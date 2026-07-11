import { XMLParser } from "fast-xml-parser";
import type { RawWordField, RawWordParagraph, RawWordTextRun } from "../types";

type OrderedNode = Record<string, unknown>;

interface FieldToken {
  type: "begin" | "separate" | "end" | "instruction" | "text" | "simple";
  value?: string;
  result?: string;
  superscript?: boolean;
  runIndex?: number;
}

interface ActiveField {
  code: string;
  result: string;
  phase: "instruction" | "result";
  fieldIndex: number;
  resultStart?: number;
}

interface ParseCounters {
  fieldIndex: number;
  zoteroIndex: number;
}

interface ParagraphNode {
  node: OrderedNode;
  container: "body" | "table";
}

interface NumberingLevel {
  start: number;
  format: string;
  text: string;
}

interface NumberingResolver {
  resolve(paragraph: OrderedNode): string | undefined;
}

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "",
  removeNSPrefix: true,
  preserveOrder: true,
  processEntities: true,
  trimValues: false
});

export function parseWordOpenXml(xml: string): RawWordParagraph[] {
  const parsed = parser.parse(xml) as OrderedNode[];
  const documentNode = findElement(parsed, "document");

  if (!documentNode) {
    throw new Error("Word Open XML 中缺少 document 节点。");
  }

  const bodyNode = findElement(childNodes(documentNode), "body");
  if (!bodyNode) {
    throw new Error("Word Open XML 中缺少正文 body 节点。");
  }

  const styleNames = readParagraphStyleNames(parsed);
  const paragraphNodes: ParagraphNode[] = [];
  collectParagraphNodes(childNodes(bodyNode), paragraphNodes);
  const numbering = createNumberingResolver(parsed);

  const counters: ParseCounters = { fieldIndex: 0, zoteroIndex: 0 };
  return paragraphNodes.map((paragraph, index) =>
    parseParagraph(paragraph.node, index + 1, styleNames, counters, paragraph.container, numbering)
  );
}

function parseParagraph(
  paragraph: OrderedNode,
  paragraphIndex: number,
  styleNames: Map<string, string>,
  counters: ParseCounters,
  container: "body" | "table",
  numbering: NumberingResolver
): RawWordParagraph {
  const tokens: FieldToken[] = [];
  collectTokens(childNodes(paragraph), tokens, { nextRunIndex: 0 });

  const fields: RawWordField[] = [];
  const textRuns: Array<RawWordTextRun & { runIndex?: number }> = [];
  const activeFields: ActiveField[] = [];
  let visibleText = "";

  const appendVisibleText = (value: string, token: FieldToken) => {
    if (!value) {
      return;
    }
    const start = visibleText.length;
    visibleText += value;
    const end = visibleText.length;
    const previous = textRuns[textRuns.length - 1];
    if (
      previous &&
      previous.end === start &&
      previous.superscript === Boolean(token.superscript) &&
      token.runIndex !== undefined &&
      token.runIndex === previous.runIndex
    ) {
      previous.text += value;
      previous.end = end;
      return;
    }
    textRuns.push({
      text: value,
      start,
      end,
      superscript: Boolean(token.superscript),
      runIndex: token.runIndex
    });
  };

  const finishField = (field: ActiveField) => {
    const code = field.code.replace(/\s+/g, " ").trim();
    const isZotero = code.includes("ZOTERO_ITEM") || code.includes("CSL_CITATION");
    const citationId = readCitationId(code);
    const locatorId = isZotero
      ? `zotero:${++counters.zoteroIndex}:${paragraphIndex}${citationId ? `:${encodeURIComponent(citationId)}` : ""}`
      : undefined;

    fields.push({
      code,
      result: field.result.replace(/\s+/g, " ").trim(),
      type: /^\s*ADDIN\b/i.test(code) ? "Addin" : undefined,
      locatorId,
      fieldIndex: field.fieldIndex,
      resultStart: field.resultStart,
      resultEnd: field.resultStart === undefined ? undefined : visibleText.length
    });
  };

  for (const token of tokens) {
    if (token.type === "begin") {
      activeFields.push({
        code: "",
        result: "",
        phase: "instruction",
        fieldIndex: ++counters.fieldIndex,
        resultStart: undefined
      });
      continue;
    }

    if (token.type === "instruction") {
      const current = activeFields[activeFields.length - 1];
      if (current) {
        current.code += token.value ?? "";
      }
      continue;
    }

    if (token.type === "separate") {
      const current = activeFields[activeFields.length - 1];
      if (current) {
        current.phase = "result";
        current.resultStart = visibleText.length;
      }
      continue;
    }

    if (token.type === "end") {
      const current = activeFields.pop();
      if (current) {
        finishField(current);
      }
      continue;
    }

    if (token.type === "simple") {
      const value = token.result ?? "";
      appendResult(activeFields, value);
      if (activeFields.every((field) => field.phase === "result")) {
        appendVisibleText(value, token);
      }

      finishField({
        code: token.value ?? "",
        result: value,
        phase: "result",
        fieldIndex: ++counters.fieldIndex,
        resultStart: Math.max(0, visibleText.length - value.length)
      });
      continue;
    }

    const value = token.value ?? "";
    appendResult(activeFields, value);
    if (activeFields.every((field) => field.phase === "result")) {
      appendVisibleText(value, token);
    }
  }

  while (activeFields.length > 0) {
    finishField(activeFields.pop() as ActiveField);
  }

  const styleId = readParagraphStyleId(paragraph);
  const formatting = readParagraphFormatting(paragraph);
  return {
    index: paragraphIndex,
    text: visibleText,
    styleBuiltIn: styleId ? styleNames.get(styleId) ?? styleId : undefined,
    fields,
    textRuns: textRuns.map(({ text, start, end, superscript }) => ({ text, start, end, superscript })),
    container,
    listLabel: numbering.resolve(paragraph),
    ...formatting
  };
}

function readParagraphFormatting(paragraph: OrderedNode): Pick<
  RawWordParagraph,
  "outlineLevel" | "alignment" | "boldRatio" | "fontSize"
> {
  const properties = childNodes(paragraph).find((node) => elementName(node) === "pPr");
  const outlineNode = properties
    ? childNodes(properties).find((node) => elementName(node) === "outlineLvl")
    : undefined;
  const alignmentNode = properties
    ? childNodes(properties).find((node) => elementName(node) === "jc")
    : undefined;
  const runs = findElements(childNodes(paragraph), "r");
  let visibleCharacters = 0;
  let boldCharacters = 0;
  let maximumHalfPoints = 0;

  for (const run of runs) {
    const textLength = readVisibleText(childNodes(run)).replace(/\s/g, "").length;
    if (textLength === 0) {
      continue;
    }
    visibleCharacters += textLength;
    const runProperties = childNodes(run).find((node) => elementName(node) === "rPr");
    if (!runProperties) {
      continue;
    }
    const boldNode = childNodes(runProperties).find((node) => elementName(node) === "b");
    if (boldNode && attribute(boldNode, "val") !== "0" && attribute(boldNode, "val") !== "false") {
      boldCharacters += textLength;
    }
    const sizeNode = childNodes(runProperties).find((node) => elementName(node) === "sz");
    maximumHalfPoints = Math.max(maximumHalfPoints, Number(sizeNode ? attribute(sizeNode, "val") : 0) || 0);
  }

  const alignment = alignmentNode ? attribute(alignmentNode, "val") : undefined;
  return {
    outlineLevel: outlineNode ? (Number(attribute(outlineNode, "val")) || 0) + 1 : undefined,
    alignment:
      alignment === "center" || alignment === "right" || alignment === "both"
        ? alignment === "both"
          ? "justify"
          : alignment
        : alignment === "left"
          ? "left"
          : undefined,
    boldRatio: visibleCharacters > 0 ? boldCharacters / visibleCharacters : undefined,
    fontSize: maximumHalfPoints > 0 ? maximumHalfPoints / 2 : undefined
  };
}

function readCitationId(code: string): string | undefined {
  return code.match(/"citationID"\s*:\s*"([^"]+)"/)?.[1];
}

function appendResult(fields: ActiveField[], value: string): void {
  for (const field of fields) {
    if (field.phase === "result") {
      field.result += value;
    }
  }
}

function collectTokens(
  nodes: OrderedNode[],
  tokens: FieldToken[],
  state: { nextRunIndex: number },
  run?: { index: number; superscript: boolean }
): void {
  for (const node of nodes) {
    const name = elementName(node);
    if (!name) {
      continue;
    }

    if (name === "r") {
      const runState = {
        index: state.nextRunIndex++,
        superscript: isSuperscriptRun(node)
      };
      collectTokens(childNodes(node), tokens, state, runState);
      continue;
    }

    if (name === "fldSimple") {
      tokens.push({
        type: "simple",
        value: attribute(node, "instr") ?? "",
        result: readVisibleText(childNodes(node)),
        superscript: run?.superscript,
        runIndex: run?.index
      });
      continue;
    }

    if (name === "fldChar") {
      const fieldType = attribute(node, "fldCharType");
      if (fieldType === "begin" || fieldType === "separate" || fieldType === "end") {
        tokens.push({ type: fieldType });
      }
      continue;
    }

    if (name === "instrText") {
      tokens.push({ type: "instruction", value: textContent(node), runIndex: run?.index });
      continue;
    }

    if (name === "t" || name === "delText") {
      tokens.push({
        type: "text",
        value: textContent(node),
        superscript: run?.superscript,
        runIndex: run?.index
      });
      continue;
    }

    if (name === "tab") {
      tokens.push({ type: "text", value: "\t", superscript: run?.superscript, runIndex: run?.index });
      continue;
    }

    if (name === "br" || name === "cr") {
      tokens.push({ type: "text", value: "\n", superscript: run?.superscript, runIndex: run?.index });
      continue;
    }

    collectTokens(childNodes(node), tokens, state, run);
  }
}

function isSuperscriptRun(run: OrderedNode): boolean {
  const properties = childNodes(run).find((node) => elementName(node) === "rPr");
  const verticalAlign = properties
    ? childNodes(properties).find((node) => elementName(node) === "vertAlign")
    : undefined;
  return verticalAlign ? attribute(verticalAlign, "val") === "superscript" : false;
}

function readVisibleText(nodes: OrderedNode[]): string {
  let value = "";
  for (const node of nodes) {
    const name = elementName(node);
    if (name === "instrText" || name === "fldChar") {
      continue;
    }
    if (name === "t" || name === "delText") {
      value += textContent(node);
      continue;
    }
    if (name === "tab") {
      value += "\t";
      continue;
    }
    if (name === "br" || name === "cr") {
      value += "\n";
      continue;
    }
    value += readVisibleText(childNodes(node));
  }
  return value;
}

function readParagraphStyleNames(nodes: OrderedNode[]): Map<string, string> {
  const styles = new Map<string, string>();
  const stylesNode = findElement(nodes, "styles");
  if (!stylesNode) {
    return styles;
  }

  for (const styleNode of findElements(childNodes(stylesNode), "style")) {
    if (attribute(styleNode, "type") !== "paragraph") {
      continue;
    }

    const styleId = attribute(styleNode, "styleId");
    const nameNode = findElement(childNodes(styleNode), "name");
    const styleName = nameNode ? attribute(nameNode, "val") : undefined;
    if (styleId && styleName) {
      styles.set(styleId, styleName);
    }
  }

  return styles;
}

function readParagraphStyleId(paragraph: OrderedNode): string | undefined {
  const paragraphProperties = childNodes(paragraph).find((node) => elementName(node) === "pPr");
  if (!paragraphProperties) {
    return undefined;
  }

  const styleNode = childNodes(paragraphProperties).find((node) => elementName(node) === "pStyle");
  return styleNode ? attribute(styleNode, "val") : undefined;
}

function createNumberingResolver(nodes: OrderedNode[]): NumberingResolver {
  const numberingNode = findElement(nodes, "numbering");
  const levels = new Map<string, NumberingLevel>();
  const numberToAbstract = new Map<string, string>();
  const counters = new Map<string, number>();

  if (numberingNode) {
    for (const abstractNode of childNodes(numberingNode).filter(
      (node) => elementName(node) === "abstractNum"
    )) {
      const abstractId = attribute(abstractNode, "abstractNumId");
      if (!abstractId) {
        continue;
      }
      for (const levelNode of childNodes(abstractNode).filter((node) => elementName(node) === "lvl")) {
        const level = attribute(levelNode, "ilvl") ?? "0";
        const startNode = childNodes(levelNode).find((node) => elementName(node) === "start");
        const formatNode = childNodes(levelNode).find((node) => elementName(node) === "numFmt");
        const textNode = childNodes(levelNode).find((node) => elementName(node) === "lvlText");
        levels.set(`${abstractId}:${level}`, {
          start: Number(startNode ? attribute(startNode, "val") : "1") || 1,
          format: formatNode ? attribute(formatNode, "val") ?? "decimal" : "decimal",
          text: textNode ? attribute(textNode, "val") ?? `%${Number(level) + 1}` : `%${Number(level) + 1}`
        });
      }
    }

    for (const numberNode of childNodes(numberingNode).filter((node) => elementName(node) === "num")) {
      const numberId = attribute(numberNode, "numId");
      const abstractNode = childNodes(numberNode).find((node) => elementName(node) === "abstractNumId");
      const abstractId = abstractNode ? attribute(abstractNode, "val") : undefined;
      if (numberId && abstractId) {
        numberToAbstract.set(numberId, abstractId);
      }
    }
  }

  return {
    resolve(paragraph) {
      const properties = childNodes(paragraph).find((node) => elementName(node) === "pPr");
      const numberProperties = properties
        ? childNodes(properties).find((node) => elementName(node) === "numPr")
        : undefined;
      if (!numberProperties) {
        return undefined;
      }

      const numberIdNode = childNodes(numberProperties).find((node) => elementName(node) === "numId");
      const levelNode = childNodes(numberProperties).find((node) => elementName(node) === "ilvl");
      const numberId = numberIdNode ? attribute(numberIdNode, "val") : undefined;
      const level = levelNode ? attribute(levelNode, "val") ?? "0" : "0";
      if (!numberId || numberId === "0") {
        return undefined;
      }

      const abstractId = numberToAbstract.get(numberId);
      const definition = abstractId ? levels.get(`${abstractId}:${level}`) : undefined;
      if (!definition || definition.format !== "decimal") {
        return undefined;
      }

      const key = `${numberId}:${level}`;
      const value = counters.get(key) ?? definition.start;
      counters.set(key, value + 1);
      return definition.text.replace(new RegExp(`%${Number(level) + 1}`, "g"), String(value));
    }
  };
}

function collectParagraphNodes(
  nodes: OrderedNode[],
  result: ParagraphNode[],
  container: "body" | "table" = "body"
): void {
  for (const node of nodes) {
    const name = elementName(node);
    if (name === "p") {
      result.push({ node, container });
      continue;
    }

    if (name === "tbl") {
      collectParagraphNodes(childNodes(node), result, "table");
      continue;
    }

    if (name === "tr") {
      collectParagraphNodes(childNodes(node), result, "table");
      result.push({ node: { p: [] }, container: "table" });
      continue;
    }

    collectParagraphNodes(childNodes(node), result, container);
  }
}

function findElement(nodes: OrderedNode[], targetName: string): OrderedNode | undefined {
  for (const node of nodes) {
    if (elementName(node) === targetName) {
      return node;
    }

    const nested = findElement(childNodes(node), targetName);
    if (nested) {
      return nested;
    }
  }

  return undefined;
}

function findElements(nodes: OrderedNode[], targetName: string): OrderedNode[] {
  const result: OrderedNode[] = [];
  for (const node of nodes) {
    if (elementName(node) === targetName) {
      result.push(node);
    }
    result.push(...findElements(childNodes(node), targetName));
  }
  return result;
}

function elementName(node: OrderedNode): string | undefined {
  return Object.keys(node).find((key) => key !== ":@" && key !== "#text" && !key.startsWith("?"));
}

function childNodes(node: OrderedNode): OrderedNode[] {
  const name = elementName(node);
  const children = name ? node[name] : undefined;
  return Array.isArray(children) ? (children as OrderedNode[]) : [];
}

function attribute(node: OrderedNode, name: string): string | undefined {
  const attributes = node[":@"];
  if (!attributes || typeof attributes !== "object") {
    return undefined;
  }

  const value = (attributes as Record<string, unknown>)[name];
  return value === undefined ? undefined : String(value);
}

function textContent(node: OrderedNode): string {
  const children = childNodes(node);
  return children
    .map((child) => {
      const value = child["#text"];
      return value === undefined ? textContent(child) : String(value);
    })
    .join("");
}
