import { XMLParser } from "fast-xml-parser";
import type { RawWordField, RawWordParagraph } from "../types";

type OrderedNode = Record<string, unknown>;

interface FieldToken {
  type: "begin" | "separate" | "end" | "instruction" | "text" | "simple";
  value?: string;
  result?: string;
}

interface ActiveField {
  code: string;
  result: string;
  phase: "instruction" | "result";
  fieldIndex: number;
}

interface ParseCounters {
  fieldIndex: number;
  zoteroIndex: number;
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
  const paragraphNodes: OrderedNode[] = [];
  collectParagraphNodes(childNodes(bodyNode), paragraphNodes);

  const counters: ParseCounters = { fieldIndex: 0, zoteroIndex: 0 };
  return paragraphNodes.map((paragraph, index) =>
    parseParagraph(paragraph, index + 1, styleNames, counters)
  );
}

function parseParagraph(
  paragraph: OrderedNode,
  paragraphIndex: number,
  styleNames: Map<string, string>,
  counters: ParseCounters
): RawWordParagraph {
  const tokens: FieldToken[] = [];
  collectTokens(childNodes(paragraph), tokens);

  const fields: RawWordField[] = [];
  const activeFields: ActiveField[] = [];
  let visibleText = "";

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
      fieldIndex: field.fieldIndex
    });
  };

  for (const token of tokens) {
    if (token.type === "begin") {
      activeFields.push({
        code: "",
        result: "",
        phase: "instruction",
        fieldIndex: ++counters.fieldIndex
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
        visibleText += value;
      }

      finishField({
        code: token.value ?? "",
        result: value,
        phase: "result",
        fieldIndex: ++counters.fieldIndex
      });
      continue;
    }

    const value = token.value ?? "";
    appendResult(activeFields, value);
    if (activeFields.every((field) => field.phase === "result")) {
      visibleText += value;
    }
  }

  while (activeFields.length > 0) {
    finishField(activeFields.pop() as ActiveField);
  }

  const styleId = readParagraphStyleId(paragraph);
  return {
    index: paragraphIndex,
    text: visibleText,
    styleBuiltIn: styleId ? styleNames.get(styleId) ?? styleId : undefined,
    fields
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

function collectTokens(nodes: OrderedNode[], tokens: FieldToken[]): void {
  for (const node of nodes) {
    const name = elementName(node);
    if (!name) {
      continue;
    }

    if (name === "fldSimple") {
      tokens.push({
        type: "simple",
        value: attribute(node, "instr") ?? "",
        result: readVisibleText(childNodes(node))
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
      tokens.push({ type: "instruction", value: textContent(node) });
      continue;
    }

    if (name === "t" || name === "delText") {
      tokens.push({ type: "text", value: textContent(node) });
      continue;
    }

    if (name === "tab") {
      tokens.push({ type: "text", value: "\t" });
      continue;
    }

    if (name === "br" || name === "cr") {
      tokens.push({ type: "text", value: "\n" });
      continue;
    }

    collectTokens(childNodes(node), tokens);
  }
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

function collectParagraphNodes(nodes: OrderedNode[], result: OrderedNode[]): void {
  for (const node of nodes) {
    const name = elementName(node);
    if (name === "p") {
      result.push(node);
      continue;
    }

    if (name === "tr") {
      collectParagraphNodes(childNodes(node), result);
      result.push({ p: [] });
      continue;
    }

    collectParagraphNodes(childNodes(node), result);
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
