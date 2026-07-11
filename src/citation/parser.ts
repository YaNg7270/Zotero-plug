import type { CitationAnomalyDraft, CitationOccurrence, RawWordField } from "../types";
import { hashText } from "./hash";
import { extractCitationNumbers } from "./numbering";

interface CslCitation {
  citationID?: string;
  citationItems?: CslCitationItem[];
  properties?: Record<string, unknown>;
}

interface CslCitationItem {
  id?: string | number;
  uris?: string[];
  itemData?: CslItemData;
}

interface CslItemData {
  id?: string | number;
  type?: string;
  title?: string;
  author?: CslName[];
  issued?: {
    "date-parts"?: Array<Array<string | number>>;
  };
  URL?: string;
  DOI?: string;
  ISBN?: string;
  PMID?: string;
  archive?: string;
  archive_location?: string;
  source?: string;
}

interface CslName {
  family?: string;
  given?: string;
  literal?: string;
}

export interface ParsedCitationItem {
  entryId: string;
  zoteroUris: string[];
  itemType?: string;
  title: string;
  authors: string[];
  year?: string;
  identifiers: import("../types").ReferenceIdentifiers;
  citationNumber?: string;
}

export interface ParsedCitationField {
  items: ParsedCitationItem[];
  formattedCitation: string;
  fieldCodeHash: string;
  anomalies: CitationAnomalyDraft[];
}

export function isLikelyZoteroField(field: RawWordField): boolean {
  const code = field.code ?? "";
  if (code.includes("ZOTERO_BIBL") || code.includes("CSL_BIBLIOGRAPHY")) {
    return false;
  }

  return code.includes("ZOTERO_ITEM") || code.includes("CSL_CITATION");
}

export function parseZoteroField(
  field: RawWordField,
  occurrenceContext: Omit<CitationOccurrence, "formattedCitation" | "fieldCodeHash" | "detectionMethod">
): ParsedCitationField {
  const fieldCodeHash = hashText(field.code);
  const formattedCitation = normalizeFieldResult(field.result);
  const baseAnomaly = {
    paragraphIndex: occurrenceContext.paragraphIndex,
    sectionTitle: occurrenceContext.sectionTitle,
    nearbyText: occurrenceContext.nearbyText,
    formattedCitation,
    fieldCodeHash,
    locatorId: field.locatorId
  };

  try {
    const citation = extractCitationJson(field.code);
    const citationItems = citation.citationItems ?? [];

    if (citationItems.length === 0) {
      return {
        items: [],
        formattedCitation,
        fieldCodeHash,
        anomalies: [
          {
            ...baseAnomaly,
            type: "damaged_zotero_field",
            message: "检测到 Zotero 字段，但其中没有可用的 citationItems 数据。"
          }
        ]
      };
    }

    const numbers = extractCitationNumbers(formattedCitation);
    const items = citationItems.map((item, index) => toParsedCitationItem(item, numbers[index]));
    const anomalies: CitationAnomalyDraft[] = [];

    if (!formattedCitation) {
      anomalies.push({
        ...baseAnomaly,
        type: "empty_zotero_field_result",
        message: "检测到 Zotero 引文字段，但字段显示结果为空。"
      });
    }

    if (numbers.length > 0 && numbers.length !== citationItems.length) {
      anomalies.push({
        ...baseAnomaly,
        type: "citation_number_mismatch",
        message: `格式化引用包含 ${numbers.length} 个编号，但 Zotero 字段中包含 ${citationItems.length} 个条目。`
      });
    }

    for (const item of items) {
      if (isUnmatchedItem(item)) {
        anomalies.push({
          ...baseAnomaly,
          type: "unmatched_zotero_item",
          message: "某个 Zotero 引用条目无法匹配到完整的文献元数据。"
        });
      }
    }

    return { items, formattedCitation, fieldCodeHash, anomalies };
  } catch (error) {
    return {
      items: [],
      formattedCitation,
      fieldCodeHash,
      anomalies: [
        {
          ...baseAnomaly,
          type: "damaged_zotero_field",
          message: error instanceof Error ? error.message : "无法解析 Zotero 字段。"
        }
      ]
    };
  }
}

export function extractCitationJson(fieldCode: string): CslCitation {
  const markerIndex = fieldCode.indexOf("CSL_CITATION");

  if (markerIndex < 0) {
    throw new Error("字段代码中不包含 CSL_CITATION。");
  }

  const jsonStart = fieldCode.indexOf("{", markerIndex);

  if (jsonStart < 0) {
    throw new Error("CSL_CITATION 字段中不包含 JSON 数据。");
  }

  const jsonText = readBalancedJson(fieldCode, jsonStart);
  return JSON.parse(jsonText) as CslCitation;
}

function readBalancedJson(value: string, startIndex: number): string {
  let depth = 0;
  let inString = false;
  let escaped = false;

  for (let index = startIndex; index < value.length; index += 1) {
    const char = value[index];

    if (inString) {
      if (escaped) {
        escaped = false;
      } else if (char === "\\") {
        escaped = true;
      } else if (char === "\"") {
        inString = false;
      }
      continue;
    }

    if (char === "\"") {
      inString = true;
      continue;
    }

    if (char === "{") {
      depth += 1;
    } else if (char === "}") {
      depth -= 1;
      if (depth === 0) {
        return value.slice(startIndex, index + 1);
      }
    }
  }

  throw new Error("CSL_CITATION 的 JSON 数据不完整。");
}

function toParsedCitationItem(item: CslCitationItem, citationNumber?: string): ParsedCitationItem {
  const data = item.itemData;
  const fallbackId = item.id ?? data?.id ?? "unknown";
  const zoteroUris = item.uris ?? [];

  return {
    entryId: zoteroUris[0] ?? String(fallbackId),
    zoteroUris,
    itemType: data?.type,
    title: data?.title?.trim() || "未命名 Zotero 条目",
    authors: formatAuthors(data?.author ?? []),
    year: extractYear(data),
    identifiers: {
      doi: data?.DOI,
      isbn: data?.ISBN,
      pmid: data?.PMID,
      arxivId: extractArxivId(data),
      url: data?.URL,
      zoteroItemKeys: zoteroUris.flatMap(extractZoteroItemKey)
    },
    citationNumber
  };
}

function extractZoteroItemKey(uri: string): string[] {
  const match = uri.match(/\/items\/([A-Z0-9]{8})(?:$|[/?#])/i);
  return match ? [match[1].toUpperCase()] : [];
}

function extractArxivId(data?: CslItemData): string | undefined {
  if (data?.archive?.toLowerCase() === "arxiv" && data.archive_location) {
    return data.archive_location;
  }

  const source = [data?.URL, data?.source].filter(Boolean).join(" ");
  return source.match(/(?:arxiv(?:\.org\/abs\/|:)\s*)([0-9]{4}\.[0-9]{4,5}(?:v\d+)?)/i)?.[1];
}

function formatAuthors(authors: CslName[]): string[] {
  return authors
    .map((author) => {
      if (author.literal) {
        return author.literal;
      }

      return [author.given, author.family].filter(Boolean).join(" ").trim();
    })
    .filter(Boolean);
}

function extractYear(data?: CslItemData): string | undefined {
  const firstPart = data?.issued?.["date-parts"]?.[0]?.[0];
  return firstPart === undefined ? undefined : String(firstPart);
}

function normalizeFieldResult(result: string): string {
  return result.replace(/\s+/g, " ").trim();
}

function isUnmatchedItem(item: ParsedCitationItem): boolean {
  return item.title === "未命名 Zotero 条目" || item.entryId === "unknown";
}
