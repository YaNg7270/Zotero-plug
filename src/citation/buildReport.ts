import type {
  CitationAnomaly,
  CitationEntry,
  CitationMapReport,
  CitationOccurrence,
  CitationSection,
  RawWordParagraph
} from "../types";
import { extractCitationNumbers, hasPlainNumericCitation } from "./numbering";
import { isLikelyZoteroField, parseZoteroField } from "./parser";

const UNTITLED_SECTION = "未归入章节";

export function buildCitationMapReport(paragraphs: RawWordParagraph[], documentTitle?: string): CitationMapReport {
  const sections: CitationSection[] = [];
  const references = new Map<string, CitationEntry>();
  const anomalies: CitationAnomaly[] = [];
  let currentSection = UNTITLED_SECTION;

  for (const paragraph of paragraphs) {
    if (isHeading(paragraph)) {
      currentSection = paragraph.text.trim() || UNTITLED_SECTION;
      sections.push({
        title: currentSection,
        firstParagraphIndex: paragraph.index
      });
    }

    const context = {
      paragraphIndex: paragraph.index,
      sectionTitle: currentSection,
      nearbyText: createNearbyText(paragraph.text)
    };

    const zoteroFields = paragraph.fields.filter(isLikelyZoteroField);

    for (const field of zoteroFields) {
      const parsed = parseZoteroField(field, context);
      anomalies.push(...parsed.anomalies);

      for (const item of parsed.items) {
        const occurrence: CitationOccurrence = {
          ...context,
          formattedCitation: parsed.formattedCitation,
          fieldCodeHash: parsed.fieldCodeHash,
          locatorId: field.locatorId
        };
        const existing = references.get(item.entryId);

        if (existing) {
          existing.occurrences.push(occurrence);
          existing.occurrenceCount = existing.occurrences.length;
          existing.zoteroUris = unique([...existing.zoteroUris, ...item.zoteroUris]);
          existing.identifiers = mergeIdentifiers(existing.identifiers, item.identifiers);
          existing.citationNumbers = unique([
            ...existing.citationNumbers,
            ...(item.citationNumber ? [item.citationNumber] : [])
          ]);
        } else {
          references.set(item.entryId, {
            entryId: item.entryId,
            zoteroUris: item.zoteroUris,
            itemType: item.itemType,
            title: item.title,
            authors: item.authors,
            year: item.year,
            identifiers: item.identifiers,
            citationNumbers: item.citationNumber ? [item.citationNumber] : [],
            occurrenceCount: 1,
            occurrences: [occurrence]
          });
        }
      }
    }

    if (
      zoteroFields.length === 0 &&
      !isBibliographyParagraph(paragraph) &&
      hasPlainNumericCitation(paragraph.text)
    ) {
      anomalies.push({
        type: "suspected_plain_text_citation",
        paragraphIndex: paragraph.index,
        sectionTitle: currentSection,
        nearbyText: createNearbyText(paragraph.text),
        message: "该段落包含数字引用格式，但未检测到对应的 Zotero 字段。"
      });
    }
  }

  const referenceList = Array.from(references.values()).sort(compareCitationEntries);
  return {
    generatedAt: new Date().toISOString(),
    documentTitle,
    sections,
    references: referenceList,
    anomalies: anomalies.map((anomaly) => linkAnomalyToReferences(anomaly, referenceList))
  };
}

function isHeading(paragraph: RawWordParagraph): boolean {
  return normalizeHeadingStyle(paragraph.styleBuiltIn) !== undefined;
}

export function normalizeHeadingStyle(style?: string): string | undefined {
  if (!style) {
    return undefined;
  }

  const normalized = style.replace(/\s+/g, "");
  const headingMatch = normalized.match(/^Heading([1-9])$/i);
  if (headingMatch) {
    return `Heading${headingMatch[1]}`;
  }

  const localizedHeadingMatch = normalized.match(/^标题([1-9])$/);
  if (localizedHeadingMatch) {
    return `Heading${localizedHeadingMatch[1]}`;
  }

  return undefined;
}

function isBibliographyParagraph(paragraph: RawWordParagraph): boolean {
  const normalizedStyle = paragraph.styleBuiltIn?.replace(/\s+/g, "").toLowerCase();
  return normalizedStyle === "bibliography" || normalizedStyle === "参考文献" || normalizedStyle === "书目";
}

function linkAnomalyToReferences(anomaly: CitationAnomaly, references: CitationEntry[]): CitationAnomaly {
  const citationNumbers = extractNumbersFromAnomaly(anomaly);
  const entryIds = references
    .filter((entry) => {
      const matchesField = Boolean(
        anomaly.fieldCodeHash &&
          entry.occurrences.some((occurrence) => occurrence.fieldCodeHash === anomaly.fieldCodeHash)
      );
      const matchesNumber = entry.citationNumbers.some((number) => citationNumbers.includes(number));
      return matchesField || matchesNumber;
    })
    .map((entry) => entry.entryId);

  return {
    ...anomaly,
    citationNumbers,
    entryIds: unique(entryIds)
  };
}

function extractNumbersFromAnomaly(anomaly: CitationAnomaly): string[] {
  const source = anomaly.formattedCitation || anomaly.nearbyText;
  const citationGroups = source.match(/[\[\(（【][0-9,\s;\-–—]+[\]\)）】]/g) ?? [];
  return unique(citationGroups.flatMap(extractCitationNumbers));
}

function createNearbyText(text: string): string {
  const normalized = text.replace(/\s+/g, " ").trim();
  return normalized.length <= 220 ? normalized : `${normalized.slice(0, 217)}...`;
}

function unique<T>(items: T[]): T[] {
  return Array.from(new Set(items));
}

function mergeIdentifiers(
  current: CitationEntry["identifiers"],
  next: CitationEntry["identifiers"]
): CitationEntry["identifiers"] {
  return {
    doi: current.doi ?? next.doi,
    isbn: current.isbn ?? next.isbn,
    pmid: current.pmid ?? next.pmid,
    arxivId: current.arxivId ?? next.arxivId,
    url: current.url ?? next.url,
    zoteroItemKeys: unique([...current.zoteroItemKeys, ...next.zoteroItemKeys])
  };
}

function compareCitationEntries(a: CitationEntry, b: CitationEntry): number {
  const aNumber = Number(a.citationNumbers[0] ?? Number.POSITIVE_INFINITY);
  const bNumber = Number(b.citationNumbers[0] ?? Number.POSITIVE_INFINITY);

  if (Number.isFinite(aNumber) || Number.isFinite(bNumber)) {
    return aNumber - bNumber;
  }

  return a.title.localeCompare(b.title);
}
