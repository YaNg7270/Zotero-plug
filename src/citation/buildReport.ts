import type {
  CitationAnomalyDraft,
  CitationEntry,
  CitationMapReport,
  CitationOccurrence,
  RawWordParagraph
} from "../types";
import { buildDocumentStructure, populateSectionStatistics } from "./documentStructure";
import { analyzeCitationAnomalies } from "./analyzeAnomalies";
import { hashText } from "./hash";
import {
  bibliographyEntriesConflict,
  detectNumericCitationCandidates,
  findZoteroResultSpans,
  parseNumberedBibliography,
  type ParsedBibliographyEntry
} from "./plainNumeric";
import { isLikelyZoteroField, parseZoteroField } from "./parser";

const UNTITLED_SECTION = "文档开头";

export function buildCitationMapReport(
  paragraphs: RawWordParagraph[],
  documentTitle?: string
): CitationMapReport {
  const structure = buildDocumentStructure(paragraphs);
  const sections = structure.sections;
  const references = new Map<string, CitationEntry>();
  const anomalies: CitationAnomalyDraft[] = [];
  const contexts = new Map<number, Omit<CitationOccurrence, "formattedCitation" | "fieldCodeHash" | "detectionMethod">>();
  const bibliography = parseNumberedBibliography(paragraphs);
  for (const paragraph of paragraphs) {
    const section = structure.sectionByParagraph.get(paragraph.index);

    const context = {
      paragraphIndex: paragraph.index,
      sectionTitle: section?.title ?? UNTITLED_SECTION,
      sectionId: section?.sectionId,
      sectionPath: section?.path,
      nearbyText: createNearbyText(paragraph.text)
    };
    contexts.set(paragraph.index, context);

    for (const field of paragraph.fields.filter(isLikelyZoteroField)) {
      const parsed = parseZoteroField(field, context);
      anomalies.push(...parsed.anomalies);

      for (const item of parsed.items) {
        const occurrence: CitationOccurrence = {
          ...context,
          formattedCitation: parsed.formattedCitation,
          fieldCodeHash: parsed.fieldCodeHash,
          locatorId: field.locatorId,
          detectionMethod: "zotero_field"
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
            occurrences: [occurrence],
            sources: ["zotero"],
            usageStatus: "cited"
          });
        }
      }
    }
  }

  const referencesByNumber = indexReferencesByNumber(references.values());
  for (const bibliographyEntry of bibliography.entries) {
    const existing = referencesByNumber.get(bibliographyEntry.number);
    if (existing) {
      if (bibliographyEntriesConflict(existing, bibliographyEntry)) {
        anomalies.push({
          type: "bibliography_number_conflict",
          paragraphIndex: bibliographyEntry.paragraphIndex,
          sectionTitle: "参考文献",
          nearbyText: createNearbyText(bibliographyEntry.rawText),
          formattedCitation: `[${bibliographyEntry.number}]`,
          fieldCodeHash: hashText(bibliographyEntry.rawText),
          citationNumbers: [bibliographyEntry.number],
          entryIds: [existing.entryId],
          message: `编号 ${bibliographyEntry.number} 的 Zotero 元数据与文末参考文献条目不一致。`
        });
      }
      mergeBibliographyEntry(existing, bibliographyEntry);
      continue;
    }

    const entry = bibliographyToCitationEntry(bibliographyEntry);
    references.set(entry.entryId, entry);
    referencesByNumber.set(bibliographyEntry.number, entry);
  }

  const knownNumbers = new Set(referencesByNumber.keys());
  for (const paragraph of paragraphs) {
    if (bibliography.paragraphIndexes.has(paragraph.index)) {
      continue;
    }
    const context = contexts.get(paragraph.index) ?? {
      paragraphIndex: paragraph.index,
      sectionTitle: UNTITLED_SECTION,
      sectionId: undefined,
      sectionPath: [UNTITLED_SECTION],
      nearbyText: createNearbyText(paragraph.text)
    };
    const zoteroFields = paragraph.fields.filter(isLikelyZoteroField);
    const candidates = detectNumericCitationCandidates(
      paragraph,
      knownNumbers,
      findZoteroResultSpans(paragraph, zoteroFields)
    );

    for (const candidate of candidates) {
      const candidateHash = hashText(
        `${paragraph.index}:${candidate.start}:${candidate.end}:${candidate.formattedCitation}`
      );
      for (const number of candidate.matchedNumbers) {
        const entry = referencesByNumber.get(number);
        if (!entry) {
          continue;
        }
        const occurrence: CitationOccurrence = {
          ...context,
          formattedCitation: candidate.formattedCitation,
          fieldCodeHash: candidateHash,
          locatorId: `paragraph:${paragraph.index}`,
          detectionMethod: candidate.detectionMethod
        };
        if (!entry.occurrences.some((item) => item.fieldCodeHash === occurrence.fieldCodeHash)) {
          entry.occurrences.push(occurrence);
          entry.occurrenceCount = entry.occurrences.length;
          entry.usageStatus = "cited";
        }
      }

      if (candidate.unmatchedNumbers.length > 0) {
        anomalies.push({
          type: "suspected_plain_text_citation",
          paragraphIndex: paragraph.index,
          sectionTitle: context.sectionTitle,
          nearbyText: context.nearbyText,
          formattedCitation: candidate.formattedCitation,
          fieldCodeHash: candidateHash,
          citationNumbers: candidate.unmatchedNumbers,
          message: `检测到数字引用 ${candidate.formattedCitation}，但编号 ${candidate.unmatchedNumbers.join(
            "、"
          )} 无法匹配 Zotero 引用或文末参考文献条目。`
        });
      }
    }
  }

  const referenceList = Array.from(references.values()).sort(compareCitationEntries);
  const analyzed = analyzeCitationAnomalies({
    paragraphs,
    sections,
    references: referenceList,
    bibliography,
    baseAnomalies: anomalies
  });
  const linkedAnomalies = analyzed.anomalies;
  populateSectionStatistics(sections, referenceList, linkedAnomalies);
  return {
    generatedAt: new Date().toISOString(),
    documentTitle,
    sections,
    headingCandidates: structure.headingCandidates,
    references: referenceList,
    anomalies: linkedAnomalies,
    anomalySummary: analyzed.summary
  };
}

function bibliographyToCitationEntry(entry: ParsedBibliographyEntry): CitationEntry {
  return {
    entryId: `bibliography:${entry.number}:${hashText(entry.rawText)}`,
    zoteroUris: [],
    itemType: entry.itemType,
    title: entry.title,
    authors: entry.authors,
    year: entry.year,
    identifiers: entry.identifiers,
    citationNumbers: [entry.number],
    occurrenceCount: 0,
    occurrences: [],
    sources: ["numbered_bibliography"],
    usageStatus: "bibliography_only",
    bibliographyText: entry.rawText,
    bibliographyParagraphIndex: entry.paragraphIndex,
    metadataMode: entry.metadataMode
  };
}

function mergeBibliographyEntry(target: CitationEntry, entry: ParsedBibliographyEntry): void {
  target.sources = unique([...target.sources, "numbered_bibliography"]);
  target.bibliographyText = entry.rawText;
  target.bibliographyParagraphIndex = entry.paragraphIndex;
  target.metadataMode = entry.metadataMode;
  target.identifiers = mergeIdentifiers(target.identifiers, entry.identifiers);
  target.year = target.year ?? entry.year;
  target.itemType = target.itemType ?? entry.itemType;
  if (target.authors.length === 0) {
    target.authors = entry.authors;
  }
  if (target.title === "未命名 Zotero 条目") {
    target.title = entry.title;
  }
}

function indexReferencesByNumber(entries: Iterable<CitationEntry>): Map<string, CitationEntry> {
  const result = new Map<string, CitationEntry>();
  for (const entry of entries) {
    for (const number of entry.citationNumbers) {
      if (!result.has(number)) {
        result.set(number, entry);
      }
    }
  }
  return result;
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
  return localizedHeadingMatch ? `Heading${localizedHeadingMatch[1]}` : undefined;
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
