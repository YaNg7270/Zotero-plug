import type {
  CitationAnomaly,
  CitationAnomalyCategory,
  CitationAnomalyDraft,
  CitationAnomalySummary,
  CitationAnomalyType,
  CitationEntry,
  CitationSection,
  RawWordParagraph
} from "../types";
import type { ParsedBibliography } from "./plainNumeric";
import { hashText } from "./hash";
import { expandNumberExpression } from "./numbering";

interface AnalyzeInput {
  paragraphs: RawWordParagraph[];
  sections: CitationSection[];
  references: CitationEntry[];
  bibliography: ParsedBibliography;
  baseAnomalies: CitationAnomalyDraft[];
}

export function analyzeCitationAnomalies(input: AnalyzeInput): {
  anomalies: CitationAnomaly[];
  summary: CitationAnomalySummary;
} {
  const drafts = [...input.baseAnomalies];
  const paragraphMap = new Map(input.paragraphs.map((paragraph) => [paragraph.index, paragraph]));
  const bibliographyNumbers = new Set(input.bibliography.entries.map((entry) => entry.number));

  addDuplicateBibliographyNumbers(drafts, input.bibliography, input.sections);
  addReferenceConsistencyChecks(drafts, input.references, input.sections, bibliographyNumbers);
  addBibliographyChecks(drafts, input.bibliography, input.sections);
  addCitationRangeChecks(drafts, input.paragraphs, input.sections, bibliographyNumbers);
  addPossiblePlainTextDuplicates(drafts, input.references, input.sections);

  const normalized = drafts.map((draft) => normalizeDraft(draft, input.sections, paragraphMap));
  const anomalies = deduplicate(normalized).map((anomaly) => linkToReferences(anomaly, input.references));
  return { anomalies, summary: summarizeAnomalies(anomalies) };
}

export function summarizeAnomalies(anomalies: CitationAnomaly[]): CitationAnomalySummary {
  const byCategory: Record<CitationAnomalyCategory, number> = {
    zotero_field: 0,
    body_citation: 0,
    bibliography: 0,
    metadata_consistency: 0
  };
  const byType: Partial<Record<CitationAnomalyType, number>> = {};
  for (const anomaly of anomalies) {
    byCategory[anomaly.category] += 1;
    byType[anomaly.type] = (byType[anomaly.type] ?? 0) + 1;
  }
  return {
    confirmed: anomalies.filter((item) => item.certainty === "confirmed").length,
    review: anomalies.filter((item) => item.certainty === "review").length,
    affectedSections: new Set(anomalies.map((item) => item.sectionTitle)).size,
    affectedReferences: new Set(anomalies.flatMap((item) => item.entryIds ?? [])).size,
    byCategory,
    byType
  };
}

function addDuplicateBibliographyNumbers(
  drafts: CitationAnomalyDraft[],
  bibliography: ParsedBibliography,
  sections: CitationSection[]
): void {
  const groups = groupBy(bibliography.entries, (entry) => entry.number);
  for (const [number, entries] of groups) {
    if (entries.length < 2) continue;
    const entry = entries[1];
    drafts.push(createDraft("duplicate_bibliography_number", entry.paragraphIndex, sections, {
      certainty: "confirmed",
      category: "bibliography",
      citationNumbers: [number],
      formattedCitation: `[${number}]`,
      nearbyText: entry.rawText,
      message: `文末参考文献编号 ${number} 出现了 ${entries.length} 次。`,
      evidence: `编号 ${number} 分别出现在第 ${entries.map((item) => item.paragraphIndex).join("、")} 段。`,
      suggestedCheck: "核对这些条目是否重复编号或是否有条目编号需要调整。"
    }));
  }
}

function addReferenceConsistencyChecks(
  drafts: CitationAnomalyDraft[],
  references: CitationEntry[],
  sections: CitationSection[],
  bibliographyNumbers: Set<string>
): void {
  const byNumber = new Map<string, CitationEntry[]>();
  for (const reference of references) {
    for (const number of reference.citationNumbers) {
      const entries = byNumber.get(number) ?? [];
      entries.push(reference);
      byNumber.set(number, entries);
    }
    const numeric = unique(reference.citationNumbers);
    if (reference.usageStatus === "bibliography_only" && numeric.length > 0) {
      drafts.push(referenceDraft("bibliography_entry_not_cited", reference, sections, {
        certainty: "review",
        category: "bibliography",
        paragraphIndex: reference.bibliographyParagraphIndex,
        locatorId: reference.bibliographyParagraphIndex ? `paragraph:${reference.bibliographyParagraphIndex}` : undefined,
        message: `参考文献编号 ${numeric.join("、")} 存在于文末，但正文中没有识别到对应引用。`,
        evidence: `条目“${reference.title}”的正文出现次数为 0。`,
        suggestedCheck: "确认该文献是否应在正文中引用；如果不需要，核对文末列表是否仍应保留。"
      }));
    }
    if (reference.usageStatus === "cited" && numeric.length > 1) {
      drafts.push(referenceDraft("multiple_numbers_same_reference", reference, sections, {
        certainty: "review",
        category: "metadata_consistency",
        message: `同一文献关联了多个引用编号：${numeric.join("、")}。`,
        evidence: `条目“${reference.title}”在扫描结果中对应 ${numeric.length} 个编号。`,
        suggestedCheck: "核对这些编号是否确实指向同一篇文献。"
      }));
    }
    if (bibliographyNumbers.size > 0 && reference.usageStatus === "cited") {
      const missing = numeric.filter((number) => !bibliographyNumbers.has(number));
      if (missing.length > 0) {
        drafts.push(referenceDraft("cited_number_missing_bibliography", reference, sections, {
          certainty: "confirmed",
          category: "body_citation",
          citationNumbers: missing,
          message: `正文引用编号 ${missing.join("、")} 在文末编号参考文献表中不存在。`,
          evidence: `正文已识别这些编号，但文末已解析的编号集合中没有对应条目。`,
          suggestedCheck: "检查文末是否遗漏条目，或正文编号是否已变成旧编号。"
        }));
      }
    }
  }

  const citedNumbers = references
    .filter((reference) => reference.usageStatus === "cited")
    .flatMap((reference) => reference.citationNumbers.map(Number))
    .filter(Number.isFinite)
    .sort((left, right) => left - right);
  const firstCitedNumber = citedNumbers[0];
  if (firstCitedNumber > 1) {
    const leadingUnused = references.filter(
      (reference) =>
        reference.usageStatus === "bibliography_only" &&
        reference.citationNumbers.some((number) => Number(number) >= 1 && Number(number) < firstCitedNumber)
    );
    const leadingNumbers = unique(leadingUnused.flatMap((reference) => reference.citationNumbers))
      .map(Number)
      .filter((number) => number < firstCitedNumber)
      .sort((left, right) => left - right)
      .map(String);
    if (leadingNumbers.length > 0) {
      const firstCitedReference = references.find((reference) => reference.citationNumbers.includes(String(firstCitedNumber)));
      const firstOccurrence = firstCitedReference?.occurrences[0];
      drafts.push(createDraft("citation_sequence_starts_late", firstOccurrence?.paragraphIndex ?? 1, sections, {
        certainty: "review",
        category: "body_citation",
        citationNumbers: leadingNumbers,
        entryIds: leadingUnused.map((reference) => reference.entryId),
        locatorId: firstOccurrence?.locatorId,
        formattedCitation: firstOccurrence?.formattedCitation,
        nearbyText: firstOccurrence?.nearbyText ?? "",
        message: `正文首个已识别引用编号为 ${firstCitedNumber}，此前编号 ${leadingNumbers.join("、")} 仅存在于文末。`,
        evidence: `正文使用的最小编号为 ${firstCitedNumber}；编号 ${leadingNumbers.join("、")} 的正文出现次数均为 0。`,
        suggestedCheck: "核对前置文献是否漏引，或参考文献编号是否尚未随正文整理。"
      }));
    }
  }

  for (const [number, entries] of byNumber) {
    const identities = new Set(entries.map(referenceIdentity));
    if (entries.length > 1 && identities.size > 1) {
      drafts.push(referenceDraft("same_number_multiple_references", entries[1], sections, {
        certainty: "confirmed",
        category: "metadata_consistency",
        citationNumbers: [number],
        entryIds: entries.map((entry) => entry.entryId),
        message: `引用编号 ${number} 同时对应 ${entries.length} 篇不同文献。`,
        evidence: entries.map((entry) => entry.title).join("；"),
        suggestedCheck: "核对正文和文末中该编号实际应对应的文献。"
      }));
    }
  }

  const strongGroups = new Map<string, CitationEntry[]>();
  for (const reference of references) {
    for (const identity of strongIdentifiers(reference)) {
      const entries = strongGroups.get(identity) ?? [];
      entries.push(reference);
      strongGroups.set(identity, entries);
    }
  }
  for (const [identity, entries] of strongGroups) {
    const numbers = unique(entries.flatMap((entry) => entry.citationNumbers));
    if (entries.length > 1 && numbers.length > 1) {
      drafts.push(referenceDraft("duplicate_reference_identifier", entries[1], sections, {
        certainty: "confirmed",
        category: "metadata_consistency",
        citationNumbers: numbers,
        entryIds: entries.map((entry) => entry.entryId),
        message: `同一文献标识符对应多个参考文献编号：${numbers.join("、")}。`,
        evidence: identity,
        suggestedCheck: "检查文末是否重复收录了同一文献。"
      }));
    }
  }

  const titleGroups = groupBy(
    references.filter((entry) => !strongIdentifiers(entry).length && entry.title && entry.year),
    (entry) => `${normalizeTitle(entry.title)}:${entry.year}`
  );
  for (const entries of titleGroups.values()) {
    if (entries.length < 2) continue;
    drafts.push(referenceDraft("possible_duplicate_reference", entries[1], sections, {
      certainty: "review",
      category: "metadata_consistency",
      citationNumbers: unique(entries.flatMap((entry) => entry.citationNumbers)),
      entryIds: entries.map((entry) => entry.entryId),
      message: "检测到题名和年份相同的疑似重复文献。",
      evidence: entries.map((entry) => entry.title).join("；"),
      suggestedCheck: "结合作者、期刊或原文链接确认这些条目是否为同一文献。"
    }));
  }
}

function addBibliographyChecks(
  drafts: CitationAnomalyDraft[],
  bibliography: ParsedBibliography,
  sections: CitationSection[]
): void {
  const numbers = unique(bibliography.entries.map((entry) => Number(entry.number)).filter(Number.isFinite)).sort((a, b) => a - b);
  if (numbers.length >= 2) {
    const missing: number[] = [];
    for (let value = numbers[0]; value <= numbers[numbers.length - 1]; value += 1) {
      if (!numbers.includes(value)) missing.push(value);
    }
    if (missing.length > 0) {
      const entry = bibliography.entries[0];
      drafts.push(createDraft("bibliography_number_gap", entry.paragraphIndex, sections, {
        certainty: "review",
        category: "bibliography",
        citationNumbers: missing.map(String),
        nearbyText: entry.rawText,
        message: `文末参考文献编号存在断档：缺少 ${missing.join("、")}。`,
        evidence: `已识别编号范围 ${numbers[0]}-${numbers[numbers.length - 1]}。`,
        suggestedCheck: "确认缺号是否由合并文档、删除条目或编号尚未更新造成。"
      }));
    }
  }
  for (const entry of bibliography.entries) {
    if (entry.metadataMode === "raw_text" || !entry.title || !entry.year || entry.authors.length === 0) {
      drafts.push(createDraft("incomplete_bibliography_metadata", entry.paragraphIndex, sections, {
        certainty: "review",
        category: "bibliography",
        citationNumbers: [entry.number],
        nearbyText: entry.rawText,
        message: `参考文献编号 ${entry.number} 的元数据无法完整拆分。`,
        evidence: `识别模式：${entry.metadataMode}；标题、作者或年份至少有一项缺失。`,
        suggestedCheck: "核对该条目的题名、作者和年份是否完整、格式是否统一。"
      }));
    }
  }
}

function addCitationRangeChecks(
  drafts: CitationAnomalyDraft[],
  paragraphs: RawWordParagraph[],
  sections: CitationSection[],
  knownNumbers: Set<string>
): void {
  const pattern = /[\[【(（]([^\]】)）]*\d\s*[-–—]\s*\d[^\]】)）]*)[\]】)）]/g;
  for (const paragraph of paragraphs) {
    const section = findSection(sections, paragraph.index);
    if (paragraph.container === "table" || section?.isBibliography || /^Bibliography$/i.test(paragraph.styleBuiltIn ?? "")) continue;
    for (const match of paragraph.text.matchAll(pattern)) {
      const range = match[1].match(/(\d+)\s*[-–—]\s*(\d+)/);
      if (!range) continue;
      const start = Number(range[1]);
      const end = Number(range[2]);
      const expanded = expandNumberExpression(`${start}-${end}`);
      const missing = expanded.filter((number) => knownNumbers.size > 0 && !knownNumbers.has(number));
      if (start <= end && missing.length === 0) continue;
      drafts.push(createDraft("invalid_citation_range", paragraph.index, sections, {
        certainty: "confirmed",
        category: "body_citation",
        formattedCitation: match[0],
        citationNumbers: start > end ? [String(start), String(end)] : missing,
        nearbyText: paragraph.text,
        message: start > end ? `引用范围 ${match[0]} 为倒序范围。` : `引用范围 ${match[0]} 包含不存在的编号 ${missing.join("、")}。`,
        evidence: start > end ? `范围起点 ${start} 大于终点 ${end}。` : "范围展开后无法全部匹配文末编号。",
        suggestedCheck: "核对范围两端及文末对应编号。"
      }));
    }
  }
}

function addPossiblePlainTextDuplicates(
  drafts: CitationAnomalyDraft[],
  references: CitationEntry[],
  sections: CitationSection[]
): void {
  for (const reference of references) {
    const byParagraph = groupBy(reference.occurrences, (occurrence) => String(occurrence.paragraphIndex));
    for (const occurrences of byParagraph.values()) {
      const zotero = occurrences.find((item) => item.detectionMethod === "zotero_field");
      const plain = occurrences.find((item) => item.detectionMethod !== "zotero_field");
      if (!zotero || !plain) continue;
      drafts.push(referenceDraft("possible_duplicate_plain_text_citation", reference, sections, {
        certainty: "review",
        category: "body_citation",
        paragraphIndex: plain.paragraphIndex,
        locatorId: plain.locatorId,
        formattedCitation: plain.formattedCitation,
        nearbyText: plain.nearbyText,
        message: "同一段落中检测到该文献的 Zotero 字段和字段外纯文本编号。",
        evidence: `Zotero 显示为 ${zotero.formattedCitation}，纯文本显示为 ${plain.formattedCitation}。`,
        suggestedCheck: "确认纯文本编号是否是重复引用或已脱离 Zotero 的旧引用。"
      }));
    }
  }
}

function normalizeDraft(
  draft: CitationAnomalyDraft,
  sections: CitationSection[],
  paragraphs: Map<number, RawWordParagraph>
): CitationAnomaly {
  const defaults = anomalyDefaults(draft.type);
  const section = findSection(sections, draft.paragraphIndex);
  const numbers = unique(draft.citationNumbers ?? []);
  const key = `${draft.type}:${draft.paragraphIndex}:${numbers.join(",")}:${draft.fieldCodeHash ?? ""}`;
  return {
    ...draft,
    anomalyId: `anomaly:${hashText(key)}`,
    certainty: draft.certainty ?? defaults.certainty,
    category: draft.category ?? defaults.category,
    sectionTitle: draft.sectionTitle || section?.title || "文档开头",
    nearbyText: draft.nearbyText || paragraphs.get(draft.paragraphIndex)?.text || "",
    citationNumbers: numbers,
    locatorId: draft.locatorId ?? `paragraph:${draft.paragraphIndex}`,
    evidence: draft.evidence ?? draft.message,
    suggestedCheck: draft.suggestedCheck ?? defaults.suggestedCheck
  };
}

function anomalyDefaults(type: CitationAnomalyType): {
  certainty: "confirmed" | "review";
  category: CitationAnomalyCategory;
  suggestedCheck: string;
} {
  if (type === "damaged_zotero_field" || type === "empty_zotero_field_result" || type === "unmatched_zotero_item" || type === "citation_number_mismatch") {
    return { certainty: "confirmed", category: "zotero_field", suggestedCheck: "在 Word 中定位该字段，并使用 Zotero 官方插件核对字段状态。" };
  }
  if (type === "suspected_plain_text_citation") {
    return { certainty: "review", category: "body_citation", suggestedCheck: "核对该数字是否为引用，以及是否存在对应参考文献条目。" };
  }
  if (type === "bibliography_number_conflict") {
    return { certainty: "confirmed", category: "metadata_consistency", suggestedCheck: "核对该编号在正文、Zotero 和文末列表中对应的文献。" };
  }
  return { certainty: "review", category: "metadata_consistency", suggestedCheck: "核对扫描结果所列的文献、编号和位置。" };
}

function createDraft(
  type: CitationAnomalyType,
  paragraphIndex: number,
  sections: CitationSection[],
  values: Partial<CitationAnomalyDraft> & Pick<CitationAnomalyDraft, "message">
): CitationAnomalyDraft {
  return {
    type,
    paragraphIndex,
    sectionTitle: findSection(sections, paragraphIndex)?.title ?? "文档开头",
    nearbyText: values.nearbyText ?? "",
    ...values
  };
}

function referenceDraft(
  type: CitationAnomalyType,
  reference: CitationEntry,
  sections: CitationSection[],
  values: Partial<CitationAnomalyDraft> & Pick<CitationAnomalyDraft, "message">
): CitationAnomalyDraft {
  const occurrence = reference.occurrences[0];
  return createDraft(type, values.paragraphIndex ?? occurrence?.paragraphIndex ?? reference.bibliographyParagraphIndex ?? 1, sections, {
    citationNumbers: reference.citationNumbers,
    entryIds: [reference.entryId],
    locatorId: occurrence?.locatorId ?? (reference.bibliographyParagraphIndex ? `paragraph:${reference.bibliographyParagraphIndex}` : undefined),
    formattedCitation: occurrence?.formattedCitation,
    nearbyText: occurrence?.nearbyText ?? reference.bibliographyText ?? reference.title,
    ...values
  });
}

function findSection(sections: CitationSection[], paragraphIndex: number): CitationSection | undefined {
  return [...sections].reverse().find((section) => paragraphIndex >= section.firstParagraphIndex && paragraphIndex <= section.lastParagraphIndex);
}

function deduplicate(anomalies: CitationAnomaly[]): CitationAnomaly[] {
  const result = new Map<string, CitationAnomaly>();
  for (const anomaly of anomalies) {
    const key = `${anomaly.type}:${anomaly.paragraphIndex}:${(anomaly.citationNumbers ?? []).join(",")}`;
    const existing = result.get(key);
    if (!existing) result.set(key, anomaly);
    else existing.entryIds = unique([...(existing.entryIds ?? []), ...(anomaly.entryIds ?? [])]);
  }
  return [...result.values()].sort((left, right) => left.paragraphIndex - right.paragraphIndex || left.type.localeCompare(right.type));
}

function linkToReferences(anomaly: CitationAnomaly, references: CitationEntry[]): CitationAnomaly {
  const linked = references.filter((reference) =>
    reference.citationNumbers.some((number) => anomaly.citationNumbers?.includes(number)) ||
    reference.occurrences.some((occurrence) => occurrence.fieldCodeHash === anomaly.fieldCodeHash)
  );
  return { ...anomaly, entryIds: unique([...(anomaly.entryIds ?? []), ...linked.map((entry) => entry.entryId)]) };
}

function strongIdentifiers(reference: CitationEntry): string[] {
  const identifiers = reference.identifiers;
  return [
    identifiers.doi ? `DOI:${identifiers.doi.toLowerCase().replace(/^https?:\/\/(?:dx\.)?doi\.org\//, "")}` : undefined,
    identifiers.isbn ? `ISBN:${identifiers.isbn.replace(/[^0-9X]/gi, "").toUpperCase()}` : undefined,
    identifiers.pmid ? `PMID:${identifiers.pmid}` : undefined,
    identifiers.arxivId ? `arXiv:${identifiers.arxivId.toLowerCase().replace(/v\d+$/, "")}` : undefined
  ].filter((value): value is string => Boolean(value));
}

function referenceIdentity(reference: CitationEntry): string {
  return strongIdentifiers(reference)[0] ?? `${normalizeTitle(reference.title)}:${reference.year ?? ""}`;
}

function normalizeTitle(value: string): string {
  return value.toLowerCase().replace(/[\s\p{P}\p{S}]+/gu, "");
}

function groupBy<T>(items: T[], key: (item: T) => string): Map<string, T[]> {
  const result = new Map<string, T[]>();
  for (const item of items) {
    const value = key(item);
    const group = result.get(value) ?? [];
    group.push(item);
    result.set(value, group);
  }
  return result;
}

function unique<T>(items: T[]): T[] {
  return [...new Set(items)];
}
