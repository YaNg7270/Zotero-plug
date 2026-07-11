export type CitationAnomalyType =
  | "damaged_zotero_field"
  | "suspected_plain_text_citation"
  | "unmatched_zotero_item"
  | "citation_number_mismatch"
  | "bibliography_number_conflict"
  | "empty_zotero_field_result"
  | "duplicate_bibliography_number"
  | "same_number_multiple_references"
  | "duplicate_reference_identifier"
  | "invalid_citation_range"
  | "cited_number_missing_bibliography"
  | "bibliography_number_gap"
  | "possible_duplicate_reference"
  | "multiple_numbers_same_reference"
  | "possible_duplicate_plain_text_citation"
  | "incomplete_bibliography_metadata"
  | "bibliography_entry_not_cited"
  | "citation_sequence_starts_late";

export type CitationAnomalyCertainty = "confirmed" | "review";
export type CitationAnomalyCategory =
  | "zotero_field"
  | "body_citation"
  | "bibliography"
  | "metadata_consistency";

export type CitationSource = "zotero" | "numbered_bibliography";
export type CitationUsageStatus = "cited" | "bibliography_only";
export type CitationDetectionMethod =
  | "zotero_field"
  | "bracketed_numeric"
  | "superscript_numeric"
  | "contextual_bare_numeric";

export interface CitationSection {
  sectionId: string;
  title: string;
  level: number;
  parentId?: string;
  path: string[];
  firstParagraphIndex: number;
  lastParagraphIndex: number;
  detectionMethod: HeadingDetectionMethod;
  referenceCount: number;
  occurrenceCount: number;
  anomalyCount: number;
  isBibliography: boolean;
}

export type HeadingDetectionMethod =
  | "word_heading_style"
  | "outline_level"
  | "numbered_title"
  | "formatting_heuristic"
  | "document_start";

export interface HeadingCandidate {
  paragraphIndex: number;
  title: string;
  suggestedLevel: number;
  reason: string;
  confidence: "possible";
}

export interface CitationOccurrence {
  paragraphIndex: number;
  sectionTitle: string;
  sectionId?: string;
  sectionPath?: string[];
  nearbyText: string;
  formattedCitation: string;
  fieldCodeHash: string;
  locatorId?: string;
  detectionMethod: CitationDetectionMethod;
}

export interface ReferenceIdentifiers {
  doi?: string;
  isbn?: string;
  pmid?: string;
  arxivId?: string;
  url?: string;
  zoteroItemKeys: string[];
}

export interface CitationEntry {
  entryId: string;
  zoteroUris: string[];
  itemType?: string;
  title: string;
  authors: string[];
  year?: string;
  identifiers: ReferenceIdentifiers;
  citationNumbers: string[];
  occurrenceCount: number;
  occurrences: CitationOccurrence[];
  sources: CitationSource[];
  usageStatus: CitationUsageStatus;
  bibliographyText?: string;
  bibliographyParagraphIndex?: number;
  metadataMode?: "structured" | "raw_text";
}

export interface CitationAnomaly {
  anomalyId: string;
  type: CitationAnomalyType;
  certainty: CitationAnomalyCertainty;
  category: CitationAnomalyCategory;
  paragraphIndex: number;
  sectionTitle: string;
  nearbyText: string;
  formattedCitation?: string;
  fieldCodeHash?: string;
  citationNumbers?: string[];
  entryIds?: string[];
  locatorId?: string;
  message: string;
  evidence: string;
  suggestedCheck: string;
}

export type CitationAnomalyDraft = Omit<
  CitationAnomaly,
  "anomalyId" | "certainty" | "category" | "evidence" | "suggestedCheck"
> &
  Partial<Pick<CitationAnomaly, "certainty" | "category" | "evidence" | "suggestedCheck">>;

export interface CitationAnomalySummary {
  confirmed: number;
  review: number;
  affectedSections: number;
  affectedReferences: number;
  byCategory: Record<CitationAnomalyCategory, number>;
  byType: Partial<Record<CitationAnomalyType, number>>;
}

export interface CitationMapReport {
  generatedAt: string;
  documentTitle?: string;
  sections: CitationSection[];
  headingCandidates?: HeadingCandidate[];
  references: CitationEntry[];
  anomalies: CitationAnomaly[];
  anomalySummary: CitationAnomalySummary;
  scanMeta?: WordScanMeta;
}

export interface WordScanMeta {
  mode: "word_open_xml" | "legacy_com";
  cached: boolean;
  joinedExistingScan?: boolean;
  snapshotMs: number;
  parseMs: number;
  totalMs: number;
  fallbackReason?: string;
}

export interface RawWordField {
  code: string;
  result: string;
  type?: string;
  locatorId?: string;
  fieldIndex?: number;
  rangeStart?: number;
  rangeEnd?: number;
  resultStart?: number;
  resultEnd?: number;
}

export interface RawWordTextRun {
  text: string;
  start: number;
  end: number;
  superscript: boolean;
}

export interface RawWordParagraph {
  index: number;
  text: string;
  styleBuiltIn?: string;
  fields: RawWordField[];
  textRuns?: RawWordTextRun[];
  container?: "body" | "table";
  listLabel?: string;
  outlineLevel?: number;
  alignment?: "left" | "center" | "right" | "justify";
  boldRatio?: number;
  fontSize?: number;
}

export interface WordComStatus {
  ok: boolean;
  wordRunning: boolean;
  hasDocument: boolean;
  documentName?: string;
  documentTitle?: string;
  paragraphCount?: number;
  fieldCount?: number;
  message?: string;
}

export interface ZoteroStatus {
  ok: boolean;
  running: boolean;
  version?: string;
  apiVersion?: string;
  message?: string;
}

export interface ZoteroCollectionSummary {
  key: string;
  name: string;
  parentCollection?: string;
  level: number;
  path: string;
}

export interface LibraryReference {
  key: string;
  itemType: string;
  title: string;
  authors: string[];
  year?: string;
  identifiers: ReferenceIdentifiers;
  collectionKeys: string[];
  collectionPaths: string[];
}

export type ReferenceMatchMethod =
  | "zotero_key"
  | "doi"
  | "isbn"
  | "pmid"
  | "arxiv"
  | "url"
  | "exact_metadata";

export interface ReferenceMatch {
  wordReference: CitationEntry;
  libraryReference: LibraryReference;
  matchMethod: ReferenceMatchMethod;
}

export interface ReferenceReviewCandidate {
  wordReference: CitationEntry;
  libraryReference: LibraryReference;
  similarity: number;
}

export interface DuplicateReferenceGroup {
  identity: string;
  reason: ReferenceMatchMethod;
  references: LibraryReference[];
}

export interface LibraryComparisonStats {
  wordReferences: number;
  libraryReferences: number;
  matched: number;
  missingFromLibrary: number;
  unusedInWord: number;
  reviewCandidates: number;
  duplicateGroups: number;
}

export interface LibraryComparisonReport {
  generatedAt: string;
  documentTitle?: string;
  collection: ZoteroCollectionSummary;
  recursive: true;
  stats: LibraryComparisonStats;
  matched: ReferenceMatch[];
  missingFromLibrary: CitationEntry[];
  unusedInWord: LibraryReference[];
  reviewCandidates: ReferenceReviewCandidate[];
  duplicateGroups: DuplicateReferenceGroup[];
}
