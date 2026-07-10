export type CitationAnomalyType =
  | "damaged_zotero_field"
  | "suspected_plain_text_citation"
  | "unmatched_zotero_item"
  | "citation_number_mismatch";

export interface CitationSection {
  title: string;
  firstParagraphIndex: number;
}

export interface CitationOccurrence {
  paragraphIndex: number;
  sectionTitle: string;
  nearbyText: string;
  formattedCitation: string;
  fieldCodeHash: string;
  locatorId?: string;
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
}

export interface CitationAnomaly {
  type: CitationAnomalyType;
  paragraphIndex: number;
  sectionTitle: string;
  nearbyText: string;
  formattedCitation?: string;
  fieldCodeHash?: string;
  citationNumbers?: string[];
  entryIds?: string[];
  message: string;
}

export interface CitationMapReport {
  generatedAt: string;
  documentTitle?: string;
  sections: CitationSection[];
  references: CitationEntry[];
  anomalies: CitationAnomaly[];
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
}

export interface RawWordParagraph {
  index: number;
  text: string;
  styleBuiltIn?: string;
  fields: RawWordField[];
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
