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

export interface CitationEntry {
  entryId: string;
  zoteroUris: string[];
  title: string;
  authors: string[];
  year?: string;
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
