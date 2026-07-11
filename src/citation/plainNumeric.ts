import type {
  CitationDetectionMethod,
  RawWordParagraph,
  ReferenceIdentifiers
} from "../types";
import { expandNumberExpression, extractCitationNumbers, normalizeSuperscriptExpression } from "./numbering";

export interface ParsedBibliographyEntry {
  number: string;
  paragraphIndex: number;
  rawText: string;
  title: string;
  authors: string[];
  year?: string;
  itemType?: string;
  identifiers: ReferenceIdentifiers;
  metadataMode: "structured" | "raw_text";
}

export interface ParsedBibliography {
  entries: ParsedBibliographyEntry[];
  paragraphIndexes: Set<number>;
}

export interface NumericCitationCandidate {
  formattedCitation: string;
  numbers: string[];
  matchedNumbers: string[];
  unmatchedNumbers: string[];
  detectionMethod: Exclude<CitationDetectionMethod, "zotero_field">;
  start: number;
  end: number;
}

interface EntryDraft {
  number: string;
  paragraphIndex: number;
  texts: string[];
  paragraphIndexes: number[];
}

const BIBLIOGRAPHY_HEADING = /^(参考文献|references|bibliography|书目)\s*$/i;
const ENTRY_PREFIX = /^\s*(?:\[(\d+)\]|【(\d+)】|\((\d+)\)|（(\d+)）|(\d+)[.、)])\s*(.*)$/s;
const BRACKETED_CITATION = /([\[【(（])([0-9,，;；\s\-–—]+)([\]】)）])/g;
const SUPERSCRIPT_SEQUENCE = /[⁰¹²³⁴⁵⁶⁷⁸⁹](?:[⁰¹²³⁴⁵⁶⁷⁸⁹⁻,，;；\s]*[⁰¹²³⁴⁵⁶⁷⁸⁹])?/g;
const BARE_EXPRESSION = /^\d+(?:\s*[-–—,，;；]\s*\d+)*$/;
const CITATION_END = /^\s*(?:$|[，,。.;；:：!?！？)）\]】])/;
const UNIT_OR_PERCENT = /^\s*(?:%|％|℃|°|mg|ng|g|kg|ml|l|h|d|s|mm|cm|m|km|mol|ppm|ppb)\b/i;
const LABEL_CONTEXT = /(?:第|图|表|式|公式|章|节|页|卷|期)\s*$/;

export function parseNumberedBibliography(paragraphs: RawWordParagraph[]): ParsedBibliography {
  const headingIndex = paragraphs.findIndex((paragraph) =>
    BIBLIOGRAPHY_HEADING.test(paragraph.text.trim())
  );
  if (headingIndex >= 0) {
    const end = findBibliographyEnd(paragraphs, headingIndex + 1);
    const parsed = parseBibliographyRegion(paragraphs, headingIndex + 1, end);
    if (parsed.entries.length > 0) {
      parsed.paragraphIndexes.add(paragraphs[headingIndex].index);
      return parsed;
    }
  }

  const styleIndex = paragraphs.findIndex((paragraph) => isBibliographyStyle(paragraph.styleBuiltIn));
  if (styleIndex >= 0) {
    const parsed = parseBibliographyRegion(paragraphs, styleIndex, paragraphs.length, true);
    if (parsed.entries.length > 0) {
      return parsed;
    }
  }

  const tailStart = Math.floor(paragraphs.length * 0.5);
  const fallback = parseBibliographyRegion(paragraphs, tailStart, paragraphs.length);
  const signalCount = fallback.entries.filter((entry) => hasBibliographySignal(entry.rawText)).length;
  return fallback.entries.length >= 3 && signalCount >= 2
    ? fallback
    : { entries: [], paragraphIndexes: new Set<number>() };
}

export function detectNumericCitationCandidates(
  paragraph: RawWordParagraph,
  knownNumbers: Set<string>,
  excludedSpans: Array<{ start: number; end: number }>
): NumericCitationCandidate[] {
  if (isHeadingStyle(paragraph.styleBuiltIn)) {
    return [];
  }

  const candidates: NumericCitationCandidate[] = [];
  const occupied: Array<{ start: number; end: number }> = [...excludedSpans];
  const text = paragraph.text;

  for (const match of text.matchAll(BRACKETED_CITATION)) {
    const start = match.index ?? 0;
    const end = start + match[0].length;
    if (overlapsAny(start, end, occupied)) {
      continue;
    }
    const numbers = expandNumberExpression(match[2]);
    if (numbers.length === 0) {
      continue;
    }
    const isRound = match[1] === "(" || match[1] === "（";
    if (isRound && !numbers.every((number) => knownNumbers.has(number))) {
      continue;
    }
    candidates.push(toCandidate(match[0], numbers, knownNumbers, "bracketed_numeric", start, end));
    occupied.push({ start, end });
  }

  for (const match of text.matchAll(SUPERSCRIPT_SEQUENCE)) {
    const start = match.index ?? 0;
    const end = start + match[0].length;
    if (overlapsAny(start, end, occupied)) {
      continue;
    }
    const normalized = normalizeSuperscriptExpression(match[0]);
    const numbers = normalized ? expandNumberExpression(normalized) : [];
    if (numbers.length === 0 || !numbers.every((number) => knownNumbers.has(number))) {
      continue;
    }
    candidates.push(toCandidate(match[0], numbers, knownNumbers, "superscript_numeric", start, end));
    occupied.push({ start, end });
  }

  for (const run of paragraph.textRuns ?? []) {
    const trimmed = run.text.trim();
    const offset = run.text.indexOf(trimmed);
    const start = run.start + Math.max(0, offset);
    const end = start + trimmed.length;
    if (!trimmed || overlapsAny(start, end, occupied)) {
      continue;
    }

    if (run.superscript) {
      const normalizedSuperscript = normalizeSuperscriptExpression(trimmed);
      const expression = normalizedSuperscript ?? (BARE_EXPRESSION.test(trimmed) ? trimmed : undefined);
      const numbers = expression ? expandNumberExpression(expression) : [];
      if (numbers.length > 0 && numbers.every((number) => knownNumbers.has(number))) {
        candidates.push(toCandidate(trimmed, numbers, knownNumbers, "superscript_numeric", start, end));
        occupied.push({ start, end });
      }
      continue;
    }

    if (
      paragraph.container !== "table" &&
      BARE_EXPRESSION.test(trimmed) &&
      isStrictBareCitation(text, start, end) &&
      !LABEL_CONTEXT.test(text.slice(Math.max(0, start - 8), start))
    ) {
      const numbers = expandNumberExpression(trimmed);
      if (numbers.length > 0 && numbers.every((number) => knownNumbers.has(number))) {
        candidates.push(toCandidate(trimmed, numbers, knownNumbers, "contextual_bare_numeric", start, end));
        occupied.push({ start, end });
      }
    }
  }

  return candidates.sort((left, right) => left.start - right.start);
}

export function findZoteroResultSpans(
  paragraph: RawWordParagraph,
  fields: Array<{ result: string; resultStart?: number; resultEnd?: number }>
): Array<{ start: number; end: number }> {
  const spans: Array<{ start: number; end: number }> = [];
  let fallbackSearchStart = 0;
  for (const field of fields) {
    if (field.resultStart !== undefined && field.resultEnd !== undefined) {
      spans.push({ start: field.resultStart, end: field.resultEnd });
      continue;
    }
    const result = field.result.trim();
    if (!result) {
      continue;
    }
    const start = paragraph.text.indexOf(result, fallbackSearchStart);
    if (start >= 0) {
      spans.push({ start, end: start + result.length });
      fallbackSearchStart = start + result.length;
    }
  }
  return spans;
}

export function bibliographyEntriesConflict(
  zotero: { title: string; identifiers: ReferenceIdentifiers },
  bibliography: ParsedBibliographyEntry
): boolean {
  const leftDoi = normalizeDoi(zotero.identifiers.doi);
  const rightDoi = normalizeDoi(bibliography.identifiers.doi);
  if (leftDoi && rightDoi) {
    return leftDoi !== rightDoi;
  }
  if (bibliography.metadataMode !== "structured") {
    return false;
  }
  const leftTitle = normalizeTitle(zotero.title);
  const rightTitle = normalizeTitle(bibliography.title);
  if (!leftTitle || !rightTitle || leftTitle.includes(rightTitle) || rightTitle.includes(leftTitle)) {
    return false;
  }
  return diceSimilarity(leftTitle, rightTitle) < 0.6;
}

function parseBibliographyRegion(
  paragraphs: RawWordParagraph[],
  start: number,
  end: number,
  requireBibliographyStyle = false
): ParsedBibliography {
  const drafts: EntryDraft[] = [];
  let current: EntryDraft | undefined;

  for (let index = start; index < end; index += 1) {
    const paragraph = paragraphs[index];
    if (current && isHeadingStyle(paragraph.styleBuiltIn) && !BIBLIOGRAPHY_HEADING.test(paragraph.text.trim())) {
      break;
    }
    if (requireBibliographyStyle && !isBibliographyStyle(paragraph.styleBuiltIn) && !current) {
      continue;
    }

    const entryStart = parseEntryStart(paragraph);
    if (entryStart) {
      if (current) {
        drafts.push(current);
      }
      current = {
        number: entryStart.number,
        paragraphIndex: paragraph.index,
        texts: entryStart.text ? [entryStart.text] : [],
        paragraphIndexes: [paragraph.index]
      };
      continue;
    }

    const text = paragraph.text.trim();
    if (current && text && (isBibliographyStyle(paragraph.styleBuiltIn) || !requireBibliographyStyle)) {
      current.texts.push(text);
      current.paragraphIndexes.push(paragraph.index);
    }
  }

  if (current) {
    drafts.push(current);
  }

  const paragraphIndexes = new Set<number>();
  for (const draft of drafts) {
    draft.paragraphIndexes.forEach((index) => paragraphIndexes.add(index));
  }
  return {
    entries: drafts.map((draft) => parseBibliographyMetadata(draft)),
    paragraphIndexes
  };
}

function parseEntryStart(paragraph: RawWordParagraph): { number: string; text: string } | undefined {
  const match = paragraph.text.match(ENTRY_PREFIX);
  if (match) {
    return {
      number: match.slice(1, 6).find(Boolean) as string,
      text: match[6].trim()
    };
  }

  const listNumber = paragraph.listLabel?.match(/\d+/)?.[0];
  return listNumber ? { number: listNumber, text: paragraph.text.trim() } : undefined;
}

function parseBibliographyMetadata(draft: EntryDraft): ParsedBibliographyEntry {
  const rawText = draft.texts.join(" ").replace(/\s+/g, " ").trim();
  const doi = rawText.match(/\b10\.\d{4,9}\/[-._;()/:A-Z0-9]+/i)?.[0].replace(/[.,;]+$/, "");
  const url = rawText.match(/https?:\/\/[^\s\]）)]+/i)?.[0].replace(/[.,;]+$/, "");
  const withoutAccessDate = rawText.replace(/\[(?:18|19|20)\d{2}-\d{1,2}-\d{1,2}\]/g, "");
  const year = withoutAccessDate.match(/\b(?:18|19|20)\d{2}\b/)?.[0];
  const typeCode = rawText.match(/\[([A-Z]+)(?:\/OL)?\]/i)?.[1]?.toUpperCase();
  const structured = extractStructuredMetadata(rawText, year);

  return {
    number: draft.number,
    paragraphIndex: draft.paragraphIndex,
    rawText,
    title: structured?.title || rawText || `参考文献 ${draft.number}`,
    authors: structured?.authors ?? [],
    year,
    itemType: mapItemType(typeCode),
    identifiers: {
      doi,
      url,
      zoteroItemKeys: []
    },
    metadataMode: structured ? "structured" : "raw_text"
  };
}

function extractStructuredMetadata(
  rawText: string,
  year?: string
): { title: string; authors: string[] } | undefined {
  const apa = rawText.match(/^(.+?)\s*\((?:18|19|20)\d{2}[a-z]?\)\.\s*(.+?)\.\s+/i);
  if (apa) {
    return { title: cleanTitle(apa[2]), authors: parseAuthors(apa[1]) };
  }

  const quoted = rawText.match(/[“"]([^”"]{8,})[”"]/);
  if (quoted) {
    const authorText = rawText.slice(0, quoted.index).replace(/[,，\s]+$/, "");
    return { title: cleanTitle(quoted[1]), authors: parseAuthors(authorText) };
  }

  const typeMarker = rawText.search(/\[[A-Z]+(?:\/OL)?\]/i);
  const beforeType = typeMarker >= 0 ? rawText.slice(0, typeMarker) : rawText;
  const authorBreak = beforeType.search(/\.\s+/);
  if (authorBreak > 0) {
    const authors = beforeType.slice(0, authorBreak).trim();
    const title = cleanTitle(beforeType.slice(authorBreak + 1));
    if (title.length >= 6 && authors.length >= 2) {
      return { title, authors: parseAuthors(authors) };
    }
  }

  if (year) {
    const yearIndex = rawText.indexOf(year);
    const afterYear = yearIndex >= 0 ? rawText.slice(yearIndex + year.length).replace(/^[).,，\s]+/, "") : "";
    const title = afterYear.split(/\.\s+/)[0]?.trim();
    if (title && title.length >= 8) {
      return { title: cleanTitle(title), authors: parseAuthors(rawText.slice(0, yearIndex)) };
    }
  }
  return undefined;
}

function parseAuthors(value: string): string[] {
  return value
    .replace(/\s*(?:等|et\s+al\.)\s*$/i, "")
    .split(/[;；]|\s+and\s+|，|,(?=\s*[A-Z\p{L}])/iu)
    .map((author) => author.trim().replace(/^[,，\s]+|[,，\s]+$/g, ""))
    .filter(Boolean);
}

function cleanTitle(value: string): string {
  return value.trim().replace(/^[.，,\s]+|[.，,\s]+$/g, "");
}

function mapItemType(typeCode?: string): string | undefined {
  const types: Record<string, string> = {
    J: "article-journal",
    M: "book",
    C: "paper-conference",
    D: "thesis",
    R: "report",
    EB: "webpage",
    N: "article-newspaper",
    P: "patent",
    S: "standard"
  };
  return typeCode ? types[typeCode] : undefined;
}

function findBibliographyEnd(paragraphs: RawWordParagraph[], start: number): number {
  for (let index = start; index < paragraphs.length; index += 1) {
    if (isHeadingStyle(paragraphs[index].styleBuiltIn) && paragraphs[index].text.trim()) {
      return index;
    }
  }
  return paragraphs.length;
}

function toCandidate(
  formattedCitation: string,
  numbers: string[],
  knownNumbers: Set<string>,
  detectionMethod: NumericCitationCandidate["detectionMethod"],
  start: number,
  end: number
): NumericCitationCandidate {
  const uniqueNumbers = Array.from(new Set(numbers));
  return {
    formattedCitation,
    numbers: uniqueNumbers,
    matchedNumbers: uniqueNumbers.filter((number) => knownNumbers.has(number)),
    unmatchedNumbers: uniqueNumbers.filter((number) => !knownNumbers.has(number)),
    detectionMethod,
    start,
    end
  };
}

function isStrictBareCitation(text: string, start: number, end: number): boolean {
  const before = text.slice(0, start);
  const after = text.slice(end);
  if (!CITATION_END.test(after) || UNIT_OR_PERCENT.test(after)) {
    return false;
  }
  if (/[\d.]\s*$/.test(before) || /^\s*[\d.%％]/.test(after)) {
    return false;
  }
  const sentence = before.split(/[。.!?！？；;]/).pop()?.trim() ?? "";
  return sentence.length >= 4;
}

function overlapsAny(start: number, end: number, spans: Array<{ start: number; end: number }>): boolean {
  return spans.some((span) => start < span.end && end > span.start);
}

function hasBibliographySignal(value: string): boolean {
  return /\b(?:18|19|20)\d{2}\b/.test(value) || /\b10\.\d{4,9}\//i.test(value) || /https?:\/\//i.test(value);
}

function isBibliographyStyle(style?: string): boolean {
  const normalized = style?.replace(/\s+/g, "").toLowerCase();
  return normalized === "bibliography" || normalized === "参考文献" || normalized === "书目";
}

function isHeadingStyle(style?: string): boolean {
  return /^(?:heading|标题)\s*[1-9]$/i.test(style?.trim() ?? "");
}

function normalizeDoi(value?: string): string {
  return (value ?? "").trim().toLowerCase().replace(/^https?:\/\/(?:dx\.)?doi\.org\//, "").replace(/[.,;]+$/, "");
}

function normalizeTitle(value: string): string {
  return value
    .normalize("NFKD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, "")
    .trim();
}

function diceSimilarity(left: string, right: string): number {
  if (left === right) {
    return 1;
  }
  const leftPairs = bigrams(left);
  const rightPairs = bigrams(right);
  let overlap = 0;
  for (const pair of leftPairs) {
    const index = rightPairs.indexOf(pair);
    if (index >= 0) {
      overlap += 1;
      rightPairs.splice(index, 1);
    }
  }
  return (2 * overlap) / Math.max(1, leftPairs.length + bigrams(right).length);
}

function bigrams(value: string): string[] {
  if (value.length < 2) {
    return value ? [value] : [];
  }
  return Array.from({ length: value.length - 1 }, (_, index) => value.slice(index, index + 2));
}
