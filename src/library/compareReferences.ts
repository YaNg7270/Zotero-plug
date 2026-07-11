import type {
  CitationEntry,
  DuplicateReferenceGroup,
  LibraryComparisonReport,
  LibraryReference,
  ReferenceIdentifiers,
  ReferenceMatchMethod,
  ReferenceReviewCandidate,
  ZoteroCollectionSummary
} from "../types";

interface CanonicalLibraryReference {
  reference: LibraryReference;
  aliases: LibraryReference[];
}

interface MatchResult {
  item: CanonicalLibraryReference;
  method: ReferenceMatchMethod;
}

export function compareReferenceSets(
  wordReferences: CitationEntry[],
  libraryReferences: LibraryReference[],
  collection: ZoteroCollectionSummary,
  documentTitle?: string
): LibraryComparisonReport {
  const citedWordReferences = wordReferences.filter((reference) => reference.usageStatus === "cited");
  const deduplicatedByKey = uniqueBy(libraryReferences, (reference) => reference.key);
  const { canonicalReferences, duplicateGroups } = canonicalizeLibrary(deduplicatedByKey);
  const matched: LibraryComparisonReport["matched"] = [];
  const missingFromLibrary: CitationEntry[] = [];
  const reviewCandidates: ReferenceReviewCandidate[] = [];
  const usedLibraryKeys = new Set<string>();
  const candidateLibraryKeys = new Set<string>();

  for (const wordReference of citedWordReferences) {
    const match = findAutomaticMatch(wordReference, canonicalReferences);
    if (match) {
      matched.push({
        wordReference,
        libraryReference: match.item.reference,
        matchMethod: match.method
      });
      match.item.aliases.forEach((reference) => usedLibraryKeys.add(reference.key));
      continue;
    }

    const candidate = findReviewCandidate(wordReference, canonicalReferences);
    if (candidate) {
      reviewCandidates.push(candidate);
      candidateLibraryKeys.add(candidate.libraryReference.key);
      continue;
    }

    missingFromLibrary.push(wordReference);
  }

  const unusedInWord = canonicalReferences
    .filter(
      (item) =>
        !item.aliases.some((reference) => usedLibraryKeys.has(reference.key)) &&
        !candidateLibraryKeys.has(item.reference.key)
    )
    .map((item) => item.reference);

  return {
    generatedAt: new Date().toISOString(),
    documentTitle,
    collection,
    recursive: true,
    stats: {
      wordReferences: citedWordReferences.length,
      libraryReferences: canonicalReferences.length,
      matched: matched.length,
      missingFromLibrary: missingFromLibrary.length,
      unusedInWord: unusedInWord.length,
      reviewCandidates: reviewCandidates.length,
      duplicateGroups: duplicateGroups.length
    },
    matched,
    missingFromLibrary,
    unusedInWord,
    reviewCandidates,
    duplicateGroups
  };
}

function findAutomaticMatch(
  wordReference: CitationEntry,
  libraryReferences: CanonicalLibraryReference[]
): MatchResult | undefined {
  const methods: Array<{
    method: ReferenceMatchMethod;
    wordValues: string[];
    libraryValues: (reference: LibraryReference) => string[];
  }> = [
    {
      method: "zotero_key",
      wordValues: wordReference.identifiers.zoteroItemKeys.map(normalizeKey),
      libraryValues: (reference) => [normalizeKey(reference.key)]
    },
    {
      method: "doi",
      wordValues: values(wordReference.identifiers.doi, normalizeDoi),
      libraryValues: (reference) => values(reference.identifiers.doi, normalizeDoi)
    },
    {
      method: "isbn",
      wordValues: values(wordReference.identifiers.isbn, normalizeIsbn),
      libraryValues: (reference) => values(reference.identifiers.isbn, normalizeIsbn)
    },
    {
      method: "pmid",
      wordValues: values(wordReference.identifiers.pmid, normalizePmid),
      libraryValues: (reference) => values(reference.identifiers.pmid, normalizePmid)
    },
    {
      method: "arxiv",
      wordValues: values(wordReference.identifiers.arxivId, normalizeArxiv),
      libraryValues: (reference) => values(reference.identifiers.arxivId, normalizeArxiv)
    },
    {
      method: "url",
      wordValues: values(wordReference.identifiers.url, normalizeUrl),
      libraryValues: (reference) => values(reference.identifiers.url, normalizeUrl)
    }
  ];

  for (const { method, wordValues, libraryValues } of methods) {
    if (wordValues.length === 0) {
      continue;
    }

    const item = libraryReferences.find((candidate) =>
      candidate.aliases.some((reference) => intersects(wordValues, libraryValues(reference)))
    );
    if (item) {
      return { item, method };
    }
  }

  const normalizedWordTitle = normalizeTitle(wordReference.title);
  const item = libraryReferences.find((candidate) =>
    candidate.aliases.some(
      (reference) =>
        normalizedWordTitle === normalizeTitle(reference.title) &&
        metadataDoesNotConflict(wordReference, reference)
    )
  );
  return item ? { item, method: "exact_metadata" } : undefined;
}

function findReviewCandidate(
  wordReference: CitationEntry,
  libraryReferences: CanonicalLibraryReference[]
): ReferenceReviewCandidate | undefined {
  let best: ReferenceReviewCandidate | undefined;

  for (const item of libraryReferences) {
    if (!hasCompatibleYearOrAuthor(wordReference, item.reference)) {
      continue;
    }

    const similarity = titleSimilarity(wordReference.title, item.reference.title);
    if (similarity >= 0.9 && (!best || similarity > best.similarity)) {
      best = {
        wordReference,
        libraryReference: item.reference,
        similarity
      };
    }
  }

  return best;
}

function canonicalizeLibrary(references: LibraryReference[]): {
  canonicalReferences: CanonicalLibraryReference[];
  duplicateGroups: DuplicateReferenceGroup[];
} {
  const groups = new Map<string, { reason: ReferenceMatchMethod; references: LibraryReference[] }>();

  for (const reference of references) {
    const identity = duplicateIdentity(reference);
    const existing = groups.get(identity.key);
    if (existing) {
      existing.references.push(reference);
    } else {
      groups.set(identity.key, { reason: identity.reason, references: [reference] });
    }
  }

  const canonicalReferences: CanonicalLibraryReference[] = [];
  const duplicateGroups: DuplicateReferenceGroup[] = [];

  for (const [identity, group] of groups) {
    const sorted = [...group.references].sort((a, b) => a.key.localeCompare(b.key));
    canonicalReferences.push({ reference: sorted[0], aliases: sorted });
    if (sorted.length > 1) {
      duplicateGroups.push({
        identity,
        reason: group.reason,
        references: sorted
      });
    }
  }

  canonicalReferences.sort((a, b) => a.reference.title.localeCompare(b.reference.title));
  duplicateGroups.sort((a, b) => a.identity.localeCompare(b.identity));
  return { canonicalReferences, duplicateGroups };
}

function duplicateIdentity(reference: LibraryReference): { key: string; reason: ReferenceMatchMethod } {
  const identifiers: Array<[ReferenceMatchMethod, string | undefined, (value: string) => string]> = [
    ["doi", reference.identifiers.doi, normalizeDoi],
    ["isbn", reference.identifiers.isbn, normalizeIsbn],
    ["pmid", reference.identifiers.pmid, normalizePmid],
    ["arxiv", reference.identifiers.arxivId, normalizeArxiv],
    ["url", reference.identifiers.url, normalizeUrl]
  ];

  for (const [reason, value, normalize] of identifiers) {
    const normalized = value ? normalize(value) : "";
    if (normalized) {
      return { key: `${reason}:${normalized}`, reason };
    }
  }

  return {
    key: `metadata:${normalizeTitle(reference.title)}|${reference.year ?? ""}|${normalizeAuthor(reference.authors[0])}`,
    reason: "exact_metadata"
  };
}

function metadataDoesNotConflict(wordReference: CitationEntry, libraryReference: LibraryReference): boolean {
  const yearsCompatible =
    !wordReference.year || !libraryReference.year || wordReference.year === libraryReference.year;
  const wordAuthor = normalizeAuthor(wordReference.authors[0]);
  const libraryAuthor = normalizeAuthor(libraryReference.authors[0]);
  const authorsCompatible = !wordAuthor || !libraryAuthor || wordAuthor === libraryAuthor;
  return yearsCompatible && authorsCompatible;
}

function hasCompatibleYearOrAuthor(
  wordReference: CitationEntry,
  libraryReference: LibraryReference
): boolean {
  const sameYear = Boolean(
    wordReference.year && libraryReference.year && wordReference.year === libraryReference.year
  );
  const wordAuthor = normalizeAuthor(wordReference.authors[0]);
  const libraryAuthor = normalizeAuthor(libraryReference.authors[0]);
  return sameYear || Boolean(wordAuthor && libraryAuthor && wordAuthor === libraryAuthor);
}

export function normalizeDoi(value: string): string {
  return value
    .trim()
    .toLowerCase()
    .replace(/^doi:\s*/, "")
    .replace(/^https?:\/\/(?:dx\.)?doi\.org\//, "")
    .replace(/[.,;)\]}]+$/, "");
}

export function normalizeUrl(value: string): string {
  try {
    const parsed = new URL(value.trim());
    parsed.hash = "";
    for (const parameter of [...parsed.searchParams.keys()]) {
      if (/^utm_/i.test(parameter)) {
        parsed.searchParams.delete(parameter);
      }
    }
    const query = parsed.searchParams.toString();
    const path = parsed.pathname.replace(/\/+$/, "");
    return `${parsed.hostname.toLowerCase().replace(/^www\./, "")}${path}${query ? `?${query}` : ""}`;
  } catch {
    return value.trim().toLowerCase().replace(/^https?:\/\//, "").replace(/^www\./, "").replace(/\/+$/, "");
  }
}

export function normalizeTitle(value: string): string {
  return value
    .normalize("NFKD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim()
    .replace(/\s+/g, " ");
}

export function titleSimilarity(left: string, right: string): number {
  const a = normalizeTitle(left).replace(/\s+/g, "");
  const b = normalizeTitle(right).replace(/\s+/g, "");
  if (!a || !b) {
    return 0;
  }
  if (a === b) {
    return 1;
  }

  const aBigrams = bigramCounts(a);
  const bBigrams = bigramCounts(b);
  let overlap = 0;
  for (const [bigram, count] of aBigrams) {
    overlap += Math.min(count, bBigrams.get(bigram) ?? 0);
  }
  return (2 * overlap) / (Math.max(1, a.length - 1) + Math.max(1, b.length - 1));
}

function bigramCounts(value: string): Map<string, number> {
  const counts = new Map<string, number>();
  for (let index = 0; index < Math.max(1, value.length - 1); index += 1) {
    const bigram = value.slice(index, index + 2);
    counts.set(bigram, (counts.get(bigram) ?? 0) + 1);
  }
  return counts;
}

function normalizeIsbn(value: string): string {
  return value.toUpperCase().replace(/[^0-9X]/g, "");
}

function normalizePmid(value: string): string {
  return value.replace(/\D/g, "");
}

function normalizeArxiv(value: string): string {
  return value
    .trim()
    .toLowerCase()
    .replace(/^https?:\/\/arxiv\.org\/abs\//, "")
    .replace(/^arxiv:\s*/, "")
    .replace(/v\d+$/, "");
}

function normalizeAuthor(value?: string): string {
  return normalizeTitle(value ?? "");
}

function normalizeKey(value: string): string {
  return value.trim().toUpperCase();
}

function values(value: string | undefined, normalize: (value: string) => string): string[] {
  if (!value) {
    return [];
  }
  const normalized = normalize(value);
  return normalized ? [normalized] : [];
}

function intersects(left: string[], right: string[]): boolean {
  const rightSet = new Set(right);
  return left.some((value) => rightSet.has(value));
}

function uniqueBy<T>(items: T[], key: (item: T) => string): T[] {
  const seen = new Set<string>();
  return items.filter((item) => {
    const value = key(item);
    if (seen.has(value)) {
      return false;
    }
    seen.add(value);
    return true;
  });
}
