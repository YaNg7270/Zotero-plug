import type { ReferenceIdentifiers } from "../types";

interface ReferenceSourceInput {
  itemType?: string;
  identifiers: ReferenceIdentifiers;
  zoteroUris?: string[];
  key?: string;
}

const articleTypes = new Set([
  "article",
  "articlejournal",
  "articlemagazine",
  "articlenewspaper",
  "conferencepaper",
  "journalarticle",
  "magazinearticle",
  "newspaperarticle",
  "paperconference"
]);

const bookTypes = new Set([
  "book",
  "booksection",
  "chapter",
  "entrydictionary",
  "entryencyclopedia"
]);

const preprintTypes = new Set(["manuscript", "preprint"]);

const urlFirstTypes = new Set([
  "dataset",
  "document",
  "post",
  "postweblog",
  "report",
  "software",
  "thesis",
  "webpage"
]);

export function referenceSource(reference: ReferenceSourceInput): string {
  const type = normalizeItemType(reference.itemType);
  const labels = sourceLabels(reference);

  if (articleTypes.has(type)) {
    return first(labels.doi, labels.url, labels.pmid, labels.arxiv, labels.zoteroKey);
  }
  if (bookTypes.has(type)) {
    return first(labels.isbn, labels.doi, labels.url, labels.zoteroKey);
  }
  if (preprintTypes.has(type)) {
    return first(labels.arxiv, labels.doi, labels.url, labels.zoteroKey);
  }
  if (urlFirstTypes.has(type)) {
    return first(labels.url, labels.doi, labels.isbn, labels.zoteroKey);
  }

  return first(
    labels.doi,
    labels.url,
    labels.isbn,
    labels.pmid,
    labels.arxiv,
    labels.zoteroKey
  );
}

function sourceLabels(reference: ReferenceSourceInput) {
  const identifiers = reference.identifiers;
  const zoteroKey =
    identifiers.zoteroItemKeys[0] ?? reference.key ?? extractKey(reference.zoteroUris?.[0]);

  return {
    doi: identifiers.doi ? `DOI: ${normalizeDoiForDisplay(identifiers.doi)}` : undefined,
    isbn: identifiers.isbn ? `ISBN: ${identifiers.isbn}` : undefined,
    pmid: identifiers.pmid ? `PMID: ${identifiers.pmid}` : undefined,
    arxiv: identifiers.arxivId ? `arXiv: ${identifiers.arxivId}` : undefined,
    url: identifiers.url,
    zoteroKey: zoteroKey ? `Zotero Key: ${zoteroKey}` : undefined
  };
}

function normalizeItemType(value?: string): string {
  return (value ?? "").replace(/[\s_-]/g, "").toLowerCase();
}

function normalizeDoiForDisplay(value: string): string {
  return value.trim().replace(/^doi:\s*/i, "").replace(/^https?:\/\/(?:dx\.)?doi\.org\//i, "");
}

function extractKey(uri?: string): string | undefined {
  return uri?.match(/\/items\/([A-Z0-9]{8})(?:$|[/?#])/i)?.[1]?.toUpperCase();
}

function first(...values: Array<string | undefined>): string {
  return values.find(Boolean) ?? "-";
}
