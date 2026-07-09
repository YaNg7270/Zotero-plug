import type { LibraryReference, ZoteroCollectionSummary } from "../types";

export interface RawZoteroCollection {
  key?: string;
  name?: string;
  parentCollection?: string | false;
  data?: {
    key?: string;
    name?: string;
    parentCollection?: string | false;
  };
}

export interface RawZoteroItem {
  key?: string;
  meta?: {
    parsedDate?: string;
  };
  data?: {
    key?: string;
    itemType?: string;
    title?: string;
    date?: string;
    DOI?: string;
    ISBN?: string;
    url?: string;
    extra?: string;
    archive?: string;
    archiveLocation?: string;
    collections?: string[];
    creators?: Array<{
      firstName?: string;
      lastName?: string;
      name?: string;
      creatorType?: string;
    }>;
  };
}

const excludedItemTypes = new Set(["attachment", "note", "annotation"]);

export function buildCollectionTree(rawCollections: RawZoteroCollection[]): ZoteroCollectionSummary[] {
  const base = new Map<
    string,
    { key: string; name: string; parentCollection?: string }
  >();

  for (const raw of rawCollections) {
    const data = raw.data ?? raw;
    const key = data.key ?? raw.key;
    const name = data.name ?? raw.name;
    if (!key || !name) {
      continue;
    }
    base.set(key, {
      key,
      name,
      parentCollection:
        data.parentCollection && typeof data.parentCollection === "string"
          ? data.parentCollection
          : undefined
    });
  }

  const resolvePath = (key: string, visited = new Set<string>()): string[] => {
    const collection = base.get(key);
    if (!collection || visited.has(key)) {
      return [];
    }
    visited.add(key);
    return collection.parentCollection
      ? [...resolvePath(collection.parentCollection, visited), collection.name]
      : [collection.name];
  };

  return Array.from(base.values())
    .map((collection) => {
      const pathParts = resolvePath(collection.key);
      return {
        ...collection,
        level: Math.max(0, pathParts.length - 1),
        path: pathParts.join(" / ")
      };
    })
    .sort((a, b) => a.path.localeCompare(b.path, "zh-CN"));
}

export function collectDescendantCollectionKeys(
  collectionKey: string,
  collections: ZoteroCollectionSummary[]
): string[] {
  const result = new Set([collectionKey]);
  let changed = true;

  while (changed) {
    changed = false;
    for (const collection of collections) {
      if (
        collection.parentCollection &&
        result.has(collection.parentCollection) &&
        !result.has(collection.key)
      ) {
        result.add(collection.key);
        changed = true;
      }
    }
  }

  return Array.from(result);
}

export function mapZoteroItems(
  rawItems: RawZoteroItem[],
  collections: ZoteroCollectionSummary[]
): LibraryReference[] {
  const paths = new Map(collections.map((collection) => [collection.key, collection.path]));
  const seen = new Set<string>();
  const result: LibraryReference[] = [];

  for (const raw of rawItems) {
    const data = raw.data;
    const key = data?.key ?? raw.key;
    const itemType = data?.itemType;
    if (!key || !itemType || excludedItemTypes.has(itemType) || seen.has(key)) {
      continue;
    }
    seen.add(key);

    const collectionKeys = data.collections ?? [];
    const extra = data.extra ?? "";
    const authors = formatCreators(data.creators ?? []);
    result.push({
      key,
      itemType,
      title: data.title?.trim() || "未命名 Zotero 条目",
      authors,
      year: extractYear(raw.meta?.parsedDate ?? data.date),
      identifiers: {
        doi: data.DOI,
        isbn: data.ISBN,
        pmid: extra.match(/(?:^|\n)\s*PMID\s*:\s*(\d+)/i)?.[1],
        arxivId:
          (data.archive?.toLowerCase() === "arxiv" ? data.archiveLocation : undefined) ??
          extra.match(/(?:^|\n)\s*arXiv\s*:\s*([^\s]+)/i)?.[1],
        url: data.url,
        zoteroItemKeys: [key]
      },
      collectionKeys,
      collectionPaths: collectionKeys.map((collectionKey) => paths.get(collectionKey)).filter(isString)
    });
  }

  return result.sort((a, b) => a.title.localeCompare(b.title));
}

function formatCreators(
  creators: NonNullable<NonNullable<RawZoteroItem["data"]>["creators"]>
): string[] {
  const preferred = creators.filter((creator) => creator.creatorType === "author");
  const selected = preferred.length > 0 ? preferred : creators.filter((creator) => creator.creatorType === "editor");
  const effective = selected.length > 0 ? selected : creators;

  return effective
    .map((creator) => creator.name ?? [creator.firstName, creator.lastName].filter(Boolean).join(" "))
    .map((creator) => creator.trim())
    .filter(Boolean);
}

function extractYear(value?: string): string | undefined {
  return value?.match(/(?:^|\D)(\d{4})(?:\D|$)/)?.[1];
}

function isString(value: string | undefined): value is string {
  return Boolean(value);
}
