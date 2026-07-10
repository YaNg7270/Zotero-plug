import type { LibraryReference, ZoteroCollectionSummary, ZoteroStatus } from "../types";
import {
  buildCollectionTree,
  collectDescendantCollectionKeys,
  mapZoteroItems,
  type RawZoteroCollection,
  type RawZoteroItem
} from "./zoteroData";

const cacheTtlMs = 15000;
let collectionsCache:
  | { expiresAt: number; value: ZoteroCollectionSummary[] }
  | undefined;
const itemsCache = new Map<string, { expiresAt: number; value: CollectionItemsResponse }>();

export async function getZoteroStatus(): Promise<ZoteroStatus> {
  return getJson<ZoteroStatus>("/api/zotero/status");
}

export async function getZoteroCollections(forceRefresh = false): Promise<ZoteroCollectionSummary[]> {
  if (!forceRefresh && collectionsCache && collectionsCache.expiresAt > Date.now()) {
    return collectionsCache.value;
  }

  const payload = await getJson<RawCollectionsResponse>("/api/zotero/raw/collections");
  const collections = buildCollectionTree(payload.collections);
  collectionsCache = { value: collections, expiresAt: Date.now() + cacheTtlMs };
  return collections;
}

export async function getZoteroCollectionItems(
  collectionKey: string,
  forceRefresh = false
): Promise<CollectionItemsResponse> {
  const cached = itemsCache.get(collectionKey);
  if (!forceRefresh && cached && cached.expiresAt > Date.now()) {
    return { ...cached.value, cached: true };
  }

  const collections = await getZoteroCollections(forceRefresh);
  const collection = collections.find((item) => item.key === collectionKey);
  if (!collection) {
    throw new Error("所选 Zotero 集合不存在或已被删除。");
  }

  const includedCollectionKeys = collectDescendantCollectionKeys(collectionKey, collections);
  const pages = await Promise.all(
    includedCollectionKeys.map((key) =>
      getJson<RawItemsResponse>(`/api/zotero/raw/collections/${encodeURIComponent(key)}/items`)
    )
  );
  const value: CollectionItemsResponse = {
    ok: true,
    collection,
    recursive: true,
    includedCollectionKeys,
    items: mapZoteroItems(pages.flatMap((page) => page.items), collections),
    cached: false
  };
  itemsCache.set(collectionKey, { value, expiresAt: Date.now() + cacheTtlMs });
  return value;
}

async function getJson<T>(url: string): Promise<T> {
  const response = await fetch(url);
  const payload = (await response.json()) as T & { message?: string };
  if (!response.ok) {
    throw new Error(payload.message ?? `请求失败，HTTP 状态码：${response.status}。`);
  }
  return payload;
}

interface RawCollectionsResponse {
  ok: boolean;
  collections: RawZoteroCollection[];
}

interface RawItemsResponse {
  ok: boolean;
  items: RawZoteroItem[];
}

export interface CollectionItemsResponse {
  ok: boolean;
  collection: ZoteroCollectionSummary;
  recursive: true;
  includedCollectionKeys: string[];
  items: LibraryReference[];
  cached: boolean;
}
