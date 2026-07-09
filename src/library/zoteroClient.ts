import type { LibraryReference, ZoteroCollectionSummary, ZoteroStatus } from "../types";

export async function getZoteroStatus(): Promise<ZoteroStatus> {
  return getJson<ZoteroStatus>("/api/zotero/status");
}

export async function getZoteroCollections(forceRefresh = false): Promise<ZoteroCollectionSummary[]> {
  const payload = await getJson<CollectionsResponse>(
    `/api/zotero/collections${forceRefresh ? "?refresh=true" : ""}`
  );
  return payload.collections;
}

export async function getZoteroCollectionItems(
  collectionKey: string,
  forceRefresh = false
): Promise<CollectionItemsResponse> {
  return getJson<CollectionItemsResponse>(
    `/api/zotero/collections/${encodeURIComponent(collectionKey)}/items?recursive=true${
      forceRefresh ? "&refresh=true" : ""
    }`
  );
}

async function getJson<T>(url: string): Promise<T> {
  const response = await fetch(url);
  const payload = (await response.json()) as T & { message?: string };
  if (!response.ok) {
    throw new Error(payload.message ?? `请求失败，HTTP 状态码：${response.status}。`);
  }
  return payload;
}

interface CollectionsResponse {
  ok: boolean;
  collections: ZoteroCollectionSummary[];
}

export interface CollectionItemsResponse {
  ok: boolean;
  collection: ZoteroCollectionSummary;
  recursive: true;
  includedCollectionKeys: string[];
  items: LibraryReference[];
  cached: boolean;
}
