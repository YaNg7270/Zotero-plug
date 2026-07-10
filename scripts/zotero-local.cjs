const http = require("http");
const {
  buildCollectionTree,
  collectDescendantCollectionKeys,
  mapZoteroItems
} = require("../dist-server/library/zoteroData.js");

const host = "127.0.0.1";
const port = 23119;
const cacheTtlMs = 15000;
const requestTimeoutMs = 10000;

let collectionsCache;
const itemsCache = new Map();

async function getZoteroStatus() {
  try {
    const response = await requestJson("/api/users/0/collections?limit=1");
    return {
      ok: true,
      running: true,
      version: response.headers["x-zotero-version"],
      apiVersion: response.headers["zotero-api-version"] ?? "3"
    };
  } catch (error) {
    return {
      ok: true,
      running: false,
      message: error instanceof Error ? error.message : "Zotero local API is unavailable."
    };
  }
}

async function getCollections(forceRefresh = false) {
  if (!forceRefresh && collectionsCache && collectionsCache.expiresAt > Date.now()) {
    return collectionsCache.value;
  }

  const rawCollections = await fetchAll("/api/users/0/collections");
  const value = buildCollectionTree(rawCollections);
  collectionsCache = { value, expiresAt: Date.now() + cacheTtlMs };
  return value;
}

async function getRawCollections() {
  return fetchAll("/api/users/0/collections");
}

async function getRawCollectionItems(collectionKey) {
  return fetchAll(`/api/users/0/collections/${encodeURIComponent(collectionKey)}/items`);
}

async function getCollectionItems(collectionKey, forceRefresh = false) {
  const cacheKey = `${collectionKey}:recursive`;
  const cached = itemsCache.get(cacheKey);
  if (!forceRefresh && cached && cached.expiresAt > Date.now()) {
    return { ...cached.value, cached: true };
  }

  const collections = await getCollections(forceRefresh);
  const collection = collections.find((item) => item.key === collectionKey);
  if (!collection) {
    const error = new Error("所选 Zotero 集合不存在或已被删除。");
    error.statusCode = 404;
    throw error;
  }

  const includedKeys = collectDescendantCollectionKeys(collectionKey, collections);
  const itemPages = await Promise.all(
    includedKeys.map((key) => fetchAll(`/api/users/0/collections/${encodeURIComponent(key)}/items`))
  );
  const items = mapZoteroItems(itemPages.flat(), collections);
  const value = {
    ok: true,
    collection,
    recursive: true,
    includedCollectionKeys: includedKeys,
    items
  };

  itemsCache.set(cacheKey, { value, expiresAt: Date.now() + cacheTtlMs });
  return { ...value, cached: false };
}

async function fetchAll(endpoint) {
  const limit = 100;
  const result = [];
  let start = 0;
  let total = Number.POSITIVE_INFINITY;

  while (start < total) {
    const separator = endpoint.includes("?") ? "&" : "?";
    const response = await requestJson(
      `${endpoint}${separator}limit=${limit}&start=${start}&include=data`
    );
    const page = Array.isArray(response.body) ? response.body : [];
    result.push(...page);
    total = Number(response.headers["total-results"] ?? result.length);
    if (page.length === 0) {
      break;
    }
    start += page.length;
  }

  return result;
}

function requestJson(pathname) {
  return new Promise((resolve, reject) => {
    const request = http.get(
      {
        host,
        port,
        path: pathname,
        headers: {
          "Zotero-API-Version": "3"
        }
      },
      (response) => {
        let body = "";
        response.setEncoding("utf8");
        response.on("data", (chunk) => {
          body += chunk;
        });
        response.on("end", () => {
          if (!response.statusCode || response.statusCode < 200 || response.statusCode >= 300) {
            const error = new Error(`Zotero local API returned HTTP ${response.statusCode ?? 500}.`);
            error.statusCode = response.statusCode ?? 500;
            reject(error);
            return;
          }

          try {
            resolve({
              body: body ? JSON.parse(body) : {},
              headers: response.headers
            });
          } catch {
            reject(new Error("Zotero local API returned invalid JSON."));
          }
        });
      }
    );

    request.setTimeout(requestTimeoutMs, () => {
      request.destroy(new Error("Zotero local API request timed out."));
    });
    request.on("error", reject);
  });
}

module.exports = {
  getZoteroStatus,
  getCollections,
  getCollectionItems,
  getRawCollections,
  getRawCollectionItems
};
