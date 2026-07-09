const crypto = require("crypto");
const fs = require("fs");
const http = require("http");
const path = require("path");
const { spawn } = require("child_process");

const { parseWordOpenXml } = require("../dist-server/word/parseWordOpenXml.js");
const {
  getZoteroStatus,
  getCollections,
  getCollectionItems
} = require("./zotero-local.cjs");

// In packaged mode, word-com.ps1 is unpacked to app.asar.unpacked/scripts/
// because PowerShell.exe can't read files inside the ASAR archive.
function getBridgeScriptPath() {
  const relativeScript = path.join("scripts", "word-com.ps1");
  if (process.resourcesPath && !__dirname.includes("asar.unpacked")) {
    return path.join(process.resourcesPath, "app.asar.unpacked", relativeScript);
  }
  return path.resolve(__dirname, "word-com.ps1");
}

const bridgeScript = getBridgeScriptPath();
const powerShellTimeoutMs = 120000;

let activeScan;
let scanCache;

// Cache resolved static file paths to avoid repeated fs.existsSync calls
const pathCache = new Map();
const PATH_CACHE_MAX = 50;

const mimeTypes = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".map": "application/json; charset=utf-8"
};

function createRequestHandler(port, root, publicRoot) {
  return async (request, response) => {
    try {
      const url = new URL(request.url || "/", `http://127.0.0.1:${port}`);

      if (url.pathname === "/api/word/status" && request.method === "GET") {
        await handleWordAction(response, "status");
        return;
      }

      if (url.pathname === "/api/word/scan" && request.method === "POST") {
        await handleScan(response);
        return;
      }

      if (url.pathname === "/api/word/navigate" && request.method === "POST") {
        await handleWordAction(response, "navigate", await readRequestBody(request));
        return;
      }

      if (url.pathname === "/api/zotero/status" && request.method === "GET") {
        writeJson(response, 200, await getZoteroStatus());
        return;
      }

      if (url.pathname === "/api/zotero/collections" && request.method === "GET") {
        const collections = await getCollections(url.searchParams.get("refresh") === "true");
        writeJson(response, 200, { ok: true, collections });
        return;
      }

      const collectionItemsMatch = url.pathname.match(/^\/api\/zotero\/collections\/([^/]+)\/items$/);
      if (collectionItemsMatch && request.method === "GET") {
        const payload = await getCollectionItems(
          decodeURIComponent(collectionItemsMatch[1]),
          url.searchParams.get("refresh") === "true"
        );
        writeJson(response, 200, payload);
        return;
      }

      serveStatic(url.pathname, response, root, publicRoot);
    } catch (error) {
      writeJson(response, error && error.statusCode ? error.statusCode : 500, {
        ok: false,
        message: error instanceof Error ? error.message : "Unexpected local server error."
      });
    }
  };
}

/**
 * Start the HTTP server. Returns the server instance (listening).
 */
function startServer(port) {
  return new Promise((resolve, reject) => {
    const root = path.resolve(__dirname, "..", "dist");
    const publicRoot = path.resolve(__dirname, "..", "public");
    const handler = createRequestHandler(port, root, publicRoot);
    const server = http.createServer(handler);

    server.on("error", reject);
    server.listen(port, "127.0.0.1", () => {
      console.log(`Citation Map COM server is running at http://127.0.0.1:${port}`);
      resolve(server);
    });
  });
}

/**
 * Stop the HTTP server gracefully.
 */
function stopServer(server) {
  activeScan = undefined;
  scanCache = undefined;
  pathCache.clear();
  if (server) {
    server.close();
  }
}

async function handleScan(response) {
  const joinedExistingScan = Boolean(activeScan);

  if (!activeScan) {
    activeScan = performScan().finally(() => {
      activeScan = undefined;
    });
  }

  const result = await activeScan;
  const payload =
    joinedExistingScan && result.scanMeta
      ? { ...result, scanMeta: { ...result.scanMeta, joinedExistingScan: true } }
      : result;
  writeJson(response, payload.ok === false ? 400 : 200, payload);
}

async function performScan() {
  const totalStartedAt = Date.now();
  const snapshotStartedAt = Date.now();
  const snapshot = await runPowerShell("snapshot");
  const snapshotMs = Date.now() - snapshotStartedAt;

  if (snapshot.ok === false) {
    return snapshot;
  }

  if (typeof snapshot.documentXml !== "string") {
    return performLegacyScan(totalStartedAt, snapshotMs, "Snapshot did not contain Word Open XML.");
  }

  const documentKey = snapshot.documentKey || snapshot.documentName || "";

  try {
    const parseStartedAt = Date.now();
    const paragraphs = parseWordOpenXml(snapshot.documentXml);
    const parseMs = Date.now() - parseStartedAt;
    const contentHash = crypto.createHash("sha256").update(JSON.stringify(paragraphs)).digest("hex");

    if (scanCache && scanCache.documentKey === documentKey && scanCache.contentHash === contentHash) {
      return {
        ...scanCache.response,
        scanMeta: {
          mode: "word_open_xml",
          cached: true,
          snapshotMs,
          parseMs,
          totalMs: Date.now() - totalStartedAt
        }
      };
    }

    const response = {
      ok: true,
      documentName: snapshot.documentName,
      documentTitle: snapshot.documentTitle,
      documentKey,
      documentSaved: snapshot.documentSaved,
      paragraphCount: snapshot.paragraphCount,
      fieldCount: snapshot.fieldCount,
      paragraphs
    };

    scanCache = { documentKey, contentHash, response };
    return {
      ...response,
      scanMeta: {
        mode: "word_open_xml",
        cached: false,
        snapshotMs,
        parseMs,
        totalMs: Date.now() - totalStartedAt
      }
    };
  } catch (error) {
    return performLegacyScan(
      totalStartedAt,
      snapshotMs,
      error instanceof Error ? error.message : "Unable to parse Word Open XML."
    );
  }
}

async function performLegacyScan(totalStartedAt, snapshotMs, fallbackReason) {
  const parseStartedAt = Date.now();
  const result = await runPowerShell("scan");

  if (result.ok === false) {
    return result;
  }

  return {
    ...result,
    scanMeta: {
      mode: "legacy_com",
      cached: false,
      snapshotMs,
      parseMs: Date.now() - parseStartedAt,
      totalMs: Date.now() - totalStartedAt,
      fallbackReason
    }
  };
}

async function handleWordAction(response, action, input = "{}") {
  const result = await runPowerShell(action, input);
  writeJson(response, result.ok === false ? 400 : 200, result);
}

function runPowerShell(action, input) {
  return new Promise((resolve) => {
    const child = spawn(
      "powershell.exe",
      ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", bridgeScript, "-Action", action],
      {
        windowsHide: true,
        stdio: ["pipe", "pipe", "pipe"]
      }
    );

    let settled = false;
    let stdout = "";
    let stderr = "";

    const finish = (result) => {
      if (settled) {
        return;
      }
      settled = true;
      clearTimeout(timeoutId);
      resolve(result);
    };

    const timeoutId = setTimeout(() => {
      child.kill();
      finish({
        ok: false,
        message: `Word COM action timed out after ${Math.round(powerShellTimeoutMs / 1000)} seconds.`
      });
    }, powerShellTimeoutMs);

    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => {
      stdout += chunk;
    });
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    child.on("error", (error) => {
      finish({ ok: false, message: error.message });
    });
    child.on("close", () => {
      const trimmed = stdout.trim();
      if (!trimmed) {
        finish({
          ok: false,
          message: stderr.trim() || "Word COM bridge returned no data."
        });
        return;
      }

      try {
        finish(JSON.parse(trimmed));
      } catch {
        finish({
          ok: false,
          message: "Word COM bridge returned invalid JSON.",
          detail: trimmed.slice(0, 2000),
          stderr: stderr.trim()
        });
      }
    });

    child.stdin.end(input || "{}");
  });
}

function serveStatic(pathname, response, root, publicRoot) {
  const filePath = resolveRequestPath(pathname, root, publicRoot);

  if (!filePath) {
    response.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    response.end("Not found");
    return;
  }

  fs.readFile(filePath, (error, content) => {
    if (error) {
      response.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
      response.end("Not found");
      return;
    }

    response.writeHead(200, {
      "Content-Type": mimeTypes[path.extname(filePath)] || "application/octet-stream",
      "Cache-Control": "no-store"
    });
    response.end(content);
  });
}

function resolveRequestPath(pathname, root, publicRoot) {
  const candidateRoots = pathname.startsWith("/assets/") ? [root, publicRoot] : [root];
  const relativePath = pathname === "/" ? "index.html" : decodeURIComponent(pathname.slice(1));

  // Check cache first
  const cacheKey = `${candidateRoots[0]}:${relativePath}`;
  const cached = pathCache.get(cacheKey);
  if (cached !== undefined) {
    return cached === "!" ? undefined : cached;
  }

  for (const candidateRoot of candidateRoots) {
    const candidate = path.resolve(candidateRoot, relativePath);
    if (candidate.startsWith(candidateRoot) && fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
      if (pathCache.size < PATH_CACHE_MAX) {
        pathCache.set(cacheKey, candidate);
      }
      return candidate;
    }
  }

  const fallback = path.resolve(root, "index.html");
  const result = fs.existsSync(fallback) ? fallback : undefined;
  if (pathCache.size < PATH_CACHE_MAX) {
    pathCache.set(cacheKey, result || "!");
  }
  return result;
}

function writeJson(response, status, payload) {
  response.writeHead(status, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store"
  });
  response.end(JSON.stringify(payload));
}

function readRequestBody(request) {
  return new Promise((resolve) => {
    let body = "";
    request.setEncoding("utf8");
    request.on("data", (chunk) => {
      body += chunk;
    });
    request.on("end", () => resolve(body || "{}"));
  });
}

module.exports = { startServer, stopServer };

// Standalone mode: start server immediately when run directly
if (require.main === module) {
  const standalonePort = Number(process.env.PORT || 3210);
  startServer(standalonePort).catch((error) => {
    console.error("Failed to start server:", error);
    process.exit(1);
  });
}
