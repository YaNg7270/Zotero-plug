const fs = require("fs");
const https = require("https");
const path = require("path");

const root = path.resolve(__dirname, "..", "dist");
const publicRoot = path.resolve(__dirname, "..", "public");
const certPath = path.resolve(__dirname, "..", "certs", "localhost.pfx");
const port = 3000;

const mimeTypes = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".map": "application/json; charset=utf-8"
};

if (!fs.existsSync(certPath)) {
  console.error("Missing certs/localhost.pfx. Run npm.cmd run setup:cert first.");
  process.exit(1);
}

const server = https.createServer(
  {
    pfx: fs.readFileSync(certPath),
    passphrase: "citation-map"
  },
  (request, response) => {
    const url = new URL(request.url || "/", `https://localhost:${port}`);
    const pathname = decodeURIComponent(url.pathname);
    const filePath = resolveRequestPath(pathname);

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
);

server.listen(port, "localhost", () => {
  console.log(`Citation Map is serving at https://localhost:${port}`);
});

function resolveRequestPath(pathname) {
  const candidateRoots = pathname.startsWith("/assets/") ? [root, publicRoot] : [root];
  const relativePath = pathname === "/" ? "index.html" : pathname.slice(1);

  for (const candidateRoot of candidateRoots) {
    const candidate = path.resolve(candidateRoot, relativePath);
    if (candidate.startsWith(candidateRoot) && fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
      return candidate;
    }
  }

  return path.resolve(root, "index.html");
}
