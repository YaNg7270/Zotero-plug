# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**Citation Map** — A read-only Word add-in that scans Zotero citations in a Word document, builds an interactive citation map, and compares Word references against a standard Zotero library collection. The UI is Chinese (zh-CN).

The add-in runs as a **two-process architecture**:
1. A local Node.js HTTP server (`word-com-server.cjs` on port 3210) — serves as the backend API, bridging to Word via PowerShell COM (`word-com.ps1`) and proxying Zotero's local API (port 23119).
2. A React 18 SPA (Vite, port 3000) — the Office taskpane frontend that calls the backend API.

## Commands

```bash
npm run dev            # Start Vite dev server (HTTPS, port 3000)
npm run build          # tsc -b + tsc -p tsconfig.server.json + vite build
npm run test           # vitest run
npm run serve:com      # Build + start the COM server (port 3210)
npm run serve:word     # Build + serve the add-in via HTTPS (port 3000)
npm run preview        # Vite preview (port 3000)
npm run setup:cert     # Generate localhost dev certificate (PFX) for HTTPS
npm run setup:sideload # Register Word add-in catalog via SMB
```

## Architecture

### Frontend (`src/`)

```
src/
├── main.tsx                          # Entry: mounts <App/>
├── styles.css                        # All styles (~1500 lines, no CSS framework)
├── types.ts                          # Core types (CitationEntry, CitationMapReport, LibraryComparisonReport, ...)
├── sampleData.ts                     # In-memory sample report for testing the UI without Word
├── ui/
│   ├── App.tsx                       # Main app shell: topbar, scan, tabs (map vs library)
│   └── LibraryCompareView.tsx        # Library comparison view (Zotero collection picker, stat categories, results)
├── office/
│   └── scanWordDocument.ts           # HTTP client to POST /api/word/scan and GET /api/word/status
├── citation/
│   ├── parser.ts                     # Parse Zotero CSL_CITATION JSON fields from Word fields
│   ├── buildReport.ts                # Build CitationMapReport from RawWordParagraph[]
│   ├── numbering.ts                  # Extract & expand citation numbers ("[3-5]" → ["3","4","5"])
│   └── hash.ts                       # DJB2 hash of field codes (for dedup/caching)
├── word/
│   ├── parseWordOpenXml.ts           # Parse Word Open XML into RawWordParagraph[] (fast-xml-parser)
│   └── parseWordOpenXml.test.ts      # Test with flat OPC XML fixtures
├── library/
│   ├── zoteroData.ts                 # Map raw Zotero API JSON → LibraryReference[], build collection tree
│   ├── zoteroClient.ts               # HTTP client for /api/zotero/* endpoints
│   ├── compareReferences.ts          # Match CitationEntry[] vs LibraryReference[] by identifiers/metadata
│   └── compareReferences.test.ts     # Tests for matching, dedup, review candidates
├── export/
│   ├── exporters.ts                  # Export CitationMapReport to Markdown, HTML, Excel, Word (docx)
│   ├── comparisonExporters.ts        # Export LibraryComparisonReport to Markdown, HTML, Excel, Word
│   └── comparisonExporters.test.ts   # Tests for comparison report export
```

### Backend (`scripts/`)

```
scripts/
├── word-com-server.cjs               # Node HTTP server (port 3210): routes for /api/word/* and /api/zotero/*
├── word-com.ps1                       # PowerShell COM bridge: status, snapshot, scan, navigate
├── zotero-local.cjs                   # Zotero local API client (port 23119): collections, items, pagination
├── serve-word-addin.cjs               # Standalone HTTPS static server for the add-in (port 3000)
├── setup-dev-cert.ps1                 # Generate & trust localhost development certificate
└── setup-word-sideload.ps1            # Register Word add-in catalog via SMB share
```

### Server-compiled files (`tsconfig.server.json`)

Two modules are compiled separately to CommonJS (`dist-server/`) for use in the Node.js server:

```
src/types.ts                   → dist-server/types.js
src/word/parseWordOpenXml.ts   → dist-server/word/parseWordOpenXml.js
src/library/zoteroData.ts      → dist-server/library/zoteroData.js
```

## Key Data Types

- **`RawWordParagraph`** — Paragraph from Word (index, text, styleBuiltIn, fields[])
- **`CitationMapReport`** — Complete scan result (sections, references[], anomalies[], scanMeta)
- **`CitationEntry`** — One reference (title, authors, identifiers, citationNumbers, occurrences[])
- **`LibraryComparisonReport`** — Word-vs-Zotero comparison (matched[], missingFromLibrary[], unusedInWord[], reviewCandidates[], duplicateGroups[])
- **`ReferenceMatchMethod`** — `zotero_key | doi | isbn | pmid | arxiv | url | exact_metadata`

## Scanning Pipeline

1. **Snapshot** (PowerShell): `$document.Content.WordOpenXML` → raw XML string
2. **Parse** (Node.js, `parseWordOpenXml.ts`): `fast-xml-parser` → `RawWordParagraph[]` — handles `fldChar` (begin/separate/end), `fldSimple`, `instrText`, and table row paragraph merging
3. **Build report** (`buildReport.ts`): Parse CSL_CITATION JSON fields → `CitationEntry[]` + detect anomalies
4. **Cache**: Server caches scan results by content hash; same document unchanged → returns cached

**Fallback path**: If XML parsing fails, falls back to `legacy_com` mode (full PowerShell iteration through every paragraph and field via COM).

## Matching Algorithm (`compareReferences.ts`)

Matches Word references to Zotero library entries with tiered priority:
1. **Zotero key** — direct item key match
2. **Persistent identifiers** — DOI, ISBN, PMID, arXiv ID, URL (each normalized)
3. **Exact metadata** — normalized title + year + first author name match
4. **Review candidates** — title similarity >= 0.9 (bigram overlap), shown for manual confirmation

Library items with the same identifier are grouped as duplicates; the first becomes canonical, others are tracked as aliases.

## Zotero Integration

- Local Zotero API at `http://127.0.0.1:23119` (Zotero's built-in API server, API v3)
- Pagination: fetches 100 items per page, loops via `total-results` header
- Caching: collection tree (15s TTL), item lists (15s TTL), forced refresh with `?refresh=true`
- Item types excluded: `attachment`, `note`, `annotation`
- Collection selection persists in `localStorage` (`citation-map-standard-collection`)

## Office Add-in Manifest (`manifest.xml`)

- TaskPaneApp type, reads `Document` permission
- Sources from `https://localhost:3000` (HTTPS required by Office)
- Icon: 16×16, 32×32, 80×80 in `public/assets/` and `dist/assets/`

## Development Setup

1. Generate dev cert: `npm run setup:cert` (creates `certs/localhost.pfx`, trusts it)
2. Sideload: `npm run setup:sideload` (creates SMB share, registers Word catalog)
3. Start backend + frontend concurrently:
   - Term A: `npm run dev` (Vite, port 3000)
   - Term B: `npm run serve:com` (COM server, port 3210)
4. In Word: Insert > My Add-ins > Shared Folder > Citation Map > Add

The Vite dev server proxies nothing — it serves the SPA. All API calls go to `http://localhost:3210` via the `office/scanWordDocument.ts` and `library/zoteroClient.ts` clients.

## Testing

Tests use **vitest**. Test files co-locate with source: `*.test.ts`.

```bash
npm run test              # Run all tests
npx vitest src/citation/parser.test.ts  # Run single test file
npx vitest --watch        # Watch mode
```
