import { Document, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from "docx";
import * as XLSX from "xlsx";
import type {
  CitationEntry,
  LibraryComparisonReport,
  LibraryReference,
  ReferenceIdentifiers,
  ReferenceMatchMethod
} from "../types";
import type { ExportFormat } from "./exporters";
import { referenceSource } from "./referenceSource";

const matchMethodLabels: Record<ReferenceMatchMethod, string> = {
  zotero_key: "Zotero 条目",
  doi: "DOI",
  isbn: "ISBN",
  pmid: "PMID",
  arxiv: "arXiv",
  url: "URL",
  exact_metadata: "题名、年份和作者"
};

export async function exportComparisonReport(
  report: LibraryComparisonReport,
  format: ExportFormat
): Promise<void> {
  if (format === "markdown") {
    downloadText("library-comparison.md", toComparisonMarkdown(report), "text/markdown;charset=utf-8");
    return;
  }
  if (format === "html") {
    downloadText("library-comparison.html", toComparisonHtml(report), "text/html;charset=utf-8");
    return;
  }
  if (format === "excel") {
    XLSX.writeFile(createComparisonWorkbook(report), "library-comparison.xlsx");
    return;
  }
  downloadBlob("library-comparison.docx", await createComparisonWordBlob(report));
}

export function toComparisonMarkdown(report: LibraryComparisonReport): string {
  return [
    "# 标准参考文库对比报告",
    "",
    `生成时间：${report.generatedAt}`,
    report.documentTitle ? `Word 文档：${report.documentTitle}` : undefined,
    `标准集合：${report.collection.path}`,
    "包含子集合：是",
    "",
    "## 摘要",
    "",
    "| Word 文献 | 标准库文献 | 已匹配 | 待入库 | 库中未引用 | 待确认 | 重复组 |",
    "| --- | --- | --- | --- | --- | --- | --- |",
    `| ${report.stats.wordReferences} | ${report.stats.libraryReferences} | ${report.stats.matched} | ${report.stats.missingFromLibrary} | ${report.stats.unusedInWord} | ${report.stats.reviewCandidates} | ${report.stats.duplicateGroups} |`,
    "",
    "## 已匹配",
    "",
    tableMarkdown(
      ["引用编号", "Word 文献", "Zotero 文献", "来源", "匹配方式", "Zotero Key"],
      report.matched.map((match) => [
        match.wordReference.citationNumbers.join(", "),
        match.wordReference.title,
        match.libraryReference.title,
        referenceSource(match.libraryReference),
        matchMethodLabels[match.matchMethod],
        match.libraryReference.key
      ])
    ),
    "",
    "## Word 已引用但标准文库缺失",
    "",
    tableMarkdown(
      ["引用编号", "标题", "作者", "年份", "来源", "标识符"],
      report.missingFromLibrary.map((reference) => wordReferenceRow(reference))
    ),
    "",
    "## 标准文库已有但 Word 未引用",
    "",
    tableMarkdown(
      ["标题", "作者", "年份", "来源", "标识符", "集合路径"],
      report.unusedInWord.map((reference) => libraryReferenceRow(reference))
    ),
    "",
    "## 待确认候选",
    "",
    tableMarkdown(
      ["Word 文献", "候选文献", "来源", "相似度", "Zotero Key"],
      report.reviewCandidates.map((candidate) => [
        candidate.wordReference.title,
        candidate.libraryReference.title,
        referenceSource(candidate.libraryReference),
        `${(candidate.similarity * 100).toFixed(1)}%`,
        candidate.libraryReference.key
      ])
    ),
    "",
    "## Zotero 重复条目",
    "",
    tableMarkdown(
      ["重复依据", "标识", "标题", "来源", "Zotero Key", "集合路径"],
      report.duplicateGroups.flatMap((group) =>
        group.references.map((reference) => [
          matchMethodLabels[group.reason],
          group.identity,
          reference.title,
          referenceSource(reference),
          reference.key,
          reference.collectionPaths.join("; ")
        ])
      )
    )
  ]
    .filter((line): line is string => line !== undefined)
    .join("\n");
}

export function toComparisonHtml(report: LibraryComparisonReport): string {
  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <title>标准参考文库对比报告</title>
  <style>
    body { font-family: Arial, sans-serif; margin: 32px; color: #17202a; }
    table { border-collapse: collapse; width: 100%; margin: 12px 0 28px; }
    th, td { border: 1px solid #d6dee8; padding: 8px; vertical-align: top; }
    th { background: #eef3f8; text-align: left; }
    .muted { color: #667085; }
  </style>
</head>
<body>
  <h1>标准参考文库对比报告</h1>
  <p class="muted">生成时间：${escapeHtml(report.generatedAt)}</p>
  ${report.documentTitle ? `<p class="muted">Word 文档：${escapeHtml(report.documentTitle)}</p>` : ""}
  <p class="muted">标准集合：${escapeHtml(report.collection.path)}（包含子集合）</p>
  <h2>摘要</h2>
  ${htmlTable(
    ["Word 文献", "标准库文献", "已匹配", "待入库", "库中未引用", "待确认", "重复组"],
    [[
      String(report.stats.wordReferences),
      String(report.stats.libraryReferences),
      String(report.stats.matched),
      String(report.stats.missingFromLibrary),
      String(report.stats.unusedInWord),
      String(report.stats.reviewCandidates),
      String(report.stats.duplicateGroups)
    ]]
  )}
  <h2>已匹配</h2>
  ${htmlTable(
    ["引用编号", "Word 文献", "Zotero 文献", "来源", "匹配方式", "Zotero Key"],
    report.matched.map((match) => [
      match.wordReference.citationNumbers.join(", "),
      match.wordReference.title,
      match.libraryReference.title,
      referenceSource(match.libraryReference),
      matchMethodLabels[match.matchMethod],
      match.libraryReference.key
    ])
  )}
  <h2>Word 已引用但标准文库缺失</h2>
  ${htmlTable(["引用编号", "标题", "作者", "年份", "来源", "标识符"], report.missingFromLibrary.map(wordReferenceRow))}
  <h2>标准文库已有但 Word 未引用</h2>
  ${htmlTable(["标题", "作者", "年份", "来源", "标识符", "集合路径"], report.unusedInWord.map(libraryReferenceRow))}
  <h2>待确认候选</h2>
  ${htmlTable(
    ["Word 文献", "候选文献", "来源", "相似度", "Zotero Key"],
    report.reviewCandidates.map((candidate) => [
      candidate.wordReference.title,
      candidate.libraryReference.title,
      referenceSource(candidate.libraryReference),
      `${(candidate.similarity * 100).toFixed(1)}%`,
      candidate.libraryReference.key
    ])
  )}
  <h2>Zotero 重复条目</h2>
  ${htmlTable(
    ["重复依据", "标识", "标题", "来源", "Zotero Key", "集合路径"],
    report.duplicateGroups.flatMap((group) =>
      group.references.map((reference) => [
        matchMethodLabels[group.reason],
        group.identity,
        reference.title,
        referenceSource(reference),
        reference.key,
        reference.collectionPaths.join("; ")
      ])
    )
  )}
</body>
</html>`;
}

export function createComparisonWorkbook(report: LibraryComparisonReport): XLSX.WorkBook {
  const workbook = XLSX.utils.book_new();
  appendSheet(workbook, "已匹配", report.matched.map((match) => ({
    引用编号: match.wordReference.citationNumbers.join(", "),
    "Word 文献": match.wordReference.title,
    "Zotero 文献": match.libraryReference.title,
    来源: referenceSource(match.libraryReference),
    匹配方式: matchMethodLabels[match.matchMethod],
    "Zotero Key": match.libraryReference.key
  })));
  appendSheet(workbook, "待入库", report.missingFromLibrary.map((reference) => ({
    引用编号: reference.citationNumbers.join(", "),
    标题: reference.title,
    作者: reference.authors.join("; "),
    年份: reference.year ?? "",
    来源: referenceSource(reference),
    标识符: identifiersLabel(reference.identifiers)
  })));
  appendSheet(workbook, "库中未引用", report.unusedInWord.map((reference) => ({
    标题: reference.title,
    作者: reference.authors.join("; "),
    年份: reference.year ?? "",
    来源: referenceSource(reference),
    标识符: identifiersLabel(reference.identifiers),
    集合路径: reference.collectionPaths.join("; "),
    "Zotero Key": reference.key
  })));
  appendSheet(workbook, "待确认", report.reviewCandidates.map((candidate) => ({
    "Word 文献": candidate.wordReference.title,
    候选文献: candidate.libraryReference.title,
    来源: referenceSource(candidate.libraryReference),
    相似度: candidate.similarity,
    "Zotero Key": candidate.libraryReference.key
  })));
  appendSheet(workbook, "重复项", report.duplicateGroups.flatMap((group) =>
    group.references.map((reference) => ({
      重复依据: matchMethodLabels[group.reason],
      标识: group.identity,
      标题: reference.title,
      来源: referenceSource(reference),
      "Zotero Key": reference.key,
      集合路径: reference.collectionPaths.join("; ")
    }))
  ));
  return workbook;
}

export async function createComparisonWordBlob(report: LibraryComparisonReport): Promise<Blob> {
  const children: Array<Paragraph | Table> = [
    heading("标准参考文库对比报告", 32),
    new Paragraph(`生成时间：${report.generatedAt}`),
    ...(report.documentTitle ? [new Paragraph(`Word 文档：${report.documentTitle}`)] : []),
    new Paragraph(`标准集合：${report.collection.path}（包含子集合）`),
    heading("摘要", 26),
    tableFromRows([
      ["Word 文献", "标准库文献", "已匹配", "待入库", "库中未引用", "待确认", "重复组"],
      [
        String(report.stats.wordReferences),
        String(report.stats.libraryReferences),
        String(report.stats.matched),
        String(report.stats.missingFromLibrary),
        String(report.stats.unusedInWord),
        String(report.stats.reviewCandidates),
        String(report.stats.duplicateGroups)
      ]
    ]),
    heading("已匹配", 26),
    tableFromRows([
      ["引用编号", "Word 文献", "Zotero 文献", "来源", "匹配方式"],
      ...report.matched.map((match) => [
        match.wordReference.citationNumbers.join(", "),
        match.wordReference.title,
        match.libraryReference.title,
        referenceSource(match.libraryReference),
        matchMethodLabels[match.matchMethod]
      ])
    ]),
    heading("Word 已引用但标准文库缺失", 26),
    tableFromRows([
      ["引用编号", "标题", "作者", "年份", "来源", "标识符"],
      ...report.missingFromLibrary.map(wordReferenceRow)
    ]),
    heading("标准文库已有但 Word 未引用", 26),
    tableFromRows([
      ["标题", "作者", "年份", "来源", "标识符", "集合路径"],
      ...report.unusedInWord.map(libraryReferenceRow)
    ]),
    heading("待确认候选", 26),
    tableFromRows([
      ["Word 文献", "候选文献", "来源", "相似度"],
      ...report.reviewCandidates.map((candidate) => [
        candidate.wordReference.title,
        candidate.libraryReference.title,
        referenceSource(candidate.libraryReference),
        `${(candidate.similarity * 100).toFixed(1)}%`
      ])
    ]),
    heading("Zotero 重复条目", 26),
    tableFromRows([
      ["重复依据", "标识", "标题", "来源", "Zotero Key"],
      ...report.duplicateGroups.flatMap((group) =>
        group.references.map((reference) => [
          matchMethodLabels[group.reason],
          group.identity,
          reference.title,
          referenceSource(reference),
          reference.key
        ])
      )
    ])
  ];

  const document = new Document({ sections: [{ children }] });
  return Packer.toBlob(document);
}

function wordReferenceRow(reference: CitationEntry): string[] {
  return [
    reference.citationNumbers.join(", "),
    reference.title,
    reference.authors.join("; "),
    reference.year ?? "",
    referenceSource(reference),
    identifiersLabel(reference.identifiers)
  ];
}

function libraryReferenceRow(reference: LibraryReference): string[] {
  return [
    reference.title,
    reference.authors.join("; "),
    reference.year ?? "",
    referenceSource(reference),
    identifiersLabel(reference.identifiers),
    reference.collectionPaths.join("; ")
  ];
}

export function identifiersLabel(identifiers: ReferenceIdentifiers): string {
  return (
    [
      identifiers.doi ? `DOI: ${identifiers.doi}` : undefined,
      identifiers.isbn ? `ISBN: ${identifiers.isbn}` : undefined,
      identifiers.pmid ? `PMID: ${identifiers.pmid}` : undefined,
      identifiers.arxivId ? `arXiv: ${identifiers.arxivId}` : undefined,
      !identifiers.doi && identifiers.url ? identifiers.url : undefined
    ]
      .filter(Boolean)
      .join("; ") || "-"
  );
}

function tableMarkdown(headers: string[], rows: string[][]): string {
  if (rows.length === 0) {
    return "无。";
  }
  return [
    `| ${headers.map(escapeMarkdown).join(" | ")} |`,
    `| ${headers.map(() => "---").join(" | ")} |`,
    ...rows.map((row) => `| ${row.map(escapeMarkdown).join(" | ")} |`)
  ].join("\n");
}

function htmlTable(headers: string[], rows: string[][]): string {
  if (rows.length === 0) {
    return "<p>无。</p>";
  }
  return `<table><thead><tr>${headers.map((header) => `<th>${escapeHtml(header)}</th>`).join("")}</tr></thead><tbody>${rows
    .map((row) => `<tr>${row.map((value) => `<td>${escapeHtml(value)}</td>`).join("")}</tr>`)
    .join("")}</tbody></table>`;
}

function appendSheet(workbook: XLSX.WorkBook, name: string, rows: Record<string, unknown>[]): void {
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(rows), name);
}

function heading(text: string, size: number): Paragraph {
  return new Paragraph({ children: [new TextRun({ text, bold: true, size })] });
}

function tableFromRows(rows: string[][]): Table {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: rows.map(
      (row) =>
        new TableRow({
          children: row.map(
            (value) =>
              new TableCell({
                children: [new Paragraph(value || "")]
              })
          )
        })
    )
  });
}

function downloadText(fileName: string, text: string, mimeType: string): void {
  downloadBlob(fileName, new Blob([text], { type: mimeType }));
}

function downloadBlob(fileName: string, blob: Blob): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.click();
  URL.revokeObjectURL(url);
}

function escapeMarkdown(value: string): string {
  return value.replace(/\|/g, "\\|").replace(/\n/g, " ");
}

function escapeHtml(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
