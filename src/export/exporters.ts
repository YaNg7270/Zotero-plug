import { Document, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from "docx";
import * as XLSX from "xlsx";
import type { CitationAnomaly, CitationAnomalyType, CitationEntry, CitationMapReport } from "../types";
import { referenceSource } from "./referenceSource";

export type ExportFormat = "markdown" | "html" | "excel" | "word";

const anomalyTypeLabels: Record<CitationAnomalyType, string> = {
  damaged_zotero_field: "Zotero 字段损坏",
  suspected_plain_text_citation: "疑似纯文本引用",
  unmatched_zotero_item: "无法匹配 Zotero 条目",
  citation_number_mismatch: "引用编号不匹配"
};

export async function exportReport(report: CitationMapReport, format: ExportFormat): Promise<void> {
  if (format === "markdown") {
    downloadText("citation-map.md", toMarkdown(report), "text/markdown;charset=utf-8");
    return;
  }

  if (format === "html") {
    downloadText("citation-map.html", toHtml(report), "text/html;charset=utf-8");
    return;
  }

  if (format === "excel") {
    XLSX.writeFile(createCitationMapWorkbook(report), "citation-map.xlsx");
    return;
  }

  downloadBlob("citation-map.docx", await createCitationMapWordBlob(report));
}

export function toMarkdown(report: CitationMapReport): string {
  const lines = [
    "# 引用地图",
    "",
    `生成时间：${report.generatedAt}`,
    report.documentTitle ? `文档：${report.documentTitle}` : undefined,
    "",
    "## 文献列表",
    "",
    "| 引用编号 | 标题 | 作者 | 年份 | 来源 | 出现次数 |",
    "| --- | --- | --- | --- | --- | --- |",
    ...report.references.map((entry) => {
      return `| ${entry.citationNumbers.join(", ") || "-"} | ${escapeMarkdown(entry.title)} | ${escapeMarkdown(
        entry.authors.join("; ") || "-"
      )} | ${entry.year ?? "-"} | ${escapeMarkdown(referenceSource(entry))} | ${entry.occurrenceCount} |`;
    }),
    "",
    "## 引用位置",
    "",
    ...report.references.flatMap(referenceToMarkdown),
    "## 异常引用",
    "",
    ...anomaliesToMarkdown(report.anomalies)
  ];

  return lines.filter((line): line is string => line !== undefined).join("\n");
}

export function toHtml(report: CitationMapReport): string {
  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <title>引用地图</title>
  <style>
    body { font-family: Arial, sans-serif; margin: 32px; color: #17202a; }
    table { border-collapse: collapse; width: 100%; margin: 16px 0 28px; }
    th, td { border: 1px solid #d6dee8; padding: 8px; vertical-align: top; }
    th { background: #eef3f8; text-align: left; }
    h1, h2, h3 { color: #102033; }
    .muted { color: #667085; }
  </style>
</head>
<body>
  <h1>引用地图</h1>
  <p class="muted">生成时间：${escapeHtml(report.generatedAt)}</p>
  ${report.documentTitle ? `<p class="muted">文档：${escapeHtml(report.documentTitle)}</p>` : ""}
  <h2>文献列表</h2>
  ${referencesTable(report.references)}
  <h2>引用位置</h2>
  ${report.references.map(referenceLocationsHtml).join("")}
  <h2>异常引用</h2>
  ${anomaliesTable(report.anomalies)}
</body>
</html>`;
}

export function createCitationMapWorkbook(report: CitationMapReport): XLSX.WorkBook {
  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(
      report.references.map((entry) => ({
        引用编号: entry.citationNumbers.join(", "),
        标题: entry.title,
        作者: entry.authors.join("; "),
        年份: entry.year ?? "",
        来源: referenceSource(entry),
        出现次数: entry.occurrenceCount,
        "Zotero URI": entry.zoteroUris.join("; ")
      }))
    ),
    "文献"
  );

  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(
      report.references.flatMap((entry) =>
        entry.occurrences.map((occurrence) => ({
          文献标题: entry.title,
          引用编号: entry.citationNumbers.join(", "),
          章节: occurrence.sectionTitle,
          段落序号: occurrence.paragraphIndex,
          格式化引用: occurrence.formattedCitation,
          附近文本: occurrence.nearbyText
        }))
      )
    ),
    "引用位置"
  );

  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(
      report.anomalies.map((anomaly) => ({
        异常类型: anomalyTypeLabels[anomaly.type],
        章节: anomaly.sectionTitle,
        段落序号: anomaly.paragraphIndex,
        格式化引用: anomaly.formattedCitation ?? "",
        说明: anomaly.message,
        附近文本: anomaly.nearbyText
      }))
    ),
    "异常引用"
  );

  return workbook;
}

export async function createCitationMapWordBlob(report: CitationMapReport): Promise<Blob> {
  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({ children: [new TextRun({ text: "引用地图", bold: true, size: 32 })] }),
          new Paragraph(`生成时间：${report.generatedAt}`),
          ...(report.documentTitle ? [new Paragraph(`文档：${report.documentTitle}`)] : []),
          new Paragraph({ children: [new TextRun({ text: "文献列表", bold: true, size: 26 })] }),
          tableFromRows([
            ["引用编号", "标题", "作者", "年份", "来源", "出现次数"],
            ...report.references.map((entry) => [
              entry.citationNumbers.join(", ") || "-",
              entry.title,
              entry.authors.join("; ") || "-",
              entry.year ?? "-",
              referenceSource(entry),
              String(entry.occurrenceCount)
            ])
          ]),
          new Paragraph({ children: [new TextRun({ text: "引用位置", bold: true, size: 26 })] }),
          tableFromRows([
            ["文献标题", "章节", "段落序号", "格式化引用", "附近文本"],
            ...report.references.flatMap((entry) =>
              entry.occurrences.map((occurrence) => [
                entry.title,
                occurrence.sectionTitle,
                String(occurrence.paragraphIndex),
                occurrence.formattedCitation,
                occurrence.nearbyText
              ])
            )
          ]),
          new Paragraph({ children: [new TextRun({ text: "异常引用", bold: true, size: 26 })] }),
          tableFromRows([
            ["异常类型", "章节", "段落序号", "说明", "附近文本"],
            ...report.anomalies.map((anomaly) => [
              anomalyTypeLabels[anomaly.type],
              anomaly.sectionTitle,
              String(anomaly.paragraphIndex),
              anomaly.message,
              anomaly.nearbyText
            ])
          ])
        ]
      }
    ]
  });

  return Packer.toBlob(doc);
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

function referenceToMarkdown(entry: CitationEntry): string[] {
  return [
    `### ${entry.citationNumbers.join(", ") || "-"} ${entry.title}`,
    "",
    "| 章节 | 段落序号 | 格式化引用 | 附近文本 |",
    "| --- | --- | --- | --- |",
    ...entry.occurrences.map(
      (occurrence) =>
        `| ${escapeMarkdown(occurrence.sectionTitle)} | ${occurrence.paragraphIndex} | ${escapeMarkdown(
          occurrence.formattedCitation
        )} | ${escapeMarkdown(occurrence.nearbyText)} |`
    ),
    ""
  ];
}

function anomaliesToMarkdown(anomalies: CitationAnomaly[]): string[] {
  if (anomalies.length === 0) {
    return ["未检测到异常引用。"];
  }

  return [
    "| 异常类型 | 章节 | 段落序号 | 说明 | 附近文本 |",
    "| --- | --- | --- | --- | --- |",
    ...anomalies.map(
      (anomaly) =>
        `| ${anomalyTypeLabels[anomaly.type]} | ${escapeMarkdown(anomaly.sectionTitle)} | ${anomaly.paragraphIndex} | ${escapeMarkdown(
          anomaly.message
        )} | ${escapeMarkdown(anomaly.nearbyText)} |`
    )
  ];
}

function referencesTable(references: CitationEntry[]): string {
  return `<table><thead><tr><th>引用编号</th><th>标题</th><th>作者</th><th>年份</th><th>来源</th><th>出现次数</th></tr></thead><tbody>${references
    .map(
      (entry) =>
        `<tr><td>${escapeHtml(entry.citationNumbers.join(", ") || "-")}</td><td>${escapeHtml(entry.title)}</td><td>${escapeHtml(
          entry.authors.join("; ") || "-"
        )}</td><td>${escapeHtml(entry.year ?? "-")}</td><td>${escapeHtml(referenceSource(entry))}</td><td>${entry.occurrenceCount}</td></tr>`
    )
    .join("")}</tbody></table>`;
}

function referenceLocationsHtml(entry: CitationEntry): string {
  return `<h3>${escapeHtml(entry.citationNumbers.join(", ") || "-")} ${escapeHtml(entry.title)}</h3>
${tableRows(["章节", "段落序号", "格式化引用", "附近文本"], entry.occurrences.map((occurrence) => [
  occurrence.sectionTitle,
  String(occurrence.paragraphIndex),
  occurrence.formattedCitation,
  occurrence.nearbyText
]))}`;
}

function anomaliesTable(anomalies: CitationAnomaly[]): string {
  if (anomalies.length === 0) {
    return "<p>未检测到异常引用。</p>";
  }

  return tableRows(
    ["异常类型", "章节", "段落序号", "说明", "附近文本"],
    anomalies.map((anomaly) => [
      anomalyTypeLabels[anomaly.type],
      anomaly.sectionTitle,
      String(anomaly.paragraphIndex),
      anomaly.message,
      anomaly.nearbyText
    ])
  );
}

function tableRows(headers: string[], rows: string[][]): string {
  return `<table><thead><tr>${headers.map((header) => `<th>${escapeHtml(header)}</th>`).join("")}</tr></thead><tbody>${rows
    .map((row) => `<tr>${row.map((value) => `<td>${escapeHtml(value)}</td>`).join("")}</tr>`)
    .join("")}</tbody></table>`;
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
