import { Document, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from "docx";
import * as XLSX from "xlsx";
import type { CitationAnomaly, CitationAnomalyType, CitationEntry, CitationMapReport } from "../types";
import { referenceSource } from "./referenceSource";

export type ExportFormat = "markdown" | "html" | "excel" | "word";

const anomalyTypeLabels: Record<CitationAnomalyType, string> = {
  damaged_zotero_field: "Zotero 字段损坏",
  suspected_plain_text_citation: "疑似纯文本引用",
  unmatched_zotero_item: "无法匹配 Zotero 条目",
  citation_number_mismatch: "引用编号不匹配",
  bibliography_number_conflict: "编号对应文献不一致",
  empty_zotero_field_result: "Zotero 字段结果为空",
  duplicate_bibliography_number: "文末编号重复",
  same_number_multiple_references: "同一编号对应多篇文献",
  duplicate_reference_identifier: "同一文献标识符对应多编号",
  invalid_citation_range: "引用范围异常",
  cited_number_missing_bibliography: "正文编号缺少文末条目",
  bibliography_number_gap: "文末编号断档",
  possible_duplicate_reference: "疑似重复文献",
  multiple_numbers_same_reference: "同一文献存在多个编号",
  possible_duplicate_plain_text_citation: "疑似重复纯文本引用",
  incomplete_bibliography_metadata: "文末元数据不完整",
  bibliography_entry_not_cited: "文末文献未在正文引用",
  citation_sequence_starts_late: "正文引用编号未从 1 开始"
};

const detectionMethodLabels = {
  zotero_field: "Zotero 字段",
  bracketed_numeric: "括号数字",
  superscript_numeric: "上标数字",
  contextual_bare_numeric: "语境裸数字"
} as const;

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

export async function exportAnomalyReport(report: CitationMapReport, format: ExportFormat): Promise<void> {
  if (format === "markdown") {
    downloadText("citation-anomalies.md", anomalyMarkdown(report), "text/markdown;charset=utf-8");
    return;
  }
  if (format === "html") {
    downloadText("citation-anomalies.html", anomalyHtml(report), "text/html;charset=utf-8");
    return;
  }
  if (format === "excel") {
    XLSX.writeFile(createAnomalyWorkbook(report), "citation-anomalies.xlsx");
    return;
  }
  downloadBlob("citation-anomalies.docx", await createAnomalyWordBlob(report));
}

export function toMarkdown(report: CitationMapReport): string {
  const lines = [
    "# 引用地图",
    "",
    `生成时间：${report.generatedAt}`,
    report.documentTitle ? `文档：${report.documentTitle}` : undefined,
    "",
    "## 文章结构与章节引用概览",
    "",
    "| 层级 | 章节路径 | 段落范围 | 识别方式 | 文献数 | 引用位置数 | 异常数 |",
    "| --- | --- | --- | --- | --- | --- | --- |",
    ...report.sections.map(
      (section) =>
        `| ${section.isBibliography ? "文末" : `H${section.level}`} | ${escapeMarkdown(section.path.join(" / "))} | ${section.firstParagraphIndex}-${section.lastParagraphIndex} | ${headingDetectionLabel(section.detectionMethod)} | ${section.referenceCount} | ${section.occurrenceCount} | ${section.anomalyCount} |`
    ),
    "",
    "## 文献列表",
    "",
    "| 引用编号 | 标题 | 作者 | 年份 | 条目来源 | 正文状态 | 文献来源 | 出现次数 | 文末原始条目 |",
    "| --- | --- | --- | --- | --- | --- | --- | --- | --- |",
    ...report.references.map((entry) => {
      return `| ${entry.citationNumbers.join(", ") || "-"} | ${escapeMarkdown(entry.title)} | ${escapeMarkdown(
        entry.authors.join("; ") || "-"
      )} | ${entry.year ?? "-"} | ${entrySourceLabel(entry)} | ${usageStatusLabel(entry)} | ${escapeMarkdown(
        referenceSource(entry)
      )} | ${entry.occurrenceCount} | ${escapeMarkdown(entry.bibliographyText ?? "-")} |`;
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
  <h2>文章结构与章节引用概览</h2>
  ${structureTable(report)}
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
      report.sections.map((section) => ({
        层级: section.isBibliography ? "文末" : `H${section.level}`,
        章节路径: section.path.join(" / "),
        起始段落: section.firstParagraphIndex,
        结束段落: section.lastParagraphIndex,
        识别方式: headingDetectionLabel(section.detectionMethod),
        文献数: section.referenceCount,
        引用位置数: section.occurrenceCount,
        异常数: section.anomalyCount
      }))
    ),
    "文章结构"
  );

  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(
      report.references.map((entry) => ({
        引用编号: entry.citationNumbers.join(", "),
        标题: entry.title,
        作者: entry.authors.join("; "),
        年份: entry.year ?? "",
        条目来源: entrySourceLabel(entry),
        正文状态: usageStatusLabel(entry),
        来源: referenceSource(entry),
        出现次数: entry.occurrenceCount,
        文末原始条目: entry.bibliographyText ?? "",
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
          识别方式: detectionMethodLabels[occurrence.detectionMethod],
          附近文本: occurrence.nearbyText
        }))
      )
    ),
    "引用位置"
  );

  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(
      report.references
        .filter((entry) => entry.usageStatus === "bibliography_only")
        .map((entry) => ({
          引用编号: entry.citationNumbers.join(", "),
          标题: entry.title,
          作者: entry.authors.join("; "),
          年份: entry.year ?? "",
          来源: referenceSource(entry),
          文末原始条目: entry.bibliographyText ?? ""
        }))
    ),
    "仅在参考文献表中"
  );

  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.json_to_sheet(
      report.anomalies.map((anomaly) => ({
        状态: certaintyLabel(anomaly),
        类别: categoryLabel(anomaly),
        异常类型: anomalyTypeLabels[anomaly.type],
        章节: anomaly.sectionTitle,
        段落序号: anomaly.paragraphIndex,
        格式化引用: anomaly.formattedCitation ?? "",
        说明: anomaly.message,
        判断依据: anomaly.evidence,
        建议核对: anomaly.suggestedCheck,
        附近文本: anomaly.nearbyText
      }))
    ),
    "异常引用"
  );

  XLSX.utils.book_append_sheet(workbook, anomalySummarySheet(report), "异常汇总");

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
          new Paragraph({ children: [new TextRun({ text: "文章结构与章节引用概览", bold: true, size: 26 })] }),
          tableFromRows([
            ["层级", "章节路径", "段落范围", "识别方式", "文献数", "引用位置数", "异常数"],
            ...report.sections.map((section) => [
              section.isBibliography ? "文末" : `H${section.level}`,
              section.path.join(" / "),
              `${section.firstParagraphIndex}-${section.lastParagraphIndex}`,
              headingDetectionLabel(section.detectionMethod),
              String(section.referenceCount),
              String(section.occurrenceCount),
              String(section.anomalyCount)
            ])
          ]),
          new Paragraph({ children: [new TextRun({ text: "文献列表", bold: true, size: 26 })] }),
          tableFromRows([
            ["引用编号", "标题", "作者", "年份", "条目来源", "正文状态", "文献来源", "出现次数", "文末原始条目"],
            ...report.references.map((entry) => [
              entry.citationNumbers.join(", ") || "-",
              entry.title,
              entry.authors.join("; ") || "-",
              entry.year ?? "-",
              entrySourceLabel(entry),
              usageStatusLabel(entry),
              referenceSource(entry),
              String(entry.occurrenceCount),
              entry.bibliographyText ?? "-"
            ])
          ]),
          new Paragraph({ children: [new TextRun({ text: "引用位置", bold: true, size: 26 })] }),
          tableFromRows([
            ["文献标题", "章节", "段落序号", "格式化引用", "识别方式", "附近文本"],
            ...report.references.flatMap((entry) =>
              entry.occurrences.map((occurrence) => [
                entry.title,
                occurrence.sectionTitle,
                String(occurrence.paragraphIndex),
                occurrence.formattedCitation,
                detectionMethodLabels[occurrence.detectionMethod],
                occurrence.nearbyText
              ])
            )
          ]),
          new Paragraph({ children: [new TextRun({ text: "异常引用", bold: true, size: 26 })] }),
          tableFromRows([
            ["状态", "类别", "异常类型", "章节", "段落序号", "说明", "判断依据", "建议核对", "附近文本"],
            ...report.anomalies.map((anomaly) => [
              certaintyLabel(anomaly),
              categoryLabel(anomaly),
              anomalyTypeLabels[anomaly.type],
              anomaly.sectionTitle,
              String(anomaly.paragraphIndex),
              anomaly.message,
              anomaly.evidence,
              anomaly.suggestedCheck,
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
    "| 章节 | 段落序号 | 格式化引用 | 识别方式 | 附近文本 |",
    "| --- | --- | --- | --- | --- |",
    ...entry.occurrences.map(
      (occurrence) =>
        `| ${escapeMarkdown(occurrence.sectionTitle)} | ${occurrence.paragraphIndex} | ${escapeMarkdown(
          occurrence.formattedCitation
        )} | ${detectionMethodLabels[occurrence.detectionMethod]} | ${escapeMarkdown(occurrence.nearbyText)} |`
    ),
    ""
  ];
}

function anomaliesToMarkdown(anomalies: CitationAnomaly[]): string[] {
  if (anomalies.length === 0) {
    return ["未检测到确定异常或待确认线索。"];
  }

  return [
    "| 状态 | 类别 | 异常类型 | 章节 | 段落序号 | 说明 | 判断依据 | 建议核对 | 附近文本 |",
    "| --- | --- | --- | --- | --- | --- | --- | --- | --- |",
    ...anomalies.map(
      (anomaly) =>
        `| ${certaintyLabel(anomaly)} | ${categoryLabel(anomaly)} | ${anomalyTypeLabels[anomaly.type]} | ${escapeMarkdown(anomaly.sectionTitle)} | ${anomaly.paragraphIndex} | ${escapeMarkdown(
          anomaly.message
        )} | ${escapeMarkdown(anomaly.evidence)} | ${escapeMarkdown(anomaly.suggestedCheck)} | ${escapeMarkdown(anomaly.nearbyText)} |`
    )
  ];
}

function referencesTable(references: CitationEntry[]): string {
  return `<table><thead><tr><th>引用编号</th><th>标题</th><th>作者</th><th>年份</th><th>条目来源</th><th>正文状态</th><th>文献来源</th><th>出现次数</th><th>文末原始条目</th></tr></thead><tbody>${references
    .map(
      (entry) =>
        `<tr><td>${escapeHtml(entry.citationNumbers.join(", ") || "-")}</td><td>${escapeHtml(entry.title)}</td><td>${escapeHtml(
          entry.authors.join("; ") || "-"
        )}</td><td>${escapeHtml(entry.year ?? "-")}</td><td>${entrySourceLabel(entry)}</td><td>${usageStatusLabel(
          entry
        )}</td><td>${escapeHtml(referenceSource(entry))}</td><td>${entry.occurrenceCount}</td><td>${escapeHtml(
          entry.bibliographyText ?? "-"
        )}</td></tr>`
    )
    .join("")}</tbody></table>`;
}

function structureTable(report: CitationMapReport): string {
  return tableRows(
    ["层级", "章节路径", "段落范围", "识别方式", "文献数", "引用位置数", "异常数"],
    report.sections.map((section) => [
      section.isBibliography ? "文末" : `H${section.level}`,
      section.path.join(" / "),
      `${section.firstParagraphIndex}-${section.lastParagraphIndex}`,
      headingDetectionLabel(section.detectionMethod),
      String(section.referenceCount),
      String(section.occurrenceCount),
      String(section.anomalyCount)
    ])
  );
}

function headingDetectionLabel(method: CitationMapReport["sections"][number]["detectionMethod"]): string {
  const labels = {
    word_heading_style: "Word 标题样式",
    outline_level: "Word 大纲级别",
    numbered_title: "标题编号",
    formatting_heuristic: "格式特征",
    document_start: "文档开头"
  } as const;
  return labels[method];
}

function referenceLocationsHtml(entry: CitationEntry): string {
  return `<h3>${escapeHtml(entry.citationNumbers.join(", ") || "-")} ${escapeHtml(entry.title)}</h3>
${tableRows(["章节", "段落序号", "格式化引用", "识别方式", "附近文本"], entry.occurrences.map((occurrence) => [
  occurrence.sectionTitle,
  String(occurrence.paragraphIndex),
  occurrence.formattedCitation,
  detectionMethodLabels[occurrence.detectionMethod],
  occurrence.nearbyText
]))}`;
}

function entrySourceLabel(entry: CitationEntry): string {
  if (entry.sources.includes("zotero") && entry.sources.includes("numbered_bibliography")) {
    return "Zotero + 纯文本";
  }
  return entry.sources.includes("zotero") ? "Zotero" : "非 Zotero";
}

function usageStatusLabel(entry: CitationEntry): string {
  return entry.usageStatus === "cited" ? "正文已引用" : "仅在参考文献表中";
}

function anomaliesTable(anomalies: CitationAnomaly[]): string {
  if (anomalies.length === 0) {
    return "<p>未检测到确定异常或待确认线索。</p>";
  }

  return tableRows(
    ["状态", "类别", "异常类型", "章节", "段落序号", "说明", "判断依据", "建议核对", "附近文本"],
    anomalies.map((anomaly) => [
      certaintyLabel(anomaly),
      categoryLabel(anomaly),
      anomalyTypeLabels[anomaly.type],
      anomaly.sectionTitle,
      String(anomaly.paragraphIndex),
      anomaly.message,
      anomaly.evidence,
      anomaly.suggestedCheck,
      anomaly.nearbyText
    ])
  );
}

function certaintyLabel(anomaly: CitationAnomaly): string {
  return anomaly.certainty === "confirmed" ? "确定异常" : "待确认";
}

function categoryLabel(anomaly: CitationAnomaly): string {
  return {
    zotero_field: "Zotero 字段",
    body_citation: "正文引用",
    bibliography: "参考文献表",
    metadata_consistency: "元数据一致性"
  }[anomaly.category];
}

function anomalySummaryRows(report: CitationMapReport): string[][] {
  return [
    ["确定异常", String(report.anomalySummary.confirmed)],
    ["待确认", String(report.anomalySummary.review)],
    ["受影响章节", String(report.anomalySummary.affectedSections)],
    ["受影响文献", String(report.anomalySummary.affectedReferences)],
    ...Object.entries(report.anomalySummary.byCategory).map(([category, count]) => [
      `类别：${({ zotero_field: "Zotero 字段", body_citation: "正文引用", bibliography: "参考文献表", metadata_consistency: "元数据一致性" } as Record<string, string>)[category]}`,
      String(count)
    ])
  ];
}

function anomalySummarySheet(report: CitationMapReport): XLSX.WorkSheet {
  return XLSX.utils.aoa_to_sheet([["统计项", "数量"], ...anomalySummaryRows(report)]);
}

function anomalyMarkdown(report: CitationMapReport): string {
  return [
    "# 异常引用检查报告",
    "",
    `生成时间：${report.generatedAt}`,
    report.documentTitle ? `文档：${report.documentTitle}` : "",
    "",
    "## 汇总",
    "",
    "| 统计项 | 数量 |",
    "| --- | --- |",
    ...anomalySummaryRows(report).map((row) => `| ${row[0]} | ${row[1]} |`),
    "",
    "## 检查结果",
    "",
    ...anomaliesToMarkdown(report.anomalies)
  ].filter(Boolean).join("\n");
}

function anomalyHtml(report: CitationMapReport): string {
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>异常引用检查报告</title><style>body{font-family:Arial,sans-serif;margin:32px;color:#17202a}table{border-collapse:collapse;width:100%;margin:16px 0 28px}th,td{border:1px solid #d6dee8;padding:8px;vertical-align:top}th{background:#eef3f8;text-align:left}.muted{color:#667085}</style></head><body><h1>异常引用检查报告</h1><p class="muted">生成时间：${escapeHtml(report.generatedAt)}</p>${report.documentTitle ? `<p class="muted">文档：${escapeHtml(report.documentTitle)}</p>` : ""}<h2>汇总</h2>${tableRows(["统计项", "数量"], anomalySummaryRows(report))}<h2>检查结果</h2>${anomaliesTable(report.anomalies)}</body></html>`;
}

export function createAnomalyWorkbook(report: CitationMapReport): XLSX.WorkBook {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, anomalySummarySheet(report), "异常汇总");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(report.anomalies.map((anomaly) => ({
    状态: certaintyLabel(anomaly), 类别: categoryLabel(anomaly), 异常类型: anomalyTypeLabels[anomaly.type],
    章节: anomaly.sectionTitle, 段落序号: anomaly.paragraphIndex, 引用编号: anomaly.citationNumbers?.join(", ") ?? "",
    说明: anomaly.message, 判断依据: anomaly.evidence, 建议核对: anomaly.suggestedCheck, 附近文本: anomaly.nearbyText
  }))), "异常引用");
  return workbook;
}

async function createAnomalyWordBlob(report: CitationMapReport): Promise<Blob> {
  const document = new Document({ sections: [{ children: [
    new Paragraph({ children: [new TextRun({ text: "异常引用检查报告", bold: true, size: 32 })] }),
    new Paragraph(`生成时间：${report.generatedAt}`),
    ...(report.documentTitle ? [new Paragraph(`文档：${report.documentTitle}`)] : []),
    new Paragraph({ children: [new TextRun({ text: "汇总", bold: true, size: 26 })] }),
    tableFromRows([["统计项", "数量"], ...anomalySummaryRows(report)]),
    new Paragraph({ children: [new TextRun({ text: "检查结果", bold: true, size: 26 })] }),
    tableFromRows([["状态", "类别", "异常类型", "章节", "段落", "说明", "判断依据", "建议核对"], ...report.anomalies.map((anomaly) => [
      certaintyLabel(anomaly), categoryLabel(anomaly), anomalyTypeLabels[anomaly.type], anomaly.sectionTitle,
      String(anomaly.paragraphIndex), anomaly.message, anomaly.evidence, anomaly.suggestedCheck
    ])])
  ] }] });
  return Packer.toBlob(document);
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
