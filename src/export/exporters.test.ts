import { describe, expect, it } from "vitest";
import * as XLSX from "xlsx";
import type { CitationMapReport } from "../types";
import {
  createAnomalyWorkbook,
  createCitationMapWordBlob,
  createCitationMapWorkbook,
  toHtml,
  toMarkdown
} from "./exporters";

const report: CitationMapReport = {
  generatedAt: "2026-07-10T00:00:00.000Z",
  documentTitle: "论文.docx",
  sections: [],
  references: [
    {
      entryId: "word-1",
      zoteroUris: [],
      itemType: "article-journal",
      title: "来源测试文献",
      authors: ["作者甲"],
      year: "2025",
      identifiers: { doi: "10.1000/source", zoteroItemKeys: [] },
      citationNumbers: ["1"],
      occurrenceCount: 1,
      occurrences: [
        {
          paragraphIndex: 3,
          sectionTitle: "引言",
          nearbyText: "正文引用 [1]。",
          formattedCitation: "[1]",
          fieldCodeHash: "field-1",
          detectionMethod: "bracketed_numeric"
        }
      ],
      sources: ["zotero"],
      usageStatus: "cited"
    },
    {
      entryId: "word-2",
      zoteroUris: [],
      title: "仅在文末的文献",
      authors: ["作者乙"],
      year: "2024",
      identifiers: { url: "https://example.com/two", zoteroItemKeys: [] },
      citationNumbers: ["2"],
      occurrenceCount: 0,
      occurrences: [],
      sources: ["numbered_bibliography"],
      usageStatus: "bibliography_only",
      bibliographyText: "作者乙. 仅在文末的文献. 2024."
    }
  ],
  anomalies: [],
  anomalySummary: {
    confirmed: 0,
    review: 0,
    affectedSections: 0,
    affectedReferences: 0,
    byCategory: { zotero_field: 0, body_citation: 0, bibliography: 0, metadata_consistency: 0 },
    byType: {}
  }
};

describe("citation map export", () => {
  it("includes the source column in Markdown and HTML", () => {
    expect(toMarkdown(report)).toContain("| 引用编号 | 标题 | 作者 | 年份 | 条目来源 | 正文状态 | 文献来源 | 出现次数 | 文末原始条目 |");
    expect(toMarkdown(report)).toContain("DOI: 10.1000/source");
    expect(toMarkdown(report)).toContain("括号数字");
    expect(toMarkdown(report)).toContain("仅在参考文献表中");
    expect(toHtml(report)).toContain("<th>文献来源</th>");
    expect(toHtml(report)).toContain("DOI: 10.1000/source");
  });

  it("includes the source column in Excel", () => {
    const workbook = createCitationMapWorkbook(report);
    const rows = XLSX.utils.sheet_to_json<Record<string, string>>(workbook.Sheets["文献"]);
    expect(rows[0].来源).toBe("DOI: 10.1000/source");
    expect(rows[0].条目来源).toBe("Zotero");
    const bibliographyOnlyRows = XLSX.utils.sheet_to_json<Record<string, string>>(
      workbook.Sheets["仅在参考文献表中"]
    );
    expect(bibliographyOnlyRows).toHaveLength(1);
  });

  it("creates a non-empty Word report", async () => {
    const blob = await createCitationMapWordBlob(report);
    expect(blob.size).toBeGreaterThan(1000);
  });

  it("creates dedicated anomaly summary and detail sheets", () => {
    const workbook = createAnomalyWorkbook(report);
    expect(workbook.SheetNames).toEqual(["异常汇总", "异常引用"]);
    const summary = XLSX.utils.sheet_to_json<Record<string, string | number>>(workbook.Sheets["异常汇总"]);
    expect(summary[0]).toMatchObject({ 统计项: "确定异常", 数量: "0" });
  });
});
