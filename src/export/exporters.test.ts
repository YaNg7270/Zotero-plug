import { describe, expect, it } from "vitest";
import * as XLSX from "xlsx";
import type { CitationMapReport } from "../types";
import {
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
      occurrences: []
    }
  ],
  anomalies: []
};

describe("citation map export", () => {
  it("includes the source column in Markdown and HTML", () => {
    expect(toMarkdown(report)).toContain("| 引用编号 | 标题 | 作者 | 年份 | 来源 | 出现次数 |");
    expect(toMarkdown(report)).toContain("DOI: 10.1000/source");
    expect(toHtml(report)).toContain("<th>来源</th>");
    expect(toHtml(report)).toContain("DOI: 10.1000/source");
  });

  it("includes the source column in Excel", () => {
    const workbook = createCitationMapWorkbook(report);
    const rows = XLSX.utils.sheet_to_json<Record<string, string>>(workbook.Sheets["文献"]);
    expect(rows[0].来源).toBe("DOI: 10.1000/source");
  });

  it("creates a non-empty Word report", async () => {
    const blob = await createCitationMapWordBlob(report);
    expect(blob.size).toBeGreaterThan(1000);
  });
});
