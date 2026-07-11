import { describe, expect, it } from "vitest";
import * as XLSX from "xlsx";
import type { LibraryComparisonReport } from "../types";
import {
  createComparisonWordBlob,
  createComparisonWorkbook,
  toComparisonHtml,
  toComparisonMarkdown
} from "./comparisonExporters";

const report: LibraryComparisonReport = {
  generatedAt: "2026-07-09T00:00:00.000Z",
  documentTitle: "论文.docx",
  collection: { key: "COLLECT1", name: "标准库", level: 0, path: "项目 / 标准库" },
  recursive: true,
  stats: {
    wordReferences: 1,
    libraryReferences: 0,
    matched: 0,
    missingFromLibrary: 1,
    unusedInWord: 0,
    reviewCandidates: 0,
    duplicateGroups: 0
  },
  matched: [],
  missingFromLibrary: [
    {
      entryId: "word-1",
      zoteroUris: [],
      title: "缺失文献",
      authors: ["作者甲"],
      year: "2024",
      identifiers: { doi: "10.1000/missing", zoteroItemKeys: [] },
      citationNumbers: ["1"],
      occurrenceCount: 1,
      occurrences: [],
      sources: ["numbered_bibliography"],
      usageStatus: "cited"
    }
  ],
  unusedInWord: [],
  reviewCandidates: [],
  duplicateGroups: []
};

describe("comparison report export", () => {
  it("renders complete Markdown sections", () => {
    const markdown = toComparisonMarkdown(report);
    expect(markdown).toContain("标准参考文库对比报告");
    expect(markdown).toContain("Word 已引用但标准文库缺失");
    expect(markdown).toContain("来源");
    expect(markdown).toContain("10.1000/missing");
  });

  it("escapes HTML content and renders summary", () => {
    const html = toComparisonHtml({
      ...report,
      documentTitle: "<论文>.docx"
    });
    expect(html).toContain("&lt;论文&gt;.docx");
    expect(html).toContain("<h2>摘要</h2>");
  });

  it("creates the five Excel category sheets with the missing reference row", () => {
    const workbook = createComparisonWorkbook(report);
    expect(workbook.SheetNames).toEqual(["已匹配", "待入库", "库中未引用", "待确认", "重复项"]);
    const missingRows = XLSX.utils.sheet_to_json<Record<string, string>>(workbook.Sheets["待入库"]);
    expect(missingRows).toHaveLength(1);
    expect(missingRows[0].标题).toBe("缺失文献");
    expect(missingRows[0].来源).toBe("DOI: 10.1000/missing");
  });

  it("creates a non-empty Word report", async () => {
    const blob = await createComparisonWordBlob(report);
    expect(blob.type).toBe("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    expect(blob.size).toBeGreaterThan(1000);
  });
});
