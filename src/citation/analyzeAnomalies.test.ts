import { describe, expect, it } from "vitest";
import type { RawWordParagraph } from "../types";
import { buildCitationMapReport } from "./buildReport";

function field(result: string, id: string, doi: string, title = `Title ${id}`) {
  return {
    result,
    locatorId: `zotero:${id}`,
    code: `ADDIN ZOTERO_ITEM CSL_CITATION ${JSON.stringify({
      citationItems: [{
        id,
        uris: [`http://zotero.org/users/local/items/${id.padEnd(8, "A").slice(0, 8)}`],
        itemData: { title, author: [{ family: "Li" }], issued: { "date-parts": [[2024]] }, DOI: doi }
      }]
    })}`
  };
}

const p = (index: number, text: string, fields: RawWordParagraph["fields"] = [], styleBuiltIn?: string): RawWordParagraph => ({
  index, text, fields, styleBuiltIn
});

describe("automatic citation anomaly analysis", () => {
  it("classifies empty Zotero results as confirmed field anomalies", () => {
    const report = buildCitationMapReport([p(1, "正文", [field("", "EMPTY001", "10.1/empty")])]);
    expect(report.anomalies[0]).toMatchObject({
      type: "empty_zotero_field_result",
      certainty: "confirmed",
      category: "zotero_field",
      locatorId: "zotero:EMPTY001"
    });
  });

  it("detects duplicate bibliography numbers, gaps and incomplete metadata", () => {
    const report = buildCitationMapReport([
      p(1, "参考文献"),
      p(2, "[1] LI A. First title[J]. 2024. DOI:10.1/one.", [], "Bibliography"),
      p(3, "[1] WANG B. Duplicate number[J]. 2023. DOI:10.1/two.", [], "Bibliography"),
      p(4, "[3] Unstructured item", [], "Bibliography")
    ]);
    expect(report.anomalies.map((item) => item.type)).toEqual(expect.arrayContaining([
      "duplicate_bibliography_number",
      "bibliography_number_gap",
      "incomplete_bibliography_metadata"
    ]));
    expect(report.anomalySummary.review).toBeGreaterThan(0);
  });

  it("detects strong identifier duplicates and body numbers missing from the bibliography", () => {
    const report = buildCitationMapReport([
      p(1, "正文 [1]。", [field("[1]", "DUPL0001", "10.1/same", "Same work")]),
      p(2, "正文 [2]。", [field("[2]", "DUPL0002", "10.1/same", "Same work")]),
      p(3, "参考文献"),
      p(4, "[1] LI A. Same work[J]. 2024. DOI:10.1/same.", [], "Bibliography")
    ]);
    expect(report.anomalies.map((item) => item.type)).toEqual(expect.arrayContaining([
      "duplicate_reference_identifier",
      "cited_number_missing_bibliography"
    ]));
  });

  it("detects reversed and unresolved numeric ranges without flagging normal years or units", () => {
    const report = buildCitationMapReport([
      p(1, "异常范围 [5-3]，缺号范围 [1-4]，年份 2024，浓度 3 ng/L。"),
      p(2, "参考文献"),
      p(3, "[1] LI A. First[J]. 2024.", [], "Bibliography"),
      p(4, "[2] LI B. Second[J]. 2024.", [], "Bibliography"),
      p(5, "[4] LI D. Fourth[J]. 2024.", [], "Bibliography")
    ]);
    const ranges = report.anomalies.filter((item) => item.type === "invalid_citation_range");
    expect(ranges).toHaveLength(2);
    expect(ranges.every((item) => item.certainty === "confirmed")).toBe(true);
  });

  it("does not treat bibliography access dates or publication months as citation ranges", () => {
    const report = buildCitationMapReport([
      p(1, "参考文献"),
      p(2, "[1] Agency. Report[R/OL]. (2024-09)[2026-07-07]. https://example.com.", [], "Bibliography")
    ]);
    expect(report.anomalies.some((item) => item.type === "invalid_citation_range")).toBe(false);
  });

  it("deduplicates identical findings and keeps document-level anomalies unassigned", () => {
    const report = buildCitationMapReport([p(1, "未知 [99]。")]);
    const unknown = report.anomalies.filter((item) => item.type === "suspected_plain_text_citation");
    expect(unknown).toHaveLength(1);
    expect(unknown[0].entryIds).toEqual([]);
    expect(unknown[0].anomalyId).toMatch(/^anomaly:/);
  });

  it("flags bibliography-only entries and explains when body numbering starts late", () => {
    const report = buildCitationMapReport([
      p(1, "正文从 [3] 开始。"),
      p(2, "参考文献"),
      p(3, "[1] LI A. Unused one[J]. 2024.", [], "Bibliography"),
      p(4, "[2] LI B. Unused two[J]. 2024.", [], "Bibliography"),
      p(5, "[3] LI C. Used three[J]. 2024.", [], "Bibliography")
    ]);
    const unused = report.anomalies.filter((item) => item.type === "bibliography_entry_not_cited");
    expect(unused).toHaveLength(2);
    expect(unused.map((item) => item.citationNumbers?.[0])).toEqual(["1", "2"]);
    expect(unused.every((item) => item.entryIds?.length === 1)).toBe(true);
    expect(report.anomalies.find((item) => item.type === "citation_sequence_starts_late")).toMatchObject({
      certainty: "review",
      citationNumbers: ["1", "2"],
      message: "正文首个已识别引用编号为 3，此前编号 1、2 仅存在于文末。"
    });
  });
});
