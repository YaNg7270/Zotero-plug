import { describe, expect, it } from "vitest";
import type { RawWordParagraph, RawWordTextRun } from "../types";
import { buildCitationMapReport } from "./buildReport";
import { parseNumberedBibliography } from "./plainNumeric";

function bibliography(entries: string[]): RawWordParagraph[] {
  return [
    { index: 90, text: "参考文献", fields: [] },
    ...entries.map((text, index) => ({
      index: 91 + index,
      text,
      styleBuiltIn: "Bibliography",
      fields: []
    }))
  ];
}

function paragraphWithRuns(index: number, segments: Array<string | { text: string; superscript?: boolean }>): RawWordParagraph {
  let text = "";
  const textRuns: RawWordTextRun[] = [];
  for (const segment of segments) {
    const value = typeof segment === "string" ? segment : segment.text;
    const start = text.length;
    text += value;
    textRuns.push({
      text: value,
      start,
      end: text.length,
      superscript: typeof segment === "string" ? false : Boolean(segment.superscript)
    });
  }
  return { index, text, fields: [], textRuns, container: "body" };
}

function zoteroField(result: string, number: string) {
  return {
    result,
    resultStart: 4,
    resultEnd: 4 + result.length,
    code: `ADDIN ZOTERO_ITEM CSL_CITATION ${JSON.stringify({
      citationItems: [
        {
          id: "ZOTERO1",
          uris: ["http://zotero.org/users/local/items/ZOTERO1"],
          itemData: {
            title: "Zotero title",
            DOI: "10.1000/zotero",
            author: [{ family: "Zhang", given: "San" }],
            issued: { "date-parts": [[2024]] }
          }
        }
      ],
      properties: { number }
    })}`
  };
}

describe("numbered bibliography parsing", () => {
  it("extracts GB/T, APA, IEEE and Word-list entries while preserving raw fallback text", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "参考文献", fields: [] },
      {
        index: 2,
        text: "[1]TIAN Z, ZHAO H, 等. A study of numeric citations[J/OL]. Science, 2021. DOI:10.1000/gbt.",
        fields: []
      },
      { index: 3, text: "[2]Smith, J. (2020). An APA reference title. Journal Name, 1(2).", fields: [] },
      { index: 4, text: "[3]J. Doe, “An IEEE reference title,” Journal, 2019.", fields: [] },
      { index: 5, text: "A report with automatic numbering, 2022. https://example.com/report", listLabel: "4.", fields: [] },
      { index: 6, text: "[5]无法可靠拆分但必须完整保留的条目", fields: [] }
    ];

    const parsed = parseNumberedBibliography(paragraphs);

    expect(parsed.entries).toHaveLength(5);
    expect(parsed.entries[0]).toMatchObject({
      number: "1",
      title: "A study of numeric citations",
      year: "2021",
      metadataMode: "structured"
    });
    expect(parsed.entries[1].title).toBe("An APA reference title");
    expect(parsed.entries[2].title).toBe("An IEEE reference title");
    expect(parsed.entries[3].number).toBe("4");
    expect(parsed.entries[4]).toMatchObject({
      title: "无法可靠拆分但必须完整保留的条目",
      metadataMode: "raw_text"
    });
  });

  it("uses a conservative tail fallback only when bibliography signals are present", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "正文", fields: [] },
      { index: 2, text: "更多正文", fields: [] },
      { index: 3, text: "[1] Alpha. First title. 2020.", fields: [] },
      { index: 4, text: "[2] Beta. Second title. DOI:10.1000/two.", fields: [] },
      { index: 5, text: "[3] Gamma. Third title. https://example.com/three", fields: [] }
    ];
    expect(parseNumberedBibliography(paragraphs).entries).toHaveLength(3);
  });
});

describe("plain numeric citation mapping", () => {
  const references = bibliography(
    Array.from({ length: 12 }, (_, index) =>
      `[${index + 1}]AUTHOR ${index + 1}. Reference title ${index + 1}[J]. Journal, 2024. DOI:10.1000/ref${index + 1}.`
    )
  );

  it("maps bracketed, Unicode superscript, Word superscript and strict bare-number citations", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "范围引用[3-5]。", fields: [] },
      { index: 2, text: "上标引用¹,²。", fields: [] },
      paragraphWithRuns(3, ["格式上标引用", { text: "6,7", superscript: true }, "。"]),
      paragraphWithRuns(4, ["严格语境裸数字引用", "8", "。"]),
      { index: 5, text: "圆括号引用(9)，中文括号引用【10】。", fields: [] },
      ...references
    ];

    const report = buildCitationMapReport(paragraphs);

    expect(report.references.filter((entry) => entry.usageStatus === "cited").map((entry) => entry.citationNumbers[0])).toEqual([
      "1", "2", "3", "4", "5", "6", "7", "8", "9", "10"
    ]);
    expect(report.references.find((entry) => entry.citationNumbers[0] === "1")?.occurrences[0].detectionMethod).toBe(
      "superscript_numeric"
    );
    expect(report.references.find((entry) => entry.citationNumbers[0] === "8")?.occurrences[0].detectionMethod).toBe(
      "contextual_bare_numeric"
    );
    expect(report.references.filter((entry) => entry.usageStatus === "bibliography_only")).toHaveLength(2);
  });

  it("rejects years, sections, table numbers, percentages, measurements and table bare numbers", () => {
    const paragraphs: RawWordParagraph[] = [
      paragraphWithRuns(1, ["发表于", "2024", "年。"]),
      paragraphWithRuns(2, ["第", "7.1", "节。"]),
      paragraphWithRuns(3, ["见表", "7-1", "。"]),
      paragraphWithRuns(4, ["去除率", "96-99", "% 。"]),
      paragraphWithRuns(5, ["浓度为", "3", " ng/L。"]),
      { ...paragraphWithRuns(6, ["表格数值", "10", "。"]), container: "table" },
      ...references
    ];

    const report = buildCitationMapReport(paragraphs);
    expect(report.references.every((entry) => entry.occurrenceCount === 0)).toBe(true);
    expect(report.anomalies.every((anomaly) => anomaly.type === "bibliography_entry_not_cited")).toBe(true);
  });

  it("handles mixed Zotero and plain text in one paragraph without double counting", () => {
    const paragraph = paragraphWithRuns(1, ["见 ", "[1]", "，另见 ", "[2]", "。"]);
    paragraph.fields = [zoteroField("[1]", "1")];
    const report = buildCitationMapReport([
      paragraph,
      ...bibliography([
        "[1]ZHANG S. Zotero title[J]. 2024. DOI:10.1000/zotero.",
        "[2]LI S. Plain text title[J]. 2023. DOI:10.1000/plain."
      ])
    ]);

    const first = report.references.find((entry) => entry.citationNumbers[0] === "1");
    const second = report.references.find((entry) => entry.citationNumbers[0] === "2");
    expect(first).toMatchObject({ occurrenceCount: 1, sources: ["zotero", "numbered_bibliography"] });
    expect(second).toMatchObject({ occurrenceCount: 1, sources: ["numbered_bibliography"] });
  });

  it("reports unmatched square-bracket numbers and objective bibliography conflicts", () => {
    const paragraph = paragraphWithRuns(1, ["Zotero ", "[1]", "，未知 ", "[99]", "。"]);
    paragraph.fields = [zoteroField("[1]", "1")];
    const report = buildCitationMapReport([
      paragraph,
      ...bibliography(["[1]LI S. A completely different work[J]. 2020. DOI:10.1000/different."])
    ]);

    expect(report.anomalies.map((anomaly) => anomaly.type).sort()).toEqual([
      "bibliography_number_conflict",
      "possible_duplicate_plain_text_citation",
      "suspected_plain_text_citation"
    ]);
    expect(report.anomalies.find((anomaly) => anomaly.type === "suspected_plain_text_citation")?.citationNumbers).toEqual([
      "99"
    ]);
  });
});
