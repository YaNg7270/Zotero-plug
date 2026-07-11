import { describe, expect, it } from "vitest";
import { buildCitationMapReport, normalizeHeadingStyle } from "./buildReport";
import { expandNumberExpression, extractCitationNumbers } from "./numbering";
import { extractCitationJson } from "./parser";
import type { RawWordParagraph } from "../types";

function zoteroField(result: string, ids: string[], locatorId?: string) {
  return {
    type: "Addin",
    locatorId,
    result,
    code: `ADDIN ZOTERO_ITEM CSL_CITATION ${JSON.stringify({
      citationItems: ids.map((id) => ({
        id,
        uris: [`http://zotero.org/users/local/items/${id}`],
        itemData: {
          id,
          type: "article-journal",
          title: `Title ${id}`,
          author: [{ given: "Jane", family: "Doe" }],
          issued: { "date-parts": [[2024]] }
        }
      }))
    })}`
  };
}

describe("citation numbering", () => {
  it("expands numeric ranges and lists", () => {
    expect(expandNumberExpression("3-5")).toEqual(["3", "4", "5"]);
    expect(expandNumberExpression("3,7,9")).toEqual(["3", "7", "9"]);
    expect(extractCitationNumbers("[3-5]")).toEqual(["3", "4", "5"]);
  });
});

describe("Zotero field parsing", () => {
  it("extracts CSL JSON from a Zotero field", () => {
    const citation = extractCitationJson(zoteroField("[1]", ["AAA"]).code);
    expect(citation.citationItems?.[0]?.id).toBe("AAA");
  });

  it("builds a citation map for normal and merged citations", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "Intro", styleBuiltIn: "Heading1", fields: [] },
      { index: 2, text: "One citation [1].", fields: [zoteroField("[1]", ["AAA"])] },
      { index: 3, text: "Merged citations [2-4].", fields: [zoteroField("[2-4]", ["BBB", "CCC", "DDD"])] }
    ];

    const report = buildCitationMapReport(paragraphs);

    expect(report.references).toHaveLength(4);
    expect(report.references[0].itemType).toBe("article-journal");
    expect(report.references.map((entry) => entry.citationNumbers[0])).toEqual(["1", "2", "3", "4"]);
    expect(report.anomalies).toHaveLength(0);
  });

  it("flags damaged fields and plain text numeric citations", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "Broken [1].", fields: [{ type: "Addin", result: "[1]", code: "ADDIN ZOTERO_ITEM CSL_CITATION {" }] },
      { index: 2, text: "Plain text [9].", fields: [] }
    ];

    const report = buildCitationMapReport(paragraphs);

    expect(report.anomalies.map((anomaly) => anomaly.type)).toEqual([
      "damaged_zotero_field",
      "suspected_plain_text_citation"
    ]);
  });

  it("flags citation number mismatches", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "Mismatch [3-5].", fields: [zoteroField("[3-5]", ["AAA"])] }
    ];

    const report = buildCitationMapReport(paragraphs);

    expect(report.anomalies[0].type).toBe("citation_number_mismatch");
    expect(report.anomalies[0].entryIds).toEqual(["http://zotero.org/users/local/items/AAA"]);
  });

  it("carries locator ids into citation occurrences", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "One citation [1].", fields: [zoteroField("[1]", ["AAA"], "field:1:10:13:1")] }
    ];

    const report = buildCitationMapReport(paragraphs);

    expect(report.references[0].occurrences[0].locatorId).toBe("field:1:10:13:1");
  });

  it("normalizes English and Chinese heading styles", () => {
    expect(normalizeHeadingStyle("Heading 1")).toBe("Heading1");
    expect(normalizeHeadingStyle("Heading2")).toBe("Heading2");
    expect(normalizeHeadingStyle("标题 3")).toBe("Heading3");
    expect(normalizeHeadingStyle("标题 3")).toBe("Heading3");
  });

  it("attaches plain-text occurrences to an existing numbered Zotero reference", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "Zotero citation [1].", fields: [zoteroField("[1]", ["AAA"])] },
      { index: 2, text: "Plain text citation [1].", fields: [] }
    ];

    const report = buildCitationMapReport(paragraphs);

    expect(report.anomalies).toHaveLength(0);
    expect(report.references[0].occurrenceCount).toBe(2);
    expect(report.references[0].occurrences[1].detectionMethod).toBe("bracketed_numeric");
  });

  it("does not flag bibliography paragraphs as plain-text citations", () => {
    const paragraphs: RawWordParagraph[] = [
      { index: 1, text: "[1] Example bibliography item.", styleBuiltIn: "Bibliography", fields: [] }
    ];

    const report = buildCitationMapReport(paragraphs);
    expect(report.anomalies.some((anomaly) => anomaly.type === "suspected_plain_text_citation")).toBe(false);
    expect(report.anomalies.map((anomaly) => anomaly.type)).toEqual(expect.arrayContaining([
      "bibliography_entry_not_cited",
      "incomplete_bibliography_metadata"
    ]));
    expect(report.references[0]).toMatchObject({ usageStatus: "bibliography_only", occurrenceCount: 0 });
  });

  it("does not treat a Zotero bibliography field as a citation field", () => {
    const paragraphs: RawWordParagraph[] = [
      {
        index: 1,
        text: "[1] Example bibliography item.",
        styleBuiltIn: "Bibliography",
        fields: [
          {
            type: "Addin",
            result: "[1] Example bibliography item.",
            code: "ADDIN ZOTERO_BIBL {\"uncited\":[]}"
          }
        ]
      }
    ];

    const report = buildCitationMapReport(paragraphs);
    expect(report.references).toHaveLength(1);
    expect(report.references[0].usageStatus).toBe("bibliography_only");
    expect(report.anomalies.some((anomaly) => anomaly.type === "suspected_plain_text_citation")).toBe(false);
    expect(report.anomalies.map((anomaly) => anomaly.type)).toEqual(expect.arrayContaining([
      "bibliography_entry_not_cited",
      "incomplete_bibliography_metadata"
    ]));
  });
});
