import { describe, expect, it } from "vitest";
import { referenceSource } from "./referenceSource";

function source(itemType: string, identifiers: Record<string, unknown>): string {
  return referenceSource({
    itemType,
    identifiers: { zoteroItemKeys: [], ...identifiers }
  });
}

describe("referenceSource", () => {
  it("uses DOI then URL for articles", () => {
    expect(source("article-journal", { doi: "https://doi.org/10.1000/ABC", url: "https://paper.test" }))
      .toBe("DOI: 10.1000/ABC");
    expect(source("journalArticle", { url: "https://paper.test" })).toBe("https://paper.test");
  });

  it("uses ISBN for books and arXiv for preprints", () => {
    expect(source("book", { isbn: "978-7-0000-0000-1", doi: "10.1000/book" }))
      .toBe("ISBN: 978-7-0000-0000-1");
    expect(source("preprint", { arxivId: "2401.12345", url: "https://arxiv.org/abs/2401.12345" }))
      .toBe("arXiv: 2401.12345");
  });

  it("uses URL for web-like items and falls back to Zotero Key", () => {
    expect(source("report", { url: "https://example.test/report", doi: "10.1000/report" }))
      .toBe("https://example.test/report");
    expect(referenceSource({
      itemType: "document",
      identifiers: { zoteroItemKeys: ["ABCD1234"] }
    })).toBe("Zotero Key: ABCD1234");
  });
});
