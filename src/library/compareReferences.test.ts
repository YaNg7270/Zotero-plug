import { describe, expect, it } from "vitest";
import type {
  CitationEntry,
  LibraryReference,
  ReferenceIdentifiers,
  ZoteroCollectionSummary
} from "../types";
import {
  compareReferenceSets,
  normalizeDoi,
  normalizeTitle,
  normalizeUrl
} from "./compareReferences";

const collection: ZoteroCollectionSummary = {
  key: "COLLECT1",
  name: "标准参考文库",
  level: 0,
  path: "标准参考文库"
};

function identifiers(overrides: Partial<ReferenceIdentifiers> = {}): ReferenceIdentifiers {
  return { zoteroItemKeys: [], ...overrides };
}

function wordReference(overrides: Partial<CitationEntry> = {}): CitationEntry {
  return {
    entryId: "word-1",
    zoteroUris: [],
    title: "A Study of Reference Matching",
    authors: ["Jane Doe"],
    year: "2024",
    identifiers: identifiers(),
    citationNumbers: ["1"],
    occurrenceCount: 1,
    occurrences: [],
    sources: ["zotero"],
    usageStatus: "cited",
    ...overrides
  };
}

function libraryReference(overrides: Partial<LibraryReference> = {}): LibraryReference {
  return {
    key: "LIBRARY1",
    itemType: "journalArticle",
    title: "A Study of Reference Matching",
    authors: ["Jane Doe"],
    year: "2024",
    identifiers: identifiers({ zoteroItemKeys: ["LIBRARY1"] }),
    collectionKeys: ["COLLECT1"],
    collectionPaths: ["标准参考文库"],
    ...overrides
  };
}

describe("reference normalization", () => {
  it("normalizes DOI, URL and title values", () => {
    expect(normalizeDoi("HTTPS://doi.org/10.1000/ABC.1")).toBe("10.1000/abc.1");
    expect(normalizeUrl("https://www.example.com/paper/?utm_source=test")).toBe("example.com/paper");
    expect(normalizeTitle("  A Study: Of Référence Matching! ")).toBe("a study of reference matching");
  });
});

describe("library comparison", () => {
  it("excludes bibliography-only entries from Word citation statistics", () => {
    const report = compareReferenceSets(
      [
        wordReference(),
        wordReference({
          entryId: "word-2",
          title: "Only in bibliography",
          citationNumbers: ["2"],
          occurrenceCount: 0,
          usageStatus: "bibliography_only"
        })
      ],
      [libraryReference()],
      collection
    );

    expect(report.stats.wordReferences).toBe(1);
    expect(report.stats.matched).toBe(1);
  });

  it("matches different Zotero keys by DOI", () => {
    const report = compareReferenceSets(
      [wordReference({ identifiers: identifiers({ doi: "https://doi.org/10.1000/ABC" }) })],
      [libraryReference({ key: "OTHERKEY", identifiers: identifiers({ doi: "10.1000/abc" }) })],
      collection
    );

    expect(report.matched[0].matchMethod).toBe("doi");
    expect(report.stats.missingFromLibrary).toBe(0);
  });

  it("matches exact metadata when identifiers are absent", () => {
    const report = compareReferenceSets([wordReference()], [libraryReference()], collection);
    expect(report.matched[0].matchMethod).toBe("exact_metadata");
  });

  it("puts fuzzy titles into review without counting them as missing or unused", () => {
    const report = compareReferenceSets(
      [wordReference({ title: "A Study of Reference Matchng" })],
      [libraryReference()],
      collection
    );

    expect(report.reviewCandidates).toHaveLength(1);
    expect(report.missingFromLibrary).toHaveLength(0);
    expect(report.unusedInWord).toHaveLength(0);
  });

  it("separates missing Word references and unused library references", () => {
    const report = compareReferenceSets(
      [wordReference({ title: "Completely Different Paper", authors: ["Other Author"] })],
      [libraryReference()],
      collection
    );

    expect(report.missingFromLibrary).toHaveLength(1);
    expect(report.unusedInWord).toHaveLength(1);
  });

  it("groups duplicate library items and matches their canonical work once", () => {
    const report = compareReferenceSets(
      [wordReference({ identifiers: identifiers({ doi: "10.1000/duplicate" }) })],
      [
        libraryReference({ key: "AAAA1111", identifiers: identifiers({ doi: "10.1000/duplicate" }) }),
        libraryReference({ key: "BBBB2222", identifiers: identifiers({ doi: "10.1000/DUPLICATE" }) })
      ],
      collection
    );

    expect(report.duplicateGroups).toHaveLength(1);
    expect(report.duplicateGroups[0].references).toHaveLength(2);
    expect(report.matched).toHaveLength(1);
    expect(report.unusedInWord).toHaveLength(0);
  });
});
