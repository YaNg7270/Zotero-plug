import { describe, expect, it } from "vitest";
import {
  buildCollectionTree,
  collectDescendantCollectionKeys,
  mapZoteroItems
} from "./zoteroData";

describe("Zotero collection mapping", () => {
  const collections = buildCollectionTree([
    { key: "ROOT0001", data: { key: "ROOT0001", name: "项目", parentCollection: false } },
    { key: "CHILD001", data: { key: "CHILD001", name: "第一章", parentCollection: "ROOT0001" } },
    { key: "GRAND001", data: { key: "GRAND001", name: "方法", parentCollection: "CHILD001" } }
  ]);

  it("builds collection levels and paths", () => {
    expect(collections.find((collection) => collection.key === "GRAND001")).toMatchObject({
      level: 2,
      path: "项目 / 第一章 / 方法"
    });
  });

  it("collects descendants recursively", () => {
    expect(collectDescendantCollectionKeys("ROOT0001", collections).sort()).toEqual([
      "CHILD001",
      "GRAND001",
      "ROOT0001"
    ]);
  });

  it("filters child items and maps bibliographic metadata", () => {
    const items = mapZoteroItems(
      [
        {
          key: "PAPER001",
          meta: { parsedDate: "2024-03-01" },
          data: {
            key: "PAPER001",
            itemType: "journalArticle",
            title: "Reference Matching",
            DOI: "10.1000/test",
            extra: "PMID: 123456",
            collections: ["GRAND001"],
            creators: [{ firstName: "Jane", lastName: "Doe", creatorType: "author" }]
          }
        },
        {
          key: "ATTACH01",
          data: { key: "ATTACH01", itemType: "attachment", title: "PDF", collections: [] }
        },
        {
          key: "PAPER001",
          data: { key: "PAPER001", itemType: "journalArticle", title: "Duplicate response row" }
        }
      ],
      collections
    );

    expect(items).toHaveLength(1);
    expect(items[0]).toMatchObject({
      key: "PAPER001",
      year: "2024",
      authors: ["Jane Doe"],
      collectionPaths: ["项目 / 第一章 / 方法"]
    });
    expect(items[0].identifiers).toMatchObject({ doi: "10.1000/test", pmid: "123456" });
  });
});
