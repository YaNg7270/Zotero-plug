import { afterEach, describe, expect, it, vi } from "vitest";

const citationJson = JSON.stringify({
  citationID: "portable-citation",
  citationItems: [
    {
      id: "PORTABLE1",
      uris: ["http://zotero.org/users/local/items/PORTABLE1"],
      itemData: {
        title: "便携版测试文献",
        author: [{ literal: "测试作者" }],
        issued: { "date-parts": [[2026]] }
      }
    }
  ]
});

const documentXml = `<?xml version="1.0" encoding="utf-8"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <pkg:part pkg:name="/word/document.xml">
    <pkg:xmlData>
      <w:document><w:body><w:p>
        <w:r><w:t>原生宿主扫描</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> ADDIN ZOTERO_ITEM CSL_CITATION ${citationJson}</w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>[8]</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p></w:body></w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;

describe("native Word scan response", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.resetModules();
  });

  it("parses embedded Word XML and reuses the report for an unchanged content hash", async () => {
    const payload = {
      ok: true,
      documentName: "portable.docx",
      documentKey: "D:/portable.docx",
      documentXml,
      contentHash: "same-hash",
      scanMeta: {
        mode: "word_open_xml",
        cached: false,
        snapshotMs: 12,
        parseMs: 0,
        totalMs: 12
      }
    };
    vi.stubGlobal(
      "fetch",
      vi.fn().mockImplementation(() =>
        Promise.resolve(
          new Response(JSON.stringify(payload), {
            status: 200,
            headers: { "Content-Type": "application/json" }
          })
        )
      )
    );

    const { scanCurrentWordDocument } = await import("./scanWordDocument");
    const first = await scanCurrentWordDocument();
    const second = await scanCurrentWordDocument();

    expect(first.references[0]).toMatchObject({
      title: "便携版测试文献",
      citationNumbers: ["8"]
    });
    expect(first.references[0].occurrences[0].locatorId).toBe(
      "zotero:1:1:portable-citation"
    );
    expect(first.scanMeta?.cached).toBe(false);
    expect(second.scanMeta).toMatchObject({ cached: true, parseMs: 0 });
  });
});
