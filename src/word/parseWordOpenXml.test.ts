import { describe, expect, it } from "vitest";
import { buildCitationMapReport } from "../citation/buildReport";
import { parseWordOpenXml } from "./parseWordOpenXml";

const citationJson = JSON.stringify({
  citationID: "test-citation",
  citationItems: [
    {
      id: "AAA",
      uris: ["http://zotero.org/users/local/items/AAA"],
      itemData: { title: "第一篇文献", author: [{ literal: "作者甲" }], issued: { "date-parts": [[2022]] } }
    },
    {
      id: "BBB",
      uris: ["http://zotero.org/users/local/items/BBB"],
      itemData: { title: "第二篇文献", author: [{ literal: "作者乙" }], issued: { "date-parts": [[2023]] } }
    },
    {
      id: "CCC",
      uris: ["http://zotero.org/users/local/items/CCC"],
      itemData: { title: "第三篇文献", author: [{ literal: "作者丙" }], issued: { "date-parts": [[2024]] } }
    }
  ]
});

function flatOpc(body: string): string {
  return `<?xml version="1.0" encoding="utf-8"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <pkg:part pkg:name="/word/styles.xml">
    <pkg:xmlData>
      <w:styles>
        <w:style w:type="paragraph" w:styleId="HeadingOne">
          <w:name w:val="标题 1"/>
        </w:style>
      </w:styles>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml">
    <pkg:xmlData>
      <w:document>
        <w:body>${body}</w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
}

describe("Word Open XML parsing", () => {
  it("extracts headings, visible text and split Zotero fields", () => {
    const paragraphs = parseWordOpenXml(
      flatOpc(`
        <w:p>
          <w:pPr><w:pStyle w:val="HeadingOne"/></w:pPr>
          <w:r><w:t>研究背景</w:t></w:r>
        </w:p>
        <w:p>
          <w:r><w:t>相关研究见</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM </w:instrText></w:r>
          <w:r><w:instrText xml:space="preserve">CSL_CITATION ${citationJson}</w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>[3-5]</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
          <w:r><w:t>。</w:t></w:r>
        </w:p>
      `)
    );

    expect(paragraphs).toHaveLength(2);
    expect(paragraphs[0]).toMatchObject({ index: 1, text: "研究背景", styleBuiltIn: "标题 1" });
    expect(paragraphs[1].text).toBe("相关研究见[3-5]。");
    expect(paragraphs[1].fields[0]).toMatchObject({
      result: "[3-5]",
      type: "Addin",
      locatorId: "zotero:1:2:test-citation"
    });

    const report = buildCitationMapReport(paragraphs, "测试文档");
    expect(report.references.map((entry) => entry.citationNumbers[0])).toEqual(["3", "4", "5"]);
    expect(report.references[0].occurrences[0].sectionTitle).toBe("研究背景");
  });

  it("keeps incomplete Zotero fields for damaged-field reporting", () => {
    const paragraphs = parseWordOpenXml(
      flatOpc(`
        <w:p>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText> ADDIN ZOTERO_ITEM CSL_CITATION {</w:instrText></w:r>
        </w:p>
      `)
    );

    const report = buildCitationMapReport(paragraphs);
    expect(report.anomalies[0].type).toBe("damaged_zotero_field");
  });

  it("reads simple fields without exposing their instructions as paragraph text", () => {
    const paragraphs = parseWordOpenXml(
      flatOpc(`
        <w:p>
          <w:r><w:t>日期：</w:t></w:r>
          <w:fldSimple w:instr="DATE">
            <w:r><w:t>2026-07-09</w:t></w:r>
          </w:fldSimple>
        </w:p>
      `)
    );

    expect(paragraphs[0].text).toBe("日期：2026-07-09");
    expect(paragraphs[0].fields[0]).toMatchObject({ code: "DATE", result: "2026-07-09" });
  });

  it("preserves Word paragraph numbering across table row markers", () => {
    const paragraphs = parseWordOpenXml(
      flatOpc(`
        <w:tbl>
          <w:tr>
            <w:tc><w:p><w:r><w:t>表头</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>数据</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
        <w:p><w:r><w:t>表后正文</w:t></w:r></w:p>
      `)
    );

    expect(paragraphs.map((paragraph) => paragraph.text)).toEqual(["表头", "", "数据", "", "表后正文"]);
    expect(paragraphs[4].index).toBe(5);
  });

  it("parses a nine-chapter document fixture within the performance budget", () => {
    const chapterXml = Array.from({ length: 9 }, (_, chapterIndex) => {
      const paragraphs = Array.from({ length: 100 }, (_, paragraphIndex) => {
        if (paragraphIndex % 5 !== 0) {
          return `<w:p><w:r><w:t>第 ${chapterIndex + 1} 章正文第 ${paragraphIndex + 1} 段。</w:t></w:r></w:p>`;
        }

        return `<w:p>
          <w:r><w:t>带引用的正文</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText> ADDIN ZOTERO_ITEM CSL_CITATION ${citationJson}</w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>[3-5]</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>`;
      }).join("");

      return `<w:p><w:pPr><w:pStyle w:val="HeadingOne"/></w:pPr><w:r><w:t>第 ${chapterIndex + 1} 章</w:t></w:r></w:p>${paragraphs}`;
    }).join("");

    const startedAt = Date.now();
    const paragraphs = parseWordOpenXml(flatOpc(chapterXml));
    const elapsedMs = Date.now() - startedAt;

    expect(paragraphs).toHaveLength(909);
    expect(paragraphs.flatMap((paragraph) => paragraph.fields)).toHaveLength(180);
    expect(elapsedMs).toBeLessThan(5000);
  });
});
