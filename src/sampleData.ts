import { buildCitationMapReport } from "./citation/buildReport";
import type { RawWordParagraph } from "./types";

const sampleZoteroField = (result: string, ids: Array<{ id: string; title: string; year: number }>) => ({
  type: "Addin",
  result,
  code: `ADDIN ZOTERO_ITEM CSL_CITATION ${JSON.stringify({
    citationID: "sample",
    citationItems: ids.map((item) => ({
      id: item.id,
      uris: [`http://zotero.org/users/local/items/${item.id}`],
      itemData: {
        id: item.id,
        title: item.title,
        author: [{ literal: "示例作者" }],
        issued: { "date-parts": [[item.year]] }
      }
    }))
  })}`
});

export function createSampleReport() {
  const paragraphs: RawWordParagraph[] = [
    { index: 1, text: "引言", styleBuiltIn: "标题 1", fields: [] },
    {
      index: 2,
      text: "本研究建立在既有的引用分析工作基础之上 [1]。",
      fields: [sampleZoteroField("[1]", [{ id: "AAA111", title: "引用分析基础", year: 2020 }])]
    },
    {
      index: 3,
      text: "研究方法同时参考了文档结构与字段处理的相关研究 [2-4]。",
      fields: [
        sampleZoteroField("[2-4]", [
          { id: "BBB222", title: "文档结构挖掘", year: 2021 },
          { id: "CCC333", title: "Word 字段处理", year: 2022 },
          { id: "DDD444", title: "文献引用工作流", year: 2023 }
        ])
      ]
    },
    { index: 4, text: "这里出现了一处可能已经转为纯文本的引用 [9]。", fields: [] }
  ];

  return buildCitationMapReport(paragraphs, "示例文档");
}
