import { describe, expect, it } from "vitest";
import type { RawWordParagraph } from "../types";
import { buildCitationMapReport } from "./buildReport";
import { buildDocumentStructure } from "./documentStructure";

const paragraph = (index: number, text: string, extra: Partial<RawWordParagraph> = {}): RawWordParagraph => ({
  index,
  text,
  fields: [],
  ...extra
});

describe("document structure detection", () => {
  it("builds hierarchy from manually typed chapter numbers", () => {
    const structure = buildDocumentStructure([
      paragraph(1, "第7章 6PPD-Q污染的治理措施"),
      paragraph(2, "7.1 源头替代与轮胎材料安全评价"),
      paragraph(3, "正文。"),
      paragraph(4, "7.1.1 材料筛选"),
      paragraph(5, "正文。"),
      paragraph(6, "7.2 道路颗粒物控制"),
      paragraph(7, "参考文献", { boldRatio: 1, fontSize: 12 })
    ]);

    expect(structure.sections.map((section) => [section.title, section.level])).toEqual([
      ["第7章 6PPD-Q污染的治理措施", 1],
      ["7.1 源头替代与轮胎材料安全评价", 2],
      ["7.1.1 材料筛选", 3],
      ["7.2 道路颗粒物控制", 2],
      ["参考文献", 1]
    ]);
    expect(structure.sections[0].lastParagraphIndex).toBe(6);
    expect(structure.sections[2].path).toEqual([
      "第7章 6PPD-Q污染的治理措施",
      "7.1 源头替代与轮胎材料安全评价",
      "7.1.1 材料筛选"
    ]);
    expect(structure.sections[4].isBibliography).toBe(true);
  });

  it("uses Word styles and outline levels before text heuristics", () => {
    const structure = buildDocumentStructure([
      paragraph(1, "研究背景", { styleBuiltIn: "标题 1" }),
      paragraph(2, "没有编号的小节", { outlineLevel: 2 }),
      paragraph(3, "正文。")
    ]);

    expect(structure.sections[0].detectionMethod).toBe("word_heading_style");
    expect(structure.sections[1]).toMatchObject({ level: 2, detectionMethod: "outline_level" });
  });

  it("keeps weak list-like headings as candidates and rejects common numeric content", () => {
    const structure = buildDocumentStructure([
      paragraph(1, "正文开始。"),
      paragraph(2, "1、可能是标题"),
      paragraph(3, "2024年研究数据。"),
      paragraph(4, "图 7.1 研究框架"),
      paragraph(5, "3 ng/L")
    ]);

    expect(structure.sections[0].title).toBe("文档开头");
    expect(structure.headingCandidates.map((candidate) => candidate.paragraphIndex)).toEqual([2]);
  });

  it("aggregates chapter statistics while assigning occurrences to the deepest section", () => {
    const report = buildCitationMapReport([
      paragraph(1, "第1章 引言"),
      paragraph(2, "1.1 背景"),
      paragraph(3, "正文 [1]。"),
      paragraph(4, "参考文献"),
      paragraph(5, "[1] 作者. 测试文献. 2024.")
    ]);

    expect(report.references[0].occurrences[0].sectionTitle).toBe("1.1 背景");
    expect(report.sections[0]).toMatchObject({ referenceCount: 1, occurrenceCount: 1 });
    expect(report.sections[1]).toMatchObject({ referenceCount: 1, occurrenceCount: 1 });
  });
});
