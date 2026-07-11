import type {
  CitationAnomaly,
  CitationEntry,
  CitationSection,
  HeadingCandidate,
  HeadingDetectionMethod,
  RawWordParagraph
} from "../types";

export const DOCUMENT_START_TITLE = "文档开头";

interface DetectedHeading {
  paragraphIndex: number;
  title: string;
  level: number;
  detectionMethod: HeadingDetectionMethod;
  isBibliography: boolean;
}

export interface DocumentStructure {
  sections: CitationSection[];
  headingCandidates: HeadingCandidate[];
  sectionByParagraph: Map<number, CitationSection>;
}

export function buildDocumentStructure(paragraphs: RawWordParagraph[]): DocumentStructure {
  const headings: DetectedHeading[] = [];
  const headingCandidates: HeadingCandidate[] = [];

  for (const paragraph of paragraphs) {
    const result = detectHeading(paragraph);
    if (result.heading) {
      headings.push(result.heading);
    } else if (result.candidate) {
      headingCandidates.push(result.candidate);
    }
  }

  if (headings.length === 0 || headings[0].paragraphIndex > 1) {
    headings.unshift({
      paragraphIndex: 1,
      title: DOCUMENT_START_TITLE,
      level: 1,
      detectionMethod: "document_start",
      isBibliography: false
    });
  }

  const sections: CitationSection[] = [];
  const stack: CitationSection[] = [];
  const finalParagraphIndex = paragraphs[paragraphs.length - 1]?.index ?? 1;
  headings.forEach((heading, index) => {
    while (stack.length > 0 && stack[stack.length - 1].level >= heading.level) {
      stack.pop();
    }
    const parent = stack[stack.length - 1];
    const nextPeer = headings.slice(index + 1).find((item) => item.level <= heading.level);
    const section: CitationSection = {
      sectionId: `section:${heading.paragraphIndex}`,
      title: heading.title,
      level: heading.level,
      parentId: parent?.sectionId,
      path: [...(parent?.path ?? []), heading.title],
      firstParagraphIndex: heading.paragraphIndex,
      lastParagraphIndex: (nextPeer?.paragraphIndex ?? finalParagraphIndex + 1) - 1,
      detectionMethod: heading.detectionMethod,
      referenceCount: 0,
      occurrenceCount: 0,
      anomalyCount: 0,
      isBibliography: heading.isBibliography
    };
    sections.push(section);
    stack.push(section);
  });

  const sectionByParagraph = new Map<number, CitationSection>();
  for (const paragraph of paragraphs) {
    const section = [...sections]
      .reverse()
      .find((item) => paragraph.index >= item.firstParagraphIndex && paragraph.index <= item.lastParagraphIndex);
    if (section) {
      sectionByParagraph.set(paragraph.index, section);
    }
  }

  return { sections, headingCandidates, sectionByParagraph };
}

export function populateSectionStatistics(
  sections: CitationSection[],
  references: CitationEntry[],
  anomalies: CitationAnomaly[]
): void {
  for (const section of sections) {
    const inSection = (paragraphIndex: number) =>
      paragraphIndex >= section.firstParagraphIndex && paragraphIndex <= section.lastParagraphIndex;
    const sectionReferences = references.filter((entry) => entry.occurrences.some((occurrence) => inSection(occurrence.paragraphIndex)));
    section.referenceCount = sectionReferences.length;
    section.occurrenceCount = sectionReferences.reduce(
      (sum, entry) => sum + entry.occurrences.filter((occurrence) => inSection(occurrence.paragraphIndex)).length,
      0
    );
    section.anomalyCount = anomalies.filter((anomaly) => inSection(anomaly.paragraphIndex)).length;
  }
}

function detectHeading(paragraph: RawWordParagraph): { heading?: DetectedHeading; candidate?: HeadingCandidate } {
  const title = paragraph.text.replace(/\s+/g, " ").trim();
  if (!title || paragraph.container === "table") {
    return {};
  }

  const styleLevel = headingStyleLevel(paragraph.styleBuiltIn);
  if (styleLevel) {
    return { heading: createHeading(paragraph.index, title, styleLevel, "word_heading_style") };
  }
  if (paragraph.outlineLevel && paragraph.outlineLevel >= 1 && paragraph.outlineLevel <= 9) {
    return { heading: createHeading(paragraph.index, title, paragraph.outlineLevel, "outline_level") };
  }
  if (/^(参考文献|References|Bibliography|书目)$/i.test(title)) {
    return { heading: createHeading(paragraph.index, title, 1, "numbered_title", true) };
  }
  if (/^(第[一二三四五六七八九十百零〇0-9]+章|Chapter\s+[0-9IVXLC]+)/i.test(title)) {
    return { heading: createHeading(paragraph.index, title, 1, "numbered_title") };
  }

  const decimal = title.match(/^(\d+(?:\.\d+){1,8})(?:\s+|[、.．])(?!\d)/);
  if (decimal && !looksLikeNonHeading(title)) {
    return {
      heading: createHeading(paragraph.index, title, decimal[1].split(".").length, "numbered_title")
    };
  }

  const chinesePrimary = title.match(/^([一二三四五六七八九十百]+)、\s*/);
  if (chinesePrimary && isShortHeading(title)) {
    return { heading: createHeading(paragraph.index, title, 1, "numbered_title") };
  }
  const chineseSecondary = title.match(/^[（(]([一二三四五六七八九十百]+)[）)]\s*/);
  if (chineseSecondary && isShortHeading(title)) {
    return { heading: createHeading(paragraph.index, title, 2, "numbered_title") };
  }

  const weakNumbered = /^(\d+)[、.)）]\s*\S+/.test(title);
  const formattingSignals = Number((paragraph.boldRatio ?? 0) >= 0.8) + Number((paragraph.fontSize ?? 0) >= 14) + Number(paragraph.alignment === "center");
  if (isShortHeading(title) && (weakNumbered || formattingSignals >= 2) && !looksLikeNonHeading(title)) {
    return {
      candidate: {
        paragraphIndex: paragraph.index,
        title,
        suggestedLevel: weakNumbered ? 3 : 1,
        reason: weakNumbered ? "编号形式可能是标题，也可能是普通列表" : "格式接近标题，但缺少明确的标题样式或层级编号",
        confidence: "possible"
      }
    };
  }
  return {};
}

function createHeading(
  paragraphIndex: number,
  title: string,
  level: number,
  detectionMethod: HeadingDetectionMethod,
  isBibliography = false
): DetectedHeading {
  return { paragraphIndex, title, level: Math.min(9, Math.max(1, level)), detectionMethod, isBibliography };
}

function headingStyleLevel(style?: string): number | undefined {
  if (!style) return undefined;
  const normalized = style.replace(/\s+/g, "");
  const match = normalized.match(/^(?:Heading|标题)([1-9])$/i);
  return match ? Number(match[1]) : undefined;
}

function isShortHeading(title: string): boolean {
  return title.length <= 80 && !/[。！？；;]$/.test(title);
}

function looksLikeNonHeading(title: string): boolean {
  return (
    title.length > 100 ||
    /^(图|表|Figure|Table|公式|式)\s*\d/i.test(title) ||
    /^\d{4}(?:年|[-/.])/.test(title) ||
    /^\d+(?:\.\d+)?\s*(?:%|mg|g|kg|ng|μg|h|min|s|mL|L)\b/i.test(title) ||
    /[。！？；;]$/.test(title)
  );
}
