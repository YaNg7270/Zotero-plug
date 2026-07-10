import type { CitationOccurrence, RawWordParagraph, WordComStatus, WordScanMeta } from "../types";
import { buildCitationMapReport } from "../citation/buildReport";
import { parseWordOpenXml } from "../word/parseWordOpenXml";

let portableScanCache:
  | {
      documentKey?: string;
      contentHash: string;
      report: ReturnType<typeof buildCitationMapReport>;
    }
  | undefined;

export async function scanCurrentWordDocument() {
  const payload = await postJson<WordScanResponse>("/api/word/scan");

  if (!payload.ok) {
    throw new Error(localizeBridgeMessage(payload.message, "无法扫描当前 Word 文档。"));
  }

  if (payload.paragraphs) {
    return {
      ...buildCitationMapReport(payload.paragraphs, payload.documentTitle ?? payload.documentName),
      scanMeta: payload.scanMeta
    };
  }

  if (!payload.documentXml || !payload.contentHash) {
    throw new Error("Word 扫描结果中缺少正文数据。");
  }

  if (
    portableScanCache?.contentHash === payload.contentHash &&
    portableScanCache.documentKey === payload.documentKey
  ) {
    return {
      ...portableScanCache.report,
      scanMeta: withPortableScanMeta(payload.scanMeta, 0, true)
    };
  }

  const parseStartedAt = performance.now();
  const paragraphs = parseWordOpenXml(payload.documentXml);
  const parseMs = Math.round(performance.now() - parseStartedAt);
  const report = buildCitationMapReport(paragraphs, payload.documentTitle ?? payload.documentName);
  portableScanCache = {
    documentKey: payload.documentKey,
    contentHash: payload.contentHash,
    report
  };

  return {
    ...report,
    scanMeta: withPortableScanMeta(payload.scanMeta, parseMs, false)
  };
}

export async function getWordStatus(): Promise<WordComStatus> {
  const payload = await getJson<WordComStatus>("/api/word/status");
  return payload;
}

export async function navigateToWordLocation(occurrence: CitationOccurrence): Promise<void> {
  if (!occurrence.locatorId) {
    throw new Error("该引用位置没有可用的 Word 定位信息。");
  }

  const payload = await postJson<WordNavigateResponse>("/api/word/navigate", {
    locatorId: occurrence.locatorId,
    paragraphIndex: occurrence.paragraphIndex,
    fieldCodeHash: occurrence.fieldCodeHash,
    formattedCitation: occurrence.formattedCitation
  });

  if (!payload.ok) {
    throw new Error(localizeBridgeMessage(payload.message, "无法在 Word 中定位。"));
  }
}

async function getJson<T>(url: string): Promise<T> {
  const response = await fetch(url);
  return parseResponse<T>(response);
}

async function postJson<T>(url: string, body?: unknown): Promise<T> {
  const response = await fetch(url, {
    method: "POST",
    headers: {
      "Content-Type": "application/json"
    },
    body: body === undefined ? "{}" : JSON.stringify(body)
  });
  return parseResponse<T>(response);
}

async function parseResponse<T>(response: Response): Promise<T> {
  const payload = (await response.json()) as T & { message?: string };
  if (!response.ok) {
    throw new Error(localizeBridgeMessage(payload.message, `请求失败，HTTP 状态码：${response.status}。`));
  }
  return payload;
}

function localizeBridgeMessage(message: string | undefined, fallback: string): string {
  if (!message) {
    return fallback;
  }

  if (message === "Word is not running." || message.startsWith("Word is not running.")) {
    return "Word 未运行。请打开 Word 文档后重试。";
  }

  if (message === "Word is running, but no document is open.") {
    return "Word 已运行，但没有打开的文档。";
  }

  if (message.startsWith("The saved Word location is no longer valid.")) {
    return "保存的 Word 位置已经失效。请重新扫描后再试。";
  }

  if (message.startsWith("Word COM action timed out")) {
    return "Word 扫描超时。请关闭自动刷新，确认 Word 可以正常操作后重新扫描。";
  }

  return message;
}

interface WordScanResponse {
  ok: boolean;
  documentName?: string;
  documentTitle?: string;
  documentKey?: string;
  documentXml?: string;
  contentHash?: string;
  paragraphs?: RawWordParagraph[];
  scanMeta?: WordScanMeta;
  message?: string;
}

interface WordNavigateResponse {
  ok: boolean;
  message?: string;
}

function withPortableScanMeta(
  scanMeta: WordScanMeta | undefined,
  parseMs: number,
  cached: boolean
): WordScanMeta {
  const base = scanMeta ?? {
    mode: "word_open_xml" as const,
    cached: false,
    snapshotMs: 0,
    parseMs: 0,
    totalMs: 0
  };

  return {
    ...base,
    cached,
    parseMs,
    totalMs: base.totalMs + parseMs
  };
}
