import {
  AlertTriangle,
  BookOpenText,
  Download,
  FileSearch,
  Library,
  LocateFixed,
  Map as MapIcon,
  RefreshCw,
  Search
} from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { exportReport, type ExportFormat } from "../export/exporters";
import { getWordStatus, navigateToWordLocation, scanCurrentWordDocument } from "../office/scanWordDocument";
import { createSampleReport } from "../sampleData";
import { LibraryCompareView } from "./LibraryCompareView";
import type {
  CitationAnomaly,
  CitationAnomalyType,
  CitationEntry,
  CitationMapReport,
  CitationOccurrence,
  WordComStatus
} from "../types";

const UNASSIGNED_ANOMALIES_ID = "__unassigned_anomalies__";

const anomalyTypeLabels: Record<CitationAnomalyType, string> = {
  damaged_zotero_field: "Zotero 字段损坏",
  suspected_plain_text_citation: "疑似纯文本引用",
  unmatched_zotero_item: "无法匹配 Zotero 条目",
  citation_number_mismatch: "引用编号不匹配"
};

const exportLabels: Record<ExportFormat, string> = {
  markdown: "Markdown",
  excel: "Excel",
  html: "HTML",
  word: "Word"
};

export function App() {
  const [activeView, setActiveView] = useState<"map" | "library">("map");
  const [report, setReport] = useState<CitationMapReport | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [query, setQuery] = useState("");
  const [sectionFilter, setSectionFilter] = useState("all");
  const [showAnomaliesOnly, setShowAnomaliesOnly] = useState(false);
  const [status, setStatus] = useState("请先打开 Word 文档，然后扫描当前文档。");
  const [isScanning, setIsScanning] = useState(false);
  const [autoRefresh, setAutoRefresh] = useState(false);
  const [wordStatus, setWordStatus] = useState<WordComStatus | null>(null);
  const scanInFlightRef = useRef<Promise<void> | null>(null);

  const sections = report?.sections.map((section) => section.title) ?? [];
  const unassignedAnomalies = report?.anomalies.filter((anomaly) => !anomaly.entryIds?.length) ?? [];
  const filteredReferences = useMemo(() => {
    if (!report) {
      return [];
    }

    return report.references.filter((entry) => {
      const matchesTitle = entry.title.toLowerCase().includes(query.trim().toLowerCase());
      const matchesSection =
        sectionFilter === "all" || entry.occurrences.some((occurrence) => occurrence.sectionTitle === sectionFilter);
      const matchesAnomaly =
        !showAnomaliesOnly ||
        report.anomalies.some((anomaly) => anomaly.entryIds?.includes(entry.entryId));

      return matchesTitle && matchesSection && matchesAnomaly;
    });
  }, [query, report, sectionFilter, showAnomaliesOnly]);

  const isUnassignedSelected = selectedId === UNASSIGNED_ANOMALIES_ID && unassignedAnomalies.length > 0;
  const selectedReference = isUnassignedSelected
    ? undefined
    : filteredReferences.find((entry) => entry.entryId === selectedId) ?? filteredReferences[0];

  const refreshWordStatus = useCallback(async () => {
    try {
      const nextStatus = await getWordStatus();
      setWordStatus(nextStatus);
    } catch (error) {
      setWordStatus({
        ok: false,
        wordRunning: false,
        hasDocument: false,
        message: error instanceof Error ? error.message : "无法连接本地 Word 服务。"
      });
    }
  }, []);

  const scanDocument = useCallback(
    (silent = false) => {
      if (scanInFlightRef.current) {
        return scanInFlightRef.current;
      }

      const task = (async () => {
        setIsScanning(true);
        if (!silent) {
          setStatus("正在扫描当前 Word 文档...");
        }

        try {
          const scannedReport = await scanCurrentWordDocument();
          setReport(scannedReport);
          setSelectedId((currentId) => {
            const hasUnassigned = scannedReport.anomalies.some((anomaly) => !anomaly.entryIds?.length);
            if (currentId === UNASSIGNED_ANOMALIES_ID && hasUnassigned) {
              return currentId;
            }
            return currentId && scannedReport.references.some((entry) => entry.entryId === currentId)
              ? currentId
              : scannedReport.references[0]?.entryId ?? (hasUnassigned ? UNASSIGNED_ANOMALIES_ID : null);
          });

          const scanMeta = scannedReport.scanMeta;
          if (scanMeta?.cached) {
            setStatus(`文档没有变化，已使用缓存结果（${formatDuration(scanMeta.totalMs)}）。`);
          } else {
            const modeNotice = scanMeta?.mode === "legacy_com" ? "，当前使用兼容扫描模式" : "";
            const durationNotice = scanMeta ? `，用时 ${formatDuration(scanMeta.totalMs)}` : "";
            setStatus(
              `扫描完成：识别 ${scannedReport.references.length} 篇文献，发现 ${scannedReport.anomalies.length} 项异常${durationNotice}${modeNotice}。`
            );
          }
          void refreshWordStatus();
        } catch (error) {
          setStatus(error instanceof Error ? error.message : "无法扫描当前文档。");
        } finally {
          setIsScanning(false);
        }
      })();

      scanInFlightRef.current = task;
      void task.finally(() => {
        if (scanInFlightRef.current === task) {
          scanInFlightRef.current = null;
        }
      });
      return task;
    },
    [refreshWordStatus]
  );

  useEffect(() => {
    void refreshWordStatus();
    const intervalId = window.setInterval(() => {
      void refreshWordStatus();
    }, 5000);
    return () => window.clearInterval(intervalId);
  }, [refreshWordStatus]);

  useEffect(() => {
    document.title = wordStatus?.documentName
      ? `${wordStatus.documentName} - 引用地图`
      : "引用地图";
  }, [wordStatus?.documentName]);

  useEffect(() => {
    if (!autoRefresh) {
      return undefined;
    }

    let stopped = false;
    let timeoutId: number;

    const scheduleNextScan = () => {
      timeoutId = window.setTimeout(async () => {
        await scanDocument(true);
        if (!stopped) {
          scheduleNextScan();
        }
      }, 15000);
    };

    scheduleNextScan();
    return () => {
      stopped = true;
      window.clearTimeout(timeoutId);
    };
  }, [autoRefresh, scanDocument]);

  function loadSample() {
    const sample = createSampleReport();
    setReport(sample);
    setSelectedId(sample.references[0]?.entryId ?? null);
    setStatus("已加载示例引用地图。");
  }

  async function handleExport(format: ExportFormat) {
    if (report) {
      await exportReport(report, format);
    }
  }

  async function handleNavigate(occurrence: CitationOccurrence) {
    try {
      await navigateToWordLocation(occurrence);
      setStatus(`已在 Word 中定位到第 ${occurrence.paragraphIndex} 段。`);
    } catch (error) {
      setStatus(error instanceof Error ? error.message : "无法在 Word 中定位。");
    }
  }

  return (
    <main className={`app-shell ${activeView === "library" ? "library-mode" : "map-mode"}`}>
      <header className="topbar">
        <div className="brand-block">
          <span className="brand-mark" aria-hidden="true">
            <BookOpenText size={22} />
          </span>
          <div>
            <h1>引用地图</h1>
            <p>Word 引用 × Zotero 标准文库</p>
          </div>
        </div>
        <div className="actions">
          <label className="switch-control">
            <input
              type="checkbox"
              checked={autoRefresh}
              onChange={(event) => setAutoRefresh(event.target.checked)}
            />
            <span className="switch-track" aria-hidden="true" />
            <span>自动刷新</span>
          </label>
          <button className="secondary-action" onClick={loadSample}>
            加载示例
          </button>
          <button className="primary" onClick={() => void scanDocument()} disabled={isScanning}>
            <RefreshCw size={17} className={isScanning ? "spin" : undefined} />
            {isScanning ? "扫描中..." : "扫描文档"}
          </button>
        </div>
      </header>

      <section className="status-band" aria-live="polite">
        <WordStatusLine status={wordStatus} />
        <p className="scan-message">{status}</p>
      </section>

      <nav className="view-tabs" aria-label="功能视图">
        <button
          className={activeView === "map" ? "selected" : undefined}
          onClick={() => setActiveView("map")}
          aria-pressed={activeView === "map"}
        >
          <MapIcon size={17} />
          引用地图
        </button>
        <button
          className={activeView === "library" ? "selected" : undefined}
          onClick={() => setActiveView("library")}
          aria-pressed={activeView === "library"}
        >
          <Library size={17} />
          文库对比
        </button>
      </nav>

      {activeView === "map" ? (
        <>
          <section className="toolbar" aria-label="引用地图工具栏">
        <div className="filter-group">
          <label className="search-box">
            <Search size={17} aria-hidden="true" />
            <span className="sr-only">按文献标题搜索</span>
            <input
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              placeholder="按文献标题搜索"
            />
          </label>
          <label className="select-control">
            <span>章节</span>
            <select value={sectionFilter} onChange={(event) => setSectionFilter(event.target.value)}>
              <option value="all">全部章节</option>
              {sections.map((section) => (
                <option key={section} value={section}>
                  {section}
                </option>
              ))}
            </select>
          </label>
          <label className="checkbox-control">
            <input
              type="checkbox"
              checked={showAnomaliesOnly}
              onChange={(event) => setShowAnomaliesOnly(event.target.checked)}
            />
            仅显示异常
          </label>
        </div>

        <div className="export-group" aria-label="导出引用地图">
          <span className="group-label">导出</span>
          {(["markdown", "excel", "html", "word"] as ExportFormat[]).map((format) => (
            <button
              key={format}
              className="export-button"
              disabled={!report}
              onClick={() => void handleExport(format)}
              title={`导出 ${exportLabels[format]} 报告`}
            >
              <Download size={15} />
              {exportLabels[format]}
            </button>
          ))}
        </div>
          </section>

          {!report ? (
            <section className="empty-state">
              <span className="empty-icon">
                <FileSearch size={32} />
              </span>
              <h2>{isScanning ? "正在读取文档" : "尚未生成引用地图"}</h2>
              <p>{isScanning ? "正在整理 Zotero 字段和引用位置，请稍候。" : "打开 Word 文档后点击“扫描文档”，也可以先加载示例查看效果。"}</p>
            </section>
          ) : (
            <section className="workspace">
          <aside className="reference-list" aria-label="文献列表">
            <div className="list-heading">
              <div>
                <h2>文献列表</h2>
                <p>按引用编号排列</p>
              </div>
              <Summary report={report} />
            </div>
            <div className="reference-scroll">
              {filteredReferences.map((entry) => (
                <ReferenceButton
                  key={entry.entryId}
                  entry={entry}
                  anomalyCount={report.anomalies.filter((anomaly) => anomaly.entryIds?.includes(entry.entryId)).length}
                  selected={entry.entryId === selectedReference?.entryId}
                  onSelect={() => setSelectedId(entry.entryId)}
                />
              ))}
              {unassignedAnomalies.length > 0 && query.trim() === "" && sectionFilter === "all" ? (
                <UnassignedAnomalyButton
                  count={unassignedAnomalies.length}
                  selected={isUnassignedSelected}
                  onSelect={() => setSelectedId(UNASSIGNED_ANOMALIES_ID)}
                />
              ) : null}
              {filteredReferences.length === 0 && unassignedAnomalies.length === 0 ? <NoResults compact /> : null}
            </div>
          </aside>

          <article className="detail-pane">
            {selectedReference ? (
              <>
                <ReferenceDetail entry={selectedReference} onNavigate={handleNavigate} />
                <AnomalyPanel
                  anomalies={report.anomalies.filter((anomaly) => anomaly.entryIds?.includes(selectedReference.entryId))}
                />
              </>
            ) : isUnassignedSelected ? (
              <UnassignedAnomalyDetail anomalies={unassignedAnomalies} />
            ) : (
              <NoResults />
            )}
          </article>
            </section>
          )}
        </>
      ) : (
        <LibraryCompareView report={report} />
      )}
    </main>
  );
}

function WordStatusLine({ status }: { status: WordComStatus | null }) {
  if (!status) {
    return (
      <p className="word-status">
        <span className="status-dot checking" />
        正在检查 Word 连接
      </p>
    );
  }

  if (!status.wordRunning) {
    return (
      <p className="word-status warning" title={status.message}>
        <span className="status-dot" />
        Word 未运行
      </p>
    );
  }

  if (!status.hasDocument) {
    return (
      <p className="word-status warning" title={status.message}>
        <span className="status-dot" />
        Word 已打开，但没有活动文档
      </p>
    );
  }

  return (
    <p className="word-status connected">
      <span className="status-dot" />
      <strong>{status.documentName ?? "当前文档"}</strong>
      <span className="status-detail">
        {status.paragraphCount ?? 0} 个段落｜{status.fieldCount ?? 0} 个字段
      </span>
    </p>
  );
}

function Summary({ report }: { report: CitationMapReport }) {
  return (
    <div className="summary-strip" aria-label="扫描摘要">
      <span>
        <strong>{report.references.length}</strong> 篇
      </span>
      <span className={report.anomalies.length > 0 ? "has-anomalies" : undefined}>
        <strong>{report.anomalies.length}</strong> 项异常
      </span>
    </div>
  );
}

function ReferenceButton({
  entry,
  anomalyCount,
  selected,
  onSelect
}: {
  entry: CitationEntry;
  anomalyCount: number;
  selected: boolean;
  onSelect: () => void;
}) {
  return (
    <button
      className={`reference-item ${selected ? "selected" : ""}`}
      onClick={onSelect}
      aria-pressed={selected}
    >
      <span className="citation-number">{entry.citationNumbers.join(", ") || "—"}</span>
      <span className="reference-text">
        <strong>{entry.title}</strong>
        <small>
          {entry.authors.join("；") || "作者未知"}
          {entry.year ? `｜${entry.year}` : ""}
        </small>
      </span>
      <span className="item-metrics" title={`正文中出现 ${entry.occurrenceCount} 次`}>
        <span>{entry.occurrenceCount} 次</span>
        {anomalyCount > 0 ? <span className="anomaly-count">{anomalyCount} 异常</span> : null}
      </span>
    </button>
  );
}

function ReferenceDetail({
  entry,
  onNavigate
}: {
  entry: CitationEntry;
  onNavigate: (occurrence: CitationOccurrence) => void;
}) {
  return (
    <section className="reference-detail">
      <div className="detail-header">
        <span className="citation-number large">{entry.citationNumbers.join(", ") || "—"}</span>
        <div>
          <span className="detail-eyebrow">文献详情</span>
          <h2>{entry.title}</h2>
          <p>
            {entry.authors.join("；") || "作者未知"}
            {entry.year ? `｜${entry.year}` : ""}
          </p>
        </div>
      </div>

      <div className="section-title-row">
        <h3>引用位置</h3>
        <span>共 {entry.occurrenceCount} 处</span>
      </div>
      <div className="location-list">
        {entry.occurrences.map((occurrence, index) => (
          <div key={`${occurrence.fieldCodeHash}-${occurrence.paragraphIndex}`} className="location-card">
            <div className="location-index">{index + 1}</div>
            <div className="location-content">
              <div className="location-meta">
                <span>{occurrence.sectionTitle}</span>
                <span>第 {occurrence.paragraphIndex} 段</span>
                {occurrence.locatorId ? (
                  <button className="link-button" onClick={() => onNavigate(occurrence)}>
                    <LocateFixed size={15} />
                    在 Word 中定位
                  </button>
                ) : null}
              </div>
              <p className="formatted-citation">{occurrence.formattedCitation}</p>
              <p className="nearby-text">{occurrence.nearbyText}</p>
            </div>
          </div>
        ))}
      </div>
    </section>
  );
}

function AnomalyPanel({
  anomalies,
  title = "该文献的异常引用"
}: {
  anomalies: CitationAnomaly[];
  title?: string;
}) {
  if (anomalies.length === 0) {
    return null;
  }

  return (
    <section className="anomaly-panel" aria-label="异常引用">
      <div className="section-title-row">
        <h3>
          <AlertTriangle size={18} />
          {title}
        </h3>
        <span>仅作客观提示，不会修改文档</span>
      </div>
      {anomalies.map((anomaly, index) => (
        <div className="anomaly-row" key={`${anomaly.type}-${anomaly.paragraphIndex}-${index}`}>
          <strong>{anomalyTypeLabels[anomaly.type]}</strong>
          <span>
            {anomaly.sectionTitle}｜第 {anomaly.paragraphIndex} 段
          </span>
          <p>{anomaly.message}</p>
        </div>
      ))}
    </section>
  );
}

function UnassignedAnomalyButton({
  count,
  selected,
  onSelect
}: {
  count: number;
  selected: boolean;
  onSelect: () => void;
}) {
  return (
    <button
      className={`reference-item anomaly-reference-item ${selected ? "selected" : ""}`}
      onClick={onSelect}
      aria-pressed={selected}
    >
      <span className="citation-number">
        <AlertTriangle size={17} />
      </span>
      <span className="reference-text">
        <strong>未归属异常</strong>
        <small>无法客观匹配到具体文献</small>
      </span>
      <span className="item-metrics">
        <span className="anomaly-count">{count} 项</span>
      </span>
    </button>
  );
}

function UnassignedAnomalyDetail({ anomalies }: { anomalies: CitationAnomaly[] }) {
  return (
    <section className="reference-detail">
      <div className="detail-header">
        <span className="citation-number large anomaly-detail-icon">
          <AlertTriangle size={20} />
        </span>
        <div>
          <span className="detail-eyebrow">文档级检查</span>
          <h2>未归属异常</h2>
          <p>这些异常缺少可用于匹配具体文献的字段或引用编号。</p>
        </div>
      </div>
      <AnomalyPanel anomalies={anomalies} title="异常位置" />
    </section>
  );
}

function NoResults({ compact = false }: { compact?: boolean }) {
  return (
    <div className={`empty-state ${compact ? "compact" : ""}`}>
      <h2>没有匹配的文献</h2>
      <p>请调整标题关键词、章节或异常筛选条件。</p>
    </div>
  );
}

function formatDuration(milliseconds: number): string {
  return milliseconds < 1000 ? `${milliseconds} 毫秒` : `${(milliseconds / 1000).toFixed(1)} 秒`;
}
