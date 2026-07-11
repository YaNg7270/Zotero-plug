import {
  AlertTriangle,
  BookOpenText,
  ChevronDown,
  ChevronRight,
  Download,
  FileSearch,
  Library,
  LocateFixed,
  List,
  ListTree,
  Map as MapIcon,
  RefreshCw,
  Search,
  ShieldCheck
} from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { CSSProperties } from "react";
import { exportAnomalyReport, exportReport, type ExportFormat } from "../export/exporters";
import { getWordStatus, navigateToWordLocation, scanCurrentWordDocument } from "../office/scanWordDocument";
import { createSampleReport } from "../sampleData";
import { LibraryCompareView } from "./LibraryCompareView";
import type {
  CitationAnomaly,
  CitationAnomalyType,
  CitationEntry,
  CitationMapReport,
  CitationOccurrence,
  CitationSection,
  WordComStatus
} from "../types";

const UNASSIGNED_ANOMALIES_ID = "__unassigned_anomalies__";

const anomalyTypeLabels: Record<CitationAnomalyType, string> = {
  damaged_zotero_field: "Zotero 字段损坏",
  suspected_plain_text_citation: "疑似纯文本引用",
  unmatched_zotero_item: "无法匹配 Zotero 条目",
  citation_number_mismatch: "引用编号不匹配",
  bibliography_number_conflict: "编号对应文献不一致",
  empty_zotero_field_result: "Zotero 字段结果为空",
  duplicate_bibliography_number: "文末编号重复",
  same_number_multiple_references: "同一编号对应多篇文献",
  duplicate_reference_identifier: "同一文献标识符对应多编号",
  invalid_citation_range: "引用范围异常",
  cited_number_missing_bibliography: "正文编号缺少文末条目",
  bibliography_number_gap: "文末编号断档",
  possible_duplicate_reference: "疑似重复文献",
  multiple_numbers_same_reference: "同一文献存在多个编号",
  possible_duplicate_plain_text_citation: "疑似重复纯文本引用",
  incomplete_bibliography_metadata: "文末元数据不完整",
  bibliography_entry_not_cited: "文末文献未在正文引用",
  citation_sequence_starts_late: "正文引用编号未从 1 开始"
};

type SourceFilter = "all" | "zotero" | "non_zotero" | "bibliography_only";

const detectionMethodLabels: Record<CitationOccurrence["detectionMethod"], string> = {
  zotero_field: "Zotero 字段",
  bracketed_numeric: "括号数字",
  superscript_numeric: "上标数字",
  contextual_bare_numeric: "语境裸数字"
};

const exportLabels: Record<ExportFormat, string> = {
  markdown: "Markdown",
  excel: "Excel",
  html: "HTML",
  word: "Word"
};

export function App() {
  const [activeView, setActiveView] = useState<"map" | "anomalies" | "library">("map");
  const [report, setReport] = useState<CitationMapReport | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [listMode, setListMode] = useState<"references" | "structure">("references");
  const [selectedSectionId, setSelectedSectionId] = useState<string | null>(null);
  const [expandedSections, setExpandedSections] = useState<Set<string>>(new Set());
  const [structureFilter, setStructureFilter] = useState<"all" | "cited" | "anomalies">("all");
  const [query, setQuery] = useState("");
  const [sectionFilter, setSectionFilter] = useState("all");
  const [sourceFilter, setSourceFilter] = useState<SourceFilter>("all");
  const [showAnomaliesOnly, setShowAnomaliesOnly] = useState(false);
  const [status, setStatus] = useState("请先打开 Word 文档，然后扫描当前文档。");
  const [isScanning, setIsScanning] = useState(false);
  const [autoRefresh, setAutoRefresh] = useState(false);
  const [wordStatus, setWordStatus] = useState<WordComStatus | null>(null);
  const scanInFlightRef = useRef<Promise<void> | null>(null);

  const sections = report?.sections ?? [];
  const unassignedAnomalies = report?.anomalies.filter((anomaly) => !anomaly.entryIds?.length) ?? [];
  const filteredReferences = useMemo(() => {
    if (!report) {
      return [];
    }

    return report.references.filter((entry) => {
      const matchesTitle = entry.title.toLowerCase().includes(query.trim().toLowerCase());
      const filterSection = report.sections.find((section) => section.sectionId === sectionFilter);
      const matchesSection =
        sectionFilter === "all" ||
        Boolean(
          filterSection &&
            entry.occurrences.some(
              (occurrence) =>
                occurrence.paragraphIndex >= filterSection.firstParagraphIndex &&
                occurrence.paragraphIndex <= filterSection.lastParagraphIndex
            )
        );
      const matchesAnomaly =
        !showAnomaliesOnly ||
        report.anomalies.some((anomaly) => anomaly.entryIds?.includes(entry.entryId));
      const matchesSource =
        sourceFilter === "all" ||
        (sourceFilter === "zotero" && entry.sources.includes("zotero")) ||
        (sourceFilter === "non_zotero" &&
          entry.sources.includes("numbered_bibliography") &&
          !entry.sources.includes("zotero") &&
          entry.usageStatus === "cited") ||
        (sourceFilter === "bibliography_only" && entry.usageStatus === "bibliography_only");

      return matchesTitle && matchesSection && matchesAnomaly && matchesSource;
    });
  }, [query, report, sectionFilter, showAnomaliesOnly, sourceFilter]);

  const isUnassignedSelected = selectedId === UNASSIGNED_ANOMALIES_ID && unassignedAnomalies.length > 0;
  const selectedReference = isUnassignedSelected
    ? undefined
    : filteredReferences.find((entry) => entry.entryId === selectedId) ?? filteredReferences[0];
  const selectedSection = report?.sections.find((section) => section.sectionId === selectedSectionId);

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
          setExpandedSections(new Set(scannedReport.sections.map((section) => section.sectionId)));
          setSelectedSectionId((current) =>
            current && scannedReport.sections.some((section) => section.sectionId === current)
              ? current
              : scannedReport.sections[0]?.sectionId ?? null
          );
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
            const citedCount = scannedReport.references.filter((entry) => entry.usageStatus === "cited").length;
            const bibliographyOnlyCount = scannedReport.references.length - citedCount;
            setStatus(
              `扫描完成：正文引用 ${citedCount} 篇，另有 ${bibliographyOnlyCount} 篇仅在文末；确定异常 ${scannedReport.anomalySummary.confirmed} 项，待确认 ${scannedReport.anomalySummary.review} 项${durationNotice}${modeNotice}。`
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
    setExpandedSections(new Set(sample.sections.map((section) => section.sectionId)));
    setSelectedSectionId(sample.sections[0]?.sectionId ?? null);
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

  function handleNavigateSection(section: CitationSection) {
    void handleNavigate({
      paragraphIndex: section.firstParagraphIndex,
      sectionTitle: section.title,
      sectionId: section.sectionId,
      sectionPath: section.path,
      nearbyText: section.title,
      formattedCitation: "",
      fieldCodeHash: section.sectionId,
      locatorId: `paragraph:${section.firstParagraphIndex}`,
      detectionMethod: "contextual_bare_numeric"
    });
  }

  return (
    <main className={`app-shell ${activeView === "library" ? "library-mode" : activeView === "anomalies" ? "anomaly-mode" : "map-mode"}`}>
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
          className={activeView === "anomalies" ? "selected" : undefined}
          onClick={() => setActiveView("anomalies")}
          aria-pressed={activeView === "anomalies"}
        >
          <ShieldCheck size={17} />
          异常检查
          {report?.anomalies.length ? <span className="tab-count">{report.anomalies.length}</span> : null}
        </button>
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
                <option key={section.sectionId} value={section.sectionId}>
                  {"　".repeat(Math.max(0, section.level - 1))}{section.title}
                </option>
              ))}
            </select>
          </label>
          <label className="select-control source-control">
            <span>来源</span>
            <select value={sourceFilter} onChange={(event) => setSourceFilter(event.target.value as SourceFilter)}>
              <option value="all">全部来源</option>
              <option value="zotero">Zotero</option>
              <option value="non_zotero">非 Zotero</option>
              <option value="bibliography_only">仅在文末</option>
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
                <h2>{listMode === "references" ? "文献列表" : "文章结构"}</h2>
                <p>{listMode === "references" ? "按引用编号排列" : "按标题层级展示引用分布"}</p>
              </div>
              <Summary report={report} />
            </div>
            <div className="list-mode-switch" role="group" aria-label="列表展示方式">
              <button className={listMode === "references" ? "selected" : ""} onClick={() => setListMode("references")}>
                <List size={15} />文献
              </button>
              <button className={listMode === "structure" ? "selected" : ""} onClick={() => setListMode("structure")}>
                <ListTree size={15} />文章结构
              </button>
            </div>
            {listMode === "references" ? <div className="reference-scroll">
              {filteredReferences.map((entry) => (
                <ReferenceButton
                  key={entry.entryId}
                  entry={entry}
                  anomalyCount={report.anomalies.filter((anomaly) => anomaly.entryIds?.includes(entry.entryId)).length}
                  selected={entry.entryId === selectedReference?.entryId}
                  onSelect={() => setSelectedId(entry.entryId)}
                />
              ))}
              {unassignedAnomalies.length > 0 && query.trim() === "" && sectionFilter === "all" && sourceFilter === "all" ? (
                <UnassignedAnomalyButton
                  count={unassignedAnomalies.length}
                  selected={isUnassignedSelected}
                  onSelect={() => setSelectedId(UNASSIGNED_ANOMALIES_ID)}
                />
              ) : null}
              {filteredReferences.length === 0 && unassignedAnomalies.length === 0 ? <NoResults compact /> : null}
            </div> : (
              <StructureTree
                report={report}
                selectedSectionId={selectedSection?.sectionId ?? null}
                expandedSections={expandedSections}
                filter={structureFilter}
                onFilterChange={setStructureFilter}
                onExpandedChange={setExpandedSections}
                onSelect={setSelectedSectionId}
              />
            )}
          </aside>

          <article className="detail-pane">
            {listMode === "structure" && selectedSection ? (
              <SectionDetail report={report} section={selectedSection} onNavigate={handleNavigate} onNavigateSection={handleNavigateSection} />
            ) : selectedReference ? (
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
      ) : activeView === "anomalies" ? (
        <AnomalyCheckView report={report} onNavigate={handleNavigate} />
      ) : (
        <LibraryCompareView report={report} />
      )}
    </main>
  );
}

const anomalyCategoryLabels = {
  zotero_field: "Zotero 字段",
  body_citation: "正文引用",
  bibliography: "参考文献表",
  metadata_consistency: "元数据一致性"
} as const;

function AnomalyCheckView({
  report,
  onNavigate
}: {
  report: CitationMapReport | null;
  onNavigate: (occurrence: CitationOccurrence) => void;
}) {
  const [certainty, setCertainty] = useState<"all" | "confirmed" | "review">("all");
  const [category, setCategory] = useState<"all" | CitationAnomaly["category"]>("all");
  const [section, setSection] = useState("all");
  const [query, setQuery] = useState("");

  const anomalies = useMemo(() => {
    if (!report) return [];
    const keyword = query.trim().toLowerCase();
    return report.anomalies.filter((anomaly) =>
      (certainty === "all" || anomaly.certainty === certainty) &&
      (category === "all" || anomaly.category === category) &&
      (section === "all" || anomaly.sectionTitle === section) &&
      (!keyword || `${anomaly.message} ${anomaly.evidence} ${anomaly.nearbyText}`.toLowerCase().includes(keyword))
    );
  }, [category, certainty, query, report, section]);

  if (!report) {
    return <section className="empty-state"><ShieldCheck size={32} /><h2>尚未执行异常检查</h2><p>扫描 Word 文档后，程序会自动分析引用一致性。</p></section>;
  }

  const summary = report.anomalySummary;
  const sections = [...new Set(report.anomalies.map((item) => item.sectionTitle))];
  return (
    <section className="anomaly-check-view">
      <header className="anomaly-check-header">
        <div><span className="detail-eyebrow">自动分析结果</span><h2>异常引用检查</h2><p>结果仅说明可验证差异和待核对线索，不会修改文档。</p></div>
        <div className="anomaly-summary-grid">
          <span className="confirmed"><strong>{summary.confirmed}</strong>确定异常</span>
          <span><strong>{summary.review}</strong>待确认</span>
          <span><strong>{summary.affectedSections}</strong>受影响章节</span>
          <span><strong>{summary.affectedReferences}</strong>受影响文献</span>
        </div>
      </header>
      <div className="anomaly-check-toolbar">
        <label className="search-box"><Search size={16} /><input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="搜索异常说明或附近文本" /></label>
        <select value={certainty} onChange={(event) => setCertainty(event.target.value as typeof certainty)} aria-label="按确定性筛选">
          <option value="all">全部状态</option><option value="confirmed">确定异常</option><option value="review">待确认</option>
        </select>
        <select value={category} onChange={(event) => setCategory(event.target.value as typeof category)} aria-label="按类别筛选">
          <option value="all">全部类别</option>{Object.entries(anomalyCategoryLabels).map(([value, label]) => <option key={value} value={value}>{label}</option>)}
        </select>
        <select value={section} onChange={(event) => setSection(event.target.value)} aria-label="按章节筛选">
          <option value="all">全部章节</option>{sections.map((title) => <option key={title} value={title}>{title}</option>)}
        </select>
        <div className="export-group anomaly-export">
          {(["markdown", "excel", "html", "word"] as ExportFormat[]).map((format) => (
            <button key={format} className="export-button" onClick={() => void exportAnomalyReport(report, format)} title={`导出 ${exportLabels[format]} 异常报告`}>
              <Download size={14} />{exportLabels[format]}
            </button>
          ))}
        </div>
      </div>
      <div className="anomaly-check-list">
        {anomalies.map((anomaly) => (
          <article className={`anomaly-check-card ${anomaly.certainty}`} key={anomaly.anomalyId}>
            <div className="anomaly-card-heading">
              <span className={`certainty-badge ${anomaly.certainty}`}>{anomaly.certainty === "confirmed" ? "确定异常" : "待确认"}</span>
              <span className="category-badge">{anomalyCategoryLabels[anomaly.category]}</span>
              <strong>{anomalyTypeLabels[anomaly.type]}</strong>
              <span>{anomaly.sectionTitle}｜第 {anomaly.paragraphIndex} 段</span>
              <button className="link-button" onClick={() => onNavigate(anomalyToOccurrence(anomaly))}><LocateFixed size={14} />定位</button>
            </div>
            <p className="anomaly-message">{anomaly.message}</p>
            {anomaly.citationNumbers?.length ? <p className="anomaly-numbers">关联编号：{anomaly.citationNumbers.join("、")}</p> : null}
            <div className="anomaly-analysis"><div><strong>判断依据</strong><p>{anomaly.evidence}</p></div><div><strong>建议核对</strong><p>{anomaly.suggestedCheck}</p></div></div>
            {anomaly.nearbyText ? <blockquote>{anomaly.nearbyText}</blockquote> : null}
          </article>
        ))}
        {anomalies.length === 0 ? <div className="empty-state compact"><h2>没有符合条件的结果</h2><p>{report.anomalies.length ? "请调整筛选条件。" : "未检测到确定异常或待确认线索。"}</p></div> : null}
      </div>
    </section>
  );
}

function anomalyToOccurrence(anomaly: CitationAnomaly): CitationOccurrence {
  return {
    paragraphIndex: anomaly.paragraphIndex,
    sectionTitle: anomaly.sectionTitle,
    nearbyText: anomaly.nearbyText,
    formattedCitation: anomaly.formattedCitation ?? "",
    fieldCodeHash: anomaly.fieldCodeHash ?? anomaly.anomalyId,
    locatorId: anomaly.locatorId ?? `paragraph:${anomaly.paragraphIndex}`,
    detectionMethod: anomaly.category === "zotero_field" ? "zotero_field" : "contextual_bare_numeric"
  };
}

function StructureTree({
  report,
  selectedSectionId,
  expandedSections,
  filter,
  onFilterChange,
  onExpandedChange,
  onSelect
}: {
  report: CitationMapReport;
  selectedSectionId: string | null;
  expandedSections: Set<string>;
  filter: "all" | "cited" | "anomalies";
  onFilterChange: (value: "all" | "cited" | "anomalies") => void;
  onExpandedChange: (value: Set<string>) => void;
  onSelect: (sectionId: string) => void;
}) {
  const sectionMap = new Map(report.sections.map((section) => [section.sectionId, section]));
  const directMatches = new Set(
    report.sections
      .filter((section) => filter === "all" || (filter === "cited" ? section.occurrenceCount > 0 : section.anomalyCount > 0))
      .map((section) => section.sectionId)
  );
  const included = new Set(directMatches);
  for (const sectionId of directMatches) {
    let parentId = sectionMap.get(sectionId)?.parentId;
    while (parentId) {
      included.add(parentId);
      parentId = sectionMap.get(parentId)?.parentId;
    }
  }
  const visibleSections = report.sections.filter((section) => {
    if (!included.has(section.sectionId)) return false;
    let parentId = section.parentId;
    while (parentId) {
      if (!expandedSections.has(parentId)) return false;
      parentId = sectionMap.get(parentId)?.parentId;
    }
    return true;
  });
  const parentIds = new Set(report.sections.map((section) => section.parentId).filter(Boolean));

  function toggle(sectionId: string) {
    const next = new Set(expandedSections);
    if (next.has(sectionId)) next.delete(sectionId);
    else next.add(sectionId);
    onExpandedChange(next);
  }

  return (
    <div className="structure-panel">
      <div className="structure-toolbar">
        <select value={filter} onChange={(event) => onFilterChange(event.target.value as typeof filter)} aria-label="筛选文章结构">
          <option value="all">全部章节</option>
          <option value="cited">仅有引用</option>
          <option value="anomalies">仅有异常</option>
        </select>
        <button title="展开全部" onClick={() => onExpandedChange(new Set(report.sections.map((section) => section.sectionId)))}>展开</button>
        <button title="折叠全部" onClick={() => onExpandedChange(new Set())}>折叠</button>
      </div>
      <div className="structure-tree" role="tree">
        {visibleSections.map((section) => {
          const hasChildren = parentIds.has(section.sectionId);
          return (
            <div
              key={section.sectionId}
              className={`structure-node ${selectedSectionId === section.sectionId ? "selected" : ""}`}
              style={{ "--tree-depth": Math.max(0, section.level - 1) } as CSSProperties}
              role="treeitem"
              aria-level={section.level}
              aria-selected={selectedSectionId === section.sectionId}
            >
              <button className="tree-toggle" onClick={() => hasChildren && toggle(section.sectionId)} aria-label={hasChildren ? "展开或折叠" : undefined}>
                {hasChildren ? (expandedSections.has(section.sectionId) ? <ChevronDown size={15} /> : <ChevronRight size={15} />) : <span />}
              </button>
              <button className="structure-node-main" onClick={() => onSelect(section.sectionId)}>
                <span className="structure-level">{section.isBibliography ? "文末" : `H${section.level}`}</span>
                <span className="structure-title">{section.title}</span>
                <span className="structure-metrics">
                  <span>{section.referenceCount} 篇</span>
                  <span>{section.occurrenceCount} 处</span>
                  {section.anomalyCount > 0 ? <strong>{section.anomalyCount} 异常</strong> : null}
                </span>
              </button>
            </div>
          );
        })}
        {visibleSections.length === 0 ? <div className="structure-empty">没有符合条件的章节。</div> : null}
      </div>
      {(report.headingCandidates?.length ?? 0) > 0 ? (
        <details className="heading-candidates">
          <summary>疑似标题 {report.headingCandidates?.length}</summary>
          {report.headingCandidates?.map((candidate) => (
            <div key={`${candidate.paragraphIndex}:${candidate.title}`}>
              <strong>第 {candidate.paragraphIndex} 段</strong>
              <span>{candidate.title}</span>
              <small>{candidate.reason}</small>
            </div>
          ))}
        </details>
      ) : null}
    </div>
  );
}

function SectionDetail({
  report,
  section,
  onNavigate,
  onNavigateSection
}: {
  report: CitationMapReport;
  section: CitationSection;
  onNavigate: (occurrence: CitationOccurrence) => void;
  onNavigateSection: (section: CitationSection) => void;
}) {
  const references = report.references
    .map((entry) => ({
      ...entry,
      occurrences: entry.occurrences.filter(
        (item) => item.paragraphIndex >= section.firstParagraphIndex && item.paragraphIndex <= section.lastParagraphIndex
      )
    }))
    .filter((entry) => entry.occurrences.length > 0);
  const anomalies = report.anomalies.filter(
    (anomaly) => anomaly.paragraphIndex >= section.firstParagraphIndex && anomaly.paragraphIndex <= section.lastParagraphIndex
  );

  return (
    <section className="reference-detail section-detail">
      <div className="detail-header section-detail-header">
        <span className="citation-number large">H{section.level}</span>
        <div>
          <span className="detail-eyebrow">文章结构</span>
          <h2>{section.title}</h2>
          <p>{section.path.join(" / ")}｜第 {section.firstParagraphIndex}-{section.lastParagraphIndex} 段</p>
          <button className="link-button section-locate" onClick={() => onNavigateSection(section)}>
            <LocateFixed size={15} />在 Word 中定位标题
          </button>
        </div>
      </div>
      <div className="section-stat-grid">
        <span><strong>{section.referenceCount}</strong> 篇文献</span>
        <span><strong>{section.occurrenceCount}</strong> 处引用</span>
        <span className={section.anomalyCount ? "warning" : ""}><strong>{section.anomalyCount}</strong> 项异常</span>
      </div>
      <div className="section-title-row"><h3>本章节引用</h3><span>按文献汇总</span></div>
      <div className="section-reference-list">
        {references.map((entry) => (
          <div className="section-reference" key={entry.entryId}>
            <div className="section-reference-heading">
              <span className="citation-number">{entry.citationNumbers.join(", ") || "—"}</span>
              <div><strong>{entry.title}</strong><small>{entry.authors.join("；") || "作者未知"}{entry.year ? `｜${entry.year}` : ""}</small></div>
              <span>{entry.occurrences.length} 处</span>
            </div>
            {entry.occurrences.map((occurrence) => (
              <div className="section-occurrence" key={`${entry.entryId}:${occurrence.fieldCodeHash}`}>
                <span>第 {occurrence.paragraphIndex} 段</span>
                <span className="detection-badge">{detectionMethodLabels[occurrence.detectionMethod]}</span>
                <p>{occurrence.nearbyText}</p>
                {occurrence.locatorId ? <button className="link-button" onClick={() => onNavigate(occurrence)}><LocateFixed size={14} />定位</button> : null}
              </div>
            ))}
          </div>
        ))}
        {references.length === 0 ? <div className="location-empty">该章节正文中暂未识别到引用。</div> : null}
      </div>
      <AnomalyPanel anomalies={anomalies} title="本章节异常引用" />
    </section>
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
  const cited = report.references.filter((entry) => entry.usageStatus === "cited");
  const plainText = cited.filter((entry) =>
    entry.occurrences.some((occurrence) => occurrence.detectionMethod !== "zotero_field")
  ).length;
  const bibliographyOnly = report.references.length - cited.length;
  return (
    <div className="summary-strip" aria-label="扫描摘要">
      <span>
        <strong>{cited.length}</strong> 正文
      </span>
      <span>
        <strong>{plainText}</strong> 纯文本
      </span>
      <span>
        <strong>{bibliographyOnly}</strong> 仅文末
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
        <span className={`entry-source-badge ${entry.usageStatus === "bibliography_only" ? "muted" : ""}`}>
          {entrySourceLabel(entry)}
        </span>
        <small>
          {entry.authors.join("；") || "作者未知"}
          {entry.year ? `｜${entry.year}` : ""}
        </small>
      </span>
      <span className="item-metrics" title={`正文中出现 ${entry.occurrenceCount} 次`}>
        <span>{entry.usageStatus === "bibliography_only" ? "仅文末" : `${entry.occurrenceCount} 次`}</span>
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
          <span className={`entry-source-badge detail-source ${entry.usageStatus === "bibliography_only" ? "muted" : ""}`}>
            {entrySourceLabel(entry)}
          </span>
          <p>
            {entry.authors.join("；") || "作者未知"}
            {entry.year ? `｜${entry.year}` : ""}
          </p>
        </div>
      </div>

      {entry.bibliographyText ? (
        <div className="bibliography-source">
          <strong>文末原始条目</strong>
          <p>{entry.bibliographyText}</p>
        </div>
      ) : null}

      <div className="section-title-row">
        <h3>引用位置</h3>
        <span>共 {entry.occurrenceCount} 处</span>
      </div>
      <div className="location-list">
        {entry.occurrences.length === 0 ? (
          <div className="location-empty">该条目目前只出现在参考文献表中，正文未识别到对应编号。</div>
        ) : null}
        {entry.occurrences.map((occurrence, index) => (
          <div key={`${occurrence.fieldCodeHash}-${occurrence.paragraphIndex}`} className="location-card">
            <div className="location-index">{index + 1}</div>
            <div className="location-content">
              <div className="location-meta">
                <span>{occurrence.sectionTitle}</span>
                <span>第 {occurrence.paragraphIndex} 段</span>
                <span className="detection-badge">{detectionMethodLabels[occurrence.detectionMethod]}</span>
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

function entrySourceLabel(entry: CitationEntry): string {
  if (entry.usageStatus === "bibliography_only") {
    return "仅在文末";
  }
  if (entry.sources.includes("zotero") && entry.sources.includes("numbered_bibliography")) {
    return "Zotero + 纯文本";
  }
  return entry.sources.includes("zotero") ? "Zotero" : "非 Zotero";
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
          <strong><span className={`certainty-badge ${anomaly.certainty}`}>{anomaly.certainty === "confirmed" ? "确定" : "待确认"}</span>{anomalyTypeLabels[anomaly.type]}</strong>
          <span>
            {anomaly.sectionTitle}｜第 {anomaly.paragraphIndex} 段
          </span>
          <p>{anomaly.message}</p>
          <small>依据：{anomaly.evidence}｜核对：{anomaly.suggestedCheck}</small>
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
