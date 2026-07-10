import {
  AlertCircle,
  Check,
  Download,
  Library,
  RefreshCw,
  Search
} from "lucide-react";
import { useCallback, useEffect, useMemo, useState } from "react";
import { exportComparisonReport, identifiersLabel } from "../export/comparisonExporters";
import type { ExportFormat } from "../export/exporters";
import { compareReferenceSets } from "../library/compareReferences";
import {
  getZoteroCollectionItems,
  getZoteroCollections,
  getZoteroStatus
} from "../library/zoteroClient";
import type {
  CitationEntry,
  CitationMapReport,
  DuplicateReferenceGroup,
  LibraryComparisonReport,
  LibraryReference,
  ReferenceMatch,
  ReferenceReviewCandidate,
  ZoteroCollectionSummary,
  ZoteroStatus
} from "../types";

const STORAGE_KEY = "citation-map-standard-collection";

const exportLabels: Record<ExportFormat, string> = {
  markdown: "Markdown",
  excel: "Excel",
  html: "HTML",
  word: "Word"
};

const matchMethodLabels: Record<ReferenceMatch["matchMethod"], string> = {
  zotero_key: "Zotero 条目",
  doi: "DOI",
  isbn: "ISBN",
  pmid: "PMID",
  arxiv: "arXiv",
  url: "URL",
  exact_metadata: "题名、年份和作者"
};

type Category = "matched" | "missing" | "unused" | "review" | "duplicates";

export function LibraryCompareView({ report }: { report: CitationMapReport | null }) {
  const [zoteroStatus, setZoteroStatus] = useState<ZoteroStatus | null>(null);
  const [collections, setCollections] = useState<ZoteroCollectionSummary[]>([]);
  const [selectedCollectionKey, setSelectedCollectionKey] = useState(
    () => window.localStorage.getItem(STORAGE_KEY) ?? ""
  );
  const [comparison, setComparison] = useState<LibraryComparisonReport | null>(null);
  const [category, setCategory] = useState<Category>("matched");
  const [query, setQuery] = useState("");
  const [isLoadingCollections, setIsLoadingCollections] = useState(false);
  const [isComparing, setIsComparing] = useState(false);
  const [message, setMessage] = useState("正在检查 Zotero 连接...");

  const loadCollections = useCallback(async (forceRefresh = false) => {
    setIsLoadingCollections(true);
    try {
      const status = await getZoteroStatus();
      setZoteroStatus(status);
      if (!status.running) {
        setCollections([]);
        setComparison(null);
        setMessage("未连接 Zotero。请启动 Zotero，并确认本地 API 已启用。");
        return;
      }

      const nextCollections = await getZoteroCollections(forceRefresh);
      setCollections(nextCollections);
      setSelectedCollectionKey((currentKey) => {
        const savedKey = window.localStorage.getItem(STORAGE_KEY);
        const nextKey =
          [currentKey, savedKey].find((key) => key && nextCollections.some((item) => item.key === key)) ??
          nextCollections[0]?.key ??
          "";
        if (nextKey) {
          window.localStorage.setItem(STORAGE_KEY, nextKey);
        }
        return nextKey;
      });
      setMessage(nextCollections.length > 0 ? "已连接 Zotero。" : "Zotero 中没有可选择的集合。");
    } catch (error) {
      setZoteroStatus({ ok: true, running: false });
      setCollections([]);
      setComparison(null);
      setMessage(errorMessage(error, "无法读取 Zotero 集合。"));
    } finally {
      setIsLoadingCollections(false);
    }
  }, []);

  const compareSelectedCollection = useCallback(
    async (forceRefresh = false) => {
      if (!report || !selectedCollectionKey) {
        setComparison(null);
        return;
      }

      setIsComparing(true);
      setMessage(forceRefresh ? "正在刷新标准参考文库..." : "正在对比 Word 引用与标准参考文库...");
      try {
        const payload = await getZoteroCollectionItems(selectedCollectionKey, forceRefresh);
        const nextComparison = compareReferenceSets(
          report.references,
          payload.items,
          payload.collection,
          report.documentTitle
        );
        setComparison(nextComparison);
        setMessage(
          `对比完成：Word ${nextComparison.stats.wordReferences} 篇，标准文库 ${nextComparison.stats.libraryReferences} 篇。`
        );
      } catch (error) {
        setComparison(null);
        setMessage(errorMessage(error, "无法完成文库对比。"));
      } finally {
        setIsComparing(false);
      }
    },
    [report, selectedCollectionKey]
  );

  useEffect(() => {
    void loadCollections();
  }, [loadCollections]);

  useEffect(() => {
    void compareSelectedCollection();
  }, [compareSelectedCollection, report?.generatedAt]);

  function handleCollectionChange(key: string) {
    setSelectedCollectionKey(key);
    setComparison(null);
    if (key) {
      window.localStorage.setItem(STORAGE_KEY, key);
    } else {
      window.localStorage.removeItem(STORAGE_KEY);
    }
  }

  async function handleRefresh() {
    await loadCollections(true);
    if (report && selectedCollectionKey) {
      await compareSelectedCollection(true);
    }
  }

  async function handleExport(format: ExportFormat) {
    if (comparison) {
      await exportComparisonReport(comparison, format);
    }
  }

  const visibleItems = useMemo(
    () => filterCategoryItems(comparison, category, query),
    [category, comparison, query]
  );

  return (
    <section className="comparison-view">
      <div className="comparison-toolbar">
        <div className="library-controls">
          <label className="collection-control">
            <span>标准参考文库</span>
            <select
              value={selectedCollectionKey}
              onChange={(event) => handleCollectionChange(event.target.value)}
              disabled={!zoteroStatus?.running || isLoadingCollections}
            >
              <option value="">请选择 Zotero 集合</option>
              {collections.map((collection) => (
                <option key={collection.key} value={collection.key}>
                  {collection.path}
                </option>
              ))}
            </select>
          </label>
          <span className={`zotero-state ${zoteroStatus?.running ? "connected" : "warning"}`}>
            <span className="status-dot" />
            {zoteroStatus?.running ? "Zotero 已连接" : "Zotero 未连接"}
          </span>
          <button
            className="secondary-action"
            onClick={() => void handleRefresh()}
            disabled={isLoadingCollections || isComparing}
            title="重新读取集合和条目"
          >
            <RefreshCw size={16} className={isLoadingCollections || isComparing ? "spin" : undefined} />
            刷新文库
          </button>
        </div>
        <div className="export-group" aria-label="导出文库对比报告">
          <span className="group-label">导出</span>
          {(["markdown", "excel", "html", "word"] as ExportFormat[]).map((format) => (
            <button
              key={format}
              className="export-button"
              disabled={!comparison}
              onClick={() => void handleExport(format)}
              title={`导出 ${exportLabels[format]} 对比报告`}
            >
              <Download size={15} />
              {exportLabels[format]}
            </button>
          ))}
        </div>
      </div>

      <div className="comparison-status" aria-live="polite">
        <Library size={16} aria-hidden="true" />
        <span>{message}</span>
        <span>固定包含所选集合的全部子集合</span>
      </div>

      {!report ? (
        <ComparisonEmpty
          title="请先扫描 Word 文档"
          message="文库对比需要当前 Word 引用列表。点击页面右上角的“扫描文档”后会自动开始对比。"
        />
      ) : !zoteroStatus?.running ? (
        <ComparisonEmpty
          title="未连接 Zotero"
          message="请启动 Zotero，并在 Zotero 设置中启用本地 API；引用地图功能不受影响。"
          warning
        />
      ) : collections.length === 0 && !isLoadingCollections ? (
        <ComparisonEmpty title="没有可用集合" message="请先在 Zotero 中建立一个标准参考文库集合。" />
      ) : !selectedCollectionKey ? (
        <ComparisonEmpty title="请选择标准参考文库" message="选择后将递归读取其全部子集合并自动对比。" />
      ) : isComparing && !comparison ? (
        <ComparisonEmpty title="正在对比" message="正在读取 Zotero 条目并执行客观匹配。" />
      ) : comparison ? (
        <>
          <ComparisonStats report={comparison} category={category} onSelect={setCategory} />
          <div className="comparison-results">
            <div className="comparison-list-header">
              <div>
                <h2>{categoryLabels[category]}</h2>
                <p>{categoryDescriptions[category]}</p>
              </div>
              <label className="search-box comparison-search">
                <Search size={17} aria-hidden="true" />
                <span className="sr-only">搜索对比结果</span>
                <input
                  value={query}
                  onChange={(event) => setQuery(event.target.value)}
                  placeholder="搜索标题、作者或标识符"
                />
              </label>
            </div>
            <div className="comparison-list">
              {visibleItems.length > 0 ? (
                visibleItems.map((item) => <ComparisonRow key={item.key} item={item} />)
              ) : (
                <div className="comparison-no-results">当前分类没有匹配的结果。</div>
              )}
            </div>
          </div>
        </>
      ) : null}
    </section>
  );
}

const categoryLabels: Record<Category, string> = {
  matched: "已匹配",
  missing: "Word 已引用，标准文库缺失",
  unused: "标准文库已有，Word 未引用",
  review: "待人工确认候选",
  duplicates: "Zotero 重复条目"
};

const categoryDescriptions: Record<Category, string> = {
  matched: "按固定标识符或完全一致的元数据自动匹配。",
  missing: "这些 Word 引用尚未在所选标准集合中找到。",
  unused: "这些标准文库条目未在当前 Word 文档中引用。",
  review: "题名高度相似，但未达到自动匹配条件，不计入已匹配或缺失。",
  duplicates: "同一标准文库中具有相同强标识符或相同元数据的条目，只作提示。"
};

function ComparisonStats({
  report,
  category,
  onSelect
}: {
  report: LibraryComparisonReport;
  category: Category;
  onSelect: (category: Category) => void;
}) {
  const stats: Array<{ category: Category; label: string; value: number; tone?: string }> = [
    { category: "matched", label: "已匹配", value: report.stats.matched, tone: "success" },
    { category: "missing", label: "待入库", value: report.stats.missingFromLibrary, tone: "warning" },
    { category: "unused", label: "库中未引用", value: report.stats.unusedInWord },
    { category: "review", label: "待确认", value: report.stats.reviewCandidates, tone: "review" },
    { category: "duplicates", label: "重复组", value: report.stats.duplicateGroups }
  ];

  return (
    <div className="comparison-stats" aria-label="文库对比统计">
      {stats.map((stat) => (
        <button
          key={stat.category}
          className={`stat-button ${stat.tone ?? ""} ${category === stat.category ? "selected" : ""}`}
          onClick={() => onSelect(stat.category)}
          aria-pressed={category === stat.category}
        >
          <strong>{stat.value}</strong>
          <span>{stat.label}</span>
        </button>
      ))}
    </div>
  );
}

interface DisplayItem {
  key: string;
  title: string;
  subtitle: string;
  meta: string[];
  badge?: string;
  tone?: "success" | "warning" | "review";
  secondaryTitle?: string;
}

function filterCategoryItems(
  report: LibraryComparisonReport | null,
  category: Category,
  query: string
): DisplayItem[] {
  if (!report) {
    return [];
  }

  const items =
    category === "matched"
      ? report.matched.map(matchedDisplayItem)
      : category === "missing"
        ? report.missingFromLibrary.map(missingDisplayItem)
        : category === "unused"
          ? report.unusedInWord.map(unusedDisplayItem)
          : category === "review"
            ? report.reviewCandidates.map(reviewDisplayItem)
            : report.duplicateGroups.map(duplicateDisplayItem);

  const normalizedQuery = query.trim().toLocaleLowerCase("zh-CN");
  if (!normalizedQuery) {
    return items;
  }
  return items.filter((item) =>
    [item.title, item.secondaryTitle, item.subtitle, ...item.meta]
      .filter(Boolean)
      .some((value) => value?.toLocaleLowerCase("zh-CN").includes(normalizedQuery))
  );
}

function matchedDisplayItem(match: ReferenceMatch): DisplayItem {
  return {
    key: `matched-${match.wordReference.entryId}`,
    title: match.wordReference.title,
    secondaryTitle:
      match.wordReference.title === match.libraryReference.title
        ? undefined
        : `Zotero：${match.libraryReference.title}`,
    subtitle: citationMeta(match.wordReference),
    meta: [
      identifiersLabel(match.libraryReference.identifiers),
      collectionPathLabel(match.libraryReference)
    ],
    badge: matchMethodLabels[match.matchMethod],
    tone: "success"
  };
}

function missingDisplayItem(reference: CitationEntry): DisplayItem {
  return {
    key: `missing-${reference.entryId}`,
    title: reference.title,
    subtitle: citationMeta(reference),
    meta: [identifiersLabel(reference.identifiers)],
    badge: "待入库",
    tone: "warning"
  };
}

function unusedDisplayItem(reference: LibraryReference): DisplayItem {
  return {
    key: `unused-${reference.key}`,
    title: reference.title,
    subtitle: authorYearLabel(reference.authors, reference.year),
    meta: [
      identifiersLabel(reference.identifiers),
      collectionPathLabel(reference),
      `Zotero Key：${reference.key}`
    ],
    badge: "库中未引用"
  };
}

function reviewDisplayItem(candidate: ReferenceReviewCandidate): DisplayItem {
  return {
    key: `review-${candidate.wordReference.entryId}-${candidate.libraryReference.key}`,
    title: candidate.wordReference.title,
    secondaryTitle: `候选：${candidate.libraryReference.title}`,
    subtitle: citationMeta(candidate.wordReference),
    meta: [
      `相似度：${(candidate.similarity * 100).toFixed(1)}%`,
      identifiersLabel(candidate.libraryReference.identifiers),
      collectionPathLabel(candidate.libraryReference)
    ],
    badge: "待确认",
    tone: "review"
  };
}

function duplicateDisplayItem(group: DuplicateReferenceGroup): DisplayItem {
  return {
    key: `duplicate-${group.identity}`,
    title: group.references[0]?.title ?? group.identity,
    subtitle: `${group.references.length} 个 Zotero 条目`,
    meta: group.references.map(
      (reference) => `${reference.key}｜${collectionPathLabel(reference)}`
    ),
    badge: matchMethodLabels[group.reason]
  };
}

function ComparisonRow({ item }: { item: DisplayItem }) {
  return (
    <article className="comparison-row">
      <span className={`comparison-row-icon ${item.tone ?? ""}`} aria-hidden="true">
        {item.tone === "success" ? <Check size={16} /> : <Library size={16} />}
      </span>
      <div className="comparison-row-content">
        <div className="comparison-row-title">
          <h3>{item.title}</h3>
          {item.badge ? <span className={`result-badge ${item.tone ?? ""}`}>{item.badge}</span> : null}
        </div>
        {item.secondaryTitle ? <p className="comparison-secondary-title">{item.secondaryTitle}</p> : null}
        <p className="comparison-subtitle">{item.subtitle}</p>
        <div className="comparison-meta">
          {item.meta.filter(Boolean).map((value, index) => (
            <span key={`${value}-${index}`}>{value}</span>
          ))}
        </div>
      </div>
    </article>
  );
}

function ComparisonEmpty({
  title,
  message,
  warning = false
}: {
  title: string;
  message: string;
  warning?: boolean;
}) {
  return (
    <div className="empty-state comparison-empty">
      <span className={`empty-icon ${warning ? "warning" : ""}`}>
        {warning ? <AlertCircle size={30} /> : <Library size={30} />}
      </span>
      <h2>{title}</h2>
      <p>{message}</p>
    </div>
  );
}

function citationMeta(reference: CitationEntry): string {
  const number = reference.citationNumbers.length > 0
    ? `引用编号：${reference.citationNumbers.join(", ")}`
    : "无数字引用编号";
  return `${number}｜${authorYearLabel(reference.authors, reference.year)}`;
}

function authorYearLabel(authors: string[], year?: string): string {
  const author = authors.join("；") || "作者未知";
  return year ? `${author}｜${year}` : author;
}

function collectionPathLabel(reference: LibraryReference): string {
  return reference.collectionPaths.length > 0
    ? `集合：${reference.collectionPaths.join("；")}`
    : "集合路径未知";
}

function errorMessage(error: unknown, fallback: string): string {
  return error instanceof Error ? error.message : fallback;
}
