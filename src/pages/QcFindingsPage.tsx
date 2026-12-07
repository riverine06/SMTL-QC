import { Check, Copy, Download, Eye, RotateCcw, X } from 'lucide-react';
import { useEffect, useState } from 'react';
import { Link } from 'react-router-dom';
import {
  DEFAULT_DASHBOARD_FILTERS,
  DEFAULT_FINDINGS_FILTERS,
  useQcWorkspace,
} from '../context/QcWorkspaceContext';
import {
  computeEndTimeFromStartAndDuration,
  computeEndTimeFromTimeString,
} from '../engine/normalize';
import type {
  DashboardStats,
  FindingDetailBundle,
  IssueGroupCount,
  PaginatedFindingsResult,
  QcFinding,
  QcIssueCategory,
  QcSeverity,
  ReviewStatus,
} from '../types/qc';
import { qcWorker } from '../workers/qcWorkerClient';

function getFindingEndTime(f: QcFinding): string {
  return f.endTime || computeEndTimeFromTimeString(f.telecastTime, f.actualDurationSec);
}

type FindingsTab = 'all' | 'single_appearance' | 'duration_mismatch';

const DURATION_ISSUE_CATEGORIES: QcIssueCategory[] = [
  'TVC Duration Mismatch',
  'Non-TVC Duration Warning',
  'Malformed Duration',
];

function SeverityText({ severity }: { severity: QcSeverity }) {
  if (severity === 'critical') {
    return <span className="font-semibold text-red-700">Critical</span>;
  }
  if (severity === 'warning') {
    return <span className="font-semibold text-amber-700">Warning</span>;
  }
  return <span className="font-medium text-sky-700">Info</span>;
}

function getGroupTone(group: IssueGroupCount): {
  label: string;
  textClass: string;
  barClass: string;
} {
  if (group.critical > 0) {
    return {
      label: `${group.critical.toLocaleString()} Critical${group.warning > 0 ? ` · ${group.warning} Warn` : ''}`,
      textClass: 'text-red-700',
      barClass: 'bg-red-600',
    };
  }
  if (group.warning > 0) {
    return {
      label: `${group.warning.toLocaleString()} Warning${group.info > 0 ? ` · ${group.info} Info` : ''}`,
      textClass: 'text-amber-700',
      barClass: 'bg-amber-500',
    };
  }
  return {
    label: `${group.info.toLocaleString()} Info`,
    textClass: 'text-sky-700',
    barClass: 'bg-sky-600',
  };
}

function deriveActiveTab(issueCategories: QcIssueCategory[]): FindingsTab {
  if (issueCategories.length === 1 && issueCategories[0] === 'Single Appearance') {
    return 'single_appearance';
  }
  if (
    issueCategories.length > 0 &&
    issueCategories.every((c) => DURATION_ISSUE_CATEGORIES.includes(c))
  ) {
    return 'duration_mismatch';
  }
  return 'all';
}

const REVIEW_STATUSES: ReviewStatus[] = ['Pending', 'Confirmed', 'False Positive', 'Resolved'];

export function QcFindingsPage() {
  const {
    hasRunQc,
    qcDataVersion,
    bumpQcDataVersion,
    settings,
    masterMetadata,
    dailyFiles,
    dashboardFilters,
    crossDateFilters,
    findingsFilters,
    setFindingsFilters,
    findingsSort,
    columnVisibility,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(50);
  const [result, setResult] = useState<PaginatedFindingsResult | null>(null);
  const [stats, setStats] = useState<DashboardStats | null>(null);
  const [detailBundle, setDetailBundle] = useState<FindingDetailBundle | null>(null);
  const [copiedAdId, setCopiedAdId] = useState<string | null>(null);
  const [isExporting, setIsExporting] = useState(false);

  const activeTab = deriveActiveTab(findingsFilters.issueCategories);

  useEffect(() => {
    setPage(1);
  }, [findingsFilters, findingsSort, pageSize]);

  useEffect(() => {
    if (!hasRunQc) {
      setStats(null);
      return;
    }
    let cancelled = false;
    qcWorker.getDashboardStats(DEFAULT_DASHBOARD_FILTERS).then((res) => {
      if (!cancelled) setStats(res);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunQc, qcDataVersion]);

  useEffect(() => {
    if (!hasRunQc) {
      setResult(null);
      return;
    }
    let cancelled = false;
    qcWorker.queryFindings(findingsFilters, findingsSort, page, pageSize).then((res) => {
      if (!cancelled) setResult(res);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunQc, qcDataVersion, findingsFilters, findingsSort, page, pageSize]);

  const switchTab = (tab: FindingsTab) => {
    if (tab === 'single_appearance') {
      setFindingsFilters({
        ...findingsFilters,
        issueCategories: ['Single Appearance'],
        onlyWithSimilarMatch: false,
      });
    } else if (tab === 'duration_mismatch') {
      setFindingsFilters({
        ...findingsFilters,
        issueCategories: [...DURATION_ISSUE_CATEGORIES],
        onlyWithSimilarMatch: false,
      });
    } else {
      setFindingsFilters({
        ...findingsFilters,
        issueCategories: [],
        onlyWithSimilarMatch: false,
      });
    }
  };

  const openFinding = async (findingId: string) => {
    const bundle = await qcWorker.getFindingDetail(findingId);
    setDetailBundle(bundle);
  };

  const handleReviewStatusChange = async (findingId: string, status: ReviewStatus) => {
    const updated = await qcWorker.updateReviewStatus(findingId, status);
    if (updated) {
      bumpQcDataVersion();
      setDetailBundle((prev) =>
        prev && prev.finding.id === findingId ? { ...prev, finding: updated } : prev
      );
      showNotice('success', `Check status updated to "${status}".`);
    }
  };

  const copyAdName = async (f: QcFinding) => {
    const text = f.adName || '';
    if (!text) return;
    try {
      await navigator.clipboard.writeText(text);
      setCopiedAdId(f.id);
      window.setTimeout(() => {
        setCopiedAdId((curr) => (curr === f.id ? null : curr));
      }, 1800);
    } catch {
      showNotice('info', `Ad Name: ${text}`);
    }
  };

  const handleExportCurrentTab = async () => {
    setIsExporting(true);
    setProgress({ active: true, percent: 20, stage: 'Preparing Excel checklist...' });
    try {
      const exported = await qcWorker.exportExcel(
        {
          scope: 'filtered',
          filters: findingsFilters,
          dashboardFilters,
          crossDateFilters,
        },
        (percent, stage) => setProgress({ active: true, percent, stage })
      );
      const blob = new Blob([exported.buffer.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = exported.filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showNotice('success', `Exported checklist "${exported.filename}".`);
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Failed to export checklist.');
    } finally {
      setIsExporting(false);
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const selectIssueGroup = (category: QcIssueCategory | null) => {
    if (category === null) {
      setFindingsFilters({ ...findingsFilters, issueCategories: [], onlyWithSimilarMatch: false });
      return;
    }
    const alreadySingleSelected =
      findingsFilters.issueCategories.length === 1 &&
      findingsFilters.issueCategories[0] === category;
    setFindingsFilters({
      ...findingsFilters,
      issueCategories: alreadySingleSelected ? [] : [category],
      onlyWithSimilarMatch: false,
    });
  };

  if (!hasRunQc) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 max-w-xl mx-auto mt-8 text-center space-y-3">
        <h2 className="text-base font-semibold text-slate-900">No QC Findings Yet</h2>
        <p className="text-xs text-slate-600">
          Upload your Daily TV Monitoring Excel file once in Dashboard &amp; Upload — Dashboard, QC
          Analysis, QC Findings, and Cross-Date Analysis all read from that same upload
          automatically.
        </p>
        <Link
          to="/dashboard"
          className="inline-flex px-4 py-2 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700"
        >
          Go to Dashboard &amp; Upload
        </Link>
      </div>
    );
  }

  const totalSessionFindings =
    (stats?.criticalErrors ?? 0) + (stats?.warnings ?? 0) + (stats?.infoFindings ?? 0);
  const scopedTotal = result?.unfilteredIssueTotal ?? totalSessionFindings;
  const categoryCounts = result?.categoryCounts ?? [];
  const activeGroup =
    findingsFilters.issueCategories.length === 1 ? findingsFilters.issueCategories[0] : null;

  const singleAppearanceCount =
    categoryCounts.find((c) => c.category === 'Single Appearance')?.count ?? 0;
  const durationMismatchCount = categoryCounts
    .filter((c) => DURATION_ISSUE_CATEGORIES.includes(c.category))
    .reduce((sum, c) => sum + c.count, 0);

  const hasSideFilters =
    findingsFilters.channels.length > 0 ||
    findingsFilters.brands.length > 0 ||
    findingsFilters.masterAdTypes.length > 0 ||
    findingsFilters.loggedAdTypes.length > 0 ||
    findingsFilters.severities.length > 0 ||
    findingsFilters.reviewStatuses.length > 0 ||
    Boolean(findingsFilters.dateFrom) ||
    Boolean(findingsFilters.dateTo) ||
    Boolean(findingsFilters.onlyWithSimilarMatch) ||
    Boolean(findingsFilters.adName.trim()) ||
    Boolean(findingsFilters.search.trim());

  const hasResettableFilters =
    hasSideFilters ||
    (activeTab === 'all' && findingsFilters.issueCategories.length > 0) ||
    (activeTab === 'duration_mismatch' &&
      findingsFilters.issueCategories.length !== DURATION_ISSUE_CATEGORIES.length);

  const handleResetFindingsFilters = () => {
    setFindingsFilters({
      ...DEFAULT_FINDINGS_FILTERS,
      issueCategories:
        activeTab === 'single_appearance'
          ? ['Single Appearance']
          : activeTab === 'duration_mismatch'
            ? [...DURATION_ISSUE_CATEGORIES]
            : [],
    });
    setPage(1);
  };

  const dateWindowLabel =
    stats?.minDate && stats?.maxDate
      ? stats.minDate === stats.maxDate
        ? stats.minDate
        : `${stats.minDate} to ${stats.maxDate}`
      : 'Active session';

  const currentRows = result?.rows ?? [];

  const isDurationSubSelected = (cats: QcIssueCategory[]) =>
    cats.length === findingsFilters.issueCategories.length &&
    cats.every((c) => findingsFilters.issueCategories.includes(c));

  return (
    <div className="space-y-4">
      {/* Sticky Header + Dedicated Tabs + Quick Search */}
      <div className="sticky top-0 z-20 -mx-4 lg:-mx-6 px-4 lg:px-6 pt-2.5 bg-slate-50/95 backdrop-blur-sm border-b border-slate-200/80 space-y-2.5">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-lg font-semibold text-slate-900">QC Findings &amp; TVC Checklists</h2>
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-0.5">
              <span className="font-mono">{dateWindowLabel}</span>
              <span aria-hidden="true">·</span>
              <span>
                {dailyFiles.length} file{dailyFiles.length === 1 ? '' : 's'}
              </span>
              <span aria-hidden="true">·</span>
              <span>
                {stats?.channelBreakdown.length ?? 0} channel
                {(stats?.channelBreakdown.length ?? 0) === 1 ? '' : 's'}
              </span>
              <span aria-hidden="true">·</span>
              <span>
                {masterMetadata
                  ? `Master: ${masterMetadata.filename}`
                  : 'Daily-only mode (Master optional)'}
              </span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              aria-label="Filter by Advertisement Type"
              value={
                findingsFilters.loggedAdTypes.length === 1
                  ? findingsFilters.loggedAdTypes[0]
                  : findingsFilters.loggedAdTypes.length > 1
                    ? '__multi__'
                    : ''
              }
              onChange={(e) => {
                const val = e.target.value;
                if (val === '__multi__') return;
                setFindingsFilters({
                  ...findingsFilters,
                  loggedAdTypes: val ? [val] : [],
                });
              }}
              className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500 text-slate-800"
            >
              <option value="">
                All Ad Types ({result?.availableLoggedAdTypes.length ?? 0})
              </option>
              {findingsFilters.loggedAdTypes.length > 1 && (
                <option value="__multi__">
                  {findingsFilters.loggedAdTypes.length} Ad Types Selected
                </option>
              )}
              {(result?.availableLoggedAdTypes ?? []).map((adType) => (
                <option key={adType} value={adType}>
                  {adType}
                </option>
              ))}
            </select>
            <input
              type="text"
              value={findingsFilters.search}
              onChange={(e) =>
                setFindingsFilters({ ...findingsFilters, search: e.target.value })
              }
              placeholder="Search ad, channel..."
              className="w-48 sm:w-56 px-3 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
            />
            <button
              type="button"
              disabled={isExporting || (result?.totalCount ?? 0) === 0}
              onClick={handleExportCurrentTab}
              className="px-3 py-1.5 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded hover:bg-slate-50 disabled:opacity-40 inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5 text-slate-500" />
              <span>Export Current Tab (.xlsx)</span>
            </button>
            <select
              value={pageSize}
              onChange={(e) => setPageSize(Number(e.target.value))}
              className="px-2 py-1.5 text-xs bg-white border border-slate-200 rounded font-mono"
            >
              <option value={50}>50 / page</option>
              <option value={100}>100 / page</option>
            </select>
            <button
              type="button"
              disabled={!hasResettableFilters}
              onClick={handleResetFindingsFilters}
              title="Reset active filters"
              className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded hover:bg-slate-100 hover:border-slate-300 disabled:opacity-45 disabled:cursor-not-allowed disabled:hover:bg-white inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
            >
              <RotateCcw className="w-3.5 h-3.5 text-slate-500" />
              <span>Reset Filters</span>
            </button>
          </div>
        </div>

        {/* Dedicated Workflow Tabs */}
        <div className="flex items-center gap-5 overflow-x-auto -mb-px">
          <button
            type="button"
            onClick={() => switchTab('all')}
            className={`pb-2 text-xs font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 flex items-center gap-2 ${
              activeTab === 'all'
                ? 'border-blue-600 text-blue-700'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <span>All Findings</span>
            <span className="font-mono tabular-nums text-[11px] text-slate-500">
              {scopedTotal.toLocaleString()}
            </span>
          </button>

          <button
            type="button"
            onClick={() => switchTab('single_appearance')}
            className={`pb-2 text-xs font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 flex items-center gap-2 ${
              activeTab === 'single_appearance'
                ? 'border-blue-600 text-blue-700'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <span>Single Appearance</span>
            <span className="font-mono tabular-nums text-[11px] text-slate-500">
              {singleAppearanceCount.toLocaleString()}
            </span>
          </button>

          <button
            type="button"
            onClick={() => switchTab('duration_mismatch')}
            className={`pb-2 text-xs font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 flex items-center gap-2 ${
              activeTab === 'duration_mismatch'
                ? 'border-blue-600 text-blue-700'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <span>Duration Mismatch</span>
            <span className="font-mono tabular-nums text-[11px] text-red-700">
              {durationMismatchCount.toLocaleString()}
            </span>
          </button>
        </div>
      </div>

      {/* ALL FINDINGS TAB HEADER STRIP */}
      {activeTab === 'all' && stats && (
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
          <div className="bg-white border border-slate-200 rounded-lg px-3.5 py-3">
            <span className="text-xs text-slate-500 block truncate">Daily Records Audited</span>
            <span className="text-xl font-semibold font-mono tabular-nums text-slate-900 mt-1 block">
              {stats.totalDailyRecords.toLocaleString()}
            </span>
            <span className="text-[11px] text-slate-500 mt-0.5 block truncate">
              Across {stats.channelBreakdown.length} channel
              {stats.channelBreakdown.length === 1 ? '' : 's'}
            </span>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg px-3.5 py-3">
            <span className="text-xs text-slate-500 block truncate">Total QC Findings</span>
            <span className="text-xl font-semibold font-mono tabular-nums text-slate-900 mt-1 block">
              {totalSessionFindings.toLocaleString()}
            </span>
            <span className="text-[11px] text-slate-500 mt-0.5 block truncate">
              {categoryCounts.length} error group{categoryCounts.length === 1 ? '' : 's'} in scope
            </span>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg px-3.5 py-3">
            <span className="text-xs text-slate-500 block truncate">Critical Errors</span>
            <span className="text-xl font-semibold font-mono tabular-nums text-red-700 mt-1 block">
              {stats.criticalErrors.toLocaleString()}
            </span>
            <span className="text-[11px] text-slate-500 mt-0.5 block truncate">
              Immediate verification
            </span>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg px-3.5 py-3">
            <span className="text-xs text-slate-500 block truncate">Warnings</span>
            <span className="text-xl font-semibold font-mono tabular-nums text-amber-700 mt-1 block">
              {stats.warnings.toLocaleString()}
            </span>
            <span className="text-[11px] text-slate-500 mt-0.5 block truncate">
              Low qty / tolerance alerts
            </span>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg px-3.5 py-3">
            <span className="text-xs text-slate-500 block truncate">
              {masterMetadata ? 'Matched to Master' : 'Info Notices'}
            </span>
            <span
              className={`text-xl font-semibold font-mono tabular-nums mt-1 block ${
                masterMetadata ? 'text-emerald-700' : 'text-sky-700'
              }`}
            >
              {masterMetadata
                ? stats.matchedRecords.toLocaleString()
                : stats.infoFindings.toLocaleString()}
            </span>
            <span className="text-[11px] text-slate-500 mt-0.5 block truncate">
              {masterMetadata
                ? `${stats.unmatchedRecords.toLocaleString()} unmatched`
                : 'Single-appearance logs'}
            </span>
          </div>
        </div>
      )}

      {/* ALL FINDINGS: Error Group Filter Bar */}
      {activeTab === 'all' && (
        <section className="bg-white border border-slate-200 rounded-lg p-3.5 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-xs font-semibold text-slate-900">Error Group Filter</h3>
              <p className="text-[11px] text-slate-500">
                Select an error type to filter the findings table below, or switch to the Single
                Appearance / Duration Mismatch tabs above for broadcast lookup cues.
              </p>
            </div>
            {findingsFilters.issueCategories.length > 0 && (
              <button
                type="button"
                onClick={() => selectIssueGroup(null)}
                className="text-xs font-medium text-blue-600 hover:text-blue-700 whitespace-nowrap shrink-0"
              >
                Show All Groups
              </button>
            )}
          </div>

          {categoryCounts.length === 0 ? (
            <div className="py-4 text-center text-xs text-slate-500 border border-dashed border-slate-200 rounded">
              No error groups match the current side filters.
            </div>
          ) : (
            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-2.5">
              <button
                type="button"
                onClick={() => selectIssueGroup(null)}
                className={`text-left rounded-lg border px-3 py-2.5 transition-colors flex flex-col justify-between ${
                  findingsFilters.issueCategories.length === 0
                    ? 'border-blue-600 bg-blue-50/70 ring-1 ring-blue-600'
                    : 'border-slate-200 bg-white hover:bg-slate-50'
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <span className="text-xs font-semibold text-slate-900 leading-snug">
                    All Errors
                  </span>
                  <span className="text-base font-semibold font-mono tabular-nums text-slate-900 leading-none">
                    {scopedTotal.toLocaleString()}
                  </span>
                </div>
                <div className="mt-2 space-y-1.5">
                  <span className="text-[11px] text-slate-600 block truncate">
                    {categoryCounts.length} active error type
                    {categoryCounts.length === 1 ? '' : 's'}
                  </span>
                  <div className="h-1 w-full bg-slate-100 rounded-full overflow-hidden">
                    <div className="h-full bg-blue-600 rounded-full w-full" />
                  </div>
                </div>
              </button>

              {categoryCounts.map((group) => {
                const isSelected =
                  activeGroup === group.category ||
                  findingsFilters.issueCategories.includes(group.category);
                const tone = getGroupTone(group);
                const sharePct =
                  scopedTotal > 0 ? Math.max(4, Math.round((group.count / scopedTotal) * 100)) : 0;

                return (
                  <button
                    key={group.category}
                    type="button"
                    onClick={() => selectIssueGroup(group.category)}
                    className={`text-left rounded-lg border px-3 py-2.5 transition-colors flex flex-col justify-between ${
                      isSelected
                        ? 'border-blue-600 bg-blue-50/70 ring-1 ring-blue-600'
                        : 'border-slate-200 bg-white hover:bg-slate-50'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <span className="text-xs font-semibold text-slate-900 leading-snug">
                        {group.category}
                      </span>
                      <span className="text-base font-semibold font-mono tabular-nums text-slate-900 leading-none">
                        {group.count.toLocaleString()}
                      </span>
                    </div>
                    <div className="mt-2 space-y-1.5">
                      <div className="flex items-center justify-between gap-1 text-[11px]">
                        <span className={`font-medium truncate ${tone.textClass}`}>
                          {tone.label}
                        </span>
                        <span className="font-mono tabular-nums text-slate-500 shrink-0">
                          {scopedTotal > 0 ? Math.round((group.count / scopedTotal) * 100) : 0}%
                        </span>
                      </div>
                      <div className="h-1 w-full bg-slate-100 rounded-full overflow-hidden">
                        <div
                          className={`h-full rounded-full ${tone.barClass}`}
                          style={{ width: `${sharePct}%` }}
                        />
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          )}

          {(hasSideFilters || findingsFilters.issueCategories.length > 0) && (
            <div className="pt-2 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-medium text-slate-800">Active Scope:</span>
                {findingsFilters.issueCategories.length > 0 && (
                  <span>Group: {findingsFilters.issueCategories.join(', ')}</span>
                )}
                {findingsFilters.channels.length > 0 && (
                  <span>· Channel: {findingsFilters.channels.join(', ')}</span>
                )}
                {findingsFilters.brands.length > 0 && (
                  <span>· Brand: {findingsFilters.brands.length} selected</span>
                )}
                {findingsFilters.severities.length > 0 && (
                  <span>· Severity: {findingsFilters.severities.join(', ')}</span>
                )}
                {findingsFilters.adName.trim() && (
                  <span>· Ad Name: &ldquo;{findingsFilters.adName.trim()}&rdquo;</span>
                )}
                {findingsFilters.search.trim() && (
                  <span>· Search: &ldquo;{findingsFilters.search.trim()}&rdquo;</span>
                )}
              </div>
              <button
                type="button"
                onClick={() => setFindingsFilters({ ...DEFAULT_FINDINGS_FILTERS })}
                className="font-medium text-blue-600 hover:text-blue-700 whitespace-nowrap shrink-0"
              >
                Reset All Filters
              </button>
            </div>
          )}
        </section>
      )}

      {/* DURATION MISMATCH DEDICATED SUB-FILTER BAR */}
      {activeTab === 'duration_mismatch' && (
        <section className="bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
          <div className="space-y-0.5">
            <h3 className="text-xs font-semibold text-slate-900">
              Duration Mismatch Verification List
            </h3>
            <p className="text-[11px] text-slate-500">
              Channel, telecast time, Ad Name, and actual vs. expected duration for quick external
              checking.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-1.5 shrink-0">
            {[
              { label: 'All Duration Issues', cats: [...DURATION_ISSUE_CATEGORIES] },
              {
                label:
                  settings.tvcDurationToleranceSec === 0
                    ? 'TVC (0s Strict)'
                    : `TVC (±${settings.tvcDurationToleranceSec}s)`,
                cats: ['TVC Duration Mismatch'] as QcIssueCategory[],
              },
              { label: 'Non-TVC', cats: ['Non-TVC Duration Warning'] as QcIssueCategory[] },
              { label: 'Malformed', cats: ['Malformed Duration'] as QcIssueCategory[] },
            ].map((opt) => {
              const selected = isDurationSubSelected(opt.cats);
              return (
                <button
                  key={opt.label}
                  type="button"
                  onClick={() =>
                    setFindingsFilters({
                      ...findingsFilters,
                      issueCategories: opt.cats,
                      onlyWithSimilarMatch: false,
                    })
                  }
                  className={`px-2.5 py-1.5 text-xs font-medium rounded border whitespace-nowrap ${
                    selected
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {opt.label}
                </button>
              );
            })}
          </div>
        </section>
      )}

      {/* MAIN TABLE AREA */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="overflow-x-auto">
          {activeTab === 'single_appearance' ? (
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel Name</th>
                  <th className="py-2.5 px-3 font-medium whitespace-nowrap">Time</th>
                  <th className="py-2.5 px-3 font-medium whitespace-nowrap">Ad Name</th>
                  <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                    Duration + Expected
                  </th>
                  <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap w-14">
                    Details
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {currentRows.length === 0 ? (
                  <tr>
                    <td colSpan={5} className="py-10 text-center text-slate-500">
                      No Single Appearance findings match your active filters.
                    </td>
                  </tr>
                ) : (
                  currentRows.map((f) => {
                    const multiInfo = result?.multiIssueMap?.[f.id];
                    const hasDurationDiff = f.durationDiffSec !== null && f.durationDiffSec !== 0;
                    const endTime = getFindingEndTime(f);

                    return (
                      <tr key={f.id} className="hover:bg-slate-50/80 align-top">
                        <td className="py-2.5 px-3 font-semibold text-slate-900 whitespace-nowrap">
                          {f.channelName}
                        </td>
                        <td className="py-2.5 px-3 font-mono tabular-nums whitespace-nowrap">
                          <div className="text-slate-900 font-medium">
                            <span className="text-[11px] font-sans text-slate-500 mr-1">Start:</span>
                            {f.telecastTime || '—'}
                          </div>
                          <div className="text-[11px] text-slate-600 mt-0.5">
                            <span className="font-sans text-slate-500 mr-1">End:</span>
                            {endTime || '—'}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 max-w-[380px]">
                          <div className="flex items-start gap-2">
                            <span className="font-semibold text-slate-900 break-words">
                              {f.adName}
                            </span>
                            <button
                              type="button"
                              onClick={() => copyAdName(f)}
                              title="Copy Ad Name"
                              className="inline-flex items-center gap-1 text-[11px] font-medium text-blue-600 hover:text-blue-700 whitespace-nowrap shrink-0 mt-0.5"
                            >
                              {copiedAdId === f.id ? (
                                <>
                                  <Check className="w-3 h-3" />
                                  <span>Copied</span>
                                </>
                              ) : (
                                <>
                                  <Copy className="w-3 h-3" />
                                  <span>Copy</span>
                                </>
                              )}
                            </button>
                          </div>
                          {f.loggedAdType && (
                            <div className="text-[11px] text-slate-500 mt-0.5">
                              {f.loggedAdType}
                            </div>
                          )}
                          {multiInfo && (
                            <div className="text-[11px] font-medium text-amber-800 mt-0.5">
                              + Also: {multiInfo.otherCategories.join(', ')}
                            </div>
                          )}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                          <div className="text-slate-900 font-semibold">
                            {f.actualDurationSec !== null
                              ? `${f.actualDurationSec}s`
                              : f.actualDurationFormatted}
                          </div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            Expected:{' '}
                            {f.expectedDurationSec !== null ? `${f.expectedDurationSec}s` : '—'}
                            {hasDurationDiff ? ` (${f.durationDiffFormatted})` : ''}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => openFinding(f.id)}
                            title="Inspect full record details"
                            className="p-1 text-slate-500 hover:text-blue-600 rounded hover:bg-slate-100"
                          >
                            <Eye className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          ) : activeTab === 'duration_mismatch' ? (
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel Name</th>
                  <th className="py-2.5 px-3 font-medium whitespace-nowrap">Time</th>
                  <th className="py-2.5 px-3 font-medium whitespace-nowrap">Ad Name</th>
                  <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                    Duration + Expected
                  </th>
                  <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap w-14">
                    Details
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {currentRows.length === 0 ? (
                  <tr>
                    <td colSpan={5} className="py-10 text-center text-slate-500">
                      No Duration Mismatch findings match your active filters.
                    </td>
                  </tr>
                ) : (
                  currentRows.map((f) => {
                    const isCriticalDur = f.severity === 'critical';
                    const endTime = getFindingEndTime(f);

                    return (
                      <tr key={f.id} className="hover:bg-slate-50/80 align-top">
                        <td className="py-2.5 px-3 font-semibold text-slate-900 whitespace-nowrap">
                          {f.channelName}
                        </td>
                        <td className="py-2.5 px-3 font-mono tabular-nums whitespace-nowrap">
                          <div className="text-slate-900 font-medium">
                            <span className="text-[11px] font-sans text-slate-500 mr-1">Start:</span>
                            {f.telecastTime || '—'}
                          </div>
                          <div className="text-[11px] text-slate-600 mt-0.5">
                            <span className="font-sans text-slate-500 mr-1">End:</span>
                            {endTime || '—'}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 max-w-[360px]">
                          <div className="flex items-start gap-2">
                            <span className="font-semibold text-slate-900 break-words">
                              {f.adName}
                            </span>
                            <button
                              type="button"
                              onClick={() => copyAdName(f)}
                              title="Copy Ad Name"
                              className="inline-flex items-center gap-1 text-[11px] font-medium text-blue-600 hover:text-blue-700 whitespace-nowrap shrink-0 mt-0.5"
                            >
                              {copiedAdId === f.id ? (
                                <>
                                  <Check className="w-3 h-3" />
                                  <span>Copied</span>
                                </>
                              ) : (
                                <>
                                  <Copy className="w-3 h-3" />
                                  <span>Copy</span>
                                </>
                              )}
                            </button>
                          </div>
                          <div className="text-[11px] text-slate-500 mt-0.5 break-words">
                            Master: {f.masterAdType} · Log: {f.loggedAdType || '—'}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                          <div className="flex items-center justify-end gap-2">
                            <span className="text-slate-900 font-semibold">
                              {f.actualDurationSec !== null
                                ? `${f.actualDurationSec}s`
                                : f.actualDurationFormatted}
                            </span>
                            <span
                              className={`font-semibold ${
                                isCriticalDur ? 'text-red-700' : 'text-amber-700'
                              }`}
                            >
                              ({f.durationDiffFormatted})
                            </span>
                          </div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            Expected:{' '}
                            {f.expectedDurationSec !== null ? `${f.expectedDurationSec}s` : '—'}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => openFinding(f.id)}
                            title="Inspect full record details"
                            className="p-1 text-slate-500 hover:text-blue-600 rounded hover:bg-slate-100"
                          >
                            <Eye className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          ) : (
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  {columnVisibility.adName && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Advertisement Name</th>
                  )}
                  {columnVisibility.company && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Company</th>
                  )}
                  {columnVisibility.channelName && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel</th>
                  )}
                  {columnVisibility.adDate && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Date</th>
                  )}
                  {columnVisibility.masterAdType && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Master Ad Type</th>
                  )}
                  {columnVisibility.loggedAdType && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Logged Ad Type</th>
                  )}
                  {columnVisibility.expectedDuration && (
                    <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                      Expected Dur.
                    </th>
                  )}
                  {columnVisibility.actualDuration && (
                    <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                      Actual Dur.
                    </th>
                  )}
                  {columnVisibility.difference && (
                    <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                      Difference
                    </th>
                  )}
                  {columnVisibility.appearanceCount && (
                    <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">Count</th>
                  )}
                  {columnVisibility.issueCategory && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">QC Issue</th>
                  )}
                  {columnVisibility.severity && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Severity</th>
                  )}
                  {columnVisibility.reviewStatus && (
                    <th className="py-2.5 px-3 font-medium whitespace-nowrap">Check Status</th>
                  )}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {!result || result.rows.length === 0 ? (
                  <tr>
                    <td colSpan={13} className="py-10 text-center text-slate-500">
                      No findings match your active filters.
                    </td>
                  </tr>
                ) : (
                  result.rows.map((f) => {
                    const multiInfo = result.multiIssueMap?.[f.id];
                    const rowHighlightClass = multiInfo
                      ? multiInfo.maxSeverity === 'critical'
                        ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                        : multiInfo.maxSeverity === 'warning'
                          ? 'bg-amber-200/75 hover:bg-amber-200 text-amber-950'
                          : 'bg-sky-100/80 hover:bg-sky-100 text-sky-950'
                      : 'hover:bg-slate-50/80';
                    const hasNonZeroDiff =
                      f.durationDiffSec !== null &&
                      f.durationDiffSec !== 0 &&
                      (Boolean(multiInfo) ||
                        f.issueCategory === 'TVC Duration Mismatch' ||
                        f.issueCategory === 'Non-TVC Duration Warning');
                    const diffToneClass = hasNonZeroDiff
                      ? multiInfo?.maxSeverity === 'warning' ||
                        f.issueCategory === 'Non-TVC Duration Warning'
                        ? 'font-semibold text-amber-950 bg-amber-300/70'
                        : 'font-semibold text-red-950 bg-red-300/70'
                      : 'text-slate-700';

                    return (
                      <tr key={f.id} className={`transition-colors ${rowHighlightClass}`}>
                        {columnVisibility.adName && (
                          <td className="py-2 px-3 font-medium text-slate-900 max-w-[200px] truncate">
                            {f.adName}
                          </td>
                        )}
                        {columnVisibility.company && (
                          <td className="py-2 px-3 text-slate-700 max-w-[150px] truncate">
                            {f.company || '—'}
                          </td>
                        )}
                        {columnVisibility.channelName && (
                          <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                            {f.channelName}
                          </td>
                        )}
                        {columnVisibility.adDate && (
                          <td className="py-2 px-3 font-mono text-slate-600 whitespace-nowrap">
                            {f.adDate || '—'}
                          </td>
                        )}
                        {columnVisibility.masterAdType && (
                          <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                            {f.masterAdType}
                          </td>
                        )}
                        {columnVisibility.loggedAdType && (
                          <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                            {f.loggedAdType || '—'}
                          </td>
                        )}
                        {columnVisibility.expectedDuration && (
                          <td className="py-2 px-3 font-mono text-right text-slate-700 whitespace-nowrap">
                            {f.expectedDurationSec !== null ? `${f.expectedDurationSec}s` : '—'}
                          </td>
                        )}
                        {columnVisibility.actualDuration && (
                          <td className="py-2 px-3 font-mono text-right text-slate-900 whitespace-nowrap">
                            {f.actualDurationSec !== null
                              ? `${f.actualDurationSec}s`
                              : f.actualDurationFormatted}
                          </td>
                        )}
                        {columnVisibility.difference && (
                          <td
                            className={`py-2 px-3 font-mono text-right whitespace-nowrap ${diffToneClass}`}
                          >
                            {f.durationDiffFormatted}
                          </td>
                        )}
                        {columnVisibility.appearanceCount && (
                          <td className="py-2 px-3 font-mono text-right text-slate-700 whitespace-nowrap">
                            {f.appearanceCount}
                          </td>
                        )}
                        {columnVisibility.issueCategory && (
                          <td className="py-2 px-3 font-medium text-slate-800 whitespace-nowrap">
                            <div>{f.issueCategory}</div>
                            {multiInfo && (
                              <div
                                className={`text-[11px] font-semibold mt-0.5 ${
                                  multiInfo.maxSeverity === 'critical'
                                    ? 'text-red-900'
                                    : multiInfo.maxSeverity === 'warning'
                                      ? 'text-amber-900'
                                      : 'text-sky-900'
                                }`}
                              >
                                + Also: {multiInfo.otherCategories.join(', ')}
                              </div>
                            )}
                          </td>
                        )}
                        {columnVisibility.severity && (
                          <td className="py-2 px-3 whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => openFinding(f.id)}
                              title="Click to inspect finding details"
                              className="inline-flex items-center hover:underline underline-offset-2 focus:outline-none focus-visible:ring-1 focus-visible:ring-blue-500 rounded cursor-pointer"
                            >
                              <SeverityText severity={f.severity} />
                            </button>
                          </td>
                        )}
                        {columnVisibility.reviewStatus && (
                          <td className="py-2 px-3 whitespace-nowrap text-slate-700">
                            {f.reviewStatus}
                          </td>
                        )}
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          )}
        </div>

        {/* Pagination Footer */}
        <div className="px-4 py-2.5 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
          <span className="font-mono">
            {result ? `${result.totalCount.toLocaleString()} matching findings` : '0 findings'} ·
            Page {result?.page ?? 1} of {result?.totalPages ?? 1}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={!result || page <= 1}
              onClick={() => setPage((p) => Math.max(1, p - 1))}
              className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
            >
              Previous
            </button>
            <button
              type="button"
              disabled={!result || page >= (result?.totalPages ?? 1)}
              onClick={() => setPage((p) => Math.min(result?.totalPages ?? 1, p + 1))}
              className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
            >
              Next
            </button>
          </div>
        </div>
      </div>

      {/* Finding Investigation Drawer */}
      {detailBundle && (
        <div className="fixed inset-0 z-50 flex justify-end bg-slate-900/40">
          <div className="bg-white w-full max-w-2xl h-full border-l border-slate-200 flex flex-col overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4">
              <div className="min-w-0">
                <div className="flex items-center gap-2 text-xs text-slate-500">
                  <SeverityText severity={detailBundle.finding.severity} />
                  <span>·</span>
                  <span className="font-medium text-slate-800">
                    {detailBundle.finding.issueCategory}
                  </span>
                  <span>·</span>
                  <span className="font-mono">{detailBundle.finding.id}</span>
                </div>
                <h3 className="text-base font-semibold text-slate-900 mt-0.5 truncate">
                  {detailBundle.finding.adName}
                </h3>
                <p className="text-xs text-slate-500">
                  {detailBundle.finding.company || '—'} · {detailBundle.finding.channelName} ·{' '}
                  <span className="font-mono">
                    {detailBundle.finding.adDate} {detailBundle.finding.telecastTime || '—'}
                    {getFindingEndTime(detailBundle.finding)
                      ? ` – ${getFindingEndTime(detailBundle.finding)}`
                      : ''}
                  </span>
                </p>
              </div>
              <div className="flex items-center gap-1.5 shrink-0">
                <button
                  type="button"
                  onClick={() => copyAdName(detailBundle.finding)}
                  className="px-2.5 py-1 text-xs font-medium text-blue-600 bg-blue-50 border border-blue-200 rounded hover:bg-blue-100 inline-flex items-center gap-1"
                >
                  {copiedAdId === detailBundle.finding.id ? (
                    <>
                      <Check className="w-3.5 h-3.5" />
                      <span>Copied</span>
                    </>
                  ) : (
                    <>
                      <Copy className="w-3.5 h-3.5" />
                      <span>Copy Ad Name</span>
                    </>
                  )}
                </button>
                <button
                  type="button"
                  onClick={() => setDetailBundle(null)}
                  className="p-1.5 text-slate-500 hover:text-slate-900 rounded hover:bg-slate-100"
                  aria-label="Close detail inspector"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-5 text-xs">
              {/* Review / Check-Off Controls */}
              <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5 flex flex-wrap items-center justify-between gap-3">
                <div>
                  <span className="block font-semibold text-slate-800">Check Status</span>
                  <span className="text-slate-500">
                    Current: {detailBundle.finding.reviewStatus}
                  </span>
                </div>
                <div className="flex flex-wrap gap-1.5">
                  {REVIEW_STATUSES.map((status) => (
                    <button
                      key={status}
                      type="button"
                      onClick={() => handleReviewStatusChange(detailBundle.finding.id, status)}
                      className={`px-3 py-1.5 rounded text-xs font-medium border transition-colors ${
                        detailBundle.finding.reviewStatus === status
                          ? 'bg-blue-600 text-white border-blue-600'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                      }`}
                    >
                      {status}
                    </button>
                  ))}
                </div>
              </div>

              {/* QC Explanation */}
              <div className="space-y-1.5">
                <h4 className="font-semibold text-slate-900">QC Explanation</h4>
                <p className="text-slate-700 leading-relaxed bg-white border border-slate-200 rounded p-3">
                  {detailBundle.finding.explanation}
                </p>
              </div>

              {result?.multiIssueMap?.[detailBundle.finding.id] && (
                <div className="bg-red-50 border border-red-200 rounded p-3 space-y-1">
                  <span className="font-semibold text-red-900 block">
                    Co-occurring QC Issues on This Broadcast Spot
                  </span>
                  <span className="text-red-800 block">
                    Also flagged for:{' '}
                    {result.multiIssueMap[detailBundle.finding.id].otherCategories.join(', ')}
                  </span>
                </div>
              )}

              {/* Expected vs Actual + Source Excel Provenance */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="border border-slate-200 rounded p-3 space-y-1">
                  <span className="text-slate-500 block">Expected Value</span>
                  <span className="font-mono font-semibold text-slate-900">
                    {detailBundle.finding.expectedValue}
                  </span>
                </div>
                <div className="border border-slate-200 rounded p-3 space-y-1">
                  <span className="text-slate-500 block">Actual Value</span>
                  <span className="font-mono font-semibold text-red-700">
                    {detailBundle.finding.actualValue}
                  </span>
                </div>
              </div>

              <div className="border border-slate-200 rounded p-3 grid grid-cols-3 gap-2">
                <div>
                  <span className="text-slate-500 block">Source Filename</span>
                  <span className="font-medium text-slate-900 break-all">
                    {detailBundle.finding.sourceFile}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Worksheet</span>
                  <span className="font-medium text-slate-900">
                    {detailBundle.finding.sheetName}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Original Excel Row</span>
                  <span className="font-mono font-semibold text-slate-900">
                    Row {detailBundle.finding.excelRow}
                  </span>
                </div>
              </div>

              {/* Master vs Daily All-Field Comparison */}
              <div className="space-y-2">
                <h4 className="font-semibold text-slate-900">
                  Master Reference vs. Daily Broadcast Record
                </h4>
                <div className="border border-slate-200 rounded overflow-hidden">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                      <tr>
                        <th className="py-2 px-3 font-medium">Field</th>
                        <th className="py-2 px-3 font-medium">Master Record</th>
                        <th className="py-2 px-3 font-medium">Daily Record</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {(
                        [
                          [
                            'Channel Name',
                            detailBundle.masterRecord?.channelName,
                            detailBundle.dailyRecord.channelName,
                          ],
                          [
                            'Company',
                            detailBundle.masterRecord?.company,
                            detailBundle.dailyRecord.company,
                          ],
                          [
                            'Ad_Name',
                            detailBundle.masterRecord?.adName,
                            detailBundle.dailyRecord.adName,
                          ],
                          [
                            'Ad_Type',
                            detailBundle.masterRecord?.adType,
                            detailBundle.dailyRecord.adType,
                          ],
                          [
                            'duration',
                            detailBundle.masterRecord?.durationSec !== null &&
                            detailBundle.masterRecord?.durationSec !== undefined
                              ? `${detailBundle.masterRecord.durationSec}s`
                              : '—',
                            detailBundle.dailyRecord.durationSec !== null
                              ? `${detailBundle.dailyRecord.durationSec}s`
                              : detailBundle.dailyRecord.durationFormatted,
                          ],
                          [
                            'Ad_Date',
                            detailBundle.masterRecord?.adDate,
                            detailBundle.dailyRecord.adDate,
                          ],
                          [
                            'Telecast_Time',
                            detailBundle.masterRecord?.telecastTime,
                            detailBundle.dailyRecord.telecastTime,
                          ],
                          ['Peak', detailBundle.masterRecord?.peak, detailBundle.dailyRecord.peak],
                          [
                            'Program_Type',
                            detailBundle.masterRecord?.programType,
                            detailBundle.dailyRecord.programType,
                          ],
                          [
                            'Program_Name',
                            detailBundle.masterRecord?.programName,
                            detailBundle.dailyRecord.programName,
                          ],
                          [
                            'Ad_Qty',
                            detailBundle.masterRecord?.adQtyRaw,
                            detailBundle.dailyRecord.adQtyRaw,
                          ],
                        ] as const
                      ).map(([field, mVal, dVal]) => (
                        <tr key={field}>
                          <td className="py-1.5 px-3 font-medium text-slate-600">{field}</td>
                          <td className="py-1.5 px-3 font-mono text-slate-800">{mVal || '—'}</td>
                          <td className="py-1.5 px-3 font-mono text-slate-900">{dVal || '—'}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Related Broadcast Records */}
              {detailBundle.relatedRecords.length > 0 && (
                <div className="space-y-2">
                  <h4 className="font-semibold text-slate-900">
                    Related Daily Broadcast Records ({detailBundle.relatedRecords.length})
                  </h4>
                  <div className="border border-slate-200 rounded overflow-x-auto">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                        <tr>
                          <th className="py-1.5 px-2.5 font-medium">File</th>
                          <th className="py-1.5 px-2.5 font-medium">Row</th>
                          <th className="py-1.5 px-2.5 font-medium">Date</th>
                          <th className="py-1.5 px-2.5 font-medium">Time</th>
                          <th className="py-1.5 px-2.5 font-medium">Type</th>
                          <th className="py-1.5 px-2.5 font-medium text-right">Duration</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {detailBundle.relatedRecords.map((r) => {
                          const relEnd = computeEndTimeFromStartAndDuration(
                            r.telecastSeconds,
                            r.durationSec
                          );
                          return (
                            <tr key={r.id}>
                              <td className="py-1.5 px-2.5 truncate max-w-[140px]">{r.sourceFile}</td>
                              <td className="py-1.5 px-2.5 font-mono">{r.excelRow}</td>
                              <td className="py-1.5 px-2.5 font-mono">{r.adDate}</td>
                              <td className="py-1.5 px-2.5 font-mono whitespace-nowrap">
                                {r.telecastTime || '—'}
                                {relEnd ? ` – ${relEnd}` : ''}
                              </td>
                              <td className="py-1.5 px-2.5">{r.adType}</td>
                              <td className="py-1.5 px-2.5 font-mono text-right">
                                {r.durationSec !== null ? `${r.durationSec}s` : r.durationFormatted}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
