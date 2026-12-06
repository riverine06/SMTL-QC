import {
  AlertCircle,
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Play,
  Trash2,
  Upload,
} from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import type { QueuedDailyItem } from '../context/QcWorkspaceContext';
import { useQcWorkspace } from '../context/QcWorkspaceContext';
import { REQUIRED_COLUMNS } from '../engine/normalize';
import type { DailyFileSummary, DailyRecord, DashboardStats, QcIssueCategory } from '../types/qc';
import { qcWorker } from '../workers/qcWorkerClient';

export function DashboardPage() {
  const navigate = useNavigate();
  const {
    masterMetadata,
    settings,
    dailyFiles,
    setDailyFiles,
    queuedDailyFiles,
    setQueuedDailyFiles,
    hasRunQc,
    setHasRunQc,
    setQcRunSummary,
    qcDataVersion,
    bumpQcDataVersion,
    setQcExecutionResult,
    dashboardFilters,
    setFindingsFilters,
    findingsFilters,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  const fileInputRef = useRef<HTMLInputElement>(null);
  const [expandedFileId, setExpandedFileId] = useState<string | null>(null);
  const [isRunning, setIsRunning] = useState(false);
  const [stats, setStats] = useState<DashboardStats | null>(null);

  useEffect(() => {
    if (!hasRunQc) {
      setStats(null);
      return;
    }
    let cancelled = false;
    qcWorker.getDashboardStats(dashboardFilters).then((res) => {
      if (!cancelled) setStats(res);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunQc, qcDataVersion, dashboardFilters]);

  const executeDailyQc = async (items: QueuedDailyItem[], redirectToFindings = false) => {
    const valid = items.filter((q) => q.parsed.valid && q.parsed.summary);
    if (valid.length === 0) {
      setDailyFiles([]);
      setHasRunQc(false);
      setQcRunSummary(null);
      bumpQcDataVersion();
      return;
    }

    setIsRunning(true);
    setProgress({ active: true, percent: 15, stage: 'Running automated QC validation...' });
    try {
      const filesPayload: Array<{ summary: DailyFileSummary; records: DailyRecord[] }> = valid.map(
        (q) => ({
          summary: q.parsed.summary!,
          records: q.parsed.records,
        })
      );

      setDailyFiles(filesPayload.map((f) => f.summary));
      const res = await qcWorker.confirmAndRunQc(filesPayload, settings, (percent, stage) =>
        setProgress({ active: true, percent, stage })
      );
      setQcExecutionResult({
        ...res,
        ranAt: new Date().toISOString(),
      });
      showNotice(
        'success',
        `QC completed: ${res.totalDailyRecords.toLocaleString()} daily records audited (${res.totalFindings.toLocaleString()} findings).`
      );
      if (redirectToFindings) {
        navigate('/qc-findings');
      }
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'QC execution failed.');
    } finally {
      setIsRunning(false);
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const handleFilesAdded = async (fileList: FileList | File[]) => {
    const arr = Array.from(fileList);
    if (arr.length === 0) return;

    setProgress({ active: true, percent: 10, stage: `Reading ${arr.length} daily Excel file(s)...` });
    try {
      const payloads: Array<{ fileId: string; filename: string; buffer: ArrayBuffer }> = [];
      for (let i = 0; i < arr.length; i++) {
        const f = arr[i];
        const buffer = await f.arrayBuffer();
        payloads.push({
          fileId: `df_${Date.now()}_${i}`,
          filename: f.name,
          buffer,
        });
      }

      const existingHashes = queuedDailyFiles
        .map((q) => q.parsed.summary?.fileHash)
        .filter((h): h is string => Boolean(h));
      const existingFilenames = queuedDailyFiles.map((q) => q.filename);

      const results = await qcWorker.parseDailyFiles(
        payloads,
        existingHashes,
        existingFilenames,
        (percent, stage) => setProgress({ active: true, percent, stage })
      );

      const nextQueued = [...queuedDailyFiles, ...results];
      setQueuedDailyFiles(nextQueued);
      await executeDailyQc(nextQueued, false);
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Failed to parse daily files.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const removeQueued = async (fileId: string) => {
    const nextQueued = queuedDailyFiles.filter((q) => q.fileId !== fileId);
    setQueuedDailyFiles(nextQueued);
    await executeDailyQc(nextQueued, false);
  };

  const jumpToCategories = (categories: QcIssueCategory[]) => {
    setFindingsFilters({
      ...findingsFilters,
      issueCategories: categories,
      onlyWithSimilarMatch: false,
    });
    navigate('/qc-findings');
  };

  const validQueued = queuedDailyFiles.filter((q) => q.parsed.valid && q.parsed.summary);
  const totalQueuedRecords = validQueued.reduce(
    (acc, q) => acc + (q.parsed.summary?.recordCount ?? 0),
    0
  );

  const kpis: Array<{
    label: string;
    value: number;
    tone: string;
    targetCategories?: QcIssueCategory[];
  }> = stats
    ? [
        { label: 'Total Daily Records', value: stats.totalDailyRecords, tone: 'text-slate-900' },
        { label: 'Matched Advertisements', value: stats.matchedRecords, tone: 'text-emerald-700' },
        {
          label: 'Unmatched Advertisements',
          value: stats.unmatchedRecords,
          tone: 'text-amber-700',
          targetCategories: ['Unmatched Advertisement'],
        },
        { label: 'Critical Errors', value: stats.criticalErrors, tone: 'text-red-700' },
        { label: 'Warnings', value: stats.warnings, tone: 'text-amber-700' },
        {
          label: 'Type Mismatches',
          value: stats.typeMismatches,
          tone: 'text-red-700',
          targetCategories: ['Type Mismatch'],
        },
        {
          label: 'Duration Mismatches',
          value: stats.durationMismatches,
          tone: 'text-red-700',
          targetCategories: ['TVC Duration Mismatch', 'Non-TVC Duration Warning', 'Malformed Duration'],
        },
        {
          label: 'Single-Appearance Ads',
          value: stats.singleAppearanceAds,
          tone: 'text-slate-900',
          targetCategories: ['Single Appearance'],
        },
        {
          label: 'Low-Quantity Ads',
          value: stats.lowQuantityAds,
          tone: 'text-amber-700',
          targetCategories: ['Low Quantity'],
        },
        {
          label: 'Duplicate Entries',
          value: stats.duplicateEntries,
          tone: 'text-red-700',
          targetCategories: ['Exact Duplicate', 'Potential Duplicate'],
        },
      ]
    : [];

  return (
    <div className="space-y-6">
      {/* Header Row */}
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">
            Daily Upload &amp; QC Operations Dashboard
          </h2>
          <p className="text-xs text-slate-500">
            {stats?.minDate && stats?.maxDate
              ? `Monitoring window: ${stats.minDate} to ${stats.maxDate}`
              : masterMetadata
                ? `Master dataset active: ${masterMetadata.filename}`
                : 'Upload daily TV monitoring Excel reports — validation and dashboard metrics update automatically'}
            {dailyFiles.length > 0 &&
              ` · ${dailyFiles.length} daily file${dailyFiles.length === 1 ? '' : 's'} active`}
            {dashboardFilters.channels.length > 0 &&
              ` · ${dashboardFilters.channels.length} channel filter(s)`}
            {dashboardFilters.brands.length > 0 &&
              ` · ${dashboardFilters.brands.length} brand filter(s)`}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {validQueued.length > 0 && (
            <button
              type="button"
              disabled={isRunning}
              onClick={() => executeDailyQc(queuedDailyFiles, true)}
              className="px-3.5 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded hover:bg-slate-50 disabled:opacity-50 flex items-center gap-1.5 whitespace-nowrap"
            >
              <Play className="w-3.5 h-3.5" />
              <span>Re-run &amp; Open Findings ({totalQueuedRecords.toLocaleString()} rows)</span>
            </button>
          )}
          {hasRunQc && stats && (
            <Link
              to="/qc-findings"
              className="px-3.5 py-2 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700 inline-flex items-center gap-1.5 whitespace-nowrap"
            >
              <span>Inspect QC Findings</span>
              <ArrowRight className="w-3.5 h-3.5" />
            </Link>
          )}
        </div>
      </div>

      {/* Master Optional Notice */}
      {!masterMetadata && (
        <div className="bg-amber-50 border border-amber-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3 text-xs text-amber-900">
          <span>
            No Master dataset uploaded yet. Daily QC checks Duplicates (same entry at same time in
            same channel), Single Appearance, Low Quantity, Malformed Durations, and Cross-Date
            anomalies. Upload Master in Settings to enable Type Mismatch &amp; Master Duration
            checks.
          </span>
          <Link
            to="/settings"
            className="font-semibold text-amber-950 underline hover:no-underline whitespace-nowrap"
          >
            Upload Master in Settings →
          </Link>
        </div>
      )}

      <input
        ref={fileInputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          if (e.target.files) handleFilesAdded(e.target.files);
          e.target.value = '';
        }}
      />

      {/* Multi-file Dropzone */}
      <div
        onDragOver={(e) => e.preventDefault()}
        onDrop={(e) => {
          e.preventDefault();
          if (e.dataTransfer.files) handleFilesAdded(e.dataTransfer.files);
        }}
        className="bg-white border border-dashed border-slate-300 rounded-lg px-5 py-4 flex flex-wrap items-center justify-between gap-4"
      >
        <div className="flex items-start gap-3 min-w-0 flex-1">
          <Upload className="w-5 h-5 text-slate-400 shrink-0 mt-0.5" />
          <div className="min-w-0 space-y-0.5">
            <p className="text-xs font-medium text-slate-900">
              Drag and drop Daily Monitoring Excel report(s) — validation runs automatically on
              upload
            </p>
            <p className="text-[11px] text-slate-500">
              Required: <span className="font-mono">{REQUIRED_COLUMNS.join(' · ')}</span>
            </p>
          </div>
        </div>
        <button
          type="button"
          onClick={() => fileInputRef.current?.click()}
          className="px-3.5 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 border border-slate-300 rounded hover:bg-slate-200 shrink-0"
        >
          Browse Daily Excel Files
        </button>
      </div>

      {/* Loaded Daily Files Panel */}
      {queuedDailyFiles.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-900">
              Loaded Daily Files ({queuedDailyFiles.length})
            </h3>
            <button
              type="button"
              onClick={() => {
                setQueuedDailyFiles([]);
                executeDailyQc([], false);
              }}
              className="text-xs text-slate-600 hover:text-slate-900"
            >
              Clear Files
            </button>
          </div>

          <div className="divide-y divide-slate-200">
            {queuedDailyFiles.map((item) => {
              const s = item.parsed.summary;
              const isExpanded = expandedFileId === item.fileId;
              return (
                <div key={item.fileId} className="p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div className="flex items-start gap-2.5 min-w-0">
                      {!item.parsed.valid ? (
                        <AlertCircle className="w-4 h-4 text-red-600 mt-0.5 shrink-0" />
                      ) : s?.isDuplicateFile ? (
                        <AlertTriangle className="w-4 h-4 text-amber-600 mt-0.5 shrink-0" />
                      ) : (
                        <CheckCircle2 className="w-4 h-4 text-emerald-600 mt-0.5 shrink-0" />
                      )}
                      <div className="min-w-0 space-y-0.5">
                        <div className="flex items-center gap-2 flex-wrap">
                          <span className="text-sm font-medium text-slate-900 truncate">
                            {item.filename}
                          </span>
                          {s && (
                            <span className="text-xs text-slate-500">
                              Sheet: {s.sheetName} · {s.minDate || '—'} to {s.maxDate || '—'}
                            </span>
                          )}
                        </div>
                        {!item.parsed.valid ? (
                          <p className="text-xs text-red-700">{item.parsed.error}</p>
                        ) : (
                          <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-slate-600 font-mono">
                            <span>{s!.recordCount.toLocaleString()} rows</span>
                            <span>{s!.channelCount} channels</span>
                            <span
                              className={s!.invalidRowCount > 0 ? 'text-amber-700 font-medium' : ''}
                            >
                              {s!.invalidRowCount} invalid rows
                            </span>
                            {s!.isDuplicateFile && (
                              <span className="text-amber-700 font-sans font-medium">
                                Duplicate File Warning: {s!.duplicateReason}
                              </span>
                            )}
                          </div>
                        )}
                      </div>
                    </div>

                    <div className="flex items-center gap-2 shrink-0">
                      {item.parsed.valid && (
                        <button
                          type="button"
                          onClick={() => setExpandedFileId(isExpanded ? null : item.fileId)}
                          className="px-2.5 py-1 text-xs text-slate-700 bg-slate-50 border border-slate-200 rounded hover:bg-slate-100 flex items-center gap-1"
                        >
                          <span>Preview</span>
                          {isExpanded ? (
                            <ChevronUp className="w-3.5 h-3.5" />
                          ) : (
                            <ChevronDown className="w-3.5 h-3.5" />
                          )}
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => removeQueued(item.fileId)}
                        aria-label={`Remove ${item.filename}`}
                        className="p-1.5 text-slate-400 hover:text-red-600 rounded hover:bg-red-50"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>

                  {isExpanded && item.parsed.valid && (
                    <div className="space-y-3 pt-2 border-t border-slate-100">
                      {s && s.invalidRows.length > 0 && (
                        <div className="bg-amber-50 border border-amber-200 rounded p-3 space-y-1">
                          <p className="text-xs font-semibold text-amber-900">
                            Detected Invalid / Malformed Rows (first {s.invalidRows.length})
                          </p>
                          <div className="max-h-28 overflow-y-auto text-[11px] font-mono text-amber-800 space-y-0.5">
                            {s.invalidRows.slice(0, 20).map((ir, idx) => (
                              <div key={idx}>
                                Row {ir.excelRow}: {ir.reason} ({ir.channelName || 'No Channel'} /{' '}
                                {ir.adName || 'No Ad'})
                              </div>
                            ))}
                          </div>
                        </div>
                      )}

                      <div className="overflow-x-auto border border-slate-200 rounded">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                            <tr>
                              <th className="py-1.5 px-2.5 font-medium">Excel Row</th>
                              <th className="py-1.5 px-2.5 font-medium">Ad Date</th>
                              <th className="py-1.5 px-2.5 font-medium">Time</th>
                              <th className="py-1.5 px-2.5 font-medium">Channel</th>
                              <th className="py-1.5 px-2.5 font-medium">Company</th>
                              <th className="py-1.5 px-2.5 font-medium">Ad Name</th>
                              <th className="py-1.5 px-2.5 font-medium">Ad Type</th>
                              <th className="py-1.5 px-2.5 font-medium text-right">Duration</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {item.parsed.records.slice(0, 8).map((r) => (
                              <tr key={r.id}>
                                <td className="py-1.5 px-2.5 font-mono text-slate-500">
                                  {r.excelRow}
                                </td>
                                <td className="py-1.5 px-2.5 font-mono">{r.adDate || '—'}</td>
                                <td className="py-1.5 px-2.5 font-mono">{r.telecastTime || '—'}</td>
                                <td className="py-1.5 px-2.5">{r.channelName}</td>
                                <td className="py-1.5 px-2.5">{r.company}</td>
                                <td className="py-1.5 px-2.5 font-medium">{r.adName}</td>
                                <td className="py-1.5 px-2.5">{r.adType}</td>
                                <td className="py-1.5 px-2.5 font-mono text-right">
                                  {r.durationSec !== null ? `${r.durationSec}s` : r.durationFormatted}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Dashboard Metrics & Breakdowns */}
      {hasRunQc && stats && (
        <>
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
            {kpis.map((item) =>
              item.targetCategories ? (
                <button
                  key={item.label}
                  type="button"
                  onClick={() => jumpToCategories(item.targetCategories!)}
                  className="text-left bg-white border border-slate-200 rounded-lg p-3.5 hover:border-blue-400 hover:bg-slate-50/70 transition-colors cursor-pointer"
                >
                  <span className="text-xs text-slate-500 block truncate">{item.label}</span>
                  <span className={`text-xl font-semibold font-mono tabular-nums mt-1 block ${item.tone}`}>
                    {item.value.toLocaleString()}
                  </span>
                </button>
              ) : (
                <div key={item.label} className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <span className="text-xs text-slate-500 block truncate">{item.label}</span>
                  <span className={`text-xl font-semibold font-mono tabular-nums mt-1 block ${item.tone}`}>
                    {item.value.toLocaleString()}
                  </span>
                </div>
              )
            )}
          </div>

          <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
            {/* Breakdown by QC Category */}
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200">
                <h3 className="text-sm font-semibold text-slate-900">Breakdown by QC Category</h3>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2 px-3 font-medium">Category</th>
                      <th className="py-2 px-3 font-medium text-right">Critical</th>
                      <th className="py-2 px-3 font-medium text-right">Warn</th>
                      <th className="py-2 px-3 font-medium text-right">Total</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {stats.categoryBreakdown.length === 0 ? (
                      <tr>
                        <td colSpan={4} className="py-6 text-center text-slate-500">
                          Zero QC discrepancies detected in scope.
                        </td>
                      </tr>
                    ) : (
                      stats.categoryBreakdown.map((row) => (
                        <tr
                          key={row.category}
                          onClick={() => jumpToCategories([row.category as QcIssueCategory])}
                          className="hover:bg-slate-50 cursor-pointer"
                        >
                          <td className="py-2 px-3 font-medium text-blue-700 hover:underline">
                            {row.category}
                          </td>
                          <td className="py-2 px-3 font-mono text-right text-red-700">
                            {row.critical}
                          </td>
                          <td className="py-2 px-3 font-mono text-right text-amber-700">
                            {row.warning}
                          </td>
                          <td className="py-2 px-3 font-mono text-right font-semibold text-slate-900">
                            {row.count.toLocaleString()}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </section>

            {/* Breakdown by Channel */}
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200">
                <h3 className="text-sm font-semibold text-slate-900">Breakdown by Channel</h3>
              </div>
              <div className="overflow-x-auto max-h-80 overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                    <tr>
                      <th className="py-2 px-3 font-medium">Channel</th>
                      <th className="py-2 px-3 font-medium text-right">Spots</th>
                      <th className="py-2 px-3 font-medium text-right">QC Issues</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {stats.channelBreakdown.map((row) => (
                      <tr key={row.channel} className="hover:bg-slate-50">
                        <td className="py-2 px-3 font-medium text-slate-800">{row.channel}</td>
                        <td className="py-2 px-3 font-mono text-right text-slate-700">
                          {row.totalSpots.toLocaleString()}
                        </td>
                        <td className="py-2 px-3 font-mono text-right text-slate-900">
                          {row.issues.toLocaleString()}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>

            {/* Breakdown by Advertisement Type */}
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200">
                <h3 className="text-sm font-semibold text-slate-900">
                  Breakdown by Advertisement Type
                </h3>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2 px-3 font-medium">Logged Type</th>
                      <th className="py-2 px-3 font-medium text-right">Spots</th>
                      <th className="py-2 px-3 font-medium text-right">QC Issues</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {stats.adTypeBreakdown.map((row) => (
                      <tr key={row.adType} className="hover:bg-slate-50">
                        <td className="py-2 px-3 font-medium text-slate-800">{row.adType}</td>
                        <td className="py-2 px-3 font-mono text-right text-slate-700">
                          {row.totalSpots.toLocaleString()}
                        </td>
                        <td className="py-2 px-3 font-mono text-right text-slate-900">
                          {row.issues.toLocaleString()}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        </>
      )}
    </div>
  );
}
