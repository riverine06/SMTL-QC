import {
  AlertCircle,
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Download,
  RotateCcw,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import { Link } from 'react-router-dom';
import type { LoadedProgramFile } from '../context/QcWorkspaceContext';
import { DEFAULT_PROGRAM_FILTERS, useQcWorkspace } from '../context/QcWorkspaceContext';
import type {
  ProgramFileSummary,
  ProgramIssueCategory,
  ProgramQcFinding,
  ProgramQcSummary,
  ProgramRecord,
  ProgramRecordIssueInfo,
  QcSeverity,
  ReviewStatus,
} from '../types/qc';
import { qcWorker } from '../workers/qcWorkerClient';

function SeverityText({ severity }: { severity: QcSeverity }) {
  if (severity === 'critical') {
    return <span className="font-semibold text-red-700">Critical</span>;
  }
  if (severity === 'warning') {
    return <span className="font-semibold text-amber-700">Warning</span>;
  }
  return <span className="font-medium text-sky-700">Info</span>;
}

function wrapWordsPerLine(text: string, maxWords = 4): string[] {
  const words = text.trim().split(/\s+/).filter(Boolean);
  if (words.length <= maxWords) return words.length > 0 ? [words.join(' ')] : [];
  const lines: string[] = [];
  for (let i = 0; i < words.length; i += maxWords) {
    lines.push(words.slice(i, i + maxWords).join(' '));
  }
  return lines;
}

const REVIEW_STATUSES: ReviewStatus[] = ['Pending', 'Confirmed', 'False Positive', 'Resolved'];

export function ProgramQcPage() {
  const {
    settings,
    hasRunProgramQc,
    setHasRunProgramQc,
    loadedProgramFiles,
    setLoadedProgramFiles,
    programDataVersion,
    bumpProgramDataVersion,
    programFilters,
    setProgramFilters,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  const fileInputRef = useRef<HTMLInputElement>(null);
  const [activeTab, setActiveTab] = useState<
    'findings' | 'daily_totals' | 'start_end' | 'channels_with_issues' | 'programs'
  >('findings');
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(50);

  const [findingsResult, setFindingsResult] = useState<{
    rows: ProgramQcFinding[];
    totalCount: number;
    page: number;
    pageSize: number;
    totalPages: number;
    summary: ProgramQcSummary | null;
    files: ProgramFileSummary[];
  } | null>(null);

  const [recordsResult, setRecordsResult] = useState<{
    rows: ProgramRecord[];
    totalCount: number;
    page: number;
    pageSize: number;
    totalPages: number;
    rowIssues: Record<string, ProgramRecordIssueInfo>;
  } | null>(null);

  const [detailBundle, setDetailBundle] = useState<{
    finding: ProgramQcFinding;
    relatedPrograms: ProgramRecord[];
  } | null>(null);

  // Sync loaded summary/files if user navigated away and returned while worker still holds results
  useEffect(() => {
    setPage(1);
  }, [programFilters, pageSize, activeTab]);

  useEffect(() => {
    if (!hasRunProgramQc) {
      setFindingsResult(null);
      setRecordsResult(null);
      return;
    }
    let cancelled = false;
    Promise.all([
      qcWorker.queryProgramFindings(programFilters, activeTab === 'findings' ? page : 1, pageSize),
      qcWorker.queryProgramRecords(programFilters, activeTab === 'programs' ? page : 1, pageSize),
    ]).then(([fRes, rRes]) => {
      if (cancelled) return;
      setFindingsResult(fRes);
      setRecordsResult(rRes);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunProgramQc, programDataVersion, programFilters, page, pageSize, activeTab]);

  const executeProgramQcOnFiles = async (nextLoaded: LoadedProgramFile[]) => {
    const valid = nextLoaded.filter((item) => item.parsed.valid && item.parsed.summary);
    if (valid.length === 0) {
      setHasRunProgramQc(false);
      setFindingsResult(null);
      return;
    }
    setProgress({ active: true, percent: 25, stage: 'Running Program QC validation rules...' });
    try {
      const payload = valid.map((item) => ({
        summary: item.parsed.summary!,
        records: item.parsed.records,
      }));
      const summary = await qcWorker.runProgramQc(
        payload,
        settings.programConfig,
        (percent, stage) => setProgress({ active: true, percent, stage })
      );
      setHasRunProgramQc(true);
      bumpProgramDataVersion();
      showNotice(
        'success',
        `Program QC completed: ${summary.totalPrograms.toLocaleString()} programs audited across ${summary.channelDayCount} channel-days (${summary.totalFindings.toLocaleString()} findings).`
      );
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Program QC validation failed.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const handleFilesAdded = async (fileList: FileList | File[]) => {
    const arr = Array.from(fileList);
    if (arr.length === 0) return;

    setProgress({
      active: true,
      percent: 10,
      stage: `Parsing ${arr.length} Program Excel file(s)...`,
    });
    try {
      const payloads: Array<{ fileId: string; filename: string; buffer: ArrayBuffer }> = [];
      for (let i = 0; i < arr.length; i++) {
        const f = arr[i];
        const buffer = await f.arrayBuffer();
        payloads.push({
          fileId: `pf_file_${Date.now()}_${i}`,
          filename: f.name,
          buffer,
        });
      }

      const existingHashes = loadedProgramFiles
        .map((q) => q.parsed.summary?.fileHash)
        .filter((h): h is string => Boolean(h));

      const parsedBatch = await qcWorker.parseProgramFiles(
        payloads,
        existingHashes,
        (percent, stage) => setProgress({ active: true, percent, stage })
      );

      const nextLoaded = [...loadedProgramFiles, ...parsedBatch];
      setLoadedProgramFiles(nextLoaded);
      await executeProgramQcOnFiles(nextLoaded);
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Failed to parse Program files.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const removeFile = async (fileId: string) => {
    const nextLoaded = loadedProgramFiles.filter((f) => f.fileId !== fileId);
    setLoadedProgramFiles(nextLoaded);
    await executeProgramQcOnFiles(nextLoaded);
  };

  const openFinding = async (findingId: string) => {
    const bundle = await qcWorker.getProgramFindingDetail(findingId);
    setDetailBundle(bundle);
  };

  const handleReviewStatusChange = async (findingId: string, status: ReviewStatus) => {
    const updated = await qcWorker.updateProgramReviewStatus(findingId, status);
    if (updated) {
      bumpProgramDataVersion();
      setDetailBundle((prev) => (prev ? { ...prev, finding: updated } : null));
      showNotice('success', `Program finding status updated to "${status}".`);
    }
  };

  const handleExport = async () => {
    setProgress({ active: true, percent: 25, stage: 'Exporting Program QC Excel report...' });
    try {
      const { buffer, filename } = await qcWorker.exportProgramExcel(
        programFilters,
        (percent, stage) => setProgress({ active: true, percent, stage })
      );
      const blob = new Blob([buffer.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showNotice('success', `Exported ${filename}`);
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Program QC export failed.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const toggleIssueCardFilter = (category: ProgramIssueCategory) => {
    const alreadySingleSelected =
      activeTab === 'findings' &&
      programFilters.issueCategories.length === 1 &&
      programFilters.issueCategories[0] === category;
    setProgramFilters({
      ...programFilters,
      issueCategories: alreadySingleSelected ? [] : [category],
    });
    setActiveTab('findings');
  };

  const summary = findingsResult?.summary ?? null;
  const activeWorkerFiles = findingsResult?.files ?? [];
  const hasActiveProgramFilters =
    Boolean(programFilters.search.trim()) ||
    Boolean(programFilters.dateFrom) ||
    Boolean(programFilters.dateTo) ||
    programFilters.channels.length > 0 ||
    programFilters.categories.length > 0 ||
    programFilters.issueCategories.length > 0 ||
    programFilters.severities.length > 0 ||
    programFilters.reviewStatuses.length > 0;
  const filteredDaySummaries = (summary?.channelDaySummaries ?? []).filter((d) =>
    programFilters.channels.length === 0 ? true : programFilters.channels.includes(d.channelName)
  );

  const issuedChannelRows = filteredDaySummaries
    .map((d) => {
      const issueEntries: Array<{
        category: string;
        count: number;
        severity: QcSeverity;
      }> = [];
      if (d.exceeds1440) {
        issueEntries.push({
          category: 'Exceeds 1440 Min Daily Limit',
          count: 1,
          severity: 'critical',
        });
      }
      if (d.boundaryViolation) {
        issueEntries.push({
          category: 'Start/End Boundary Violation',
          count: 1,
          severity: 'critical',
        });
      }
      if (d.invalidTimeOrderCount > 0) {
        issueEntries.push({
          category: 'Invalid Program Time Order',
          count: d.invalidTimeOrderCount,
          severity: 'critical',
        });
      }
      if (d.overlapCount > 0) {
        issueEntries.push({
          category: 'Program Overlap',
          count: d.overlapCount,
          severity: 'critical',
        });
      }
      if (d.categoryMismatchCount > 0) {
        issueEntries.push({
          category: 'Live/Record Category Mismatch',
          count: d.categoryMismatchCount,
          severity: 'warning',
        });
      }
      if (d.nameTimeMismatchCount > 0) {
        issueEntries.push({
          category: 'Program Name Time Mismatch',
          count: d.nameTimeMismatchCount,
          severity: 'warning',
        });
      }
      if (d.nameCapitalizationCount > 0) {
        issueEntries.push({
          category: 'Program Name Capitalization',
          count: d.nameCapitalizationCount,
          severity: 'warning',
        });
      }
      if (d.movieNameFormatErrorCount > 0) {
        issueEntries.push({
          category: 'Movie Name Format Error',
          count: d.movieNameFormatErrorCount,
          severity: 'warning',
        });
      }
      if (d.azanSequenceErrorCount > 0) {
        issueEntries.push({
          category: 'Azan Sequence Error',
          count: d.azanSequenceErrorCount,
          severity: 'warning',
        });
      }
      if (d.generalDuringMovieCount > 0) {
        issueEntries.push({
          category: 'General Program During Movie',
          count: d.generalDuringMovieCount,
          severity: 'warning',
        });
      }
      if (d.zeroDurationCount > 0) {
        issueEntries.push({
          category: 'Zero Duration Program',
          count: d.zeroDurationCount,
          severity: 'warning',
        });
      }
      if (issueEntries.length === 0) return null;
      const hasCritical = issueEntries.some((e) => e.severity === 'critical');
      const totalIssues = issueEntries.reduce((sum, e) => sum + e.count, 0);
      return {
        summary: d,
        issueEntries,
        severity: (hasCritical ? 'critical' : 'warning') as QcSeverity,
        totalIssues,
      };
    })
    .filter((row): row is NonNullable<typeof row> => row !== null)
    .filter((row) => {
      const q = programFilters.search.trim().toLowerCase();
      if (!q) return true;
      const hay = `${row.summary.channelName} ${row.summary.programDate} ${row.issueEntries
        .map((e) => e.category)
        .join(' ')}`.toLowerCase();
      return hay.includes(q);
    });

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">Program Files Quality Control</h2>
          <p className="text-xs text-slate-500">
            Audits {settings.programConfig.dailyMaxMinutes} min limit, strict 00:00:01–23:59:59
            boundaries, Start &lt; End order, Live/Record rules (including religious Azan), News/Movie
            AM–PM &amp; movie name format/continuity, Movie Title Case, Azan Fajr–Isha sequence,
            General-during-movie blocks, overlaps, and 0-duration entries.
          </p>
        </div>

        {hasRunProgramQc && (
          <div className="flex flex-wrap items-center gap-2">
            <Link
              to="/cross-date-analysis"
              className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 inline-flex items-center gap-1.5"
            >
              <span>Cross-Date Analysis</span>
              <ArrowRight className="w-3.5 h-3.5" />
            </Link>
            <button
              type="button"
              onClick={handleExport}
              className="px-3.5 py-2 text-xs font-medium text-white bg-slate-900 rounded hover:bg-slate-800 inline-flex items-center gap-1.5"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export Program QC (.xlsx)</span>
            </button>
          </div>
        )}
      </div>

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

      {/* Dropzone */}
      <div
        onDragOver={(e) => e.preventDefault()}
        onDrop={(e) => {
          e.preventDefault();
          if (e.dataTransfer.files) handleFilesAdded(e.dataTransfer.files);
        }}
        className="bg-white border border-dashed border-slate-300 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3"
      >
        <div className="flex items-center gap-3 min-w-0">
          <Upload className="w-5 h-5 text-slate-400 shrink-0" />
          <div className="min-w-0">
            <p className="text-xs font-medium text-slate-900">
              Drag and drop Program Monitoring Excel file(s)
            </p>
            <p className="text-[11px] text-slate-500">
              Expected columns: Channel Name, Date, Program Name, Category/Type, Live/Record, Start
              Time, End Time, Duration. Validation runs automatically on upload.
            </p>
          </div>
        </div>
        <button
          type="button"
          onClick={() => fileInputRef.current?.click()}
          className="px-3.5 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 border border-slate-300 rounded hover:bg-slate-200 shrink-0"
        >
          Browse Program Excel Files
        </button>
      </div>

      {/* Uploaded Files List */}
      {(loadedProgramFiles.length > 0 || activeWorkerFiles.length > 0) && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-2.5 border-b border-slate-200 flex items-center justify-between">
            <h3 className="text-xs font-semibold text-slate-800">
              Loaded Program Files ({loadedProgramFiles.length || activeWorkerFiles.length})
            </h3>
            {loadedProgramFiles.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  setLoadedProgramFiles([]);
                  executeProgramQcOnFiles([]);
                }}
                className="text-xs text-slate-600 hover:text-slate-900"
              >
                Clear Files
              </button>
            )}
          </div>
          <div className="divide-y divide-slate-100">
            {loadedProgramFiles.length > 0
              ? loadedProgramFiles.map((item) => {
                  const s = item.parsed.summary;
                  return (
                    <div
                      key={item.fileId}
                      className="px-4 py-2.5 flex items-center justify-between gap-3 text-xs"
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        {!item.parsed.valid ? (
                          <AlertCircle className="w-4 h-4 text-red-600 shrink-0" />
                        ) : s?.isDuplicateFile ? (
                          <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                        ) : (
                          <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                        )}
                        <div className="min-w-0">
                          <span className="font-medium text-slate-900 truncate block">
                            {item.filename}
                          </span>
                          {!item.parsed.valid ? (
                            <span className="text-red-700">{item.parsed.error}</span>
                          ) : (
                            <span className="font-mono text-[11px] text-slate-500">
                              {s!.sheetName} · {s!.recordCount.toLocaleString()} programs ·{' '}
                              {s!.channelCount} channels · {s!.minDate || '—'} to {s!.maxDate || '—'}
                              {s!.isDuplicateFile ? ' · Duplicate content warning' : ''}
                            </span>
                          )}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => removeFile(item.fileId)}
                        aria-label={`Remove ${item.filename}`}
                        className="p-1 text-slate-400 hover:text-red-600 rounded hover:bg-red-50"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  );
                })
              : activeWorkerFiles.map((s) => (
                  <div
                    key={s.fileId}
                    className="px-4 py-2.5 flex items-center justify-between gap-3 text-xs"
                  >
                    <div className="flex items-center gap-2 min-w-0">
                      <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                      <div className="min-w-0">
                        <span className="font-medium text-slate-900 truncate block">
                          {s.filename}
                        </span>
                        <span className="font-mono text-[11px] text-slate-500">
                          {s.sheetName} · {s.recordCount.toLocaleString()} programs · {s.channelCount}{' '}
                          channels · {s.minDate || '—'} to {s.maxDate || '—'}
                        </span>
                      </div>
                    </div>
                  </div>
                ))}
          </div>
        </div>
      )}

      {/* Results Area */}
      {hasRunProgramQc && summary && (
        <>
          {/* KPI Summary Strip */}
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-6 gap-3">
            <button
              type="button"
              onClick={() => {
                setProgramFilters({ ...programFilters, issueCategories: [] });
                setActiveTab('programs');
              }}
              className="text-left bg-white border border-slate-200 rounded-lg p-3.5 hover:border-slate-300 hover:bg-slate-50/70 transition-colors cursor-pointer"
            >
              <span className="text-[11px] text-slate-500 block">Total Programs</span>
              <span className="text-lg font-mono font-semibold text-slate-900">
                {summary.totalPrograms.toLocaleString()}
              </span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('daily_totals')}
              className="text-left bg-white border border-slate-200 rounded-lg p-3.5 hover:border-slate-300 hover:bg-slate-50/70 transition-colors cursor-pointer"
            >
              <span className="text-[11px] text-slate-500 block">Channel-Days</span>
              <span className="text-lg font-mono font-semibold text-slate-900">
                {summary.channelDayCount.toLocaleString()}
              </span>
            </button>
            {(
              [
                {
                  category: 'Exceeds 1440 Min Daily Limit' as ProgramIssueCategory,
                  label: `Days > ${settings.programConfig.dailyMaxMinutes} Min`,
                  count: summary.exceeding1440Count,
                  toneClass: 'text-red-700',
                },
                {
                  category: 'Start/End Boundary Violation' as ProgramIssueCategory,
                  label: 'Start/End Violations',
                  count: summary.boundaryViolationCount,
                  toneClass: 'text-red-700',
                },
                {
                  category: 'Invalid Program Time Order' as ProgramIssueCategory,
                  label: 'Start ≥ End Errors',
                  count: summary.invalidTimeOrderCount,
                  toneClass: 'text-red-700',
                },
                {
                  category: 'Program Overlap' as ProgramIssueCategory,
                  label: 'Program Overlaps',
                  count: summary.overlapFindingsCount,
                  toneClass: 'text-red-700',
                },
                {
                  category: 'Live/Record Category Mismatch' as ProgramIssueCategory,
                  label: 'Live/Record Mismatch',
                  count: summary.liveRecordMismatchCount,
                  toneClass: 'text-amber-700',
                },
                {
                  category: 'Program Name Time Mismatch' as ProgramIssueCategory,
                  label: 'Name Time Mismatch',
                  count: summary.nameTimeMismatchCount,
                  toneClass: 'text-amber-700',
                },
                {
                  category: 'Program Name Capitalization' as ProgramIssueCategory,
                  label: 'Movie Capitalization',
                  count: summary.nameCapitalizationCount,
                  toneClass: 'text-amber-700',
                },
                {
                  category: 'Movie Name Format Error' as ProgramIssueCategory,
                  label: 'Movie Format Errors',
                  count: summary.movieNameFormatErrorCount,
                  toneClass: 'text-amber-700',
                },
                {
                  category: 'Azan Sequence Error' as ProgramIssueCategory,
                  label: 'Azan Sequence Errors',
                  count: summary.azanSequenceErrorCount,
                  toneClass: 'text-amber-700',
                },
                {
                  category: 'General Program During Movie' as ProgramIssueCategory,
                  label: 'General in Movie',
                  count: summary.generalDuringMovieCount,
                  toneClass: 'text-amber-700',
                },
                {
                  category: 'Zero Duration Program' as ProgramIssueCategory,
                  label: 'Zero Duration',
                  count: summary.zeroDurationCount,
                  toneClass: 'text-amber-700',
                },
              ] as const
            ).map((card) => {
              const isSelected =
                activeTab === 'findings' &&
                programFilters.issueCategories.includes(card.category);
              return (
                <button
                  key={card.category}
                  type="button"
                  onClick={() => toggleIssueCardFilter(card.category)}
                  title={`Show "${card.category}" in Program QC Findings`}
                  className={`text-left rounded-lg border p-3.5 transition-colors cursor-pointer ${
                    isSelected
                      ? 'border-blue-600 bg-blue-50/70 ring-1 ring-blue-600'
                      : 'border-slate-200 bg-white hover:border-blue-400 hover:bg-slate-50/70'
                  }`}
                >
                  <span className="text-[11px] text-slate-500 block">{card.label}</span>
                  <span
                    className={`text-lg font-mono font-semibold ${
                      card.count > 0 ? card.toneClass : 'text-emerald-700'
                    }`}
                  >
                    {card.count.toLocaleString()}
                  </span>
                </button>
              );
            })}
          </div>

          {/* Sticky Sub-navigation Tabs, Search & Active Filter Header */}
          <div className="sticky top-0 z-20 -mx-4 lg:-mx-6 px-4 lg:px-6 py-2.5 bg-slate-50/95 backdrop-blur-sm border-b border-slate-200/80 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="inline-flex flex-wrap border border-slate-200 bg-white rounded-md p-0.5 text-xs">
                <button
                  type="button"
                  onClick={() => setActiveTab('findings')}
                  className={`px-3 py-1.5 rounded font-medium transition-colors ${
                    activeTab === 'findings'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Program QC Findings ({findingsResult?.totalCount ?? 0})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('daily_totals')}
                  className={`px-3 py-1.5 rounded font-medium transition-colors ${
                    activeTab === 'daily_totals'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Daily Channel Duration Totals ({filteredDaySummaries.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('start_end')}
                  className={`px-3 py-1.5 rounded font-medium transition-colors ${
                    activeTab === 'start_end'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Start / End Times ({filteredDaySummaries.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('channels_with_issues')}
                  className={`px-3 py-1.5 rounded font-medium transition-colors ${
                    activeTab === 'channels_with_issues'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Channels with Issues ({issuedChannelRows.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('programs')}
                  className={`px-3 py-1.5 rounded font-medium transition-colors ${
                    activeTab === 'programs'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Logged Programs ({recordsResult?.totalCount ?? 0})
                </button>
              </div>

              {(activeTab !== 'daily_totals' && activeTab !== 'start_end') ||
              hasActiveProgramFilters ? (
                <div className="flex flex-wrap items-center gap-2">
                  {activeTab !== 'daily_totals' && activeTab !== 'start_end' && (
                    <input
                      type="text"
                      value={programFilters.search}
                      onChange={(e) =>
                        setProgramFilters({ ...programFilters, search: e.target.value })
                      }
                      placeholder={
                        activeTab === 'channels_with_issues'
                          ? 'Search channel or issue type...'
                          : 'Search channel, program, message...'
                      }
                      className="w-60 px-3 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
                    />
                  )}
                  {activeTab !== 'daily_totals' &&
                    activeTab !== 'start_end' &&
                    activeTab !== 'channels_with_issues' && (
                      <select
                        value={pageSize}
                        onChange={(e) => setPageSize(Number(e.target.value))}
                        className="px-2 py-1.5 text-xs bg-white border border-slate-200 rounded font-mono"
                      >
                        <option value={50}>50 / page</option>
                        <option value={100}>100 / page</option>
                      </select>
                    )}
                  <button
                    type="button"
                    disabled={!hasActiveProgramFilters}
                    onClick={() => {
                      setProgramFilters({ ...DEFAULT_PROGRAM_FILTERS });
                      setPage(1);
                    }}
                    title="Reset all active filters"
                    className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded hover:bg-slate-100 hover:border-slate-300 disabled:opacity-45 disabled:cursor-not-allowed disabled:hover:bg-white inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                  >
                    <RotateCcw className="w-3.5 h-3.5 text-slate-500" />
                    <span>Reset Filters</span>
                  </button>
                </div>
              ) : null}
            </div>

            {activeTab === 'findings' && programFilters.issueCategories.length > 0 && (
              <div className="px-3.5 py-2 bg-blue-50/90 border border-blue-200/80 rounded-md flex flex-wrap items-center justify-between gap-2 text-xs">
                <span className="text-slate-700">
                  Filtered by issue:{' '}
                  <span className="font-semibold text-slate-900">
                    {programFilters.issueCategories.join(', ')}
                  </span>
                </span>
                <button
                  type="button"
                  onClick={() =>
                    setProgramFilters({ ...programFilters, issueCategories: [] })
                  }
                  className="font-medium text-blue-600 hover:text-blue-700"
                >
                  Show All Findings
                </button>
              </div>
            )}
          </div>

          {/* Findings Table */}
          {activeTab === 'findings' && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Time Window</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Program Name</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Program Type</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Telecast Type</th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Duration
                      </th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">QC Issue</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Issue Details</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {!findingsResult || findingsResult.rows.length === 0 ? (
                      <tr>
                        <td colSpan={8} className="py-10 text-center text-slate-500">
                          No program QC issues match your active filters.
                        </td>
                      </tr>
                    ) : (
                      findingsResult.rows.map((f) => (
                        <tr
                          key={f.id}
                          className="hover:bg-slate-50/80 transition-colors"
                        >
                          <td className="py-2 px-3 text-slate-800 whitespace-nowrap font-medium">
                            {f.channelName}
                          </td>
                          <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                            {f.timeWindow}
                          </td>
                          <td className="py-2 px-3 text-slate-900 max-w-[200px] truncate">
                            {f.programName}
                          </td>
                          <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                            {f.programCategory}
                          </td>
                          <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                            {f.telecastStatus}
                          </td>
                          <td className="py-2 px-3 font-mono text-right text-slate-800 whitespace-nowrap">
                            {f.durationMinutes !== null ? `${f.durationMinutes.toFixed(1)} min` : '—'}
                          </td>
                          <td className="py-2 px-3 whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => openFinding(f.id)}
                              title="Click to inspect finding details"
                              className={`font-semibold text-left hover:underline underline-offset-2 focus:outline-none focus-visible:ring-1 focus-visible:ring-blue-500 rounded cursor-pointer ${
                                f.severity === 'critical'
                                  ? 'text-red-700'
                                  : f.severity === 'warning'
                                    ? 'text-amber-700'
                                    : 'text-sky-700'
                              }`}
                            >
                              {f.issueCategory}
                            </button>
                          </td>
                          <td className="py-2 px-3 text-slate-700 min-w-[280px] max-w-[420px]">
                            {f.message}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>

              <div className="px-4 py-2.5 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
                <span className="font-mono">
                  {findingsResult
                    ? `${findingsResult.totalCount.toLocaleString()} matching findings`
                    : '0 findings'}{' '}
                  · Page {findingsResult?.page ?? 1} of {findingsResult?.totalPages ?? 1}
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={!findingsResult || page <= 1}
                    onClick={() => setPage((p) => Math.max(1, p - 1))}
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Previous
                  </button>
                  <button
                    type="button"
                    disabled={!findingsResult || page >= (findingsResult?.totalPages ?? 1)}
                    onClick={() =>
                      setPage((p) => Math.min(findingsResult?.totalPages ?? 1, p + 1))
                    }
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Next
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* Daily Channel Duration Totals Table */}
          {activeTab === 'daily_totals' && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel Name</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Date</th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Programs
                      </th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Total Duration (min)
                      </th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">
                        {settings.programConfig.dailyMaxMinutes} Min Limit Status
                      </th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Overlaps
                      </th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Zero Duration
                      </th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Live/Record Mismatch
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredDaySummaries.length === 0 ? (
                      <tr>
                        <td colSpan={8} className="py-10 text-center text-slate-500">
                          No channel-day totals match the selected channel filter.
                        </td>
                      </tr>
                    ) : (
                      filteredDaySummaries.map((d) => {
                        const rowTone = d.exceeds1440
                          ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                          : 'hover:bg-slate-50';
                        return (
                          <tr key={`${d.channelName}||${d.programDate}`} className={rowTone}>
                            <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">
                              {d.channelName}
                            </td>
                            <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                              {d.programDate}
                            </td>
                            <td className="py-2 px-3 font-mono text-right text-slate-800">
                              {d.programCount}
                            </td>
                            <td
                              className={`py-2 px-3 font-mono text-right font-semibold ${
                                d.exceeds1440 ? 'text-red-900 font-bold' : 'text-slate-900'
                              }`}
                            >
                              {d.totalMinutes.toFixed(1)} min
                            </td>
                            <td className="py-2 px-3 whitespace-nowrap">
                              {d.exceeds1440 ? (
                                <span className="font-bold text-red-900 font-mono">
                                  Exceeds (+{d.excessMinutes.toFixed(1)} min)
                                </span>
                              ) : (
                                <span className="text-emerald-700 font-medium">Within Limit</span>
                              )}
                            </td>
                            <td
                              className={`py-2 px-3 font-mono text-right ${
                                d.overlapCount > 0 ? 'text-red-700 font-semibold' : 'text-slate-600'
                              }`}
                            >
                              {d.overlapCount}
                            </td>
                            <td
                              className={`py-2 px-3 font-mono text-right ${
                                d.zeroDurationCount > 0
                                  ? 'text-amber-700 font-semibold'
                                  : 'text-slate-600'
                              }`}
                            >
                              {d.zeroDurationCount}
                            </td>
                            <td
                              className={`py-2 px-3 font-mono text-right ${
                                d.categoryMismatchCount > 0
                                  ? 'text-amber-700 font-semibold'
                                  : 'text-slate-600'
                              }`}
                            >
                              {d.categoryMismatchCount}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Start / End Times Table */}
          {activeTab === 'start_end' && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel Name</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Date</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">
                        First Program Start
                      </th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">
                        Last Program End
                      </th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">
                        Boundary Status (00:00:01 – 23:59:59)
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredDaySummaries.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="py-10 text-center text-slate-500">
                          No channels match the selected filter.
                        </td>
                      </tr>
                    ) : (
                      filteredDaySummaries.map((d) => {
                        const startInvalid = d.firstStartSeconds !== 1;
                        const endInvalid = d.lastEndSeconds !== 86399;
                        const rowTone = d.boundaryViolation
                          ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                          : 'hover:bg-slate-50';
                        return (
                          <tr key={`${d.channelName}||${d.programDate}_se`} className={rowTone}>
                            <td className="py-2.5 px-3 font-semibold text-slate-900 whitespace-nowrap">
                              {d.channelName}
                            </td>
                            <td className="py-2.5 px-3 font-mono text-slate-700 whitespace-nowrap">
                              {d.programDate}
                            </td>
                            <td className="py-2.5 px-3 font-mono whitespace-nowrap">
                              <span
                                className={
                                  startInvalid
                                    ? 'inline-block bg-red-300/90 text-red-950 font-bold px-2 py-0.5 rounded'
                                    : 'text-emerald-800 font-medium'
                                }
                              >
                                {d.firstStartTime}
                              </span>
                            </td>
                            <td className="py-2.5 px-3 font-mono whitespace-nowrap">
                              <span
                                className={
                                  endInvalid
                                    ? 'inline-block bg-red-300/90 text-red-950 font-bold px-2 py-0.5 rounded'
                                    : 'text-emerald-800 font-medium'
                                }
                              >
                                {d.lastEndTime}
                              </span>
                            </td>
                            <td className="py-2.5 px-3 whitespace-nowrap">
                              {d.boundaryViolation ? (
                                <span className="font-bold text-red-900">{d.boundaryDetails}</span>
                              ) : (
                                <span className="text-emerald-700 font-medium">
                                  Strict Valid (00:00:01 – 23:59:59)
                                </span>
                              )}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Channels with Issues Table */}
          {activeTab === 'channels_with_issues' && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel Name</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Date</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Severity</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Issue Types</th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Total Issues
                      </th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Duration (min)
                      </th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {issuedChannelRows.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="py-10 text-center text-slate-500">
                          No channels with QC issues match the active filters.
                        </td>
                      </tr>
                    ) : (
                      issuedChannelRows.map((row) => {
                        const d = row.summary;
                        const rowTone =
                          row.severity === 'critical'
                            ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                            : 'bg-amber-200/75 hover:bg-amber-200 text-amber-950';
                        return (
                          <tr key={`${d.channelName}||${d.programDate}_iss`} className={rowTone}>
                            <td className="py-2.5 px-3 font-semibold text-slate-900 whitespace-nowrap">
                              {d.channelName}
                            </td>
                            <td className="py-2.5 px-3 font-mono text-slate-700 whitespace-nowrap">
                              {d.programDate}
                            </td>
                            <td className="py-2.5 px-3 whitespace-nowrap">
                              <SeverityText severity={row.severity} />
                            </td>
                            <td className="py-2.5 px-3">
                              <div className="flex flex-wrap gap-1.5">
                                {row.issueEntries.map((entry) => (
                                  <span
                                    key={entry.category}
                                    className={`inline-block px-2 py-0.5 rounded font-semibold whitespace-nowrap ${
                                      entry.severity === 'critical'
                                        ? 'bg-red-300/90 text-red-950'
                                        : 'bg-amber-300/90 text-amber-950'
                                    }`}
                                  >
                                    {entry.category} ({entry.count})
                                  </span>
                                ))}
                              </div>
                            </td>
                            <td className="py-2.5 px-3 font-mono text-right font-bold text-slate-900 whitespace-nowrap">
                              {row.totalIssues}
                            </td>
                            <td className="py-2.5 px-3 font-mono text-right text-slate-800 whitespace-nowrap">
                              {d.totalMinutes.toFixed(1)} min
                            </td>
                            <td className="py-2.5 px-3 whitespace-nowrap">
                              <button
                                type="button"
                                onClick={() => {
                                  setProgramFilters({
                                    ...programFilters,
                                    channels: [d.channelName],
                                  });
                                  setActiveTab('findings');
                                }}
                                className="font-semibold text-blue-800 hover:underline inline-flex items-center gap-1"
                              >
                                <span>Inspect Findings</span>
                                <ArrowRight className="w-3 h-3" />
                              </button>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Logged Programs Table */}
          {activeTab === 'programs' && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Row</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">QC Status</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Channel</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Date</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Start Time</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">End Time</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Program Name</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Program Type</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Telecast Type</th>
                      <th className="py-2.5 px-3 font-medium text-right whitespace-nowrap">
                        Duration
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {!recordsResult || recordsResult.rows.length === 0 ? (
                      <tr>
                        <td colSpan={10} className="py-10 text-center text-slate-500">
                          No logged programs match the selected filters.
                        </td>
                      </tr>
                    ) : (
                      recordsResult.rows.map((p) => {
                        const issue = recordsResult.rowIssues?.[p.id];
                        const hasMismatch =
                          issue?.categories.includes('Live/Record Category Mismatch') ?? false;
                        const hasNameTimeMismatch =
                          issue?.categories.includes('Program Name Time Mismatch') ?? false;
                        const hasNameCap =
                          issue?.categories.includes('Program Name Capitalization') ?? false;
                        const hasMovieFormat =
                          issue?.categories.includes('Movie Name Format Error') ?? false;
                        const hasAzanSeq =
                          issue?.categories.includes('Azan Sequence Error') ?? false;
                        const hasGeneralInMovie =
                          issue?.categories.includes('General Program During Movie') ?? false;
                        const hasOverlap = issue?.categories.includes('Program Overlap') ?? false;
                        const hasTimeOrder =
                          issue?.categories.includes('Invalid Program Time Order') ?? false;
                        const hasBoundary =
                          issue?.categories.includes('Start/End Boundary Violation') ?? false;
                        const hasZeroDur =
                          issue?.categories.includes('Zero Duration Program') ?? false;
                        const rowTone = !issue
                          ? 'hover:bg-slate-50'
                          : issue.severity === 'critical'
                            ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                            : 'bg-amber-200/75 hover:bg-amber-200 text-amber-950';

                        return (
                          <tr key={p.id} className={rowTone}>
                            <td className="py-2 px-3 font-mono text-slate-700 font-medium">
                              {p.excelRow}
                            </td>
                            <td className="py-2 px-3 align-top">
                              {issue ? (
                                <button
                                  type="button"
                                  onClick={() => openFinding(issue.findingId)}
                                  title={issue.messages.join(' ')}
                                  className={`font-bold text-left hover:underline flex flex-col gap-0.5 leading-snug ${
                                    issue.severity === 'critical'
                                      ? 'text-red-900'
                                      : 'text-amber-950'
                                  }`}
                                >
                                  {issue.categories.flatMap((cat, catIdx) =>
                                    wrapWordsPerLine(cat, 4).map((line, lineIdx) => (
                                      <span
                                        key={`${catIdx}-${lineIdx}`}
                                        className="whitespace-nowrap"
                                      >
                                        {line}
                                      </span>
                                    ))
                                  )}
                                </button>
                              ) : (
                                <span className="text-slate-400">OK</span>
                              )}
                            </td>
                            <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">
                              {p.channelName}
                            </td>
                            <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                              {p.programDate}
                            </td>
                            <td className="py-2 px-3 font-mono whitespace-nowrap">
                              <span
                                className={
                                  hasOverlap || hasTimeOrder || hasBoundary
                                    ? 'inline-block bg-red-300/90 text-red-950 font-bold px-1.5 py-0.5 rounded'
                                    : 'text-slate-800'
                                }
                              >
                                {p.startTime || '—'}
                              </span>
                            </td>
                            <td className="py-2 px-3 font-mono whitespace-nowrap">
                              <span
                                className={
                                  hasOverlap || hasTimeOrder || hasBoundary
                                    ? 'inline-block bg-red-300/90 text-red-950 font-bold px-1.5 py-0.5 rounded'
                                    : 'text-slate-800'
                                }
                              >
                                {p.endTime || '—'}
                              </span>
                            </td>
                            <td className="py-2 px-3 text-slate-900 max-w-[260px] truncate">
                              <span
                                className={
                                  hasNameTimeMismatch || hasNameCap || hasMovieFormat || hasAzanSeq
                                    ? 'inline-block bg-amber-300/90 text-amber-950 font-bold px-1.5 py-0.5 rounded'
                                    : ''
                                }
                              >
                                {p.programName}
                              </span>
                            </td>
                            <td
                              className={`py-2 px-3 whitespace-nowrap ${
                                hasMismatch || hasGeneralInMovie
                                  ? 'font-bold text-amber-950'
                                  : 'text-slate-700'
                              }`}
                            >
                              <span
                                className={
                                  hasGeneralInMovie
                                    ? 'inline-block bg-amber-300/90 text-amber-950 font-bold px-1.5 py-0.5 rounded'
                                    : ''
                                }
                              >
                                {p.programCategory || '—'}
                              </span>
                            </td>
                            <td className="py-2 px-3 whitespace-nowrap">
                              <span
                                className={
                                  hasMismatch
                                    ? 'inline-block bg-amber-300/90 text-amber-950 font-bold px-1.5 py-0.5 rounded'
                                    : 'text-slate-700'
                                }
                              >
                                {p.telecastStatus || '—'}
                              </span>
                            </td>
                            <td className="py-2 px-3 font-mono text-right whitespace-nowrap">
                              <span
                                className={
                                  hasZeroDur
                                    ? 'inline-block bg-amber-300/90 text-amber-950 font-bold px-1.5 py-0.5 rounded'
                                    : 'text-slate-800'
                                }
                              >
                                {p.durationMinutes !== null
                                  ? `${p.durationMinutes.toFixed(1)} min`
                                  : '—'}
                              </span>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>

              <div className="px-4 py-2.5 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
                <span className="font-mono">
                  {recordsResult
                    ? `${recordsResult.totalCount.toLocaleString()} matching programs`
                    : '0 programs'}{' '}
                  · Page {recordsResult?.page ?? 1} of {recordsResult?.totalPages ?? 1}
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={!recordsResult || page <= 1}
                    onClick={() => setPage((p) => Math.max(1, p - 1))}
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Previous
                  </button>
                  <button
                    type="button"
                    disabled={!recordsResult || page >= (recordsResult?.totalPages ?? 1)}
                    onClick={() =>
                      setPage((p) => Math.min(recordsResult?.totalPages ?? 1, p + 1))
                    }
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Next
                  </button>
                </div>
              </div>
            </div>
          )}
        </>
      )}

      {/* Detail Inspector Drawer */}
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
                  {detailBundle.finding.programName}
                </h3>
                <p className="text-xs text-slate-500">
                  {detailBundle.finding.channelName} · {detailBundle.finding.programDate} ·{' '}
                  {detailBundle.finding.timeWindow}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setDetailBundle(null)}
                className="p-1.5 text-slate-500 hover:text-slate-900 rounded hover:bg-slate-100"
                aria-label="Close detail inspector"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-5 text-xs">
              <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5 flex flex-wrap items-center justify-between gap-3">
                <div>
                  <span className="block font-semibold text-slate-800">Review Status</span>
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

              <div className="space-y-1.5">
                <h4 className="font-semibold text-slate-900">QC Finding Explanation</h4>
                <p className="text-slate-700 leading-relaxed bg-white border border-slate-200 rounded p-3">
                  {detailBundle.finding.message}
                </p>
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
                  <span className="text-slate-500 block">Excel Row</span>
                  <span className="font-mono font-semibold text-slate-900">
                    Row {detailBundle.finding.excelRow}
                  </span>
                </div>
              </div>

              {detailBundle.relatedPrograms.length > 0 && (
                <div className="space-y-2">
                  <h4 className="font-semibold text-slate-900">
                    Related Logged Programs ({detailBundle.relatedPrograms.length})
                  </h4>
                  <div className="border border-slate-200 rounded overflow-x-auto">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                        <tr>
                          <th className="py-1.5 px-2.5 font-medium">Row</th>
                          <th className="py-1.5 px-2.5 font-medium">Time</th>
                          <th className="py-1.5 px-2.5 font-medium">Program Name</th>
                          <th className="py-1.5 px-2.5 font-medium">Category</th>
                          <th className="py-1.5 px-2.5 font-medium">Status</th>
                          <th className="py-1.5 px-2.5 font-medium text-right">Duration</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {detailBundle.relatedPrograms.map((p) => (
                          <tr key={p.id}>
                            <td className="py-1.5 px-2.5 font-mono text-slate-600">
                              {p.excelRow}
                            </td>
                            <td className="py-1.5 px-2.5 font-mono whitespace-nowrap">
                              {p.startTime || '—'}–{p.endTime || '—'}
                            </td>
                            <td className="py-1.5 px-2.5 font-medium text-slate-900">
                              {p.programName}
                            </td>
                            <td className="py-1.5 px-2.5">{p.programCategory || '—'}</td>
                            <td className="py-1.5 px-2.5">{p.telecastStatus || '—'}</td>
                            <td className="py-1.5 px-2.5 font-mono text-right">
                              {p.durationMinutes !== null ? `${p.durationMinutes.toFixed(1)} min` : '—'}
                            </td>
                          </tr>
                        ))}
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
