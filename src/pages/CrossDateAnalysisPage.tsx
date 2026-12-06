import { Download } from 'lucide-react';
import { useEffect, useState } from 'react';
import { Link } from 'react-router-dom';
import { useQcWorkspace } from '../context/QcWorkspaceContext';
import type {
  CrossDateAnalysisResult,
  ProgramCrossDateAnalysisResult,
} from '../types/qc';
import { qcWorker } from '../workers/qcWorkerClient';

export function CrossDateAnalysisPage() {
  const {
    hasRunQc,
    qcDataVersion,
    hasRunProgramQc,
    programDataVersion,
    crossDateFilters,
    dashboardFilters,
    findingsFilters,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  const [tvcData, setTvcData] = useState<CrossDateAnalysisResult | null>(null);
  const [programData, setProgramData] = useState<ProgramCrossDateAnalysisResult | null>(null);
  const [scopeMode, setScopeMode] = useState<'all' | 'tvc' | 'program'>('all');

  useEffect(() => {
    if (!hasRunQc) {
      setTvcData(null);
      return;
    }
    let cancelled = false;
    qcWorker.computeCrossDate(crossDateFilters).then((res) => {
      if (!cancelled) setTvcData(res);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunQc, qcDataVersion, crossDateFilters]);

  useEffect(() => {
    if (!hasRunProgramQc) {
      setProgramData(null);
      return;
    }
    let cancelled = false;
    qcWorker.computeProgramCrossDate(crossDateFilters).then((res) => {
      if (!cancelled) setProgramData(res);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunProgramQc, programDataVersion, crossDateFilters]);

  // Keep scopeMode sensible based on what datasets are loaded
  useEffect(() => {
    if (hasRunQc && hasRunProgramQc) {
      return;
    }
    if (hasRunQc && !hasRunProgramQc && scopeMode === 'program') {
      setScopeMode('all');
    } else if (!hasRunQc && hasRunProgramQc && scopeMode === 'tvc') {
      setScopeMode('all');
    }
  }, [hasRunQc, hasRunProgramQc, scopeMode]);

  if (!hasRunQc && !hasRunProgramQc) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 max-w-xl mx-auto mt-8 text-center space-y-3">
        <h2 className="text-base font-semibold text-slate-900">
          Cross-Date Analysis Unavailable
        </h2>
        <p className="text-xs text-slate-600">
          Upload Daily TV Monitoring (TVC/Ad) files or Program Monitoring files to inspect
          cross-date anomalies, midnight boundary pairs, and Program channel frequencies.
        </p>
        <div className="flex flex-wrap items-center justify-center gap-2">
          <Link
            to="/dashboard"
            className="inline-flex px-4 py-2 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700"
          >
            Go to Dashboard &amp; Upload
          </Link>
          <Link
            to="/program-qc"
            className="inline-flex px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50"
          >
            Go to Program QC
          </Link>
        </div>
      </div>
    );
  }

  const handleExportCrossDate = async () => {
    setProgress({ active: true, percent: 20, stage: 'Exporting Cross-Date Analysis (.xlsx)...' });
    try {
      const { buffer, filename } = await qcWorker.exportExcel(
        {
          scope: 'cross_date',
          filters: findingsFilters,
          dashboardFilters,
          crossDateFilters,
        },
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
      showNotice('error', err instanceof Error ? err.message : 'Cross-Date export failed.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const cat = crossDateFilters.analysisCategory;
  const showChannelFreq = cat === 'all' || cat === 'channel_frequency';
  const showItemFreq = cat === 'all' || cat === 'ad_frequency';
  const showAnomalies =
    cat === 'all' ||
    cat === 'cross_file_duplicates' ||
    cat === 'midnight_boundary' ||
    cat === 'date_anomalies';

  const filterAnomalyType = <T extends { type: string }>(rows: T[]) =>
    rows.filter((a) => {
      if (cat === 'cross_file_duplicates') return a.type === 'Cross-File Duplicate';
      if (cat === 'midnight_boundary') return a.type === 'Midnight Boundary Duplicate';
      if (cat === 'date_anomalies') return a.type === 'Date/Timestamp Consistency';
      return true;
    });

  const filteredTvcAnomalies = tvcData ? filterAnomalyType(tvcData.anomalies) : [];
  const filteredProgramAnomalies = programData ? filterAnomalyType(programData.anomalies) : [];

  const renderTvc = hasRunQc && tvcData && (scopeMode === 'all' || scopeMode === 'tvc');
  const renderProgram =
    hasRunProgramQc && programData && (scopeMode === 'all' || scopeMode === 'program');

  const combinedDatesCount = new Set([
    ...(tvcData?.dates ?? []),
    ...(programData?.dates ?? []),
  ]).size;

  const programBoundaryIssuesCount =
    programData?.channelFrequencies.filter((c) => c.boundaryViolation || c.exceeds1440).length ?? 0;

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">
            Cross-Date Broadcast Analysis (TVC &amp; Program)
          </h2>
          <p className="text-xs text-slate-500">
            Comparing {combinedDatesCount} broadcast date(s) across active TVC and Program files.
            Configure scope in the right-side Filters &amp; Options panel.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex border border-slate-200 bg-white rounded-md p-0.5 text-xs">
            <button
              type="button"
              onClick={() => setScopeMode('all')}
              className={`px-3 py-1.5 rounded font-medium transition-colors ${
                scopeMode === 'all'
                  ? 'bg-slate-900 text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              All Loaded
            </button>
            <button
              type="button"
              disabled={!hasRunQc}
              onClick={() => setScopeMode('tvc')}
              className={`px-3 py-1.5 rounded font-medium transition-colors disabled:opacity-40 ${
                scopeMode === 'tvc'
                  ? 'bg-slate-900 text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              TVC / Ads ({tvcData?.dates.length ?? 0}d)
            </button>
            <button
              type="button"
              disabled={!hasRunProgramQc}
              onClick={() => setScopeMode('program')}
              className={`px-3 py-1.5 rounded font-medium transition-colors disabled:opacity-40 ${
                scopeMode === 'program'
                  ? 'bg-slate-900 text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Programs ({programData?.dates.length ?? 0}d)
            </button>
          </div>

          <button
            type="button"
            onClick={handleExportCrossDate}
            className="px-3.5 py-1.5 text-xs font-medium text-white bg-slate-900 rounded hover:bg-slate-800 inline-flex items-center gap-1.5"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Export Cross-Date (.xlsx)</span>
          </button>
        </div>
      </div>

      {/* Cross-Date KPI Summary Strip (TVC + Program) */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-[11px] text-slate-500 block">Broadcast Dates</span>
          <span className="text-lg font-mono font-semibold text-slate-900">
            {combinedDatesCount}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-[11px] text-slate-500 block">TVC Cross-Date Anomalies</span>
          <span
            className={`text-lg font-mono font-semibold ${
              filteredTvcAnomalies.length > 0 ? 'text-red-700' : 'text-emerald-700'
            }`}
          >
            {hasRunQc ? filteredTvcAnomalies.length.toLocaleString() : '—'}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-[11px] text-slate-500 block">Program Cross-Date Anomalies</span>
          <span
            className={`text-lg font-mono font-semibold ${
              filteredProgramAnomalies.length > 0 ? 'text-red-700' : 'text-emerald-700'
            }`}
          >
            {hasRunProgramQc ? filteredProgramAnomalies.length.toLocaleString() : '—'}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-[11px] text-slate-500 block">Program Boundary / 1440 Issues</span>
          <span
            className={`text-lg font-mono font-semibold ${
              programBoundaryIssuesCount > 0 ? 'text-red-700' : 'text-emerald-700'
            }`}
          >
            {hasRunProgramQc ? programBoundaryIssuesCount.toLocaleString() : '—'}
          </span>
        </div>
      </div>

      {/* TVC / Ads Cross-Date Section */}
      {renderTvc && (
        <div className="space-y-4">
          <div className="flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-900">
              TVC / Advertisement Cross-Date Analysis
            </h3>
            <span className="text-xs font-mono text-slate-500">
              {tvcData.dates.length} date(s) · {tvcData.anomalies.length} anomaly item(s)
            </span>
          </div>

          {showAnomalies && (
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200">
                <h4 className="text-xs font-semibold text-slate-900">
                  TVC Cross-File Duplicates, Midnight Boundary &amp; Date Consistency (
                  {filteredTvcAnomalies.length})
                </h4>
              </div>
              <div className="overflow-x-auto max-h-80 overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                    <tr>
                      <th className="py-2 px-3 font-medium">Type</th>
                      <th className="py-2 px-3 font-medium">Severity</th>
                      <th className="py-2 px-3 font-medium">Channel</th>
                      <th className="py-2 px-3 font-medium">Company</th>
                      <th className="py-2 px-3 font-medium">Ad Name</th>
                      <th className="py-2 px-3 font-medium">Occurrence A</th>
                      <th className="py-2 px-3 font-medium">Occurrence B</th>
                      <th className="py-2 px-3 font-medium">Details</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredTvcAnomalies.length === 0 ? (
                      <tr>
                        <td colSpan={8} className="py-6 text-center text-slate-500">
                          No TVC cross-date or midnight boundary anomalies detected for the selected
                          filters.
                        </td>
                      </tr>
                    ) : (
                      filteredTvcAnomalies.slice(0, 200).map((a) => {
                        const rowTone =
                          a.severity === 'critical'
                            ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                            : a.severity === 'warning'
                              ? 'bg-amber-200/75 hover:bg-amber-200 text-amber-950'
                              : 'hover:bg-slate-50';
                        return (
                          <tr key={a.id} className={rowTone}>
                            <td className="py-2 px-3 font-medium whitespace-nowrap">{a.type}</td>
                            <td className="py-2 px-3 whitespace-nowrap">
                              <span
                                className={
                                  a.severity === 'critical'
                                    ? 'font-bold text-red-900'
                                    : a.severity === 'warning'
                                      ? 'font-bold text-amber-900'
                                      : 'text-sky-700 font-medium'
                                }
                              >
                                {a.severity.toUpperCase()}
                              </span>
                            </td>
                            <td className="py-2 px-3 whitespace-nowrap">{a.channelName}</td>
                            <td className="py-2 px-3 whitespace-nowrap">{a.company}</td>
                            <td className="py-2 px-3 font-medium">{a.adName}</td>
                            <td className="py-2 px-3 font-mono whitespace-nowrap">
                              {a.dateA} {a.timeA} (Row {a.rowA})
                            </td>
                            <td className="py-2 px-3 font-mono whitespace-nowrap">
                              {a.dateB ? `${a.dateB} ${a.timeB} (Row ${a.rowB})` : '—'}
                            </td>
                            <td className="py-2 px-3 max-w-md">{a.details}</td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </section>
          )}

          {!showAnomalies && (
            <div className="bg-white border border-slate-200 rounded-lg p-5 text-xs text-slate-500">
              Frequency tables apply to Program QC only. Switch Analysis Category to All Analyses,
              Possible Cross-File Duplicates, Midnight Boundary Checks, or Date &amp; Timestamp
              Consistency to inspect TVC cross-date issues.
            </div>
          )}
        </div>
      )}

      {/* Program Cross-Date Section */}
      {renderProgram && (
        <div className="space-y-4 pt-2">
          <div className="flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-900">
              Program Cross-Date Analysis
            </h3>
            <span className="text-xs font-mono text-slate-500">
              {programData.dates.length} date(s) · {programData.anomalies.length} anomaly item(s)
            </span>
          </div>

          {showAnomalies && (
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200">
                <h4 className="text-xs font-semibold text-slate-900">
                  Program Cross-File Duplicates, Midnight Boundary &amp; Time Consistency (
                  {filteredProgramAnomalies.length})
                </h4>
              </div>
              <div className="overflow-x-auto max-h-80 overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                    <tr>
                      <th className="py-2 px-3 font-medium">Type</th>
                      <th className="py-2 px-3 font-medium">Severity</th>
                      <th className="py-2 px-3 font-medium">Channel</th>
                      <th className="py-2 px-3 font-medium">Program Type</th>
                      <th className="py-2 px-3 font-medium">Program Name</th>
                      <th className="py-2 px-3 font-medium">Occurrence A</th>
                      <th className="py-2 px-3 font-medium">Occurrence B</th>
                      <th className="py-2 px-3 font-medium">Details</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredProgramAnomalies.length === 0 ? (
                      <tr>
                        <td colSpan={8} className="py-6 text-center text-slate-500">
                          No program cross-date or midnight boundary anomalies detected for the
                          selected filters.
                        </td>
                      </tr>
                    ) : (
                      filteredProgramAnomalies.slice(0, 200).map((a) => {
                        const rowTone =
                          a.severity === 'critical'
                            ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                            : a.severity === 'warning'
                              ? 'bg-amber-200/75 hover:bg-amber-200 text-amber-950'
                              : 'hover:bg-slate-50';
                        return (
                          <tr key={a.id} className={rowTone}>
                            <td className="py-2 px-3 font-medium whitespace-nowrap">{a.type}</td>
                            <td className="py-2 px-3 whitespace-nowrap">
                              <span
                                className={
                                  a.severity === 'critical'
                                    ? 'font-bold text-red-900'
                                    : a.severity === 'warning'
                                      ? 'font-bold text-amber-900'
                                      : 'text-sky-700 font-medium'
                                }
                              >
                                {a.severity.toUpperCase()}
                              </span>
                            </td>
                            <td className="py-2 px-3 whitespace-nowrap">{a.channelName}</td>
                            <td className="py-2 px-3 whitespace-nowrap">{a.programCategory}</td>
                            <td className="py-2 px-3 font-medium">{a.programName}</td>
                            <td className="py-2 px-3 font-mono whitespace-nowrap">
                              {a.dateA} {a.timeA} (Row {a.rowA})
                            </td>
                            <td className="py-2 px-3 font-mono whitespace-nowrap">
                              {a.dateB ? `${a.dateB} ${a.timeB} (Row ${a.rowB})` : '—'}
                            </td>
                            <td className="py-2 px-3 max-w-md">{a.details}</td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </section>
          )}

          {showChannelFreq && (
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200">
                <h4 className="text-xs font-semibold text-slate-900">
                  Program Daily Channel Summary &amp; Boundaries ({programData.channelFrequencies.length}{' '}
                  entries)
                </h4>
              </div>
              <div className="overflow-x-auto max-h-72 overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                    <tr>
                      <th className="py-2 px-3 font-medium">Broadcast Date</th>
                      <th className="py-2 px-3 font-medium">Channel Name</th>
                      <th className="py-2 px-3 font-medium">First Start</th>
                      <th className="py-2 px-3 font-medium">Last End</th>
                      <th className="py-2 px-3 font-medium text-right">Programs</th>
                      <th className="py-2 px-3 font-medium text-right">Total Duration (min)</th>
                      <th className="py-2 px-3 font-medium">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {programData.channelFrequencies.map((cf) => {
                      const hasError = cf.boundaryViolation || cf.exceeds1440;
                      const issues: string[] = [];
                      if (cf.boundaryViolation) issues.push('Boundary ≠ 00:00:01–23:59:59');
                      if (cf.exceeds1440) issues.push('Exceeds 1440 min');
                      return (
                        <tr
                          key={`${cf.date}_${cf.channel}`}
                          className={
                            hasError
                              ? 'bg-red-200/75 hover:bg-red-200 text-red-950'
                              : 'hover:bg-slate-50'
                          }
                        >
                          <td className="py-2 px-3 font-mono">{cf.date}</td>
                          <td className="py-2 px-3 font-medium">{cf.channel}</td>
                          <td
                            className={`py-2 px-3 font-mono ${
                              cf.firstStartTime !== '00:00:01' ? 'font-bold text-red-900' : ''
                            }`}
                          >
                            {cf.firstStartTime}
                          </td>
                          <td
                            className={`py-2 px-3 font-mono ${
                              cf.lastEndTime !== '23:59:59' ? 'font-bold text-red-900' : ''
                            }`}
                          >
                            {cf.lastEndTime}
                          </td>
                          <td className="py-2 px-3 font-mono text-right">{cf.programCount}</td>
                          <td className="py-2 px-3 font-mono text-right font-semibold">
                            {cf.totalMinutes.toFixed(1)} min
                          </td>
                          <td className="py-2 px-3 font-semibold">
                            {hasError ? (
                              <span className="text-red-900">{issues.join(' · ')}</span>
                            ) : (
                              <span className="text-emerald-700 font-medium">Valid</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </section>
          )}

          {showItemFreq && (
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200">
                <h4 className="text-xs font-semibold text-slate-900">
                  Program Frequency Across Dates (showing top{' '}
                  {Math.min(200, programData.programFrequencies.length)} of{' '}
                  {programData.programFrequencies.length.toLocaleString()})
                </h4>
              </div>
              <div className="overflow-x-auto max-h-80 overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                    <tr>
                      <th className="py-2 px-3 font-medium">Program Name</th>
                      <th className="py-2 px-3 font-medium">Program Type</th>
                      <th className="py-2 px-3 font-medium">Telecast Type</th>
                      <th className="py-2 px-3 font-medium text-right">Total Runs</th>
                      <th className="py-2 px-3 font-medium text-right">Active Dates</th>
                      <th className="py-2 px-3 font-medium">Channels</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {programData.programFrequencies.slice(0, 200).map((pf) => (
                      <tr key={pf.key} className="hover:bg-slate-50">
                        <td className="py-2 px-3 font-medium text-slate-900">{pf.programName}</td>
                        <td className="py-2 px-3 text-slate-700">{pf.programCategory}</td>
                        <td className="py-2 px-3 text-slate-700">{pf.telecastStatus}</td>
                        <td className="py-2 px-3 font-mono text-right font-semibold text-slate-900">
                          {pf.totalAppearances.toLocaleString()}
                        </td>
                        <td className="py-2 px-3 font-mono text-right text-slate-700">
                          {pf.datesCount}
                        </td>
                        <td className="py-2 px-3 text-slate-600 max-w-xs truncate">
                          {pf.channels.join(', ')}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          )}
        </div>
      )}
    </div>
  );
}
