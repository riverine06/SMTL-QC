import { RefreshCw } from 'lucide-react';
import { Link } from 'react-router-dom';
import { useQcWorkspace } from '../context/QcWorkspaceContext';
import { qcWorker } from '../workers/qcWorkerClient';

export function QcAnalysisPage() {
  const {
    masterMetadata,
    dailyFiles,
    hasRunQc,
    qcRunSummary,
    settings,
    setQcExecutionResult,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  const handleRerun = async () => {
    if (!hasRunQc) return;
    setProgress({ active: true, percent: 10, stage: 'Re-running QC validation engine...' });
    try {
      const out = await qcWorker.rerunQc(settings, (percent, stage) =>
        setProgress({ active: true, percent, stage })
      );
      setQcExecutionResult({ ...out, ranAt: new Date().toISOString() });
      showNotice(
        'success',
        `QC re-run complete: ${out.totalFindings.toLocaleString()} findings generated.`
      );
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'QC re-run failed.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  if (!hasRunQc || !qcRunSummary) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 max-w-xl mx-auto mt-8 text-center space-y-3">
        <h2 className="text-base font-semibold text-slate-900">No Active Daily Upload</h2>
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

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">QC Validation Engine Summary</h2>
          <p className="text-xs text-slate-500">
            Last executed: {new Date(qcRunSummary.ranAt).toLocaleString()}{' '}
            {masterMetadata
              ? `against Master ${masterMetadata.filename}`
              : '(Daily-only mode — upload Master later for type & duration mismatch checks)'}
          </p>
        </div>

        <button
          type="button"
          onClick={handleRerun}
          className="px-3.5 py-2 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700 flex items-center gap-1.5"
        >
          <RefreshCw className="w-3.5 h-3.5" />
          <span>Re-run QC Analysis</span>
        </button>
      </div>

      <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-xs text-slate-500 block">Daily Records Audited</span>
          <span className="text-xl font-semibold font-mono text-slate-900">
            {qcRunSummary.totalDailyRecords.toLocaleString()}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-xs text-slate-500 block">Exact Channel+Ad Matches</span>
          <span className="text-xl font-semibold font-mono text-emerald-700">
            {qcRunSummary.matchedCount.toLocaleString()}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-xs text-slate-500 block">Channel Mismatches</span>
          <span className="text-xl font-semibold font-mono text-amber-700">
            {qcRunSummary.channelMismatchCount.toLocaleString()}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-xs text-slate-500 block">Unmatched Ads</span>
          <span className="text-xl font-semibold font-mono text-amber-700">
            {qcRunSummary.unmatchedCount.toLocaleString()}
          </span>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <span className="text-xs text-slate-500 block">Total QC Findings</span>
          <span className="text-xl font-semibold font-mono text-red-700">
            {qcRunSummary.totalFindings.toLocaleString()}
          </span>
        </div>
      </div>

      {/* Active Rules Matrix */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200">
          <h3 className="text-sm font-semibold text-slate-900">Active Validation Rule Configuration</h3>
        </div>
        <div className="divide-y divide-slate-100 text-xs">
          <div className="px-4 py-2.5 flex items-center justify-between">
            <span className="font-medium text-slate-800">Advertisement Matching</span>
            <span className="font-mono text-slate-600">
              Strict Normalized Exact ({settings.matchingMode})
            </span>
          </div>
          <div className="px-4 py-2.5 flex items-center justify-between">
            <span className="font-medium text-slate-800">TVC Duration Tolerance (Master-Governed)</span>
            <span className="font-mono text-slate-600">
              ±{settings.tvcDurationToleranceSec}s ({settings.severityOverrides.tvcDuration})
            </span>
          </div>
          <div className="px-4 py-2.5 flex items-center justify-between">
            <span className="font-medium text-slate-800">Non-TVC Duration Tolerance</span>
            <span className="font-mono text-slate-600">
              ±{settings.nonTvcDurationToleranceSec}s ({settings.severityOverrides.nonTvcDuration})
            </span>
          </div>
          <div className="px-4 py-2.5 flex items-center justify-between">
            <span className="font-medium text-slate-800">Low-Quantity Thresholds</span>
            <span className="font-mono text-slate-600">
              Single ≤ {settings.singleAppearanceThreshold} · Low ≤ {settings.lowQuantityThreshold}
            </span>
          </div>
          <div className="px-4 py-2.5 flex items-center justify-between">
            <span className="font-medium text-slate-800">Duplicate Detection Window</span>
            <span className="font-mono text-slate-600">
              Exact (0s) &amp; Potential (≤ {settings.duplicateToleranceSec}s)
            </span>
          </div>
        </div>
      </section>

      {/* Session Daily Files Summary */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200">
          <h3 className="text-sm font-semibold text-slate-900">
            Processed Daily Files ({dailyFiles.length})
          </h3>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
              <tr>
                <th className="py-2 px-3 font-medium">Filename</th>
                <th className="py-2 px-3 font-medium">Worksheet</th>
                <th className="py-2 px-3 font-medium">Date Range</th>
                <th className="py-2 px-3 font-medium text-right">Rows</th>
                <th className="py-2 px-3 font-medium text-right">Channels</th>
                <th className="py-2 px-3 font-medium text-right">Invalid Rows</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {dailyFiles.map((f) => (
                <tr key={f.fileId}>
                  <td className="py-2 px-3 font-medium text-slate-900">{f.filename}</td>
                  <td className="py-2 px-3 text-slate-600">{f.sheetName}</td>
                  <td className="py-2 px-3 font-mono text-slate-600">
                    {f.minDate || '—'} to {f.maxDate || '—'}
                  </td>
                  <td className="py-2 px-3 font-mono text-right">
                    {f.recordCount.toLocaleString()}
                  </td>
                  <td className="py-2 px-3 font-mono text-right">{f.channelCount}</td>
                  <td className="py-2 px-3 font-mono text-right">{f.invalidRowCount}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
}
