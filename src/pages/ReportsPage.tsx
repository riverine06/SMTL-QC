import { Download } from 'lucide-react';
import { Link } from 'react-router-dom';
import { useQcWorkspace } from '../context/QcWorkspaceContext';
import type { ExportScope } from '../types/qc';
import { qcWorker } from '../workers/qcWorkerClient';

const EXPORT_OPTIONS: Array<{
  scope: ExportScope;
  title: string;
  description: string;
}> = [
  {
    scope: 'complete',
    title: 'Complete QC Findings Report',
    description:
      'Includes an Executive Summary sheet plus all detected QC discrepancies with source filenames, worksheets, and Excel row numbers.',
  },
  {
    scope: 'filtered',
    title: 'Filtered QC Findings Export',
    description:
      'Exports only the rows matching your active Filters & Options selection on the QC Findings page.',
  },
  {
    scope: 'type_mismatch',
    title: 'Type Mismatches Report',
    description:
      'Isolates TVC logged as L-Shape, L-Shape logged as TVC, Popup, F-Corner, and other advertisement category discrepancies.',
  },
  {
    scope: 'tvc_duration',
    title: 'TVC Duration Errors',
    description:
      'Strict 0-second Master-governed TVC duration discrepancies (including TVCs misclassified in daily logs).',
  },
  {
    scope: 'non_tvc_duration',
    title: 'Non-TVC Duration Warnings',
    description:
      'Non-TVC duration deviations exceeding your configured tolerance threshold.',
  },
  {
    scope: 'low_quantity',
    title: 'Low-Quantity & Single-Appearance Ads',
    description:
      'Advertisements appearing once or below your low-quantity threshold per date, channel, and brand.',
  },
  {
    scope: 'duplicates',
    title: 'Duplicate Records Report',
    description:
      'All Exact Duplicates and Potential / Overlapping Duplicates requiring manual verification.',
  },
  {
    scope: 'cross_date',
    title: 'Cross-Date Analysis Workbook',
    description:
      'Multi-sheet export containing TVC Cross-File / Midnight Boundary Anomalies and Program Cross-Date Analysis.',
  },
];

export function ReportsPage() {
  const {
    hasRunQc,
    hasRunProgramQc,
    findingsFilters,
    dashboardFilters,
    crossDateFilters,
    programFilters,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  const triggerDownload = (buffer: Uint8Array, filename: string) => {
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
    showNotice('success', `Downloaded ${filename}`);
  };

  const triggerExport = async (scope: ExportScope) => {
    setProgress({ active: true, percent: 15, stage: 'Generating Excel workbook...' });
    try {
      if (scope === 'program_qc') {
        const { buffer, filename } = await qcWorker.exportProgramExcel(
          programFilters,
          (percent, stage) => setProgress({ active: true, percent, stage })
        );
        triggerDownload(buffer, filename);
        return;
      }

      const { buffer, filename } = await qcWorker.exportExcel(
        {
          scope,
          filters: findingsFilters,
          dashboardFilters,
          crossDateFilters,
        },
        (percent, stage) => setProgress({ active: true, percent, stage })
      );
      triggerDownload(buffer, filename);
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Excel export failed.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  if (!hasRunQc && !hasRunProgramQc) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 max-w-xl mx-auto mt-8 text-center space-y-3">
        <h2 className="text-base font-semibold text-slate-900">No QC Reports to Export</h2>
        <p className="text-xs text-slate-600">
          Upload Daily Advertisement Excel reports or Program Excel files before exporting Excel
          workbooks.
        </p>
        <div className="flex items-center justify-center gap-2">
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

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-lg font-semibold text-slate-900">QC Excel Reports &amp; Exports</h2>
        <p className="text-xs text-slate-500">
          Formatted `.xlsx` exports preserving original filenames, worksheet names, and exact Excel
          row numbers.
        </p>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {hasRunProgramQc && (
          <div className="bg-white border border-slate-200 rounded-lg p-4 flex flex-col justify-between gap-4">
            <div className="space-y-1">
              <h3 className="text-sm font-semibold text-slate-900">
                Program Files QC Report
              </h3>
              <p className="text-xs text-slate-600 leading-relaxed">
                Three-sheet export with Daily Channel Duration Totals (1440 min limit), Channels with
                Issues, and all filtered Program QC findings.
              </p>
            </div>
            <div>
              <button
                type="button"
                onClick={() => triggerExport('program_qc')}
                className="px-3.5 py-2 text-xs font-medium text-white bg-slate-900 rounded hover:bg-slate-800 inline-flex items-center gap-1.5"
              >
                <Download className="w-3.5 h-3.5" />
                <span>Download .xlsx</span>
              </button>
            </div>
          </div>
        )}

        {(hasRunQc || hasRunProgramQc) &&
          EXPORT_OPTIONS.filter((opt) => (opt.scope === 'cross_date' ? true : hasRunQc)).map(
            (opt) => (
              <div
                key={opt.scope}
                className="bg-white border border-slate-200 rounded-lg p-4 flex flex-col justify-between gap-4"
              >
                <div className="space-y-1">
                  <h3 className="text-sm font-semibold text-slate-900">{opt.title}</h3>
                  <p className="text-xs text-slate-600 leading-relaxed">{opt.description}</p>
                </div>
                <div>
                  <button
                    type="button"
                    onClick={() => triggerExport(opt.scope)}
                    className="px-3.5 py-2 text-xs font-medium text-white bg-slate-900 rounded hover:bg-slate-800 inline-flex items-center gap-1.5"
                  >
                    <Download className="w-3.5 h-3.5" />
                    <span>Download .xlsx</span>
                  </button>
                </div>
              </div>
            )
          )}
      </div>
    </div>
  );
}
