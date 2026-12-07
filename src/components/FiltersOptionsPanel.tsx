import { Download, RotateCcw, X } from 'lucide-react';
import { useEffect, useState } from 'react';
import { useLocation } from 'react-router-dom';
import {
  DEFAULT_CROSS_DATE_FILTERS,
  DEFAULT_DASHBOARD_FILTERS,
  DEFAULT_FINDINGS_FILTERS,
  DEFAULT_PROGRAM_FILTERS,
  DEFAULT_SORT_OPTION,
  useQcWorkspace,
} from '../context/QcWorkspaceContext';
import type {
  ColumnVisibilityState,
  CrossDateFilters,
  QcSettings,
  QcSeverity,
  SortOption,
} from '../types/qc';
import { DEFAULT_COLUMN_VISIBILITY, DEFAULT_QC_SETTINGS } from '../types/qc';
import { BLANK_COMPANY_OPTION } from '../engine/normalize';
import { qcWorker } from '../workers/qcWorkerClient';
import { MultiSelectChecklist } from './MultiSelectChecklist';

const ALL_SEVERITIES: QcSeverity[] = ['critical', 'warning', 'info'];

const COLUMN_LABELS: Array<{ key: keyof ColumnVisibilityState; label: string }> = [
  { key: 'adName', label: 'Advertisement Name' },
  { key: 'company', label: 'Company' },
  { key: 'channelName', label: 'Channel' },
  { key: 'adDate', label: 'Date' },
  { key: 'masterAdType', label: 'Master Ad Type' },
  { key: 'loggedAdType', label: 'Logged Ad Type' },
  { key: 'expectedDuration', label: 'Expected Duration' },
  { key: 'actualDuration', label: 'Actual Duration' },
  { key: 'difference', label: 'Difference' },
  { key: 'appearanceCount', label: 'Appearance Count' },
  { key: 'issueCategory', label: 'QC Issue' },
  { key: 'severity', label: 'Severity' },
];

export function FiltersOptionsPanel({ onCloseMobile }: { onCloseMobile?: () => void }) {
  const { pathname } = useLocation();
  const {
    hasRunQc,
    qcDataVersion,
    masterMetadata,
    settings,
    saveSettings,
    dashboardFilters,
    setDashboardFilters,
    findingsFilters,
    setFindingsFilters,
    findingsSort,
    setFindingsSort,
    columnVisibility,
    setColumnVisibility,
    crossDateFilters,
    setCrossDateFilters,
    hasRunProgramQc,
    programDataVersion,
    programFilters,
    setProgramFilters,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  // Available facet options fetched from Worker
  const [facetChannels, setFacetChannels] = useState<string[]>([]);
  const [facetBrands, setFacetBrands] = useState<string[]>([]);
  const [facetAdTypes, setFacetAdTypes] = useState<string[]>([]);
  const [facetMasterTypes, setFacetMasterTypes] = useState<string[]>([]);
  const [facetLoggedTypes, setFacetLoggedTypes] = useState<string[]>([]);
  const [programChannels, setProgramChannels] = useState<string[]>([]);
  const [programCategories, setProgramCategories] = useState<string[]>([]);

  const [draftSettings, setDraftSettings] = useState<QcSettings>(settings);

  useEffect(() => {
    setDraftSettings(settings);
  }, [settings]);

  useEffect(() => {
    if (!hasRunProgramQc) {
      setProgramChannels([]);
      setProgramCategories([]);
      return;
    }
    let cancelled = false;
    qcWorker.queryProgramFindings(DEFAULT_PROGRAM_FILTERS, 1, 1).then((res) => {
      if (cancelled) return;
      setProgramChannels(res.summary?.availableChannels ?? []);
      setProgramCategories(res.summary?.availableCategories ?? []);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunProgramQc, programDataVersion]);

  useEffect(() => {
    if (!hasRunQc) {
      setFacetChannels([]);
      setFacetBrands([]);
      setFacetAdTypes([]);
      setFacetMasterTypes([]);
      setFacetLoggedTypes([]);
      return;
    }

    let cancelled = false;
    Promise.all([
      qcWorker.getDashboardStats(DEFAULT_DASHBOARD_FILTERS),
      qcWorker.queryFindings(DEFAULT_FINDINGS_FILTERS, DEFAULT_SORT_OPTION, 1, 1),
    ]).then(([dash, find]) => {
      if (cancelled) return;
      setFacetChannels(dash.availableChannels);
      setFacetBrands(dash.availableBrands);
      setFacetAdTypes(dash.availableAdTypes);
      setFacetMasterTypes(find.availableMasterAdTypes);
      setFacetLoggedTypes(find.availableLoggedAdTypes);
    });
    return () => {
      cancelled = true;
    };
  }, [hasRunQc, qcDataVersion]);

  const handleExportFiltered = async () => {
    setProgress({ active: true, percent: 15, stage: 'Exporting filtered QC findings...' });
    try {
      const { buffer, filename } = await qcWorker.exportExcel(
        {
          scope: 'filtered',
          filters: {
            ...findingsFilters,
            dateFrom: '',
            dateTo: '',
          },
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
      showNotice('error', err instanceof Error ? err.message : 'Export failed.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const handleExportProgramFiltered = async () => {
    setProgress({ active: true, percent: 25, stage: 'Exporting Program QC report...' });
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

  const renderPanelBody = () => {
    if (pathname.startsWith('/program-qc')) {
      const selectedChannel = programFilters.channels[0] ?? '';
      const selectedType = programFilters.categories[0] ?? '';

      return (
        <div className="space-y-4">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">Channel</label>
            <select
              value={selectedChannel}
              onChange={(e) =>
                setProgramFilters({
                  ...programFilters,
                  channels: e.target.value ? [e.target.value] : [],
                })
              }
              className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
            >
              <option value="">All Channels ({programChannels.length})</option>
              {programChannels.map((ch) => (
                <option key={ch} value={ch}>
                  {ch}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">Program Type</label>
            <select
              value={selectedType}
              onChange={(e) =>
                setProgramFilters({
                  ...programFilters,
                  categories: e.target.value ? [e.target.value] : [],
                })
              }
              className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
            >
              <option value="">All Program Types ({programCategories.length})</option>
              {programCategories.map((cat) => (
                <option key={cat} value={cat}>
                  {cat}
                </option>
              ))}
            </select>
          </div>

          <div className="pt-3 border-t border-slate-200 space-y-2">
            <button
              type="button"
              onClick={() => setProgramFilters({ ...DEFAULT_PROGRAM_FILTERS })}
              className="w-full py-1.5 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 transition-colors"
            >
              Reset Filters
            </button>
            <button
              type="button"
              disabled={!hasRunProgramQc}
              onClick={handleExportProgramFiltered}
              className="w-full py-2 px-3 text-xs font-medium text-slate-800 bg-slate-100 border border-slate-300 rounded hover:bg-slate-200 disabled:opacity-50 flex items-center justify-center gap-1.5 transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export Program QC (.xlsx)</span>
            </button>
          </div>
        </div>
      );
    }

    if (pathname.startsWith('/qc-findings')) {
      return (
        <div className="space-y-4">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Advertisement Name
            </label>
            <input
              type="text"
              value={findingsFilters.adName}
              onChange={(e) =>
                setFindingsFilters({ ...findingsFilters, adName: e.target.value })
              }
              placeholder="Contains ad name..."
              className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
            />
          </div>

          <MultiSelectChecklist
            label="Channel Name"
            options={facetChannels}
            selected={findingsFilters.channels}
            onChange={(channels) => setFindingsFilters({ ...findingsFilters, channels })}
            allOptionLabel="All Channels"
          />

          <MultiSelectChecklist
            label="Company / Brand"
            options={facetBrands}
            selected={findingsFilters.brands}
            onChange={(brands) => setFindingsFilters({ ...findingsFilters, brands })}
            blankOptionLabel={BLANK_COMPANY_OPTION}
          />

          <MultiSelectChecklist
            label="Master Advertisement Type"
            options={facetMasterTypes}
            selected={findingsFilters.masterAdTypes}
            onChange={(masterAdTypes) =>
              setFindingsFilters({ ...findingsFilters, masterAdTypes })
            }
          />

          <MultiSelectChecklist
            label="Logged Advertisement Type"
            options={facetLoggedTypes}
            selected={findingsFilters.loggedAdTypes}
            onChange={(loggedAdTypes) =>
              setFindingsFilters({ ...findingsFilters, loggedAdTypes })
            }
          />

          <MultiSelectChecklist
            label="Severity"
            options={ALL_SEVERITIES}
            selected={findingsFilters.severities}
            onChange={(severities) =>
              setFindingsFilters({
                ...findingsFilters,
                severities: severities as QcSeverity[],
              })
            }
          />

          <div className="pt-2 border-t border-slate-200 space-y-2">
            <span className="block text-xs font-semibold text-slate-800">Sort Options</span>
            <div className="grid grid-cols-2 gap-2">
              <select
                value={findingsSort.field}
                onChange={(e) =>
                  setFindingsSort({
                    ...findingsSort,
                    field: e.target.value as SortOption['field'],
                  })
                }
                className="px-2 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
              >
                <option value="severity">Severity</option>
                <option value="adDate">Date</option>
                <option value="adName">Ad Name</option>
                <option value="company">Company</option>
                <option value="channelName">Channel</option>
                <option value="issueCategory">QC Issue</option>
                <option value="durationDiffSec">Duration Diff</option>
                <option value="appearanceCount">Appearance Count</option>
              </select>
              <select
                value={findingsSort.direction}
                onChange={(e) =>
                  setFindingsSort({
                    ...findingsSort,
                    direction: e.target.value as 'asc' | 'desc',
                  })
                }
                className="px-2 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
              >
                <option value="desc">Descending</option>
                <option value="asc">Ascending</option>
              </select>
            </div>
          </div>

          <div className="pt-2 border-t border-slate-200 space-y-1.5">
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold text-slate-800">Column Visibility</span>
              <button
                type="button"
                onClick={() => setColumnVisibility({ ...DEFAULT_COLUMN_VISIBILITY })}
                className="text-xs text-blue-600 hover:text-blue-700"
              >
                Show All
              </button>
            </div>
            <div className="grid grid-cols-1 gap-1 max-h-40 overflow-y-auto border border-slate-200 rounded p-2 bg-slate-50/60">
              {COLUMN_LABELS.map((col) => (
                <label
                  key={col.key}
                  className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    checked={columnVisibility[col.key]}
                    onChange={(e) =>
                      setColumnVisibility({ ...columnVisibility, [col.key]: e.target.checked })
                    }
                    className="rounded border-slate-300 text-blue-600"
                  />
                  <span>{col.label}</span>
                </label>
              ))}
            </div>
          </div>

          <div className="pt-3 border-t border-slate-200 space-y-2">
            <div className="grid grid-cols-2 gap-2">
              <button
                type="button"
                onClick={() => {
                  setFindingsFilters({ ...DEFAULT_FINDINGS_FILTERS });
                  setFindingsSort({ ...DEFAULT_SORT_OPTION });
                }}
                className="py-1.5 px-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 transition-colors"
              >
                Reset Filters
              </button>
              <button
                type="button"
                onClick={() => {
                  setFindingsFilters({ ...DEFAULT_FINDINGS_FILTERS });
                  setFindingsSort({ ...DEFAULT_SORT_OPTION });
                  setColumnVisibility({ ...DEFAULT_COLUMN_VISIBILITY });
                }}
                className="py-1.5 px-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 transition-colors"
              >
                Clear All
              </button>
            </div>
            <button
              type="button"
              disabled={!hasRunQc}
              onClick={handleExportFiltered}
              className="w-full py-2 px-3 text-xs font-medium text-slate-800 bg-slate-100 border border-slate-300 rounded hover:bg-slate-200 disabled:opacity-50 flex items-center justify-center gap-1.5 transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export Filtered Results</span>
            </button>
          </div>
        </div>
      );
    }

    if (pathname.startsWith('/cross-date-analysis')) {
      const mergedCrossDateChannels = Array.from(
        new Set([...facetChannels, ...programChannels])
      ).sort((a, b) => a.localeCompare(b));

      return (
        <div className="space-y-4">
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Start Date</label>
              <input
                type="date"
                value={crossDateFilters.dateFrom}
                onChange={(e) =>
                  setCrossDateFilters({ ...crossDateFilters, dateFrom: e.target.value })
                }
                className="w-full px-2 py-1.5 text-xs bg-white border border-slate-200 rounded"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">End Date</label>
              <input
                type="date"
                value={crossDateFilters.dateTo}
                onChange={(e) =>
                  setCrossDateFilters({ ...crossDateFilters, dateTo: e.target.value })
                }
                className="w-full px-2 py-1.5 text-xs bg-white border border-slate-200 rounded"
              />
            </div>
          </div>

          <MultiSelectChecklist
            label="Channel Selection"
            options={mergedCrossDateChannels}
            selected={crossDateFilters.channels}
            onChange={(channels) => setCrossDateFilters({ ...crossDateFilters, channels })}
            allOptionLabel="All Channels"
          />

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Ad / Program Name
            </label>
            <input
              type="text"
              value={crossDateFilters.adName}
              onChange={(e) =>
                setCrossDateFilters({ ...crossDateFilters, adName: e.target.value })
              }
              placeholder="Filter by ad or program name..."
              className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded"
            />
          </div>

          {programCategories.length > 0 && (
            <MultiSelectChecklist
              label="Program Type (Programs)"
              options={programCategories}
              selected={crossDateFilters.programCategories ?? []}
              onChange={(programCategories) =>
                setCrossDateFilters({ ...crossDateFilters, programCategories })
              }
            />
          )}

          <MultiSelectChecklist
            label="Brand Selection (TVC)"
            options={facetBrands}
            selected={crossDateFilters.brands}
            onChange={(brands) => setCrossDateFilters({ ...crossDateFilters, brands })}
            blankOptionLabel={BLANK_COMPANY_OPTION}
          />

          <MultiSelectChecklist
            label="Advertisement Type (TVC)"
            options={facetAdTypes}
            selected={crossDateFilters.adTypes}
            onChange={(adTypes) => setCrossDateFilters({ ...crossDateFilters, adTypes })}
          />

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Analysis Category
            </label>
            <select
              value={crossDateFilters.analysisCategory}
              onChange={(e) =>
                setCrossDateFilters({
                  ...crossDateFilters,
                  analysisCategory: e.target.value as CrossDateFilters['analysisCategory'],
                })
              }
              className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded"
            >
              <option value="all">All Analyses</option>
              <option value="channel_frequency">Daily Summary by Channel (Programs)</option>
              <option value="ad_frequency">Program Frequency Across Dates</option>
              <option value="cross_file_duplicates">Possible Cross-File Duplicates</option>
              <option value="midnight_boundary">Midnight Boundary Checks</option>
              <option value="date_anomalies">Date & Timestamp Consistency</option>
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Minimum Program Frequency Threshold
            </label>
            <input
              type="number"
              min={1}
              max={1000}
              value={crossDateFilters.frequencyThreshold}
              onChange={(e) =>
                setCrossDateFilters({
                  ...crossDateFilters,
                  frequencyThreshold: Math.max(1, Number(e.target.value) || 1),
                })
              }
              className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
            />
          </div>

          <div className="pt-3 border-t border-slate-200">
            <button
              type="button"
              onClick={() => setCrossDateFilters({ ...DEFAULT_CROSS_DATE_FILTERS })}
              className="w-full py-2 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 transition-colors"
            >
              Reset Filters
            </button>
          </div>
        </div>
      );
    }

    if (pathname === '/' || pathname.startsWith('/dashboard')) {
      return (
        <div className="space-y-4">
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Date From</label>
              <input
                type="date"
                value={dashboardFilters.dateFrom}
                onChange={(e) =>
                  setDashboardFilters({ ...dashboardFilters, dateFrom: e.target.value })
                }
                className="w-full px-2 py-1.5 text-xs bg-white border border-slate-200 rounded"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Date To</label>
              <input
                type="date"
                value={dashboardFilters.dateTo}
                onChange={(e) =>
                  setDashboardFilters({ ...dashboardFilters, dateTo: e.target.value })
                }
                className="w-full px-2 py-1.5 text-xs bg-white border border-slate-200 rounded"
              />
            </div>
          </div>

          <MultiSelectChecklist
            label="Channel Selection"
            options={facetChannels}
            selected={dashboardFilters.channels}
            onChange={(channels) => setDashboardFilters({ ...dashboardFilters, channels })}
            allOptionLabel="All Channels"
          />

          <MultiSelectChecklist
            label="Advertisement Type"
            options={facetAdTypes}
            selected={dashboardFilters.adTypes}
            onChange={(adTypes) => setDashboardFilters({ ...dashboardFilters, adTypes })}
          />

          <MultiSelectChecklist
            label="Brand Selection"
            options={facetBrands}
            selected={dashboardFilters.brands}
            onChange={(brands) => setDashboardFilters({ ...dashboardFilters, brands })}
            blankOptionLabel={BLANK_COMPANY_OPTION}
          />

          <div className="pt-3 border-t border-slate-200">
            <button
              type="button"
              onClick={() => setDashboardFilters({ ...DEFAULT_DASHBOARD_FILTERS })}
              className="w-full py-2 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 transition-colors"
            >
              Reset Filters
            </button>
          </div>
        </div>
      );
    }

    if (pathname.startsWith('/settings')) {
      return (
        <div className="space-y-4">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Single Appearance Threshold (spots)
            </label>
            <input
              type="number"
              min={1}
              max={10}
              value={draftSettings.singleAppearanceThreshold}
              onChange={(e) =>
                setDraftSettings({
                  ...draftSettings,
                  singleAppearanceThreshold: Math.max(1, Number(e.target.value) || 1),
                })
              }
              className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Low Quantity Threshold (spots)
            </label>
            <input
              type="number"
              min={1}
              max={20}
              value={draftSettings.lowQuantityThreshold}
              onChange={(e) =>
                setDraftSettings({
                  ...draftSettings,
                  lowQuantityThreshold: Math.max(1, Number(e.target.value) || 2),
                })
              }
              className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              TVC Duration Tolerance (seconds)
            </label>
            <input
              type="number"
              min={0}
              max={600}
              value={draftSettings.tvcDurationToleranceSec}
              onChange={(e) =>
                setDraftSettings({
                  ...draftSettings,
                  tvcDurationToleranceSec: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Non-TVC Duration Tolerance (seconds)
            </label>
            <input
              type="number"
              min={0}
              max={600}
              value={draftSettings.nonTvcDurationToleranceSec}
              onChange={(e) =>
                setDraftSettings({
                  ...draftSettings,
                  nonTvcDurationToleranceSec: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Duplicate Detection Tolerance (seconds)
            </label>
            <input
              type="number"
              min={0}
              max={3600}
              value={draftSettings.duplicateToleranceSec}
              onChange={(e) =>
                setDraftSettings({
                  ...draftSettings,
                  duplicateToleranceSec: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Matching Strictness / Fuzzy Sensitivity
            </label>
            <select
              value={draftSettings.matchingMode}
              onChange={(e) =>
                setDraftSettings({
                  ...draftSettings,
                  matchingMode: e.target.value as QcSettings['matchingMode'],
                })
              }
              className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded mb-2"
            >
              <option value="strict_exact">Strict Normalized Exact (Case-Insensitive)</option>
              <option value="strict_exact_case_sensitive">Strict Exact (Case-Sensitive)</option>
            </select>
            <div className="flex items-center justify-between text-[11px] text-slate-500">
              <span>Exactness Sensitivity</span>
              <span className="font-mono">{draftSettings.fuzzySensitivity}% (Strict)</span>
            </div>
            <input
              type="range"
              min={80}
              max={100}
              value={draftSettings.fuzzySensitivity}
              onChange={(e) =>
                setDraftSettings({
                  ...draftSettings,
                  fuzzySensitivity: Number(e.target.value),
                })
              }
              className="w-full accent-blue-600"
            />
          </div>

          <div className="pt-2 border-t border-slate-200 space-y-2">
            <span className="block text-xs font-semibold text-slate-800">QC Severity Overrides</span>
            {(
              [
                ['typeMismatch', 'Type Mismatch'],
                ['tvcDuration', 'TVC Duration Mismatch'],
                ['nonTvcDuration', 'Non-TVC Duration'],
                ['lowQuantity', 'Low Quantity'],
                ['exactDuplicate', 'Exact Duplicate'],
                ['potentialDuplicate', 'Potential Duplicate'],
                ['unmatched', 'Unmatched Ad'],
              ] as const
            ).map(([key, label]) => (
              <div key={key} className="flex items-center justify-between gap-2">
                <span className="text-xs text-slate-700 truncate">{label}</span>
                <select
                  value={draftSettings.severityOverrides[key]}
                  onChange={(e) =>
                    setDraftSettings({
                      ...draftSettings,
                      severityOverrides: {
                        ...draftSettings.severityOverrides,
                        [key]: e.target.value as QcSeverity,
                      },
                    })
                  }
                  className="px-2 py-1 text-xs bg-white border border-slate-200 rounded"
                >
                  <option value="critical">Critical</option>
                  <option value="warning">Warning</option>
                  <option value="info">Info</option>
                </select>
              </div>
            ))}
          </div>

          <div className="pt-2 border-t border-slate-200 space-y-2">
            <span className="block text-xs font-semibold text-slate-800">Program QC Limits</span>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Daily Max Program Minutes
              </label>
              <input
                type="number"
                min={60}
                max={2880}
                value={draftSettings.programConfig.dailyMaxMinutes}
                onChange={(e) =>
                  setDraftSettings({
                    ...draftSettings,
                    programConfig: {
                      ...draftSettings.programConfig,
                      dailyMaxMinutes: Math.max(60, Number(e.target.value) || 1440),
                    },
                  })
                }
                className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Overlap Tolerance (seconds)
              </label>
              <input
                type="number"
                min={0}
                max={300}
                value={draftSettings.programConfig.overlapToleranceSec}
                onChange={(e) =>
                  setDraftSettings({
                    ...draftSettings,
                    programConfig: {
                      ...draftSettings.programConfig,
                      overlapToleranceSec: Math.max(0, Number(e.target.value) || 0),
                    },
                  })
                }
                className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
              />
            </div>
          </div>

          <div className="pt-3 border-t border-slate-200 space-y-2">
            <button
              type="button"
              onClick={() => saveSettings(draftSettings, true)}
              className="w-full py-2 px-3 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700 transition-colors"
            >
              Save & Re-run QC
            </button>
            <button
              type="button"
              onClick={() => {
                setDraftSettings({ ...DEFAULT_QC_SETTINGS });
                saveSettings({ ...DEFAULT_QC_SETTINGS }, true);
              }}
              className="w-full py-1.5 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 flex items-center justify-center gap-1.5"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Restore Defaults</span>
            </button>
          </div>
        </div>
      );
    }

    return (
      <div className="space-y-4 text-xs text-slate-600">
        <div className="space-y-1">
          <p className="font-semibold text-slate-800">Active QC Thresholds</p>
          <p>Matching: Strict Normalized Exact</p>
          <p className="font-mono">
            TVC Tolerance: {settings.tvcDurationToleranceSec === 0 ? '0s (Strict)' : `±${settings.tvcDurationToleranceSec}s`}
          </p>
          <p className="font-mono">Non-TVC Tolerance: ±{settings.nonTvcDurationToleranceSec}s</p>
          <p className="font-mono">Low Quantity: ≤ {settings.lowQuantityThreshold} spots</p>
          <p className="font-mono">Duplicate Window: ≤ {settings.duplicateToleranceSec}s</p>
        </div>
        <div className="pt-3 border-t border-slate-200 space-y-1">
          <p className="font-semibold text-slate-800">Master Reference Status</p>
          {masterMetadata ? (
            <>
              <p className="truncate font-medium text-slate-900">{masterMetadata.filename}</p>
              <p className="font-mono text-slate-500">
                {masterMetadata.totalRecords.toLocaleString()} rows · {masterMetadata.uniqueAdCount.toLocaleString()} ads
              </p>
            </>
          ) : (
            <p className="text-amber-700">No active Master dataset uploaded.</p>
          )}
        </div>
      </div>
    );
  };

  return (
    <div className="flex flex-col h-full min-h-0 bg-white">
      <div className="flex items-center justify-between px-4 py-3 border-b border-slate-200 shrink-0">
        <div>
          <h2 className="text-sm font-semibold text-slate-900">Filters &amp; Options</h2>
          <p className="text-[11px] text-slate-500">Contextual controls for active view</p>
        </div>
        {onCloseMobile && (
          <button
            type="button"
            onClick={onCloseMobile}
            aria-label="Close Filters & Options"
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded hover:bg-slate-100"
          >
            <X className="w-4 h-4" />
          </button>
        )}
      </div>

      <div className="flex-1 min-h-0 overflow-y-auto p-4">{renderPanelBody()}</div>
    </div>
  );
}
