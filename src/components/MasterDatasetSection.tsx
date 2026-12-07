import {
  AlertCircle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  RefreshCw,
  Upload,
} from 'lucide-react';
import React, { useEffect, useRef, useState } from 'react';
import { useQcWorkspace } from '../context/QcWorkspaceContext';
import type { MasterParseResult } from '../engine/excelParser';
import { REQUIRED_COLUMNS } from '../engine/normalize';
import type { MasterRecord } from '../types/qc';
import { qcWorker } from '../workers/qcWorkerClient';

export function MasterDatasetSection() {
  const {
    user,
    masterMetadata,
    masterBootstrapping,
    masterSyncVersion,
    commitMasterDataset,
    downloadMasterOriginal,
    masterFilterState,
    setMasterFilterState,
    setProgress,
    showNotice,
  } = useQcWorkspace();

  const fileInputRef = useRef<HTMLInputElement>(null);
  const replaceInputRef = useRef<HTMLInputElement>(null);

  const [pendingUpload, setPendingUpload] = useState<{
    parsed: MasterParseResult;
    buffer: ArrayBuffer;
    isReplacement: boolean;
  } | null>(null);
  const [confirmReplaceModalOpen, setConfirmReplaceModalOpen] = useState(false);
  const [isSaving, setIsSaving] = useState(false);

  const [rows, setRows] = useState<MasterRecord[]>([]);
  const [totalCount, setTotalCount] = useState(0);
  const [page, setPage] = useState(1);
  const [totalPages, setTotalPages] = useState(1);
  const [availableBrands, setAvailableBrands] = useState<string[]>([]);
  const [availableAdTypes, setAvailableAdTypes] = useState<string[]>([]);
  const pageSize = 50;

  useEffect(() => {
    setPage(1);
  }, [masterFilterState.search, masterFilterState.brand, masterFilterState.adType]);

  useEffect(() => {
    if (!masterMetadata) {
      setRows([]);
      setTotalCount(0);
      setAvailableBrands([]);
      setAvailableAdTypes([]);
      return;
    }
    let cancelled = false;
    qcWorker
      .queryMaster({
        search: masterFilterState.search,
        brand: masterFilterState.brand,
        adType: masterFilterState.adType,
        page,
        pageSize,
      })
      .then((res) => {
        if (cancelled) return;
        setRows(res.rows);
        setTotalCount(res.totalCount);
        setTotalPages(res.totalPages);
        setAvailableBrands(res.availableBrands);
        setAvailableAdTypes(res.availableAdTypes);
      });
    return () => {
      cancelled = true;
    };
  }, [
    masterMetadata,
    masterSyncVersion,
    masterFilterState.search,
    masterFilterState.brand,
    masterFilterState.adType,
    page,
  ]);

  const handleFileSelected = async (file: File, isReplacement: boolean) => {
    setProgress({ active: true, percent: 15, stage: `Validating "${file.name}"...` });
    try {
      const buffer = await file.arrayBuffer();
      const datasetVersion = `v_${Date.now()}`;
      const parsed = await qcWorker.parseMaster(buffer, file.name, datasetVersion, (p, s) =>
        setProgress({ active: true, percent: p, stage: s })
      );
      setPendingUpload({ parsed, buffer, isReplacement });
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Failed to read Excel file.');
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  };

  const handleConfirmActivate = async () => {
    if (!pendingUpload?.parsed.valid || !pendingUpload.parsed.metadata) return;
    setIsSaving(true);
    try {
      await commitMasterDataset(
        pendingUpload.parsed.metadata,
        pendingUpload.parsed.records,
        pendingUpload.buffer
      );
      setPendingUpload(null);
    } catch (err) {
      showNotice(
        'error',
        err instanceof Error ? err.message : 'Failed to store Master dataset in Firestore.'
      );
    } finally {
      setIsSaving(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    const file = e.dataTransfer.files?.[0];
    if (file) {
      handleFileSelected(file, Boolean(masterMetadata));
    }
  };

  return (
    <section className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h3 className="text-base font-semibold text-slate-900">
            Master Advertisement Dataset
          </h3>
          <p className="text-xs text-slate-500">
            {user
              ? 'Permanent reference workbook stored in Cloud Firestore across sessions and reloads.'
              : 'Permanent reference workbook saved persistently in this browser across reloads.'}
          </p>
        </div>

        <div className="flex items-center gap-2">
          {masterMetadata && (
            <>
              <button
                type="button"
                onClick={downloadMasterOriginal}
                className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 flex items-center gap-1.5 whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" />
                <span>Download Original Excel</span>
              </button>
              <button
                type="button"
                onClick={() => setConfirmReplaceModalOpen(true)}
                className="px-3.5 py-2 text-xs font-medium text-white bg-slate-900 rounded hover:bg-slate-800 flex items-center gap-1.5 whitespace-nowrap"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                <span>Replace Master</span>
              </button>
            </>
          )}
        </div>
      </div>

      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) handleFileSelected(file, false);
          e.target.value = '';
        }}
      />
      <input
        ref={replaceInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) handleFileSelected(file, true);
          e.target.value = '';
        }}
      />

      {pendingUpload && (
        <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <div className="flex flex-wrap items-start justify-between gap-4">
            <div className="space-y-1">
              <div className="flex items-center gap-2">
                {pendingUpload.parsed.valid ? (
                  <CheckCircle2 className="w-4 h-4 text-emerald-600" />
                ) : (
                  <AlertCircle className="w-4 h-4 text-red-600" />
                )}
                <h4 className="text-sm font-semibold text-slate-900">
                  {pendingUpload.isReplacement
                    ? 'Master Replacement Validation Report'
                    : 'Master Excel Validation Report'}
                </h4>
              </div>
              <p className="text-xs text-slate-500">
                File: {pendingUpload.parsed.metadata?.filename ?? 'Uploaded Workbook'}
              </p>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={isSaving}
                onClick={() => setPendingUpload(null)}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50"
              >
                Cancel
              </button>
              {pendingUpload.parsed.valid && (
                <button
                  type="button"
                  disabled={isSaving}
                  onClick={handleConfirmActivate}
                  className="px-4 py-1.5 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700 disabled:opacity-50"
                >
                  {isSaving
                    ? user
                      ? 'Saving to Firestore...'
                      : 'Saving Master dataset...'
                    : pendingUpload.isReplacement
                      ? 'Confirm & Replace Master'
                      : 'Confirm & Activate Master'}
                </button>
              )}
            </div>
          </div>

          {!pendingUpload.parsed.valid ? (
            <div className="p-3.5 bg-red-50 border border-red-200 rounded space-y-1.5 text-xs text-red-900">
              <p className="font-semibold">Validation Failed — Existing Master Preserved</p>
              <p>{pendingUpload.parsed.error}</p>
              {pendingUpload.parsed.missingColumns.length > 0 && (
                <p className="font-mono">
                  Missing columns: {pendingUpload.parsed.missingColumns.join(', ')}
                </p>
              )}
            </div>
          ) : (
            <>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 bg-slate-50 border border-slate-200 rounded p-3 text-xs">
                <div>
                  <span className="text-slate-500 block">Total Records</span>
                  <span className="font-mono text-sm font-semibold text-slate-900">
                    {pendingUpload.parsed.metadata?.totalRecords.toLocaleString()}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Unique Ads</span>
                  <span className="font-mono text-sm font-semibold text-slate-900">
                    {pendingUpload.parsed.metadata?.uniqueAdCount.toLocaleString()}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Unique Brands</span>
                  <span className="font-mono text-sm font-semibold text-slate-900">
                    {pendingUpload.parsed.metadata?.uniqueBrandCount.toLocaleString()}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Malformed Rows</span>
                  <span className="font-mono text-sm font-semibold text-slate-900">
                    {pendingUpload.parsed.invalidRows.length}
                  </span>
                </div>
              </div>

              <div className="overflow-x-auto border border-slate-200 rounded">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2 px-3 font-medium">Row</th>
                      <th className="py-2 px-3 font-medium">Channel Name</th>
                      <th className="py-2 px-3 font-medium">Company</th>
                      <th className="py-2 px-3 font-medium">Ad Name</th>
                      <th className="py-2 px-3 font-medium">Ad Type</th>
                      <th className="py-2 px-3 font-medium text-right">Duration</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {pendingUpload.parsed.records.slice(0, 10).map((rec) => (
                      <tr key={rec.id} className="hover:bg-slate-50">
                        <td className="py-1.5 px-3 font-mono text-slate-500">{rec.excelRow}</td>
                        <td className="py-1.5 px-3 text-slate-800">{rec.channelName}</td>
                        <td className="py-1.5 px-3 text-slate-800">{rec.company}</td>
                        <td className="py-1.5 px-3 font-medium text-slate-900">{rec.adName}</td>
                        <td className="py-1.5 px-3 text-slate-700">{rec.adType}</td>
                        <td className="py-1.5 px-3 font-mono text-right text-slate-700">
                          {rec.durationSec !== null ? `${rec.durationSec}s` : rec.durationFormatted}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <p className="text-[11px] text-slate-500">
                Previewing first {Math.min(10, pendingUpload.parsed.records.length)} of{' '}
                {pendingUpload.parsed.records.length.toLocaleString()} validated records.
              </p>
            </>
          )}
        </div>
      )}

      {!masterMetadata && !masterBootstrapping && !pendingUpload && (
        <div
          onDragOver={(e) => e.preventDefault()}
          onDrop={handleDrop}
          className="bg-white border border-dashed border-slate-300 rounded-lg p-7 text-center space-y-3"
        >
          <FileSpreadsheet className="w-7 h-7 text-slate-400 mx-auto" />
          <div className="space-y-1">
            <h4 className="text-sm font-semibold text-slate-900">
              Upload Master Advertisement Excel
            </h4>
            <p className="text-xs text-slate-500 max-w-lg mx-auto">
              {user
                ? 'Upload your permanent reference Master Excel sheet once. It will remain available across sessions for Daily QC checks.'
                : 'Upload your reference Master Excel sheet once. It stays saved persistently in this browser across page refreshes.'}
            </p>
          </div>
          <p className="text-[11px] font-mono text-slate-500 max-w-2xl mx-auto">
            Required columns: {REQUIRED_COLUMNS.join(' · ')}
          </p>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="px-4 py-2 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700 inline-flex items-center gap-2"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>Select Master Excel File</span>
          </button>
        </div>
      )}

      {masterMetadata && (
        <div className="space-y-3">
          <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
            <div className="bg-white border border-slate-200 rounded-lg p-3.5">
              <span className="text-xs text-slate-500 block">Total Master Records</span>
              <span className="text-xl font-semibold font-mono text-slate-900">
                {masterMetadata.totalRecords.toLocaleString()}
              </span>
            </div>
            <div className="bg-white border border-slate-200 rounded-lg p-3.5">
              <span className="text-xs text-slate-500 block">Unique Advertisements</span>
              <span className="text-xl font-semibold font-mono text-slate-900">
                {masterMetadata.uniqueAdCount.toLocaleString()}
              </span>
            </div>
            <div className="bg-white border border-slate-200 rounded-lg p-3.5">
              <span className="text-xs text-slate-500 block">Unique Brands</span>
              <span className="text-xl font-semibold font-mono text-slate-900">
                {masterMetadata.uniqueBrandCount.toLocaleString()}
              </span>
            </div>
            <div className="bg-white border border-slate-200 rounded-lg p-3.5 col-span-2">
              <span className="text-xs text-slate-500 block mb-1">
                Advertisement Type Distribution
              </span>
              <div className="flex flex-wrap gap-x-4 gap-y-1 text-xs">
                {Object.entries(masterMetadata.adTypeDistribution).map(([type, count]) => (
                  <span key={type} className="text-slate-700">
                    <span className="font-medium">{type}:</span>{' '}
                    <span className="font-mono text-slate-900">{count.toLocaleString()}</span>
                  </span>
                ))}
              </div>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[240px]">
                <input
                  type="text"
                  value={masterFilterState.search}
                  onChange={(e) =>
                    setMasterFilterState({ ...masterFilterState, search: e.target.value })
                  }
                  placeholder="Search advertisement, brand, channel..."
                  className="w-full sm:w-64 px-3 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded focus:outline-none focus:border-blue-500"
                />
                <select
                  value={masterFilterState.brand}
                  onChange={(e) =>
                    setMasterFilterState({ ...masterFilterState, brand: e.target.value })
                  }
                  className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded"
                >
                  <option value="">All Brands ({availableBrands.length})</option>
                  {availableBrands.map((b) => (
                    <option key={b} value={b}>
                      {b}
                    </option>
                  ))}
                </select>
                <select
                  value={masterFilterState.adType}
                  onChange={(e) =>
                    setMasterFilterState({ ...masterFilterState, adType: e.target.value })
                  }
                  className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded"
                >
                  <option value="">All Types ({availableAdTypes.length})</option>
                  {availableAdTypes.map((t) => (
                    <option key={t} value={t}>
                      {t}
                    </option>
                  ))}
                </select>
              </div>
              <div className="text-xs text-slate-500 font-mono">
                Showing {rows.length} of {totalCount.toLocaleString()} matching rows
              </div>
            </div>

            <div className="overflow-x-auto max-h-96 overflow-y-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                  <tr>
                    <th className="py-2.5 px-3 font-medium">Row</th>
                    <th className="py-2.5 px-3 font-medium">Ad Date</th>
                    <th className="py-2.5 px-3 font-medium">Channel Name</th>
                    <th className="py-2.5 px-3 font-medium">Company</th>
                    <th className="py-2.5 px-3 font-medium">Ad Name</th>
                    <th className="py-2.5 px-3 font-medium">Ad Type</th>
                    <th className="py-2.5 px-3 font-medium text-right">Duration</th>
                    <th className="py-2.5 px-3 font-medium">Peak</th>
                    <th className="py-2.5 px-3 font-medium">Program Name</th>
                    <th className="py-2.5 px-3 font-medium text-right">Ad Qty</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {rows.length === 0 ? (
                    <tr>
                      <td colSpan={10} className="py-8 text-center text-slate-500">
                        No Master records match your active filters.
                      </td>
                    </tr>
                  ) : (
                    rows.map((rec) => (
                      <tr key={rec.id} className="hover:bg-slate-50">
                        <td className="py-2 px-3 font-mono text-slate-400">{rec.excelRow}</td>
                        <td className="py-2 px-3 font-mono text-slate-600">{rec.adDate || '—'}</td>
                        <td className="py-2 px-3 text-slate-800">{rec.channelName}</td>
                        <td className="py-2 px-3 text-slate-800">{rec.company}</td>
                        <td className="py-2 px-3 font-medium text-slate-900">{rec.adName}</td>
                        <td className="py-2 px-3 text-slate-700">{rec.adType}</td>
                        <td className="py-2 px-3 font-mono text-right text-slate-800">
                          {rec.durationSec !== null ? `${rec.durationSec}s` : rec.durationFormatted}
                        </td>
                        <td className="py-2 px-3 text-slate-600">{rec.peak || '—'}</td>
                        <td className="py-2 px-3 text-slate-600 max-w-[180px] truncate">
                          {rec.programName || '—'}
                        </td>
                        <td className="py-2 px-3 font-mono text-right text-slate-700">
                          {rec.adQty ?? '—'}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>

            <div className="px-4 py-2.5 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
              <span className="font-mono">
                Page {page} of {totalPages}
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={page <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Previous
                </button>
                <button
                  type="button"
                  disabled={page >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Next
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {confirmReplaceModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50">
          <div className="bg-white border border-slate-200 rounded-lg max-w-md w-full p-5 space-y-4">
            <h4 className="text-base font-semibold text-slate-900">Replace Active Master Excel?</h4>
            <p className="text-xs text-slate-600 leading-relaxed">
              You will select a new Master Advertisement Excel file to validate and preview. Your
              current Master dataset ({masterMetadata?.filename}) will remain active until the new
              file passes validation and you confirm the replacement.
            </p>
            <div className="flex items-center justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setConfirmReplaceModalOpen(false)}
                className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={() => {
                  setConfirmReplaceModalOpen(false);
                  replaceInputRef.current?.click();
                }}
                className="px-3.5 py-2 text-xs font-medium text-white bg-blue-600 rounded hover:bg-blue-700"
              >
                Select Replacement File
              </button>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
