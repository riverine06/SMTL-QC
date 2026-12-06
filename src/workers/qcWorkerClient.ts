import type { DailyParseResult, MasterParseResult } from '../engine/excelParser';
import type { ProgramParseResult } from '../engine/programQcEngine';
import type {
  CrossDateAnalysisResult,
  CrossDateFilters,
  DailyFileSummary,
  DailyRecord,
  DashboardFilters,
  DashboardStats,
  ExportScope,
  FindingDetailBundle,
  FindingsFilters,
  MasterMetadata,
  MasterRecord,
  PaginatedFindingsResult,
  ProgramCrossDateAnalysisResult,
  ProgramFileSummary,
  ProgramQcConfig,
  ProgramQcFilters,
  ProgramQcFinding,
  ProgramQcSummary,
  ProgramRecord,
  ProgramRecordIssueInfo,
  QcFinding,
  QcSettings,
  ReviewStatus,
  SortOption,
} from '../types/qc';

type ProgressCallback = (percent: number, stage: string) => void;

class QcWorkerClient {
  private worker: Worker | null = null;
  private nextId = 1;
  private pending = new Map<
    number,
    {
      resolve: (value: unknown) => void;
      reject: (reason?: unknown) => void;
      onProgress?: ProgressCallback;
    }
  >();

  private getWorker(): Worker {
    if (!this.worker) {
      this.worker = new Worker(new URL('./qc.worker.ts', import.meta.url), {
        type: 'module',
      });
      this.worker.onmessage = (event: MessageEvent) => {
        const data = event.data;
        if (data?.type === 'progress') {
          const entry = this.pending.get(data.id);
          entry?.onProgress?.(data.percent, data.stage);
          return;
        }
        const entry = this.pending.get(data.id);
        if (!entry) return;
        this.pending.delete(data.id);
        if (data.ok) {
          entry.resolve(data.result);
        } else {
          entry.reject(new Error(data.error ?? 'Worker execution error'));
        }
      };
      this.worker.onerror = (err) => {
        for (const entry of this.pending.values()) {
          entry.reject(err);
        }
        this.pending.clear();
      };
    }
    return this.worker;
  }

  private call<T>(type: string, payload?: unknown, onProgress?: ProgressCallback): Promise<T> {
    const worker = this.getWorker();
    const id = this.nextId++;
    return new Promise<T>((resolve, reject) => {
      this.pending.set(id, {
        resolve: resolve as (v: unknown) => void,
        reject,
        onProgress,
      });
      worker.postMessage({ id, type, payload });
    });
  }

  parseMaster(
    buffer: ArrayBuffer,
    filename: string,
    datasetVersion: string,
    onProgress?: ProgressCallback
  ): Promise<MasterParseResult> {
    return this.call('parseMaster', { buffer, filename, datasetVersion }, onProgress);
  }

  setMasterData(records: MasterRecord[], metadata: MasterMetadata | null): Promise<boolean> {
    return this.call('setMasterData', { records, metadata });
  }

  queryMaster(params: {
    search: string;
    brand: string;
    adType: string;
    page: number;
    pageSize: number;
  }): Promise<{
    rows: MasterRecord[];
    totalCount: number;
    page: number;
    pageSize: number;
    totalPages: number;
    availableBrands: string[];
    availableAdTypes: string[];
    metadata: MasterMetadata | null;
  }> {
    return this.call('queryMaster', params);
  }

  parseDailyFiles(
    files: Array<{ fileId: string; filename: string; buffer: ArrayBuffer }>,
    existingHashes: string[],
    existingFilenames: string[],
    onProgress?: ProgressCallback
  ): Promise<Array<{ fileId: string; filename: string; parsed: DailyParseResult }>> {
    return this.call(
      'parseDailyFiles',
      { files, existingHashes, existingFilenames },
      onProgress
    );
  }

  confirmAndRunQc(
    files: Array<{ summary: DailyFileSummary; records: DailyRecord[] }>,
    settings: QcSettings,
    onProgress?: ProgressCallback
  ): Promise<{
    totalDailyRecords: number;
    totalFindings: number;
    matchedCount: number;
    unmatchedCount: number;
    channelMismatchCount: number;
  }> {
    return this.call('confirmAndRunQc', { files, settings }, onProgress);
  }

  rerunQc(
    settings: QcSettings,
    onProgress?: ProgressCallback
  ): Promise<{
    totalDailyRecords: number;
    totalFindings: number;
    matchedCount: number;
    unmatchedCount: number;
    channelMismatchCount: number;
  }> {
    return this.call('rerunQc', { settings }, onProgress);
  }

  getDashboardStats(filters: DashboardFilters): Promise<DashboardStats> {
    return this.call('getDashboardStats', { filters });
  }

  queryFindings(
    filters: FindingsFilters,
    sort: SortOption,
    page: number,
    pageSize: number
  ): Promise<PaginatedFindingsResult> {
    return this.call('queryFindings', { filters, sort, page, pageSize });
  }

  getFindingDetail(findingId: string): Promise<FindingDetailBundle | null> {
    return this.call('getFindingDetail', { findingId });
  }

  updateReviewStatus(findingId: string, reviewStatus: ReviewStatus): Promise<QcFinding | null> {
    return this.call('updateReviewStatus', { findingId, reviewStatus });
  }

  bulkUpdateReviewStatus(findingIds: string[], reviewStatus: ReviewStatus): Promise<number> {
    return this.call('bulkUpdateReviewStatus', { findingIds, reviewStatus });
  }

  computeCrossDate(filters: CrossDateFilters): Promise<CrossDateAnalysisResult> {
    return this.call('computeCrossDate', { filters });
  }

  computeProgramCrossDate(filters: CrossDateFilters): Promise<ProgramCrossDateAnalysisResult> {
    return this.call('computeProgramCrossDate', { filters });
  }

  exportExcel(
    params: {
      scope: ExportScope;
      filters?: FindingsFilters;
      dashboardFilters: DashboardFilters;
      crossDateFilters: CrossDateFilters;
    },
    onProgress?: ProgressCallback
  ): Promise<{ buffer: Uint8Array; filename: string }> {
    return this.call('exportExcel', params, onProgress);
  }

  parseProgramFiles(
    files: Array<{ fileId: string; filename: string; buffer: ArrayBuffer }>,
    existingHashes: string[],
    onProgress?: ProgressCallback
  ): Promise<Array<{ fileId: string; filename: string; parsed: ProgramParseResult }>> {
    return this.call('parseProgramFiles', { files, existingHashes }, onProgress);
  }

  runProgramQc(
    files: Array<{ summary: ProgramFileSummary; records: ProgramRecord[] }>,
    config: ProgramQcConfig,
    onProgress?: ProgressCallback
  ): Promise<ProgramQcSummary> {
    return this.call('runProgramQc', { files, config }, onProgress);
  }

  rerunProgramQc(config: ProgramQcConfig, onProgress?: ProgressCallback): Promise<ProgramQcSummary> {
    return this.call('rerunProgramQc', { config }, onProgress);
  }

  queryProgramFindings(
    filters: ProgramQcFilters,
    page: number,
    pageSize: number
  ): Promise<{
    rows: ProgramQcFinding[];
    totalCount: number;
    page: number;
    pageSize: number;
    totalPages: number;
    summary: ProgramQcSummary | null;
    files: ProgramFileSummary[];
  }> {
    return this.call('queryProgramFindings', { filters, page, pageSize });
  }

  queryProgramRecords(
    filters: ProgramQcFilters,
    page: number,
    pageSize: number
  ): Promise<{
    rows: ProgramRecord[];
    totalCount: number;
    page: number;
    pageSize: number;
    totalPages: number;
    rowIssues: Record<string, ProgramRecordIssueInfo>;
  }> {
    return this.call('queryProgramRecords', { filters, page, pageSize });
  }

  getProgramFindingDetail(
    findingId: string
  ): Promise<{ finding: ProgramQcFinding; relatedPrograms: ProgramRecord[] } | null> {
    return this.call('getProgramFindingDetail', { findingId });
  }

  updateProgramReviewStatus(
    findingId: string,
    reviewStatus: ReviewStatus
  ): Promise<ProgramQcFinding | null> {
    return this.call('updateProgramReviewStatus', { findingId, reviewStatus });
  }

  exportProgramExcel(
    filters?: ProgramQcFilters,
    onProgress?: ProgressCallback
  ): Promise<{ buffer: Uint8Array; filename: string }> {
    return this.call('exportProgramExcel', { filters }, onProgress);
  }

  clearWorkspace(): Promise<boolean> {
    return this.call('clearWorkspace');
  }
}

export const qcWorker = new QcWorkerClient();
