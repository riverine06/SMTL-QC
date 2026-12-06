import {
  generateProgramQcExcelExport,
  generateQcExcelExport,
} from '../engine/excelExport';
import { parseDailyExcelBuffer, parseMasterExcelBuffer } from '../engine/excelParser';
import { normalizeText } from '../engine/normalize';
import {
  computeProgramCrossDateAnalysis,
  filterProgramFindings,
  filterProgramRecords,
  parseProgramExcelBuffer,
  runProgramQcEngine,
} from '../engine/programQcEngine';
import {
  computeCrossDateAnalysis,
  computeDashboardStats,
  queryPaginatedFindings,
  runQcValidationEngine,
} from '../engine/qcEngine';
import type {
  CrossDateFilters,
  DailyFileSummary,
  DailyRecord,
  DashboardFilters,
  ExportScope,
  FindingsFilters,
  MasterMetadata,
  MasterRecord,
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
import { DEFAULT_QC_SETTINGS } from '../types/qc';

let masterRecords: MasterRecord[] = [];
let masterMetadata: MasterMetadata | null = null;
let dailyFiles: DailyFileSummary[] = [];
let dailyRecords: DailyRecord[] = [];
let qcFindings: QcFinding[] = [];
let currentSettings: QcSettings = { ...DEFAULT_QC_SETTINGS };

let programFiles: ProgramFileSummary[] = [];
let programRecords: ProgramRecord[] = [];
let programFindings: ProgramQcFinding[] = [];
let programSummary: ProgramQcSummary | null = null;

export type WorkerAction =
  | { id: number; type: 'parseMaster'; payload: { buffer: ArrayBuffer; filename: string; datasetVersion: string } }
  | { id: number; type: 'setMasterData'; payload: { records: MasterRecord[]; metadata: MasterMetadata | null } }
  | {
      id: number;
      type: 'queryMaster';
      payload: { search: string; brand: string; adType: string; page: number; pageSize: number };
    }
  | {
      id: number;
      type: 'parseDailyFiles';
      payload: {
        files: Array<{ fileId: string; filename: string; buffer: ArrayBuffer }>;
        existingHashes: string[];
        existingFilenames: string[];
      };
    }
  | {
      id: number;
      type: 'confirmAndRunQc';
      payload: {
        files: Array<{ summary: DailyFileSummary; records: DailyRecord[] }>;
        settings: QcSettings;
      };
    }
  | { id: number; type: 'rerunQc'; payload: { settings: QcSettings } }
  | { id: number; type: 'getDashboardStats'; payload: { filters: DashboardFilters } }
  | {
      id: number;
      type: 'queryFindings';
      payload: { filters: FindingsFilters; sort: SortOption; page: number; pageSize: number };
    }
  | { id: number; type: 'getFindingDetail'; payload: { findingId: string } }
  | { id: number; type: 'updateReviewStatus'; payload: { findingId: string; reviewStatus: ReviewStatus } }
  | { id: number; type: 'bulkUpdateReviewStatus'; payload: { findingIds: string[]; reviewStatus: ReviewStatus } }
  | { id: number; type: 'computeCrossDate'; payload: { filters: CrossDateFilters } }
  | { id: number; type: 'computeProgramCrossDate'; payload: { filters: CrossDateFilters } }
  | {
      id: number;
      type: 'exportExcel';
      payload: { scope: ExportScope; filters?: FindingsFilters; dashboardFilters: DashboardFilters; crossDateFilters: CrossDateFilters };
    }
  | {
      id: number;
      type: 'parseProgramFiles';
      payload: {
        files: Array<{ fileId: string; filename: string; buffer: ArrayBuffer }>;
        existingHashes: string[];
      };
    }
  | {
      id: number;
      type: 'runProgramQc';
      payload: {
        files: Array<{ summary: ProgramFileSummary; records: ProgramRecord[] }>;
        config: ProgramQcConfig;
      };
    }
  | {
      id: number;
      type: 'rerunProgramQc';
      payload: { config: ProgramQcConfig };
    }
  | {
      id: number;
      type: 'queryProgramFindings';
      payload: { filters: ProgramQcFilters; page: number; pageSize: number };
    }
  | {
      id: number;
      type: 'queryProgramRecords';
      payload: { filters: ProgramQcFilters; page: number; pageSize: number };
    }
  | {
      id: number;
      type: 'getProgramFindingDetail';
      payload: { findingId: string };
    }
  | {
      id: number;
      type: 'updateProgramReviewStatus';
      payload: { findingId: string; reviewStatus: ReviewStatus };
    }
  | {
      id: number;
      type: 'exportProgramExcel';
      payload: { filters?: ProgramQcFilters };
    }
  | { id: number; type: 'clearWorkspace' };

self.onmessage = async (event: MessageEvent<WorkerAction>) => {
  const msg = event.data;
  const emitProgress = (percent: number, stage: string) => {
    self.postMessage({ type: 'progress', id: msg.id, percent, stage });
  };

  try {
    switch (msg.type) {
      case 'parseMaster': {
        emitProgress(20, 'Reading Master Excel workbook...');
        const res = parseMasterExcelBuffer(
          msg.payload.buffer,
          msg.payload.filename,
          msg.payload.datasetVersion
        );
        emitProgress(100, 'Master validation complete.');
        self.postMessage({ id: msg.id, ok: true, result: res });
        break;
      }

      case 'setMasterData': {
        masterRecords = msg.payload.records;
        masterMetadata = msg.payload.metadata;
        self.postMessage({ id: msg.id, ok: true, result: true });
        break;
      }

      case 'queryMaster': {
        const { search, brand, adType, page, pageSize } = msg.payload;
        const searchNorm = normalizeText(search);
        const brandsSet = new Set<string>();
        const typesSet = new Set<string>();
        for (const m of masterRecords) {
          if (m.company) brandsSet.add(m.company);
          if (m.adType) typesSet.add(m.adType);
        }

        const filtered = masterRecords.filter((m) => {
          if (brand && m.company !== brand) return false;
          if (adType && m.adType !== adType) return false;
          if (searchNorm) {
            const hay = `${m.adName} ${m.company} ${m.channelName} ${m.adType} ${m.programName}`.toLowerCase();
            if (!hay.includes(searchNorm)) return false;
          }
          return true;
        });

        const totalCount = filtered.length;
        const totalPages = Math.max(1, Math.ceil(totalCount / pageSize));
        const safePage = Math.min(Math.max(1, page), totalPages);
        const start = (safePage - 1) * pageSize;

        self.postMessage({
          id: msg.id,
          ok: true,
          result: {
            rows: filtered.slice(start, start + pageSize),
            totalCount,
            page: safePage,
            pageSize,
            totalPages,
            availableBrands: Array.from(brandsSet).sort((a, b) => a.localeCompare(b)),
            availableAdTypes: Array.from(typesSet).sort((a, b) => a.localeCompare(b)),
            metadata: masterMetadata,
          },
        });
        break;
      }

      case 'parseDailyFiles': {
        const { files, existingHashes, existingFilenames } = msg.payload;
        const hashSet = new Set(existingHashes);
        const nameSet = new Set(existingFilenames.map((n) => n.toLowerCase()));
        const results = [];

        for (let i = 0; i < files.length; i++) {
          const f = files[i];
          emitProgress(
            Math.round(((i + 0.5) / Math.max(1, files.length)) * 100),
            `Validating ${f.filename} (${i + 1}/${files.length})...`
          );
          const parsed = parseDailyExcelBuffer(f.buffer, f.filename, f.fileId, hashSet, nameSet);
          if (parsed.valid && parsed.summary) {
            hashSet.add(parsed.summary.fileHash);
            nameSet.add(parsed.summary.filename.toLowerCase());
          }
          results.push({ fileId: f.fileId, filename: f.filename, parsed });
        }

        self.postMessage({ id: msg.id, ok: true, result: results });
        break;
      }

      case 'confirmAndRunQc': {
        const { files, settings } = msg.payload;
        currentSettings = settings;
        dailyFiles = files.map((f) => f.summary);
        const combinedRecords: DailyRecord[] = [];
        for (const f of files) {
          for (const rec of f.records) {
            combinedRecords.push(rec);
          }
        }

        const out = runQcValidationEngine(
          masterRecords,
          combinedRecords,
          dailyFiles,
          settings,
          emitProgress
        );
        dailyRecords = out.dailyRecords;
        qcFindings = out.findings;

        self.postMessage({
          id: msg.id,
          ok: true,
          result: {
            totalDailyRecords: dailyRecords.length,
            totalFindings: qcFindings.length,
            matchedCount: out.matchedCount,
            unmatchedCount: out.unmatchedCount,
            channelMismatchCount: out.channelMismatchCount,
          },
        });
        break;
      }

      case 'rerunQc': {
        currentSettings = msg.payload.settings;
        const out = runQcValidationEngine(
          masterRecords,
          dailyRecords,
          dailyFiles,
          currentSettings,
          emitProgress
        );
        dailyRecords = out.dailyRecords;
        qcFindings = out.findings;

        self.postMessage({
          id: msg.id,
          ok: true,
          result: {
            totalDailyRecords: dailyRecords.length,
            totalFindings: qcFindings.length,
            matchedCount: out.matchedCount,
            unmatchedCount: out.unmatchedCount,
            channelMismatchCount: out.channelMismatchCount,
          },
        });
        break;
      }

      case 'getDashboardStats': {
        const stats = computeDashboardStats(dailyRecords, qcFindings, msg.payload.filters);
        self.postMessage({ id: msg.id, ok: true, result: stats });
        break;
      }

      case 'queryFindings': {
        const { filters, sort, page, pageSize } = msg.payload;
        const paged = queryPaginatedFindings(qcFindings, filters, sort, page, pageSize);
        self.postMessage({ id: msg.id, ok: true, result: paged });
        break;
      }

      case 'getFindingDetail': {
        const finding = qcFindings.find((f) => f.id === msg.payload.findingId);
        if (!finding) {
          self.postMessage({ id: msg.id, ok: true, result: null });
          break;
        }
        const dailyRecord = dailyRecords.find((d) => d.id === finding.dailyRecordId) ?? null;
        const masterRecord = finding.masterRecordId
          ? masterRecords.find((m) => m.id === finding.masterRecordId) ?? null
          : null;
        const relatedSet = new Set(finding.relatedRecordIds);
        const relatedRecords = dailyRecords.filter((d) => relatedSet.has(d.id));
        self.postMessage({
          id: msg.id,
          ok: true,
          result: dailyRecord ? { finding, dailyRecord, masterRecord, relatedRecords } : null,
        });
        break;
      }

      case 'updateReviewStatus': {
        const { findingId, reviewStatus } = msg.payload;
        const target = qcFindings.find((f) => f.id === findingId);
        if (target) {
          target.reviewStatus = reviewStatus;
        }
        self.postMessage({ id: msg.id, ok: true, result: target ?? null });
        break;
      }

      case 'bulkUpdateReviewStatus': {
        const { findingIds, reviewStatus } = msg.payload;
        const idSet = new Set(findingIds);
        let updatedCount = 0;
        for (const f of qcFindings) {
          if (idSet.has(f.id)) {
            f.reviewStatus = reviewStatus;
            updatedCount++;
          }
        }
        self.postMessage({ id: msg.id, ok: true, result: updatedCount });
        break;
      }

      case 'computeCrossDate': {
        const res = computeCrossDateAnalysis(
          dailyRecords,
          dailyFiles,
          currentSettings,
          msg.payload.filters
        );
        self.postMessage({ id: msg.id, ok: true, result: res });
        break;
      }

      case 'exportExcel': {
        const { scope, filters, dashboardFilters, crossDateFilters } = msg.payload;
        emitProgress(25, 'Preparing Excel report...');
        const stats = computeDashboardStats(dailyRecords, qcFindings, dashboardFilters);
        const crossDate = computeCrossDateAnalysis(
          dailyRecords,
          dailyFiles,
          currentSettings,
          crossDateFilters
        );
        const programCrossDate = computeProgramCrossDateAnalysis(
          programRecords,
          programFiles,
          programSummary?.channelDaySummaries ?? [],
          crossDateFilters
        );
        emitProgress(65, 'Formatting workbook worksheets...');
        const exported = await generateQcExcelExport({
          scope,
          findings: qcFindings,
          filters,
          stats,
          crossDate,
          programCrossDate,
        });
        emitProgress(100, 'Export ready.');
        self.postMessage({ id: msg.id, ok: true, result: exported });
        break;
      }

      case 'parseProgramFiles': {
        const { files, existingHashes } = msg.payload;
        const hashSet = new Set(existingHashes);
        const results = [];
        for (let i = 0; i < files.length; i++) {
          const f = files[i];
          emitProgress(
            Math.round(((i + 0.5) / Math.max(1, files.length)) * 100),
            `Parsing program file ${f.filename} (${i + 1}/${files.length})...`
          );
          const parsed = parseProgramExcelBuffer(f.buffer, f.filename, f.fileId, hashSet);
          if (parsed.valid && parsed.summary) {
            hashSet.add(parsed.summary.fileHash);
          }
          results.push({ fileId: f.fileId, filename: f.filename, parsed });
        }
        self.postMessage({ id: msg.id, ok: true, result: results });
        break;
      }

      case 'runProgramQc': {
        const { files, config } = msg.payload;
        emitProgress(25, 'Validating program logs...');
        programFiles = files.map((f) => f.summary);
        programRecords = [];
        for (const f of files) {
          for (const rec of f.records) programRecords.push(rec);
        }
        const out = runProgramQcEngine(programRecords, config);
        programFindings = out.findings;
        programSummary = out.summary;
        emitProgress(100, 'Program QC complete.');
        self.postMessage({ id: msg.id, ok: true, result: programSummary });
        break;
      }

      case 'rerunProgramQc': {
        emitProgress(30, 'Re-running Program QC rules...');
        const out = runProgramQcEngine(programRecords, msg.payload.config);
        programFindings = out.findings;
        programSummary = out.summary;
        emitProgress(100, 'Program QC complete.');
        self.postMessage({ id: msg.id, ok: true, result: programSummary });
        break;
      }

      case 'queryProgramFindings': {
        const { filters, page, pageSize } = msg.payload;
        const filtered = filterProgramFindings(programFindings, filters);
        const totalCount = filtered.length;
        const totalPages = Math.max(1, Math.ceil(totalCount / pageSize));
        const safePage = Math.min(Math.max(1, page), totalPages);
        const start = (safePage - 1) * pageSize;
        self.postMessage({
          id: msg.id,
          ok: true,
          result: {
            rows: filtered.slice(start, start + pageSize),
            totalCount,
            page: safePage,
            pageSize,
            totalPages,
            summary: programSummary,
            files: programFiles,
          },
        });
        break;
      }

      case 'queryProgramRecords': {
        const { filters, page, pageSize } = msg.payload;
        const filtered = filterProgramRecords(programRecords, filters);
        const totalCount = filtered.length;
        const totalPages = Math.max(1, Math.ceil(totalCount / pageSize));
        const safePage = Math.min(Math.max(1, page), totalPages);
        const start = (safePage - 1) * pageSize;
        const pageRows = filtered.slice(start, start + pageSize);

        const pageIdSet = new Set(pageRows.map((r) => r.id));
        const rowIssues: Record<string, ProgramRecordIssueInfo> = {};
        const sevRank = { critical: 3, warning: 2, info: 1 } as const;

        for (const f of programFindings) {
          if (f.issueCategory === 'Exceeds 1440 Min Daily Limit') continue;
          for (const pid of f.relatedProgramIds) {
            if (!pageIdSet.has(pid)) continue;
            const existing = rowIssues[pid];
            if (!existing) {
              rowIssues[pid] = {
                findingId: f.id,
                severity: f.severity,
                categories: [f.issueCategory],
                messages: [f.message],
              };
            } else {
              if (sevRank[f.severity] > sevRank[existing.severity]) {
                existing.severity = f.severity;
                existing.findingId = f.id;
              }
              if (!existing.categories.includes(f.issueCategory)) {
                existing.categories.push(f.issueCategory);
              }
              existing.messages.push(f.message);
            }
          }
        }

        self.postMessage({
          id: msg.id,
          ok: true,
          result: {
            rows: pageRows,
            totalCount,
            page: safePage,
            pageSize,
            totalPages,
            rowIssues,
          },
        });
        break;
      }

      case 'getProgramFindingDetail': {
        const finding = programFindings.find((f) => f.id === msg.payload.findingId);
        if (!finding) {
          self.postMessage({ id: msg.id, ok: true, result: null });
          break;
        }
        const relatedSet = new Set(finding.relatedProgramIds);
        const relatedPrograms = programRecords.filter((p) => relatedSet.has(p.id));
        self.postMessage({
          id: msg.id,
          ok: true,
          result: { finding, relatedPrograms },
        });
        break;
      }

      case 'computeProgramCrossDate': {
        const res = computeProgramCrossDateAnalysis(
          programRecords,
          programFiles,
          programSummary?.channelDaySummaries ?? [],
          msg.payload.filters
        );
        self.postMessage({ id: msg.id, ok: true, result: res });
        break;
      }

      case 'updateProgramReviewStatus': {
        const { findingId, reviewStatus } = msg.payload;
        const target = programFindings.find((f) => f.id === findingId);
        if (target) target.reviewStatus = reviewStatus;
        self.postMessage({ id: msg.id, ok: true, result: target ?? null });
        break;
      }

      case 'exportProgramExcel': {
        if (!programSummary) {
          throw new Error('No Program QC results available to export.');
        }
        emitProgress(40, 'Generating Program QC Excel report...');
        const list = msg.payload.filters
          ? filterProgramFindings(programFindings, msg.payload.filters)
          : programFindings;
        const exported = await generateProgramQcExcelExport({
          findings: list,
          summary: programSummary,
        });
        emitProgress(100, 'Export ready.');
        self.postMessage({ id: msg.id, ok: true, result: exported });
        break;
      }

      case 'clearWorkspace': {
        dailyFiles = [];
        dailyRecords = [];
        qcFindings = [];
        programFiles = [];
        programRecords = [];
        programFindings = [];
        programSummary = null;
        self.postMessage({ id: msg.id, ok: true, result: true });
        break;
      }
    }
  } catch (err) {
    self.postMessage({
      id: msg.id,
      ok: false,
      error: err instanceof Error ? err.message : 'Worker processing failed.',
    });
  }
};
