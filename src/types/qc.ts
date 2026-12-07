export type QcSeverity = 'critical' | 'warning' | 'info';

export type ReviewStatus = 'Pending' | 'Confirmed' | 'False Positive' | 'Resolved';

export type QcIssueCategory =
  | 'Type Mismatch'
  | 'TVC Duration Mismatch'
  | 'Non-TVC Duration Warning'
  | 'Malformed Duration'
  | 'Channel Mismatch'
  | 'Unmatched Advertisement'
  | 'Single Appearance'
  | 'Low Quantity'
  | 'Exact Duplicate'
  | 'Potential Duplicate';

export type MatchingMode = 'strict_exact' | 'strict_exact_case_sensitive';

export interface SeverityOverrides {
  typeMismatch: QcSeverity;
  tvcDuration: QcSeverity;
  nonTvcDuration: QcSeverity;
  malformedDuration: QcSeverity;
  channelMismatch: QcSeverity;
  unmatched: QcSeverity;
  singleAppearance: QcSeverity;
  lowQuantity: QcSeverity;
  exactDuplicate: QcSeverity;
  potentialDuplicate: QcSeverity;
}

export interface ProgramQcConfig {
  dailyMaxMinutes: number;
  overlapToleranceSec: number;
  alwaysRecordCategories: string[];
  alwaysLiveCategories: string[];
}

export const DEFAULT_PROGRAM_QC_CONFIG: ProgramQcConfig = {
  dailyMaxMinutes: 1440,
  overlapToleranceSec: 0,
  alwaysRecordCategories: [
    'Drama',
    'Movie',
    'Telefilm',
    'General',
    'Cinema',
    'Film',
    'Cartoon',
    'Documentary',
  ],
  alwaysLiveCategories: ['News', 'Bulletin', 'Headlines', 'Breaking News'],
};

export interface QcSettings {
  singleAppearanceThreshold: number;
  lowQuantityThreshold: number;
  tvcDurationToleranceSec: number;
  nonTvcDurationToleranceSec: number;
  duplicateToleranceSec: number;
  matchingMode: MatchingMode;
  fuzzySensitivity: number;
  severityOverrides: SeverityOverrides;
  programConfig: ProgramQcConfig;
}

export const DEFAULT_QC_SETTINGS: QcSettings = {
  singleAppearanceThreshold: 1,
  lowQuantityThreshold: 2,
  tvcDurationToleranceSec: 0,
  nonTvcDurationToleranceSec: 2,
  duplicateToleranceSec: 0,
  matchingMode: 'strict_exact',
  fuzzySensitivity: 100,
  severityOverrides: {
    typeMismatch: 'critical',
    tvcDuration: 'critical',
    nonTvcDuration: 'warning',
    malformedDuration: 'warning',
    channelMismatch: 'warning',
    unmatched: 'warning',
    singleAppearance: 'info',
    lowQuantity: 'warning',
    exactDuplicate: 'critical',
    potentialDuplicate: 'warning',
  },
  programConfig: { ...DEFAULT_PROGRAM_QC_CONFIG },
};

export interface MasterRecord {
  id: string;
  adDate: string;
  adDateRaw: string;
  channelName: string;
  company: string;
  adType: string;
  peak: string;
  telecastTime: string;
  durationSec: number | null;
  durationRaw: string;
  durationFormatted: string;
  adName: string;
  programType: string;
  programName: string;
  adQty: number | null;
  adQtyRaw: string;
  excelRow: number;
  sheetName: string;
}

export interface MasterMetadata {
  datasetVersion: string;
  filename: string;
  fileHash: string;
  fileSizeBytes: number;
  sheetName: string;
  totalRecords: number;
  uniqueAdCount: number;
  uniqueBrandCount: number;
  chunkCount: number;
  fileChunkCount: number;
  adTypeDistribution: Record<string, number>;
  uploadedAt?: string;
}

export interface DailyRecord {
  id: string;
  adDate: string;
  adDateRaw: string;
  dateValid: boolean;
  channelName: string;
  company: string;
  adType: string;
  peak: string;
  telecastTime: string;
  telecastSeconds: number | null;
  timeValid: boolean;
  durationSec: number | null;
  durationRaw: string;
  durationFormatted: string;
  durationValid: boolean;
  durationError?: string;
  adName: string;
  programType: string;
  programName: string;
  adQty: number | null;
  adQtyRaw: string;
  sourceFile: string;
  sheetName: string;
  excelRow: number;
  matchStatus: 'matched' | 'channel_mismatch' | 'unmatched';
  masterRecordId: string | null;
}

export interface InvalidRowInfo {
  sourceFile: string;
  sheetName: string;
  excelRow: number;
  reason: string;
  adName: string;
  channelName: string;
}

export interface DailyFileSummary {
  fileId: string;
  filename: string;
  fileHash: string;
  fileSizeBytes: number;
  sheetName: string;
  recordCount: number;
  validRecordCount: number;
  invalidRowCount: number;
  channelCount: number;
  channels: string[];
  minDate: string;
  maxDate: string;
  isDuplicateFile: boolean;
  duplicateReason?: string;
  invalidRows: InvalidRowInfo[];
}

export interface SimilarAdMatch {
  adName: string;
  company: string;
  adType: string;
  durationSec: number | null;
  similarityPct: number;
  source: 'Same-Day Ads' | 'Master';
  sameDaySpots: number;
}

export interface QcFinding {
  id: string;
  dailyRecordId: string;
  masterRecordId: string | null;
  adName: string;
  company: string;
  channelName: string;
  adDate: string;
  telecastTime: string;
  endTime?: string;
  programName?: string;
  masterAdType: string;
  loggedAdType: string;
  expectedDurationSec: number | null;
  expectedDurationFormatted: string;
  actualDurationSec: number | null;
  actualDurationFormatted: string;
  durationDiffSec: number | null;
  durationDiffFormatted: string;
  appearanceCount: number;
  issueCategory: QcIssueCategory;
  severity: QcSeverity;
  reviewStatus: ReviewStatus;
  explanation: string;
  expectedValue: string;
  actualValue: string;
  sourceFile: string;
  sheetName: string;
  excelRow: number;
  relatedRecordIds: string[];
  similarMatches?: SimilarAdMatch[];
}

export interface DashboardFilters {
  dateFrom: string;
  dateTo: string;
  channels: string[];
  adTypes: string[];
  brands: string[];
}

export interface FindingsFilters {
  search: string;
  dateFrom: string;
  dateTo: string;
  channels: string[];
  brands: string[];
  adName: string;
  masterAdTypes: string[];
  loggedAdTypes: string[];
  issueCategories: QcIssueCategory[];
  severities: QcSeverity[];
  reviewStatuses: ReviewStatus[];
  onlyWithSimilarMatch?: boolean;
}

export interface SortOption {
  field:
    | 'severity'
    | 'adDate'
    | 'adName'
    | 'company'
    | 'channelName'
    | 'issueCategory'
    | 'durationDiffSec'
    | 'appearanceCount'
    | 'reviewStatus';
  direction: 'asc' | 'desc';
}

export interface ColumnVisibilityState {
  adName: boolean;
  company: boolean;
  channelName: boolean;
  adDate: boolean;
  masterAdType: boolean;
  loggedAdType: boolean;
  expectedDuration: boolean;
  actualDuration: boolean;
  difference: boolean;
  appearanceCount: boolean;
  issueCategory: boolean;
  severity: boolean;
  reviewStatus: boolean;
}

export const DEFAULT_COLUMN_VISIBILITY: ColumnVisibilityState = {
  adName: true,
  company: true,
  channelName: true,
  adDate: true,
  masterAdType: true,
  loggedAdType: true,
  expectedDuration: true,
  actualDuration: true,
  difference: true,
  appearanceCount: true,
  issueCategory: true,
  severity: true,
  reviewStatus: true,
};

export interface DashboardStats {
  totalDailyRecords: number;
  matchedRecords: number;
  unmatchedRecords: number;
  criticalErrors: number;
  warnings: number;
  infoFindings: number;
  typeMismatches: number;
  durationMismatches: number;
  singleAppearanceAds: number;
  lowQuantityAds: number;
  duplicateEntries: number;
  channelMismatches: number;
  categoryBreakdown: Array<{ category: string; count: number; critical: number; warning: number }>;
  channelBreakdown: Array<{ channel: string; totalSpots: number; issues: number }>;
  adTypeBreakdown: Array<{ adType: string; totalSpots: number; issues: number }>;
  availableChannels: string[];
  availableBrands: string[];
  availableAdTypes: string[];
  minDate: string;
  maxDate: string;
}

export interface CrossDateFilters {
  dateFrom: string;
  dateTo: string;
  channels: string[];
  brands: string[];
  adName: string;
  adTypes: string[];
  programCategories?: string[];
  analysisCategory: 'all' | 'channel_frequency' | 'ad_frequency' | 'cross_file_duplicates' | 'midnight_boundary' | 'date_anomalies';
  frequencyThreshold: number;
}

export interface CrossDateChannelFrequency {
  date: string;
  channel: string;
  spotCount: number;
  uniqueAds: number;
}

export interface CrossDateAdFrequency {
  key: string;
  adName: string;
  company: string;
  adType: string;
  totalAppearances: number;
  datesCount: number;
  channels: string[];
  dateCounts: Record<string, number>;
}

export interface CrossDateAnomaly {
  id: string;
  type: 'Cross-File Duplicate' | 'Midnight Boundary Duplicate' | 'Date/Timestamp Consistency';
  severity: QcSeverity;
  adName: string;
  company: string;
  channelName: string;
  dateA: string;
  timeA: string;
  fileA: string;
  rowA: number;
  dateB?: string;
  timeB?: string;
  fileB?: string;
  rowB?: number;
  deltaSeconds?: number;
  details: string;
}

export interface CrossDateAnalysisResult {
  dates: string[];
  channelFrequencies: CrossDateChannelFrequency[];
  adFrequencies: CrossDateAdFrequency[];
  anomalies: CrossDateAnomaly[];
  availableChannels: string[];
  availableBrands: string[];
  availableAdTypes: string[];
}

export interface IssueGroupCount {
  category: QcIssueCategory;
  count: number;
  critical: number;
  warning: number;
  info: number;
}

export interface FindingMultiIssueInfo {
  otherCategories: QcIssueCategory[];
  allCategories: QcIssueCategory[];
  maxSeverity: QcSeverity;
}

export interface PaginatedFindingsResult {
  rows: QcFinding[];
  totalCount: number;
  unfilteredIssueTotal: number;
  categoryCounts: IssueGroupCount[];
  multiIssueMap: Record<string, FindingMultiIssueInfo>;
  page: number;
  pageSize: number;
  totalPages: number;
  availableChannels: string[];
  availableBrands: string[];
  availableMasterAdTypes: string[];
  availableLoggedAdTypes: string[];
}

export interface FindingDetailBundle {
  finding: QcFinding;
  dailyRecord: DailyRecord;
  masterRecord: MasterRecord | null;
  relatedRecords: DailyRecord[];
}

export type ExportScope =
  | 'complete'
  | 'filtered'
  | 'type_mismatch'
  | 'tvc_duration'
  | 'non_tvc_duration'
  | 'low_quantity'
  | 'duplicates'
  | 'cross_date'
  | 'program_qc';

export type ProgramIssueCategory =
  | 'Exceeds 1440 Min Daily Limit'
  | 'Live/Record Category Mismatch'
  | 'Program Overlap'
  | 'Zero Duration Program'
  | 'Start/End Boundary Violation'
  | 'Invalid Program Time Order'
  | 'Program Name Time Mismatch'
  | 'Program Name Capitalization'
  | 'Movie Name Format Error'
  | 'Azan Sequence Error'
  | 'General Program During Movie';

export interface ProgramRecord {
  id: string;
  programDate: string;
  programDateRaw: string;
  dateValid: boolean;
  channelName: string;
  programName: string;
  programCategory: string;
  telecastStatus: string; // e.g., Live, Record, Recorded
  startTime: string;
  startSeconds: number | null;
  endTime: string;
  endSeconds: number | null;
  durationSec: number | null;
  durationMinutes: number | null;
  durationFormatted: string;
  durationRaw: string;
  sourceFile: string;
  sheetName: string;
  excelRow: number;
}

export interface ProgramFileSummary {
  fileId: string;
  filename: string;
  fileHash: string;
  sheetName: string;
  recordCount: number;
  channelCount: number;
  channels: string[];
  minDate: string;
  maxDate: string;
  isDuplicateFile: boolean;
}

export interface ProgramChannelDaySummary {
  channelName: string;
  programDate: string;
  programCount: number;
  totalMinutes: number;
  exceeds1440: boolean;
  excessMinutes: number;
  overlapCount: number;
  zeroDurationCount: number;
  categoryMismatchCount: number;
  firstStartTime: string;
  firstStartSeconds: number | null;
  lastEndTime: string;
  lastEndSeconds: number | null;
  boundaryViolation: boolean;
  boundaryDetails: string;
  invalidTimeOrderCount: number;
  nameTimeMismatchCount: number;
  nameCapitalizationCount: number;
  movieNameFormatErrorCount: number;
  azanSequenceErrorCount: number;
  generalDuringMovieCount: number;
}

export interface ProgramQcFinding {
  id: string;
  channelName: string;
  programDate: string;
  timeWindow: string;
  programName: string;
  programCategory: string;
  telecastStatus: string;
  durationMinutes: number | null;
  durationFormatted: string;
  issueCategory: ProgramIssueCategory;
  severity: QcSeverity;
  reviewStatus: ReviewStatus;
  message: string;
  sourceFile: string;
  sheetName: string;
  excelRow: number;
  relatedProgramIds: string[];
}

export interface ProgramQcFilters {
  search: string;
  dateFrom: string;
  dateTo: string;
  channels: string[];
  categories: string[];
  issueCategories: ProgramIssueCategory[];
  severities: QcSeverity[];
  reviewStatuses: ReviewStatus[];
}

export interface ProgramQcSummary {
  totalPrograms: number;
  channelDayCount: number;
  exceeding1440Count: number;
  overlapFindingsCount: number;
  liveRecordMismatchCount: number;
  zeroDurationCount: number;
  boundaryViolationCount: number;
  invalidTimeOrderCount: number;
  nameTimeMismatchCount: number;
  nameCapitalizationCount: number;
  movieNameFormatErrorCount: number;
  azanSequenceErrorCount: number;
  generalDuringMovieCount: number;
  totalFindings: number;
  channelDaySummaries: ProgramChannelDaySummary[];
  availableChannels: string[];
  availableCategories: string[];
}

export interface ProgramRecordIssueInfo {
  findingId: string;
  severity: QcSeverity;
  categories: ProgramIssueCategory[];
  messages: string[];
}

export interface ProgramCrossDateChannelFrequency {
  date: string;
  channel: string;
  programCount: number;
  totalMinutes: number;
  firstStartTime: string;
  lastEndTime: string;
  boundaryViolation: boolean;
  exceeds1440: boolean;
}

export interface ProgramCrossDateProgramFrequency {
  key: string;
  programName: string;
  programCategory: string;
  telecastStatus: string;
  totalAppearances: number;
  datesCount: number;
  channels: string[];
  dateCounts: Record<string, number>;
}

export interface ProgramCrossDateAnomaly {
  id: string;
  type: 'Cross-File Duplicate' | 'Midnight Boundary Duplicate' | 'Date/Timestamp Consistency';
  severity: QcSeverity;
  programName: string;
  programCategory: string;
  channelName: string;
  dateA: string;
  timeA: string;
  fileA: string;
  rowA: number;
  dateB?: string;
  timeB?: string;
  fileB?: string;
  rowB?: number;
  deltaSeconds?: number;
  details: string;
}

export interface ProgramCrossDateAnalysisResult {
  dates: string[];
  channelFrequencies: ProgramCrossDateChannelFrequency[];
  programFrequencies: ProgramCrossDateProgramFrequency[];
  anomalies: ProgramCrossDateAnomaly[];
  availableChannels: string[];
  availableCategories: string[];
}

