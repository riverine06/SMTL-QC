import ExcelJS from 'exceljs';
import type {
  CrossDateAnalysisResult,
  DashboardStats,
  ExportScope,
  FindingsFilters,
  ProgramCrossDateAnalysisResult,
  ProgramQcFinding,
  ProgramQcSummary,
  QcFinding,
} from '../types/qc';
import { computeEndTimeFromTimeString } from './normalize';
import { filterFindingsList } from './qcEngine';

function styleHeaderRow(row: ExcelJS.Row) {
  row.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
  row.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF0F172A' },
  };
  row.alignment = { vertical: 'middle', horizontal: 'left' };
  row.height = 24;
}

function formatClosestMatchHint(f: QcFinding): string {
  if (!f.similarMatches || f.similarMatches.length === 0) return '—';
  return f.similarMatches
    .map((m) => {
      const parts = [`${m.similarityPct}%`];
      if (m.company) parts.push(m.company);
      if (m.durationSec !== null) parts.push(`${m.durationSec}s`);
      if (m.source === 'Same-Day Ads' && m.sameDaySpots > 0) {
        parts.push(`${m.sameDaySpots} spots today`);
      } else {
        parts.push(m.source);
      }
      return `${m.adName} (${parts.join(', ')})`;
    })
    .join('; ');
}

function addFindingsWorksheet(
  workbook: ExcelJS.Workbook,
  sheetTitle: string,
  findings: QcFinding[]
) {
  const sheet = workbook.addWorksheet(sheetTitle, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  sheet.columns = [
    { header: 'Finding ID', key: 'id', width: 12 },
    { header: 'Severity', key: 'severity', width: 12 },
    { header: 'QC Issue', key: 'issueCategory', width: 24 },
    { header: 'Check Status', key: 'reviewStatus', width: 15 },
    { header: 'Ad_Date', key: 'adDate', width: 13 },
    { header: 'Telecast_Time', key: 'telecastTime', width: 14 },
    { header: 'End_Time', key: 'endTime', width: 14 },
    { header: 'Channel Name', key: 'channelName', width: 18 },
    { header: 'Program_Name', key: 'programName', width: 26 },
    { header: 'Company', key: 'company', width: 20 },
    { header: 'Ad_Name', key: 'adName', width: 28 },
    { header: 'Closest Match Hint', key: 'closestMatchHint', width: 38 },
    { header: 'Master Ad_Type', key: 'masterAdType', width: 16 },
    { header: 'Logged Ad_Type', key: 'loggedAdType', width: 16 },
    { header: 'Expected Duration', key: 'expectedDurationFormatted', width: 17 },
    { header: 'Actual Duration', key: 'actualDurationFormatted', width: 16 },
    { header: 'Difference', key: 'durationDiffFormatted', width: 13 },
    { header: 'Appearance Count', key: 'appearanceCount', width: 16 },
    { header: 'Expected Value', key: 'expectedValue', width: 22 },
    { header: 'Actual Value', key: 'actualValue', width: 22 },
    { header: 'Explanation', key: 'explanation', width: 48 },
    { header: 'Source Filename', key: 'sourceFile', width: 26 },
    { header: 'Worksheet', key: 'sheetName', width: 18 },
    { header: 'Excel Row #', key: 'excelRow', width: 13 },
  ];

  styleHeaderRow(sheet.getRow(1));

  for (const f of findings) {
    const row = sheet.addRow({
      id: f.id,
      severity: f.severity.toUpperCase(),
      issueCategory: f.issueCategory,
      reviewStatus: f.reviewStatus,
      adDate: f.adDate,
      telecastTime: f.telecastTime,
      endTime: f.endTime || computeEndTimeFromTimeString(f.telecastTime, f.actualDurationSec) || '—',
      channelName: f.channelName,
      programName: f.programName || '—',
      company: f.company,
      adName: f.adName,
      closestMatchHint: formatClosestMatchHint(f),
      masterAdType: f.masterAdType,
      loggedAdType: f.loggedAdType,
      expectedDurationFormatted:
        f.expectedDurationSec !== null ? `${f.expectedDurationSec}s` : f.expectedDurationFormatted,
      actualDurationFormatted:
        f.actualDurationSec !== null ? `${f.actualDurationSec}s` : f.actualDurationFormatted,
      durationDiffFormatted: f.durationDiffFormatted,
      appearanceCount: f.appearanceCount,
      expectedValue: f.expectedValue,
      actualValue: f.actualValue,
      explanation: f.explanation,
      sourceFile: f.sourceFile,
      sheetName: f.sheetName,
      excelRow: f.excelRow,
    });

    const sevCell = row.getCell('severity');
    if (f.severity === 'critical') {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
      sevCell.font = { bold: true, color: { argb: 'FFB91C1C' } };
    } else if (f.severity === 'warning') {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      sevCell.font = { bold: true, color: { argb: 'FFB45309' } };
    } else {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE0F2FE' } };
      sevCell.font = { bold: true, color: { argb: 'FF0369A1' } };
    }
  }

  sheet.autoFilter = {
    from: 'A1',
    to: `X${Math.max(1, findings.length + 1)}`,
  };
}

export async function generateQcExcelExport(params: {
  scope: ExportScope;
  findings: QcFinding[];
  filters?: FindingsFilters;
  stats: DashboardStats;
  crossDate: CrossDateAnalysisResult;
  programCrossDate?: ProgramCrossDateAnalysisResult | null;
}): Promise<{ buffer: Uint8Array; filename: string }> {
  const { scope, findings, filters, stats, crossDate, programCrossDate } = params;
  const ExcelNS = (ExcelJS as unknown as { default?: typeof ExcelJS }).default ?? ExcelJS;
  const workbook = new ExcelNS.Workbook();
  workbook.creator = 'Broadcast Ad QC';
  workbook.created = new Date();

  const dateStamp = new Date().toISOString().slice(0, 10);

  if (scope === 'complete') {
    const summarySheet = workbook.addWorksheet('Executive Summary');
    summarySheet.columns = [
      { header: 'Metric', key: 'metric', width: 34 },
      { header: 'Value', key: 'value', width: 20 },
    ];
    styleHeaderRow(summarySheet.getRow(1));
    summarySheet.addRows([
      { metric: 'Total Daily Records', value: stats.totalDailyRecords },
      { metric: 'Matched Advertisements', value: stats.matchedRecords },
      { metric: 'Unmatched Advertisements', value: stats.unmatchedRecords },
      { metric: 'Critical Errors', value: stats.criticalErrors },
      { metric: 'Warnings', value: stats.warnings },
      { metric: 'Type Mismatches', value: stats.typeMismatches },
      { metric: 'Duration Mismatches', value: stats.durationMismatches },
      { metric: 'Single-Appearance Ads', value: stats.singleAppearanceAds },
      { metric: 'Low-Quantity Ads', value: stats.lowQuantityAds },
      { metric: 'Duplicate Entries', value: stats.duplicateEntries },
      { metric: 'Channel Mismatches', value: stats.channelMismatches },
    ]);

    addFindingsWorksheet(workbook, 'All QC Findings', findings);
    const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
    return { buffer, filename: `QC_Complete_Report_${dateStamp}.xlsx` };
  }

  if (scope === 'filtered') {
    const filtered = filters ? filterFindingsList(findings, filters) : findings;
    const cats = filters?.issueCategories ?? [];
    const isSingleOnly = cats.length === 1 && cats[0] === 'Single Appearance';
    const isDurationOnly =
      cats.length > 0 &&
      cats.every(
        (c) =>
          c === 'TVC Duration Mismatch' ||
          c === 'Non-TVC Duration Warning' ||
          c === 'Malformed Duration'
      );
    const sheetTitle = isSingleOnly
      ? 'Single Appearance Checklist'
      : isDurationOnly
        ? 'Duration Mismatch Checklist'
        : 'Filtered QC Findings';
    const filePrefix = isSingleOnly
      ? 'QC_Single_Appearance_Checklist'
      : isDurationOnly
        ? 'QC_Duration_Mismatch_Checklist'
        : 'QC_Filtered_Findings';
    addFindingsWorksheet(workbook, sheetTitle, filtered);
    const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
    return { buffer, filename: `${filePrefix}_${dateStamp}.xlsx` };
  }

  if (scope === 'type_mismatch') {
    const subset = findings.filter((f) => f.issueCategory === 'Type Mismatch');
    addFindingsWorksheet(workbook, 'Type Mismatches', subset);
    const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
    return { buffer, filename: `QC_Type_Mismatches_${dateStamp}.xlsx` };
  }

  if (scope === 'tvc_duration') {
    const subset = findings.filter((f) => f.issueCategory === 'TVC Duration Mismatch');
    addFindingsWorksheet(workbook, 'TVC Duration Errors', subset);
    const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
    return { buffer, filename: `QC_TVC_Duration_Errors_${dateStamp}.xlsx` };
  }

  if (scope === 'non_tvc_duration') {
    const subset = findings.filter((f) => f.issueCategory === 'Non-TVC Duration Warning');
    addFindingsWorksheet(workbook, 'Non-TVC Duration Warnings', subset);
    const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
    return { buffer, filename: `QC_NonTVC_Duration_Warnings_${dateStamp}.xlsx` };
  }

  if (scope === 'low_quantity') {
    const subset = findings.filter(
      (f) => f.issueCategory === 'Single Appearance' || f.issueCategory === 'Low Quantity'
    );
    addFindingsWorksheet(workbook, 'Low Quantity Ads', subset);
    const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
    return { buffer, filename: `QC_Low_Quantity_${dateStamp}.xlsx` };
  }

  if (scope === 'duplicates') {
    const subset = findings.filter(
      (f) => f.issueCategory === 'Exact Duplicate' || f.issueCategory === 'Potential Duplicate'
    );
    addFindingsWorksheet(workbook, 'Duplicate Records', subset);
    const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
    return { buffer, filename: `QC_Duplicate_Records_${dateStamp}.xlsx` };
  }

  // Cross-Date Analysis export (TVC + Program)
  const hasTvcCrossDate =
    crossDate.dates.length > 0 ||
    crossDate.anomalies.length > 0 ||
    !programCrossDate ||
    (programCrossDate.dates.length === 0 && programCrossDate.anomalies.length === 0);

  if (hasTvcCrossDate) {
    const anomSheet = workbook.addWorksheet('TVC Cross-Date Anomalies', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    anomSheet.columns = [
      { header: 'Anomaly Type', key: 'type', width: 26 },
      { header: 'Severity', key: 'severity', width: 12 },
      { header: 'Channel Name', key: 'channelName', width: 18 },
      { header: 'Company', key: 'company', width: 20 },
      { header: 'Ad_Name', key: 'adName', width: 26 },
      { header: 'Date A', key: 'dateA', width: 13 },
      { header: 'Time A', key: 'timeA', width: 12 },
      { header: 'File A', key: 'fileA', width: 24 },
      { header: 'Row A', key: 'rowA', width: 10 },
      { header: 'Date B', key: 'dateB', width: 13 },
      { header: 'Time B', key: 'timeB', width: 12 },
      { header: 'File B', key: 'fileB', width: 24 },
      { header: 'Row B', key: 'rowB', width: 10 },
      { header: 'Gap (s)', key: 'deltaSeconds', width: 10 },
      { header: 'Details', key: 'details', width: 52 },
    ];
    styleHeaderRow(anomSheet.getRow(1));
    anomSheet.addRows(crossDate.anomalies);
  }

  if (
    programCrossDate &&
    (programCrossDate.dates.length > 0 || programCrossDate.anomalies.length > 0)
  ) {
    const pChanSheet = workbook.addWorksheet('Program Cross-Date Channels', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    pChanSheet.columns = [
      { header: 'Date', key: 'date', width: 14 },
      { header: 'Channel Name', key: 'channel', width: 22 },
      { header: 'First Start', key: 'firstStartTime', width: 14 },
      { header: 'Last End', key: 'lastEndTime', width: 14 },
      { header: 'Programs', key: 'programCount', width: 12 },
      { header: 'Total Duration (min)', key: 'totalMinutes', width: 18 },
      { header: 'Boundary Violation', key: 'boundaryViolation', width: 18 },
      { header: 'Exceeds 1440 Min', key: 'exceeds1440', width: 18 },
    ];
    styleHeaderRow(pChanSheet.getRow(1));
    pChanSheet.addRows(
      programCrossDate.channelFrequencies.map((c) => ({
        ...c,
        boundaryViolation: c.boundaryViolation ? 'YES' : 'NO',
        exceeds1440: c.exceeds1440 ? 'YES' : 'NO',
      }))
    );

    const pFreqSheet = workbook.addWorksheet('Program Frequency Dates', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    pFreqSheet.columns = [
      { header: 'Program Name', key: 'programName', width: 32 },
      { header: 'Program Type', key: 'programCategory', width: 18 },
      { header: 'Telecast Type', key: 'telecastStatus', width: 14 },
      { header: 'Total Runs', key: 'totalAppearances', width: 14 },
      { header: 'Active Dates', key: 'datesCount', width: 14 },
      { header: 'Channels', key: 'channels', width: 30 },
    ];
    styleHeaderRow(pFreqSheet.getRow(1));
    pFreqSheet.addRows(
      programCrossDate.programFrequencies.map((pf) => ({
        ...pf,
        channels: pf.channels.join(', '),
      }))
    );

    const pAnomSheet = workbook.addWorksheet('Program Cross-Date Anomalies', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    pAnomSheet.columns = [
      { header: 'Anomaly Type', key: 'type', width: 26 },
      { header: 'Severity', key: 'severity', width: 12 },
      { header: 'Channel Name', key: 'channelName', width: 18 },
      { header: 'Program Type', key: 'programCategory', width: 18 },
      { header: 'Program Name', key: 'programName', width: 28 },
      { header: 'Date A', key: 'dateA', width: 13 },
      { header: 'Time A', key: 'timeA', width: 18 },
      { header: 'File A', key: 'fileA', width: 24 },
      { header: 'Row A', key: 'rowA', width: 10 },
      { header: 'Date B', key: 'dateB', width: 13 },
      { header: 'Time B', key: 'timeB', width: 18 },
      { header: 'File B', key: 'fileB', width: 24 },
      { header: 'Row B', key: 'rowB', width: 10 },
      { header: 'Gap (s)', key: 'deltaSeconds', width: 10 },
      { header: 'Details', key: 'details', width: 52 },
    ];
    styleHeaderRow(pAnomSheet.getRow(1));
    pAnomSheet.addRows(programCrossDate.anomalies);
  }

  const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
  return { buffer, filename: `QC_Cross_Date_Analysis_${dateStamp}.xlsx` };
}

export async function generateProgramQcExcelExport(params: {
  findings: ProgramQcFinding[];
  summary: ProgramQcSummary;
}): Promise<{ buffer: Uint8Array; filename: string }> {
  const { findings, summary } = params;
  const ExcelNS = (ExcelJS as unknown as { default?: typeof ExcelJS }).default ?? ExcelJS;
  const workbook = new ExcelNS.Workbook();
  workbook.creator = 'Broadcast Ad QC';
  workbook.created = new Date();
  const dateStamp = new Date().toISOString().slice(0, 10);

  const daySheet = workbook.addWorksheet('Daily Duration Totals', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  daySheet.columns = [
    { header: 'Channel Name', key: 'channelName', width: 22 },
    { header: 'Date', key: 'programDate', width: 14 },
    { header: 'First Start', key: 'firstStartTime', width: 14 },
    { header: 'Last End', key: 'lastEndTime', width: 14 },
    { header: 'Boundary (00:00:01–23:59:59)', key: 'boundaryStatus', width: 28 },
    { header: 'Programs Logged', key: 'programCount', width: 16 },
    { header: 'Total Minutes', key: 'totalMinutes', width: 16 },
    { header: 'Exceeds 1440 Min', key: 'exceeds1440', width: 18 },
    { header: 'Excess Minutes', key: 'excessMinutes', width: 16 },
    { header: 'Overlaps', key: 'overlapCount', width: 12 },
    { header: 'Zero Duration', key: 'zeroDurationCount', width: 14 },
    { header: 'Start >= End', key: 'invalidTimeOrderCount', width: 14 },
    { header: 'Live/Record Mismatch', key: 'categoryMismatchCount', width: 20 },
    { header: 'Name Time Mismatch', key: 'nameTimeMismatchCount', width: 20 },
    { header: 'Name Capitalization', key: 'nameCapitalizationCount', width: 20 },
    { header: 'Movie Format Errors', key: 'movieNameFormatErrorCount', width: 20 },
    { header: 'Azan Sequence Errors', key: 'azanSequenceErrorCount', width: 20 },
    { header: 'General in Movie', key: 'generalDuringMovieCount', width: 18 },
  ];
  styleHeaderRow(daySheet.getRow(1));
  daySheet.addRows(
    summary.channelDaySummaries.map((d) => ({
      ...d,
      exceeds1440: d.exceeds1440 ? 'YES' : 'NO',
      boundaryStatus: d.boundaryViolation ? `VIOLATION: ${d.boundaryDetails}` : 'Valid',
    }))
  );

  const issuedSheet = workbook.addWorksheet('Channels with Issues', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  issuedSheet.columns = [
    { header: 'Channel Name', key: 'channelName', width: 22 },
    { header: 'Date', key: 'programDate', width: 14 },
    { header: 'Severity', key: 'severity', width: 12 },
    { header: 'Issue Types', key: 'issueTypes', width: 52 },
    { header: 'Total Issues', key: 'totalIssues', width: 14 },
    { header: 'Total Duration (min)', key: 'totalMinutes', width: 18 },
    { header: 'First Start', key: 'firstStartTime', width: 14 },
    { header: 'Last End', key: 'lastEndTime', width: 14 },
  ];
  styleHeaderRow(issuedSheet.getRow(1));
  for (const d of summary.channelDaySummaries) {
    const types: string[] = [];
    if (d.exceeds1440) types.push('Exceeds 1440 Min Daily Limit (1)');
    if (d.boundaryViolation) types.push('Start/End Boundary Violation (1)');
    if (d.invalidTimeOrderCount > 0) types.push(`Invalid Program Time Order (${d.invalidTimeOrderCount})`);
    if (d.overlapCount > 0) types.push(`Program Overlap (${d.overlapCount})`);
    if (d.categoryMismatchCount > 0) types.push(`Live/Record Category Mismatch (${d.categoryMismatchCount})`);
    if (d.nameTimeMismatchCount > 0) types.push(`Program Name Time Mismatch (${d.nameTimeMismatchCount})`);
    if (d.nameCapitalizationCount > 0) types.push(`Program Name Capitalization (${d.nameCapitalizationCount})`);
    if (d.movieNameFormatErrorCount > 0) types.push(`Movie Name Format Error (${d.movieNameFormatErrorCount})`);
    if (d.azanSequenceErrorCount > 0) types.push(`Azan Sequence Error (${d.azanSequenceErrorCount})`);
    if (d.generalDuringMovieCount > 0) types.push(`General Program During Movie (${d.generalDuringMovieCount})`);
    if (d.zeroDurationCount > 0) types.push(`Zero Duration Program (${d.zeroDurationCount})`);
    if (types.length === 0) continue;
    const isCritical =
      d.exceeds1440 || d.boundaryViolation || d.invalidTimeOrderCount > 0 || d.overlapCount > 0;
    const totalIssues =
      (d.exceeds1440 ? 1 : 0) +
      (d.boundaryViolation ? 1 : 0) +
      d.invalidTimeOrderCount +
      d.overlapCount +
      d.categoryMismatchCount +
      d.nameTimeMismatchCount +
      d.nameCapitalizationCount +
      d.movieNameFormatErrorCount +
      d.azanSequenceErrorCount +
      d.generalDuringMovieCount +
      d.zeroDurationCount;
    issuedSheet.addRow({
      channelName: d.channelName,
      programDate: d.programDate,
      severity: isCritical ? 'CRITICAL' : 'WARNING',
      issueTypes: types.join(', '),
      totalIssues,
      totalMinutes: d.totalMinutes,
      firstStartTime: d.firstStartTime,
      lastEndTime: d.lastEndTime,
    });
  }

  const findSheet = workbook.addWorksheet('Program QC Findings', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  findSheet.columns = [
    { header: 'Finding ID', key: 'id', width: 12 },
    { header: 'Channel Name', key: 'channelName', width: 20 },
    { header: 'Date', key: 'programDate', width: 13 },
    { header: 'Time Window', key: 'timeWindow', width: 20 },
    { header: 'Program Name', key: 'programName', width: 32 },
    { header: 'Program Type', key: 'programCategory', width: 18 },
    { header: 'Live/Record', key: 'telecastStatus', width: 14 },
    { header: 'Duration (min)', key: 'durationMinutes', width: 15 },
    { header: 'QC Issue', key: 'issueCategory', width: 28 },
    { header: 'Severity', key: 'severity', width: 12 },
    { header: 'Review Status', key: 'reviewStatus', width: 15 },
    { header: 'Details', key: 'message', width: 56 },
    { header: 'Source File', key: 'sourceFile', width: 24 },
    { header: 'Worksheet', key: 'sheetName', width: 18 },
    { header: 'Excel Row', key: 'excelRow', width: 12 },
  ];
  styleHeaderRow(findSheet.getRow(1));
  for (const f of findings) {
    const row = findSheet.addRow({
      ...f,
      severity: f.severity.toUpperCase(),
    });
    const sevCell = row.getCell('severity');
    if (f.severity === 'critical') {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
      sevCell.font = { bold: true, color: { argb: 'FFB91C1C' } };
    } else if (f.severity === 'warning') {
      sevCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      sevCell.font = { bold: true, color: { argb: 'FFB45309' } };
    }
  }

  const buffer = new Uint8Array(await workbook.xlsx.writeBuffer());
  return { buffer, filename: `Program_QC_Report_${dateStamp}.xlsx` };
}

