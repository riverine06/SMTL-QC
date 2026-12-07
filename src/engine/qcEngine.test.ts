import assert from 'node:assert/strict';
import test from 'node:test';
import * as XLSX from 'xlsx';
import { DEFAULT_QC_SETTINGS } from '../types/qc';
import { generateQcExcelExport } from './excelExport';
import { parseDailyExcelBuffer, parseMasterExcelBuffer } from './excelParser';
import {
  computeDashboardStats,
  queryPaginatedFindings,
  runQcValidationEngine,
} from './qcEngine';

function buildWorkbookBuffer(rows: unknown[][], sheetName = 'Monitoring'): ArrayBuffer {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  return out;
}

const HEADERS = [
  'Ad_Date',
  'Channel Name',
  'Company',
  'Ad_Type',
  'Peak',
  'Telecast_Time',
  'duration',
  'Ad_Name',
  'Program_Type',
  'Program_Name',
  'Ad_Qty',
];

function createSampleMasterBuffer(): ArrayBuffer {
  return buildWorkbookBuffer(
    [
      HEADERS,
      ['2026-12-01', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:00:00', '30', 'Baby Lotion', 'Drama', 'Evening Prime', 1],
      ['2026-12-01', 'Channel One', 'Brand B', 'L-Shape', 'Off-Peak', '14:00:00', '15', 'Summer Drink', 'News', 'Midday News', 1],
      ['2026-12-01', 'Channel Two', 'Brand C', 'Popup', 'Prime', '21:00:00', '10', 'Fresh Mint', 'Sports', 'Live Match', 1],
      ['2026-12-01', 'Channel One', 'Brand D', 'TVC', 'Prime', '19:30:00', '00:00:45', 'Gold Coffee', 'Talk Show', 'Night Show', 1],
    ],
    'MasterSheet'
  );
}

test('Master & Daily Excel validation rejects missing required columns and allows missing optional Ad_Qty', () => {
  const badMaster = buildWorkbookBuffer([['Ad_Date', 'Company', 'Ad_Name'], ['2026-12-01', 'Brand A', 'Spot']]);
  const res = parseMasterExcelBuffer(badMaster, 'bad_master.xlsx', 'v1');
  assert.equal(res.valid, false);
  assert.ok(res.missingColumns.includes('Channel Name'));
  assert.ok(res.missingColumns.includes('Ad_Type'));
  assert.ok(res.missingColumns.includes('duration'));

  const headersNoQty = HEADERS.filter((h) => h !== 'Ad_Qty');
  const dailyNoQty = buildWorkbookBuffer([
    headersNoQty,
    ['2026-12-04', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:00:00', '30', 'Baby Lotion', 'Drama', 'Evening Prime'],
  ]);
  const parsedNoQty = parseDailyExcelBuffer(dailyNoQty, 'no_qty.xlsx', 'f_noqty', new Set(), new Set());
  assert.equal(parsedNoQty.valid, true);
  assert.equal(parsedNoQty.records.length, 1);
  assert.equal(parsedNoQty.records[0].adQty, null);
});

test('QC Engine detects Type Mismatch, Master-governed TVC Duration Mismatch, Non-TVC tolerance, Malformed Duration, and Strict Unmatched', () => {
  const masterParsed = parseMasterExcelBuffer(createSampleMasterBuffer(), 'master.xlsx', 'v1');
  assert.equal(masterParsed.valid, true);

  const dailyBuffer1 = buildWorkbookBuffer(
    [
      HEADERS,
      // Row 2: TVC logged as L-Shape + 1s duration error (29s vs 30s) -> MUST trigger Type Mismatch AND Critical TVC Duration Mismatch!
      ['2026-12-02', 'Channel One', 'Brand A', 'L-Shape', 'Prime', '20:05:00', '29', 'Baby Lotion', 'Drama', 'Show 1', 1],
      // Row 3: L-Shape within tolerance (17s vs 15s, tolerance=2s) -> NO duration warning!
      ['2026-12-02', 'Channel One', 'Brand B', 'L-Shape', 'Off-Peak', '14:10:00', '17', 'Summer Drink', 'News', 'Show 2', 1],
      // Row 4: L-Shape outside tolerance (20s vs 15s, tolerance=2s) -> Non-TVC Duration Warning
      ['2026-12-02', 'Channel One', 'Brand B', 'L-Shape', 'Off-Peak', '15:10:00', '20', 'Summer Drink', 'News', 'Show 2', 1],
      // Row 5: L-Shape logged as TVC -> Type Mismatch
      ['2026-12-02', 'Channel One', 'Brand B', 'TVC', 'Off-Peak', '16:10:00', '15', 'Summer Drink', 'News', 'Show 2', 1],
      // Row 6: Malformed duration
      ['2026-12-02', 'Channel Two', 'Brand C', 'Popup', 'Prime', '21:05:00', 'bad_dur', 'Fresh Mint', 'Sports', 'Match', 1],
      // Row 7: Fuzzy typo ("Baby Loton") -> MUST NOT silently match; flags Unmatched Advertisement
      ['2026-12-02', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:15:00', '30', 'Baby Loton', 'Drama', 'Show 1', 1],
      // Row 8: Channel mismatch (Gold Coffee is on Channel One in Master, aired on Channel Two)
      ['2026-12-02', 'Channel Two', 'Brand D', 'TVC', 'Prime', '19:45:00', '45', 'Gold Coffee', 'Talk Show', 'Night Show', 1],
    ],
    'Daily_Dec02'
  );

  const dailyParsed = parseDailyExcelBuffer(dailyBuffer1, 'daily_dec02.xlsx', 'f1', new Set(), new Set());
  assert.equal(dailyParsed.valid, true);
  assert.equal(dailyParsed.summary?.invalidRowCount, 1); // row 6 bad_dur

  const out = runQcValidationEngine(
    masterParsed.records,
    dailyParsed.records,
    [dailyParsed.summary!],
    DEFAULT_QC_SETTINGS
  );

  // Verify Type Mismatch on Baby Lotion (TVC logged as L-Shape) & Summer Drink (L-Shape logged as TVC)
  const typeMismatches = out.findings.filter((f) => f.issueCategory === 'Type Mismatch');
  assert.equal(typeMismatches.length, 2);
  assert.equal(typeMismatches[0].masterAdType, 'TVC');
  assert.equal(typeMismatches[0].loggedAdType, 'L-Shape');
  assert.equal(typeMismatches[0].severity, 'critical');

  // Verify Master-governed TVC Duration Mismatch even though Daily logged it as L-Shape!
  const tvcDur = out.findings.filter((f) => f.issueCategory === 'TVC Duration Mismatch');
  assert.equal(tvcDur.length, 1);
  assert.equal(tvcDur[0].severity, 'critical');
  assert.equal(tvcDur[0].excelRow, 2);
  assert.equal(tvcDur[0].durationDiffSec, -1);
  assert.equal(tvcDur[0].telecastTime, '20:05:00');
  assert.equal(tvcDur[0].endTime, '20:05:29');

  // Verify Non-TVC Duration Warning (only row 4 exceeded 2s tolerance; row 3 within tolerance)
  const nonTvcDur = out.findings.filter((f) => f.issueCategory === 'Non-TVC Duration Warning');
  assert.equal(nonTvcDur.length, 1);
  assert.equal(nonTvcDur[0].excelRow, 4);
  assert.equal(nonTvcDur[0].severity, 'warning');
  assert.equal(nonTvcDur[0].endTime, '15:10:20');

  // Verify Malformed Duration
  const malformed = out.findings.filter((f) => f.issueCategory === 'Malformed Duration');
  assert.equal(malformed.length, 1);
  assert.equal(malformed[0].excelRow, 6);
  assert.equal(malformed[0].endTime, '');

  // Verify Strict Matching rejected "Baby Loton"
  const unmatched = out.findings.filter((f) => f.issueCategory === 'Unmatched Advertisement');
  assert.equal(unmatched.length, 1);
  assert.equal(unmatched[0].adName, 'Baby Loton');
  assert.equal(unmatched[0].endTime, '20:15:30');

  // Verify Channel Mismatch on Gold Coffee
  const chanMismatch = out.findings.filter((f) => f.issueCategory === 'Channel Mismatch');
  assert.equal(chanMismatch.length, 1);
  assert.equal(chanMismatch[0].expectedValue, 'Channel One');
  assert.equal(chanMismatch[0].actualValue, 'Channel Two');
});

test('QC Engine detects Low-Quantity, Exact Same-Time Same-Channel Duplicates, and supports Daily QC without Master', () => {
  const masterParsed = parseMasterExcelBuffer(createSampleMasterBuffer(), 'master.xlsx', 'v1');
  const dailyBuf = buildWorkbookBuffer([
    HEADERS,
    // Exact duplicate on Dec 02 (same time 20:00:00, same channel, same entry) -> 2 appearances (Low Quantity + Exact Duplicate)
    ['2026-12-02', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:00:00', '30', 'Baby Lotion', 'Drama', 'Show', 1],
    ['2026-12-02', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:00:00', '30', 'Baby Lotion', 'Drama', 'Show', 1],
    // Same entry at same time 20:00:00 on Channel Two (DIFFERENT channel) + separate date Dec 03 -> NOT duplicate!
    ['2026-12-03', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:00:00', '30', 'Baby Lotion', 'Drama', 'Show', 1],
    // Different timestamps (14:00:00, 14:00:30, 18:00:00) on Channel One -> NOT duplicates (only same time is duplicate!)
    ['2026-12-02', 'Channel One', 'Brand B', 'L-Shape', 'Off-Peak', '14:00:00', '15', 'Summer Drink', 'News', 'Show', 1],
    ['2026-12-02', 'Channel One', 'Brand B', 'L-Shape', 'Off-Peak', '14:00:30', '15', 'Summer Drink', 'News', 'Show', 1],
    ['2026-12-02', 'Channel One', 'Brand B', 'L-Shape', 'Off-Peak', '18:00:00', '15', 'Summer Drink', 'News', 'Show', 1],
    // Same entry at same time 14:00:00 on Channel Two (different channel) -> NOT duplicate with Channel One
    ['2026-12-02', 'Channel Two', 'Brand B', 'L-Shape', 'Off-Peak', '14:00:00', '15', 'Summer Drink', 'News', 'Show', 1],
  ]);

  const dailyParsed = parseDailyExcelBuffer(dailyBuf, 'dupes.xlsx', 'f1', new Set(), new Set());
  const out = runQcValidationEngine(
    masterParsed.records,
    dailyParsed.records,
    [dailyParsed.summary!],
    DEFAULT_QC_SETTINGS
  );

  const exactDupes = out.findings.filter((f) => f.issueCategory === 'Exact Duplicate');
  assert.equal(exactDupes.length, 1);
  assert.equal(exactDupes[0].severity, 'critical');
  assert.equal(exactDupes[0].channelName, 'Channel One');
  assert.equal(exactDupes[0].telecastTime, '20:00:00');

  const potentialDupes = out.findings.filter((f) => f.issueCategory === 'Potential Duplicate');
  assert.equal(potentialDupes.length, 0);

  const singleApps = out.findings.filter((f) => f.issueCategory === 'Single Appearance');
  // Only Dec 03 Baby Lotion appeared once in the whole day; Dec 02 Channel Two Summer Drink aired 4 times total on 2026-12-02
  assert.equal(singleApps.length, 1);
  assert.equal(singleApps[0].adDate, '2026-12-03');
  assert.equal(singleApps[0].adName, 'Baby Lotion');

  const lowQty = out.findings.filter((f) => f.issueCategory === 'Low Quantity');
  assert.equal(lowQty.length, 2);
  assert.ok(lowQty.some((f) => f.adDate === '2026-12-02' && f.adName === 'Baby Lotion' && f.appearanceCount === 2));
  assert.ok(lowQty.some((f) => f.adDate === '2026-12-02' && f.channelName === 'Channel Two' && f.adName === 'Summer Drink' && f.appearanceCount === 1));

  // Explicit check: ad appearing once on Channel One and once on Channel Two on same day (whole-day count = 2) MUST NOT appear in Single Appearance
  const multiChannelSameDayBuf = buildWorkbookBuffer([
    HEADERS,
    ['2026-12-05', 'Channel One', 'Brand C', 'Popup', 'Prime', '19:00:00', '10', 'Fresh Mint', 'Sports', 'Show', 1],
    ['2026-12-05', 'Channel Two', 'Brand C', 'Popup', 'Prime', '21:00:00', '10', 'Fresh Mint', 'Sports', 'Match', 1],
    ['2026-12-05', 'Channel Two', 'Brand A', 'TVC', 'Prime', '22:00:00', '30', 'Solo Spot', 'Drama', 'Late', 1],
  ]);
  const multiChanParsed = parseDailyExcelBuffer(multiChannelSameDayBuf, 'multi_chan.xlsx', 'fmc', new Set(), new Set());
  const multiChanOut = runQcValidationEngine([], multiChanParsed.records, [multiChanParsed.summary!], DEFAULT_QC_SETTINGS);
  const multiChanSingle = multiChanOut.findings.filter((f) => f.issueCategory === 'Single Appearance');
  assert.equal(multiChanSingle.length, 1);
  assert.equal(multiChanSingle[0].adName, 'Solo Spot');

  // Daily QC WITHOUT Master dataset -> no Unmatched Advertisement spam, still catches Duplicates + Low Quantity + Ad_Name duration suffix
  const noMasterOut = runQcValidationEngine(
    [],
    dailyParsed.records,
    [dailyParsed.summary!],
    DEFAULT_QC_SETTINGS
  );
  assert.equal(
    noMasterOut.findings.filter((f) => f.issueCategory === 'Unmatched Advertisement').length,
    0
  );
  assert.equal(
    noMasterOut.findings.filter((f) => f.issueCategory === 'Exact Duplicate').length,
    1
  );

  // Ad_Name suffix duration extraction ("Commercial X-10" -> 10s expected) & blank company filtering
  const suffixBuf = buildWorkbookBuffer([
    HEADERS,
    ['2026-12-04', 'Bangla TV', '', 'TVC', 'Prime', '20:00:00', '12', 'Commercial X-10', 'Drama', 'Show', 1],
  ]);
  const suffixParsed = parseDailyExcelBuffer(suffixBuf, 'suffix.xlsx', 'fs', new Set(), new Set());
  const suffixOut = runQcValidationEngine(
    [],
    suffixParsed.records,
    [suffixParsed.summary!],
    DEFAULT_QC_SETTINGS
  );
  const tvcMismatch = suffixOut.findings.find((f) => f.issueCategory === 'TVC Duration Mismatch');
  assert.ok(tvcMismatch);
  assert.equal(tvcMismatch.expectedDurationSec, 10);
  assert.equal(tvcMismatch.actualDurationSec, 12);
  assert.equal(tvcMismatch.durationDiffFormatted, '+2s');

  const blankPaged = queryPaginatedFindings(
    suffixOut.findings,
    {
      search: '',
      dateFrom: '',
      dateTo: '',
      channels: [],
      brands: ['(Blank)'],
      adName: '',
      masterAdTypes: [],
      loggedAdTypes: [],
      issueCategories: [],
      severities: [],
      reviewStatuses: [],
    },
    { field: 'severity', direction: 'desc' },
    1,
    50
  );
  assert.equal(blankPaged.totalCount, suffixOut.findings.length);

  const singleAppSuffix = suffixOut.findings.find((f) => f.issueCategory === 'Single Appearance');
  assert.ok(singleAppSuffix);
  const singlePaged = queryPaginatedFindings(
    suffixOut.findings,
    {
      search: '',
      dateFrom: '',
      dateTo: '',
      channels: [],
      brands: [],
      adName: '',
      masterAdTypes: [],
      loggedAdTypes: [],
      issueCategories: ['Single Appearance'],
      severities: [],
      reviewStatuses: [],
    },
    { field: 'severity', direction: 'desc' },
    1,
    50
  );
  assert.equal(singlePaged.rows.length, 1);
  assert.ok(singlePaged.multiIssueMap[singleAppSuffix.id]);
  assert.equal(singlePaged.multiIssueMap[singleAppSuffix.id].maxSeverity, 'critical');
  assert.ok(
    singlePaged.multiIssueMap[singleAppSuffix.id].otherCategories.includes('TVC Duration Mismatch')
  );
});

test('Cross-Date Analysis detects Cross-File Duplicates and Midnight Boundary rollovers', () => {
  const masterParsed = parseMasterExcelBuffer(createSampleMasterBuffer(), 'master.xlsx', 'v1');

  const fileA = buildWorkbookBuffer([
    HEADERS,
    ['2026-12-01', 'Channel One', 'Brand A', 'TVC', 'Prime', '23:59:30', '30', 'Baby Lotion', 'Drama', 'Late', 1],
    ['2026-12-01', 'Channel One', 'Brand B', 'L-Shape', 'Prime', '20:00:00', '15', 'Summer Drink', 'News', 'Prime', 1],
  ]);
  const fileB = buildWorkbookBuffer([
    HEADERS,
    // Midnight boundary pair (45s after 23:59:30 on Dec 01)
    ['2026-12-02', 'Channel One', 'Brand A', 'TVC', 'Prime', '00:00:15', '30', 'Baby Lotion', 'Drama', 'Late', 1],
    // Cross-file duplicate on same date/time in different file
    ['2026-12-01', 'Channel One', 'Brand B', 'L-Shape', 'Prime', '20:00:00', '15', 'Summer Drink', 'News', 'Prime', 1],
  ]);

  const pA = parseDailyExcelBuffer(fileA, 'day1.xlsx', 'fa', new Set(), new Set());
  const pB = parseDailyExcelBuffer(fileB, 'day2.xlsx', 'fb', new Set([pA.summary!.fileHash]), new Set(['day1.xlsx']));
  const out = runQcValidationEngine(
    masterParsed.records,
    [...pA.records, ...pB.records],
    [pA.summary!, pB.summary!],
    DEFAULT_QC_SETTINGS
  );

  const crossFileDup = out.crossDate.anomalies.filter((a) => a.type === 'Cross-File Duplicate');
  assert.equal(crossFileDup.length, 1);
  assert.equal(crossFileDup[0].fileA, 'day1.xlsx');
  assert.equal(crossFileDup[0].fileB, 'day2.xlsx');

  const midnightDup = out.crossDate.anomalies.filter((a) => a.type === 'Midnight Boundary Duplicate');
  assert.equal(midnightDup.length, 1);
  assert.equal(midnightDup[0].deltaSeconds, 45);
});

test('Engine processes 37,500+ daily records, paginates findings, and generates formatted ExcelJS export', async () => {
  const masterParsed = parseMasterExcelBuffer(createSampleMasterBuffer(), 'master.xlsx', 'v1');
  const syntheticDaily = Array.from({ length: 37500 }, (_, idx) => ({
    id: `bulk_${idx}`,
    adDate: idx % 2 === 0 ? '2026-12-01' : '2026-12-02',
    adDateRaw: '2026-12-01',
    dateValid: true,
    channelName: 'Channel One',
    company: 'Brand A',
    adType: idx % 100 === 0 ? 'L-Shape' : 'TVC',
    peak: 'Prime',
    telecastTime: `${String(Math.floor((idx % 86400) / 3600)).padStart(2, '0')}:${String(Math.floor((idx % 3600) / 60)).padStart(2, '0')}:${String(idx % 60).padStart(2, '0')}`,
    telecastSeconds: idx % 86400,
    timeValid: true,
    durationSec: 30,
    durationRaw: '30',
    durationFormatted: '00:00:30',
    durationValid: true,
    adName: 'Baby Lotion',
    programType: 'Drama',
    programName: 'Show',
    adQty: 1,
    adQtyRaw: '1',
    sourceFile: 'bulk_37k.xlsx',
    sheetName: 'Sheet1',
    excelRow: idx + 2,
    matchStatus: 'unmatched' as const,
    masterRecordId: null,
  }));

  const startMs = Date.now();
  const out = runQcValidationEngine(
    masterParsed.records,
    syntheticDaily,
    [],
    DEFAULT_QC_SETTINGS
  );
  const elapsedMs = Date.now() - startMs;

  assert.equal(out.dailyRecords.length, 37500);
  assert.ok(elapsedMs < 5000, `Expected 37.5k rows under 5000ms, took ${elapsedMs}ms`);

  const paged = queryPaginatedFindings(
    out.findings,
    {
      search: '',
      dateFrom: '',
      dateTo: '',
      channels: [],
      brands: [],
      adName: '',
      masterAdTypes: [],
      loggedAdTypes: [],
      issueCategories: ['Type Mismatch'],
      severities: [],
      reviewStatuses: [],
    },
    { field: 'severity', direction: 'desc' },
    1,
    50
  );
  assert.equal(paged.totalCount, 375);
  assert.equal(paged.rows.length, 50);
  assert.ok(paged.unfilteredIssueTotal >= 375);
  assert.ok(paged.categoryCounts.some((g) => g.category === 'Type Mismatch' && g.count === 375));

  const stats = computeDashboardStats(out.dailyRecords, out.findings, {
    dateFrom: '',
    dateTo: '',
    channels: [],
    adTypes: [],
    brands: [],
  });
  assert.equal(stats.totalDailyRecords, 37500);
  assert.equal(stats.typeMismatches, 375);

  const exported = await generateQcExcelExport({
    scope: 'type_mismatch',
    findings: out.findings,
    stats,
    crossDate: out.crossDate,
  });
  assert.ok(exported.buffer.byteLength > 5000);
  assert.match(exported.filename, /^QC_Type_Mismatches_/);
});

test('Single Appearance Closest Match Hints identify near-typos and preserve category counts when filtered', async () => {
  const masterParsed = parseMasterExcelBuffer(createSampleMasterBuffer(), 'master.xlsx', 'v1');
  const dailyBuffer = buildWorkbookBuffer([
    HEADERS,
    // Appears 2 times on 2026-12-06 -> Same-Day Ads multi-spot candidate
    ['2026-12-06', 'Channel One', 'Brand A', 'TVC', 'Prime', '19:00:00', '30', 'Baby Lotion', 'Drama', 'Prime Show', 1],
    ['2026-12-06', 'Channel Two', 'Brand A', 'TVC', 'Prime', '20:00:00', '30', 'Baby Lotion', 'Drama', 'Night Show', 1],
    // Appears once with typo ("Baby Loton") -> Single Appearance WITH Closest Match Hint to Baby Lotion
    ['2026-12-06', 'Channel One', 'Brand A', 'TVC', 'Prime', '21:15:00', '30', 'Baby Loton', 'Drama', 'Late Drama', 1],
    // Appears once with completely unrelated name -> Single Appearance WITHOUT Closest Match Hint
    ['2026-12-06', 'Channel Two', 'Brand Z', 'TVC', 'Off-Peak', '11:10:00', '20', 'Galaxy Biscuit', 'News', 'Noon Bulletin', 1],
  ]);

  const parsed = parseDailyExcelBuffer(dailyBuffer, 'hints.xlsx', 'f_hints', new Set(), new Set());
  const out = runQcValidationEngine(
    masterParsed.records,
    parsed.records,
    [parsed.summary!],
    DEFAULT_QC_SETTINGS
  );

  const singleTypo = out.findings.find(
    (f) => f.issueCategory === 'Single Appearance' && f.adName === 'Baby Loton'
  );
  assert.ok(singleTypo);
  assert.equal(singleTypo.programName, 'Late Drama');
  assert.ok(singleTypo.similarMatches && singleTypo.similarMatches.length >= 1);
  assert.equal(singleTypo.similarMatches![0].adName, 'Baby Lotion');
  assert.ok(singleTypo.similarMatches![0].similarityPct >= 75);

  const singleUnrelated = out.findings.find(
    (f) => f.issueCategory === 'Single Appearance' && f.adName === 'Galaxy Biscuit'
  );
  assert.ok(singleUnrelated);
  assert.equal(singleUnrelated.similarMatches, undefined);

  const onlyClosePaged = queryPaginatedFindings(
    out.findings,
    {
      search: '',
      dateFrom: '',
      dateTo: '',
      channels: [],
      brands: [],
      adName: '',
      masterAdTypes: [],
      loggedAdTypes: [],
      issueCategories: ['Single Appearance'],
      severities: [],
      reviewStatuses: [],
      onlyWithSimilarMatch: true,
    },
    { field: 'severity', direction: 'desc' },
    1,
    50
  );
  assert.equal(onlyClosePaged.totalCount, 1);
  assert.equal(onlyClosePaged.rows[0].adName, 'Baby Loton');
  // categoryCounts should still report total Single Appearance count (2) so tab badge doesn't collapse
  const singleCatCount = onlyClosePaged.categoryCounts.find(
    (c) => c.category === 'Single Appearance'
  );
  assert.equal(singleCatCount?.count, 2);

  const stats = computeDashboardStats(out.dailyRecords, out.findings, {
    dateFrom: '',
    dateTo: '',
    channels: [],
    adTypes: [],
    brands: [],
  });
  const checklistExport = await generateQcExcelExport({
    scope: 'filtered',
    findings: out.findings,
    filters: {
      search: '',
      dateFrom: '',
      dateTo: '',
      channels: [],
      brands: [],
      adName: '',
      masterAdTypes: [],
      loggedAdTypes: [],
      issueCategories: ['Single Appearance'],
      severities: [],
      reviewStatuses: [],
      onlyWithSimilarMatch: true,
    },
    stats,
    crossDate: out.crossDate,
  });
  assert.match(checklistExport.filename, /^QC_Single_Appearance_Checklist_/);
  assert.ok(checklistExport.buffer.byteLength > 4000);
});

test('QC Engine respects editable tvcDurationToleranceSec in both Master-governed and Daily-only modes', () => {
  const masterParsed = parseMasterExcelBuffer(createSampleMasterBuffer(), 'master.xlsx', 'v1');
  assert.equal(masterParsed.valid, true);

  const dailyBuffer = buildWorkbookBuffer(
    [
      HEADERS,
      // Master TVC (Baby Lotion 30s) aired at 29s (diff 1s) -> allowed when tvcDurationToleranceSec = 2
      ['2026-12-02', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:05:00', '29', 'Baby Lotion', 'Drama', 'Show 1', 1],
      // Master TVC (Baby Lotion 30s) aired at 27s (diff 3s) -> flagged when tvcDurationToleranceSec = 2
      ['2026-12-02', 'Channel One', 'Brand A', 'TVC', 'Prime', '20:15:00', '27', 'Baby Lotion', 'Drama', 'Show 1', 1],
    ],
    'Daily_TvcTol'
  );
  const dailyParsed = parseDailyExcelBuffer(dailyBuffer, 'daily_tvctol.xlsx', 'f_tol', new Set(), new Set());
  assert.equal(dailyParsed.valid, true);

  const customSettings = {
    ...DEFAULT_QC_SETTINGS,
    tvcDurationToleranceSec: 2,
  };

  const withMaster = runQcValidationEngine(
    masterParsed.records,
    dailyParsed.records,
    [dailyParsed.summary!],
    customSettings
  );
  const tvcFindings = withMaster.findings.filter((f) => f.issueCategory === 'TVC Duration Mismatch');
  assert.equal(tvcFindings.length, 1);
  assert.equal(tvcFindings[0].excelRow, 3);
  assert.equal(tvcFindings[0].durationDiffSec, -3);

  const dailyOnlyBuffer = buildWorkbookBuffer(
    [
      HEADERS,
      // Daily-only TVC with embedded 30s aired at 32s (diff 2s) -> allowed when tvcDurationToleranceSec = 2
      ['2026-12-02', 'Channel One', 'Brand X', 'TVC', 'Prime', '21:00:00', '32', 'Tea Promo-30', 'Drama', 'Show 2', 1],
      // Daily-only TVC with embedded 30s aired at 34s (diff 4s) -> flagged when tvcDurationToleranceSec = 2
      ['2026-12-02', 'Channel One', 'Brand X', 'TVC', 'Prime', '21:10:00', '34', 'Tea Promo-30', 'Drama', 'Show 2', 1],
    ],
    'DailyOnly_TvcTol'
  );
  const dailyOnlyParsed = parseDailyExcelBuffer(dailyOnlyBuffer, 'dailyonly_tvctol.xlsx', 'f_tol2', new Set(), new Set());
  assert.equal(dailyOnlyParsed.valid, true);

  const withoutMaster = runQcValidationEngine(
    [],
    dailyOnlyParsed.records,
    [dailyOnlyParsed.summary!],
    customSettings
  );
  const dailyOnlyTvcFindings = withoutMaster.findings.filter(
    (f) => f.issueCategory === 'TVC Duration Mismatch'
  );
  assert.equal(dailyOnlyTvcFindings.length, 1);
  assert.equal(dailyOnlyTvcFindings[0].excelRow, 3);
  assert.equal(dailyOnlyTvcFindings[0].durationDiffSec, 4);
});

