import assert from 'node:assert/strict';
import test from 'node:test';
import * as XLSX from 'xlsx';
import { DEFAULT_PROGRAM_QC_CONFIG } from '../types/qc';
import { generateProgramQcExcelExport } from './excelExport';
import {
  computeProgramCrossDateAnalysis,
  filterProgramFindings,
  filterProgramRecords,
  parseProgramExcelBuffer,
  runProgramQcEngine,
} from './programQcEngine';

function buildProgramWorkbookBuffer(rows: unknown[][], sheetName = 'Programs'): ArrayBuffer {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
}

const PROGRAM_HEADERS = [
  'Channel Name',
  'Date',
  'Program Name',
  'Category',
  'Live/Record',
  'Start Time',
  'End Time',
  'Duration',
];

test('Program QC detects daily total > 1440 min, Live/Record mismatches, overlaps, and 0-duration programs', async () => {
  const buf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    // 1. Movie logged as Live (should always be Record)
    [
      'Bangla TV',
      '2026-11-25',
      'Bangla Movie At 07:00 AM(Goriber Bondhu)',
      'Movie',
      'Live',
      '07:00:02',
      '09:30:01',
      150,
    ],
    // 2. News logged as Record (should always be Live)
    ['Bangla TV', '2026-11-25', 'Evening News 7 PM', 'News', 'Record', '19:00:00', '19:30:00', 30],
    // 3. Compliant Movie (Record) and News (Live) on 2026-11-25
    ['Bangla TV', '2026-11-25', 'Afternoon Drama', 'Drama', 'Record', '14:00:00', '15:00:00', 60],
    ['Bangla TV', '2026-11-25', 'Night Bulletin', 'News', 'Live', '22:00:00', '22:30:00', 30],

    // 4. Overlapping entries & >1440 total on 2026-11-28 (Bangla TV)
    ['Bangla TV', '2026-11-28', 'Morning Magazine', 'Magazine', 'Record', '00:00:00', '21:30:00', 1290],
    ['Bangla TV', '2026-11-28', 'Probase Songlap', 'Talk Show', 'Live', '21:30:33', '23:59:59', 149.4],
    ['Bangla TV', '2026-11-28', 'General', 'General', 'Record', '22:19:58', '22:30:24', 10.4],
    [
      'Bangla TV',
      '2026-11-28',
      'Bangla Movie At 10:30 PM(Peyarar Subash)',
      'Movie',
      'Record',
      '22:30:25',
      '23:59:59',
      87.4,
    ],
    // 5. Zero-duration program on 2026-11-28
    ['Bangla TV', '2026-11-28', 'Filler Promo Clip', 'Filler', 'Record', '12:00:00', '12:00:00', 0],
    // 6. Different channel same date (Channel Two) -> should NOT overlap with Bangla TV and <= 1440 min
    ['Channel Two', '2026-11-28', 'Late Night Show', 'Talk Show', 'Live', '22:00:00', '23:59:00', 119],
  ]);

  const parsed = parseProgramExcelBuffer(buf, 'bangla_tv_programs.xlsx', 'pf1', new Set());
  assert.equal(parsed.valid, true);
  assert.equal(parsed.records.length, 10);

  const { findings, summary } = runProgramQcEngine(parsed.records, DEFAULT_PROGRAM_QC_CONFIG);

  // Check 1440 limit on Bangla TV 2026-11-28 (1290 + 149.4 + 10.4 + 87.4 = 1537.2 min)
  assert.equal(summary.exceeding1440Count, 1);
  const exceedFinding = findings.find((f) => f.issueCategory === 'Exceeds 1440 Min Daily Limit');
  assert.ok(exceedFinding);
  assert.equal(exceedFinding.channelName, 'Bangla TV');
  assert.equal(exceedFinding.programDate, '2026-11-28');
  assert.match(exceedFinding.message, /1537\.2 min, exceeding 1440 min/);

  // Check Live/Record mismatches (Bangla Movie Live -> should be Record; Evening News Record -> should be Live)
  const mismatches = findings.filter((f) => f.issueCategory === 'Live/Record Category Mismatch');
  assert.equal(mismatches.length, 2);
  assert.ok(mismatches.some((m) => m.message.includes('should always be Record')));
  assert.ok(mismatches.some((m) => m.message.includes('should always be Live')));

  // Check overlapping slots on Bangla TV 2026-11-28 (Probase Songlap, General, Bangla Movie At 10:30 PM)
  const overlaps = findings.filter((f) => f.issueCategory === 'Program Overlap');
  assert.equal(overlaps.length, 3);
  assert.ok(overlaps.every((o) => o.channelName === 'Bangla TV' && o.programDate === '2026-11-28'));

  // Check 0-duration finding
  const zeros = findings.filter((f) => f.issueCategory === 'Zero Duration Program');
  assert.equal(zeros.length, 1);
  assert.equal(zeros[0].programName, 'Filler Promo Clip');

  // Filtering findings & records by channel + program type
  const onlyOverlaps = filterProgramFindings(findings, {
    search: '',
    dateFrom: '',
    dateTo: '',
    channels: ['Bangla TV'],
    categories: [],
    issueCategories: ['Program Overlap'],
    severities: [],
    reviewStatuses: [],
  });
  assert.equal(onlyOverlaps.length, 3);

  const movieRecords = filterProgramRecords(parsed.records, {
    search: '',
    dateFrom: '',
    dateTo: '',
    channels: ['Bangla TV'],
    categories: ['Movie'],
    issueCategories: [],
    severities: [],
    reviewStatuses: [],
  });
  assert.equal(movieRecords.length, 2);

  // Excel export check
  const exported = await generateProgramQcExcelExport({ findings, summary });
  assert.ok(exported.buffer.byteLength > 4000);
  assert.match(exported.filename, /^Program_QC_Report_/);
});

test('Program parser calibrates HH:MM:SS, seconds-based logs, and Prog_Type / Live_Rec headers accurately', () => {
  const buf = buildProgramWorkbookBuffer([
    ['Channel', 'Date', 'Programme', 'Prog_Type', 'Live/Rec', 'From', 'To', 'Duration(HH:MM:SS)'],
    ['Channel X', '2026-11-29', 'News Hour', 'News', 'Live', '18:00:00', '19:00:00', '01:00:00'],
    ['Channel X', '2026-11-29', 'Feature Film', 'Film', 'Record', '20:00:00', '22:00:00', 7200],
  ]);

  const parsed = parseProgramExcelBuffer(buf, 'seconds_log.xlsx', 'pf2', new Set());
  assert.equal(parsed.valid, true);
  assert.equal(parsed.records[0].programCategory, 'News');
  assert.equal(parsed.records[1].programCategory, 'Film');
  assert.equal(parsed.records[0].durationMinutes, 60);
  assert.equal(parsed.records[1].durationMinutes, 120);

  const { findings, summary } = runProgramQcEngine(parsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(summary.totalPrograms, 2);
  assert.equal(summary.availableCategories.length, 2);
  assert.equal(summary.overlapFindingsCount, 0);
  assert.equal(summary.liveRecordMismatchCount, 0);
  assert.equal(summary.zeroDurationCount, 0);
  // Strict 00:00:01-23:59:59 boundary triggers 1 finding since log covers 18:00:00-22:00:00
  assert.equal(summary.boundaryViolationCount, 1);
  assert.equal(findings.length, 1);
});

test('Program QC collects Telecast Type from uploaded file and enforces Drama/Movie/Telefilm/General=Record & News=Live', () => {
  const buf = buildProgramWorkbookBuffer([
    ['Channel Name', 'Date', 'Program Name', 'Program Type', 'Program Telecast Type', 'Start Time', 'End Time', 'Duration'],
    ['Bangla TV', '2026-12-04', 'Natok 1', 'Drama Dubbing-Serial', 'Live', '08:00:00', '08:30:00', 30],
    ['Bangla TV', '2026-12-04', 'Kids Show', 'Drama-Kids Single', 'Live', '08:35:00', '09:05:00', 30],
    ['Bangla TV', '2026-12-04', 'Cartoon Film', 'Movie-Kids', 'Live', '09:10:00', '10:10:00', 60],
    ['Bangla TV', '2026-12-04', 'Eid Special', 'Telefilm', 'Live', '10:15:00', '11:15:00', 60],
    ['Bangla TV', '2026-12-04', 'General', 'General', 'Live', '11:20:00', '11:40:00', 20],
    ['Bangla TV', '2026-12-04', 'Program-General Show', 'Program-General', 'Live', '11:45:00', '12:15:00', 30],
    ['Bangla TV', '2026-12-04', 'Desh Bangla', 'News', 'Record', '12:20:00', '12:50:00', 30],
  ]);

  const parsed = parseProgramExcelBuffer(buf, 'telecast_type.xlsx', 'pf3', new Set());
  assert.equal(parsed.valid, true);
  assert.equal(parsed.records[0].telecastStatus, 'Live');
  assert.equal(parsed.records[6].telecastStatus, 'Record');

  const { findings } = runProgramQcEngine(parsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  const mismatches = findings.filter((f) => f.issueCategory === 'Live/Record Category Mismatch');
  // Drama Dubbing-Serial, Drama-Kids Single, Movie-Kids, Telefilm, General (5 Record) + News (1 Live) = 6
  assert.equal(mismatches.length, 6);
});

test('Program QC enforces strict 00:00:01–23:59:59 start/end boundaries, Start < End order, and Cross-Date Analysis', () => {
  const day1Buf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    // Valid strict channel-day: starts 00:00:01, ends 23:59:59
    ['Channel Valid', '2026-12-04', 'Early News', 'News', 'Live', '00:00:01', '12:00:00', 720],
    ['Channel Valid', '2026-12-04', 'Late Movie', 'Movie', 'Record', '12:00:01', '23:59:59', 720],
    // Violates boundary (00:00:00 != 00:00:01) & includes invalid Start > End row
    ['Channel Bad', '2026-12-04', 'Midnight Opening', 'General', 'Record', '00:00:00', '10:00:00', 600],
    ['Channel Bad', '2026-12-04', 'Reversed Slot', 'Talk Show', 'Live', '15:00:00', '14:00:00', 60],
    ['Channel Bad', '2026-12-04', 'Closing Show', 'Talk Show', 'Live', '16:00:00', '23:59:50', 479],
  ]);

  const day2Buf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    // Cross-file duplicate on 2026-12-04 + midnight continuation onto 2026-12-05
    ['Channel Valid', '2026-12-04', 'Early News', 'News', 'Live', '00:00:01', '12:00:00', 720],
    ['Channel Valid', '2026-12-05', 'Late Movie', 'Movie', 'Record', '00:00:01', '23:59:59', 1439],
  ]);

  const p1 = parseProgramExcelBuffer(day1Buf, 'prog_day1.xlsx', 'p1', new Set());
  const p2 = parseProgramExcelBuffer(day2Buf, 'prog_day2.xlsx', 'p2', new Set());
  assert.equal(p1.valid, true);
  assert.equal(p2.valid, true);

  const { findings, summary } = runProgramQcEngine(p1.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(summary.boundaryViolationCount, 1);
  assert.equal(summary.invalidTimeOrderCount, 1);

  const validDay = summary.channelDaySummaries.find((d) => d.channelName === 'Channel Valid');
  assert.ok(validDay);
  assert.equal(validDay.firstStartTime, '00:00:01');
  assert.equal(validDay.lastEndTime, '23:59:59');
  assert.equal(validDay.boundaryViolation, false);

  const badDay = summary.channelDaySummaries.find((d) => d.channelName === 'Channel Bad');
  assert.ok(badDay);
  assert.equal(badDay.boundaryViolation, true);
  assert.equal(badDay.firstStartTime, '00:00:00');
  assert.equal(badDay.lastEndTime, '23:59:50');

  const timeOrderFinding = findings.find((f) => f.issueCategory === 'Invalid Program Time Order');
  assert.ok(timeOrderFinding);
  assert.equal(timeOrderFinding.programName, 'Reversed Slot');

  const combined = [...p1.records, ...p2.records];
  const combinedQc = runProgramQcEngine(combined, DEFAULT_PROGRAM_QC_CONFIG);
  const crossDate = computeProgramCrossDateAnalysis(
    combined,
    [p1.summary!, p2.summary!],
    combinedQc.summary.channelDaySummaries
  );
  assert.deepEqual(crossDate.dates, ['2026-12-04', '2026-12-05']);
  assert.ok(crossDate.anomalies.some((a) => a.type === 'Cross-File Duplicate'));
  assert.ok(crossDate.anomalies.some((a) => a.type === 'Midnight Boundary Duplicate'));
  assert.ok(
    crossDate.anomalies.some(
      (a) => a.type === 'Date/Timestamp Consistency' && a.programName === 'Reversed Slot'
    )
  );

  // Filter Cross-Date Program Analysis by Program Type
  const movieOnlyCrossDate = computeProgramCrossDateAnalysis(
    combined,
    [p1.summary!, p2.summary!],
    combinedQc.summary.channelDaySummaries,
    {
      dateFrom: '',
      dateTo: '',
      channels: [],
      brands: [],
      adName: '',
      adTypes: [],
      programCategories: ['Movie'],
      analysisCategory: 'all',
      frequencyThreshold: 1,
    }
  );
  assert.ok(movieOnlyCrossDate.programFrequencies.every((pf) => pf.programCategory === 'Movie'));
});

test('Program QC enforces News/Movie AM-PM & slot times, movie continuation first-start-time continuity, and no General during active movie', () => {
  const validScheduleBuf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 10:30 PM(Kheya Ghater Majhi)', 'Movie', 'Record', '00:00:01', '01:15:58', 75.95],
    ['Bangla TV', '2026-12-04', 'General', 'General', 'Record', '01:15:59', '01:30:21', 14.37],
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 02:30 AM(Munshigiri)', 'Movie', 'Record', '02:30:23', '02:59:45', 29.37],
    ['Bangla TV', '2026-12-04', 'Bissho Bangla', 'News', 'Live', '03:00:00', '03:19:41', 19.68],
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 02:30 AM(Munshigiri)', 'Movie', 'Record', '03:19:45', '05:00:20', 100.58],
    ['Bangla TV', '2026-12-04', 'Desh Bangla', 'News', 'Live', '12:29:37', '12:52:42', 23.08],
    ['Bangla TV', '2026-12-04', 'General', 'General', 'Record', '12:52:43', '12:59:17', 6.57],
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 01:00 PM(Golui)', 'Movie', 'Record', '12:59:19', '16:18:42', 199.38],
    ['Bangla TV', '2026-12-04', '04:30 PM News', 'News', 'Live', '16:29:38', '17:01:32', 31.9],
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 05:00 PM(Network Er Baire)', 'Movie', 'Record', '17:01:36', '23:59:59', 418.38],
  ]);

  const validParsed = parseProgramExcelBuffer(validScheduleBuf, 'valid_schedule.xlsx', 'pv', new Set());
  assert.equal(validParsed.valid, true);
  const validOut = runProgramQcEngine(validParsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(validOut.summary.nameTimeMismatchCount, 0);
  assert.equal(validOut.summary.generalDuringMovieCount, 0);
  assert.equal(validOut.findings.length, 0);

  const errorScheduleBuf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    // Valid start
    ['Bangla TV', '2026-12-04', 'Early Specific News', 'News', 'Live', '00:00:01', '02:30:00', 150],
    // Movie Munshigiri part 1 (valid)
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 02:30 AM(Munshigiri)', 'Movie', 'Record', '02:30:23', '02:59:45', 29.3],
    // General inserted BEFORE Munshigiri ends -> General Program During Movie!
    ['Bangla TV', '2026-12-04', 'General', 'General', 'Record', '02:59:50', '03:10:00', 10.1],
    // Movie Munshigiri part 2 changed time to 03:20 AM instead of keeping 02:30 AM -> Program Name Time Mismatch!
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 03:20 AM(Munshigiri)', 'Movie', 'Record', '03:19:45', '05:00:20', 100.5],
    // News starting at 17:00:00 wrongly labeled 05:00 AM News -> Program Name Time Mismatch (AM vs PM)!
    ['Bangla TV', '2026-12-04', '05:00 AM News', 'News', 'Live', '17:00:00', '17:29:59', 30],
    // Movie starting at 17:30:00 wrongly labeled 05:30 AM -> Program Name Time Mismatch (AM vs PM)!
    ['Bangla TV', '2026-12-04', 'Bangla Movie At 05:30 AM(Test Film)', 'Movie', 'Record', '17:30:00', '23:59:59', 390],
  ]);

  const errParsed = parseProgramExcelBuffer(errorScheduleBuf, 'error_schedule.xlsx', 'pe', new Set());
  assert.equal(errParsed.valid, true);
  const errOut = runProgramQcEngine(errParsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(errOut.summary.nameTimeMismatchCount, 3);
  assert.equal(errOut.summary.generalDuringMovieCount, 1);

  const nameFindings = errOut.findings.filter((f) => f.issueCategory === 'Program Name Time Mismatch');
  assert.equal(nameFindings.length, 3);
  assert.ok(nameFindings.some((f) => f.programName === '05:00 AM News' && f.message.includes('expected "PM"')));
  assert.ok(nameFindings.some((f) => f.programName.includes('03:20 AM(Munshigiri)') && f.message.includes('02:30 AM')));
  assert.ok(nameFindings.some((f) => f.programName.includes('05:30 AM(Test Film)') && f.message.includes('expected "PM"')));

  const genFindings = errOut.findings.filter((f) => f.issueCategory === 'General Program During Movie');
  assert.equal(genFindings.length, 1);
  assert.match(genFindings[0].message, /Munshigiri/);
});

test('Program QC enforces exact movie name preservation until end and first-letter capitalization for movie names only', () => {
  const buf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    // Valid title case + apostrophe + numeric token
    ['Bangla TV', '2026-12-06', "Today's Morning News", 'News', 'Live', '00:00:01', '02:30:00', 150],
    // First movie occurrence
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 02:30 AM(Munshigiri)', 'Movie', 'Record', '02:30:01', '03:00:00', 30],
    // News interruption
    ['Bangla TV', '2026-12-06', 'Bissho Bangla', 'News', 'Live', '03:00:01', '03:19:59', 20],
    // Movie continuation missing preserved prefix/time ("Movie At 02:30 AM(Munshigiri)") -> should flag name preservation!
    ['Bangla TV', '2026-12-06', 'Movie At 02:30 AM(Munshigiri)', 'Movie', 'Record', '03:20:00', '04:00:00', 40],
    // Movie continuation reduced to just "Munshigiri" -> should also flag name preservation!
    ['Bangla TV', '2026-12-06', 'Munshigiri', 'Movie', 'Record', '04:00:01', '05:00:00', 60],
    // Lowercase first letter in movie title "(network er Baire)" and lowercase "am" -> capitalization error!
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 05:00 am(network er Baire)', 'Movie', 'Record', '05:00:01', '06:00:00', 60],
    // Lowercase word in regular non-movie program ("Rupali porda") -> must NOT trigger capitalization error!
    ['Bangla TV', '2026-12-06', 'Rupali porda', 'Program-Music', 'Record', '06:00:01', '23:59:59', 1079],
  ]);

  const parsed = parseProgramExcelBuffer(buf, 'movie_name_cap.xlsx', 'pmc1', new Set());
  assert.equal(parsed.valid, true);

  const { findings, summary } = runProgramQcEngine(parsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(summary.boundaryViolationCount, 0);

  // Movie continuation checks: both "Movie At 02:30 AM(Munshigiri)" and "Munshigiri" fail exact movie name preservation
  assert.equal(summary.nameTimeMismatchCount, 2);
  const continuityFindings = findings.filter(
    (f) => f.issueCategory === 'Program Name Time Mismatch'
  );
  assert.equal(continuityFindings.length, 2);
  assert.ok(
    continuityFindings.every((f) =>
      f.message.includes('Bangla Movie At 02:30 AM(Munshigiri)')
    )
  );

  // Capitalization checks: ONLY movie names are checked; non-movie "Rupali porda" must NOT fail
  assert.equal(summary.nameCapitalizationCount, 1);
  const capFindings = findings.filter(
    (f) => f.issueCategory === 'Program Name Capitalization'
  );
  assert.equal(capFindings.length, 1);
  assert.equal(capFindings[0].programName, 'Bangla Movie At 05:00 am(network er Baire)');
});

test('Program QC enforces Azan in Religious programs as Record and sequential order Fajr, Zuhr, Asar, Magrib, Isha', () => {
  const buf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    // Valid channel-day Azan sequence (all Record) + Live Islamic Q&A show (non-Azan religious show is allowed Live)
    ['Channel A', '2026-12-06', 'Azan (Fajr)', 'Program-Religions', 'Record', '00:00:01', '05:10:00', 310],
    ['Channel A', '2026-12-06', 'Islamic Jiggasha O Jobab', 'Program-Religions', 'Live', '10:00:00', '11:00:00', 60],
    ['Channel A', '2026-12-06', 'Azan-Zuhr', 'Program-Religious', 'Record', '12:15:00', '12:20:00', 5],
    ['Channel A', '2026-12-06', 'Asar Azan', 'Program-Religions', 'Record', '15:45:00', '15:50:00', 5],
    ['Channel A', '2026-12-06', 'Azan Maghrib', 'Program-Religions', 'Record', '17:20:00', '17:25:00', 5],
    ['Channel A', '2026-12-06', 'Isha Azan', 'Program-Religions', 'Record', '18:50:00', '23:59:59', 310],

    // Channel B: Azan logged as Live + Out-of-order Asar -> Zuhr + Repeated Magrib -> Magrib
    ['Channel B', '2026-12-06', 'Fajr Azan', 'Program-Religions', 'Live', '00:00:01', '05:15:00', 315],
    ['Channel B', '2026-12-06', 'Asar Azan', 'Program-Religions', 'Record', '12:15:00', '12:20:00', 5],
    ['Channel B', '2026-12-06', 'Zuhr Azan', 'Program-Religions', 'Record', '15:45:00', '15:50:00', 5],
    ['Channel B', '2026-12-06', 'Magrib Azan', 'Program-Religions', 'Record', '17:20:00', '17:25:00', 5],
    ['Channel B', '2026-12-06', 'Maghrib Azan', 'Program-Religions', 'Record', '18:00:00', '18:05:00', 5],
    ['Channel B', '2026-12-06', 'Isha Azan', 'Program-Religions', 'Record', '19:00:00', '23:59:59', 300],
  ]);

  const parsed = parseProgramExcelBuffer(buf, 'azan_qc.xlsx', 'paz1', new Set());
  assert.equal(parsed.valid, true);

  const { findings, summary } = runProgramQcEngine(parsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(summary.boundaryViolationCount, 0);

  // Only Channel B Fajr Azan (Live) should fail Live/Record; Channel A's Live Q&A show must NOT fail
  assert.equal(summary.liveRecordMismatchCount, 1);
  const liveMismatches = findings.filter((f) => f.issueCategory === 'Live/Record Category Mismatch');
  assert.equal(liveMismatches.length, 1);
  assert.equal(liveMismatches[0].channelName, 'Channel B');
  assert.equal(liveMismatches[0].programName, 'Fajr Azan');

  // Channel B has 2 Azan sequence errors: Zuhr after Asar, and repeated Maghrib after Magrib
  assert.equal(summary.azanSequenceErrorCount, 2);
  const seqFindings = findings.filter((f) => f.issueCategory === 'Azan Sequence Error');
  assert.equal(seqFindings.length, 2);
  assert.ok(seqFindings.every((f) => f.channelName === 'Channel B'));
  assert.ok(seqFindings.some((f) => f.programName === 'Zuhr Azan' && f.message.includes('Asar')));
  assert.ok(seqFindings.some((f) => f.programName === 'Maghrib Azan' && f.message.includes('repeated')));
});

test('Program QC accepts rounded movie slot times (10:33:21 -> 10:35 AM) and flags nested/duplicate movie name formats', () => {
  const buf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    // Valid rounded 5-min slot time (10:33:21 -> 10:35 AM) and valid format
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 10:35 AM(Rounded Slot Film)', 'Movie', 'Record', '00:00:01', '02:00:00', 120],
  ]);
  // Re-test with actual start at 10:33:21 on a clean schedule
  const cleanRoundedBuf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    ['Bangla TV', '2026-12-06', 'Early News', 'News', 'Live', '00:00:01', '10:33:20', 633.3],
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 10:35 AM(Rounded Slot Film)', 'Movie', 'Record', '10:33:21', '23:59:59', 806.6],
  ]);
  const cleanParsed = parseProgramExcelBuffer(cleanRoundedBuf, 'rounded_ok.xlsx', 'prok', new Set());
  assert.equal(cleanParsed.valid, true);
  const cleanOut = runProgramQcEngine(cleanParsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(cleanOut.summary.nameTimeMismatchCount, 0);
  assert.equal(cleanOut.summary.movieNameFormatErrorCount, 0);
  assert.equal(cleanOut.findings.length, 0);

  // Now test nested/repeated format + missing parentheses/At
  const badFormatBuf = buildProgramWorkbookBuffer([
    PROGRAM_HEADERS,
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 02:30 AM(Munshigiri)', 'Movie', 'Record', '00:00:01', '02:59:59', 180],
    // Twice-appearing prefix + nested parens -> Movie Name Format Error + continuation mismatch
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 02:30 AM(Bangla Movie At 02:30 AM(Munshigiri))', 'Movie', 'Record', '03:00:00', '05:00:00', 120],
    // Repeated time/prefix inside single parens -> Movie Name Format Error
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 07:00 AM(Bangla Movie At 07:00 AM)', 'Movie', 'Record', '07:00:10', '09:00:00', 120],
    // Missing parentheses around movie name -> Movie Name Format Error
    ['Bangla TV', '2026-12-06', 'Bangla Movie At 10:35 AM Missing Parens', 'Movie', 'Record', '10:33:21', '23:59:59', 806.6],
  ]);
  const badParsed = parseProgramExcelBuffer(badFormatBuf, 'bad_movie_fmt.xlsx', 'pbmf', new Set());
  assert.equal(badParsed.valid, true);
  const badOut = runProgramQcEngine(badParsed.records, DEFAULT_PROGRAM_QC_CONFIG);
  assert.equal(badOut.summary.movieNameFormatErrorCount, 3);
  const fmtFindings = badOut.findings.filter(
    (f) => f.issueCategory === 'Movie Name Format Error'
  );
  assert.equal(fmtFindings.length, 3);
  assert.ok(
    fmtFindings.some((f) =>
      f.programName.includes('Bangla Movie At 02:30 AM(Bangla Movie At 02:30 AM(Munshigiri))')
    )
  );
  assert.ok(cleanOut && buf);
});





