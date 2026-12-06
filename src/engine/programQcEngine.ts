import * as XLSX from 'xlsx';
import type {
  CrossDateFilters,
  ProgramChannelDaySummary,
  ProgramCrossDateAnalysisResult,
  ProgramCrossDateAnomaly,
  ProgramCrossDateChannelFrequency,
  ProgramCrossDateProgramFrequency,
  ProgramFileSummary,
  ProgramQcConfig,
  ProgramQcFilters,
  ProgramQcFinding,
  ProgramQcSummary,
  ProgramRecord,
  QcSeverity,
} from '../types/qc';
import {
  cleanDisplayText,
  computeBufferHash,
  formatSecondsToHms,
  normalizeDateValue,
  normalizeDurationValue,
  normalizeHeaderKey,
  normalizeText,
  normalizeTimeValue,
} from './normalize';

type ProgramColumnKey =
  | 'Channel'
  | 'Date'
  | 'ProgramName'
  | 'Category'
  | 'Status'
  | 'StartTime'
  | 'EndTime'
  | 'Duration';

const PROGRAM_COL_ALIASES: Record<string, ProgramColumnKey> = {
  channelname: 'Channel',
  channel: 'Channel',
  chname: 'Channel',
  station: 'Channel',
  tvchannel: 'Channel',
  programdate: 'Date',
  progdate: 'Date',
  date: 'Date',
  addate: 'Date',
  broadcastdate: 'Date',
  telecastdate: 'Date',
  programname: 'ProgramName',
  programmename: 'ProgramName',
  program: 'ProgramName',
  programme: 'ProgramName',
  showname: 'ProgramName',
  title: 'ProgramName',
  programtype: 'Category',
  programmetype: 'Category',
  programcategory: 'Category',
  progtype: 'Category',
  progcategory: 'Category',
  progcat: 'Category',
  programcat: 'Category',
  programgenre: 'Category',
  programclassification: 'Category',
  showtype: 'Category',
  showcategory: 'Category',
  categoryname: 'Category',
  typename: 'Category',
  category: 'Category',
  genre: 'Category',
  type: 'Category',
  livestatus: 'Status',
  liverecord: 'Status',
  liverecorded: 'Status',
  liveorrecord: 'Status',
  liveorrecorded: 'Status',
  recordlive: 'Status',
  reclive: 'Status',
  liverec: 'Status',
  recordstatus: 'Status',
  recordtype: 'Status',
  recstatus: 'Status',
  telecast: 'Status',
  telecasttype: 'Status',
  telecaststatus: 'Status',
  telecastmode: 'Status',
  telecastcat: 'Status',
  telecastcategory: 'Status',
  programtelecast: 'Status',
  programtelecasttype: 'Status',
  progtelecast: 'Status',
  progtelecasttype: 'Status',
  programstatus: 'Status',
  progstatus: 'Status',
  broadcaststatus: 'Status',
  broadcasttype: 'Status',
  broadcastmode: 'Status',
  airtype: 'Status',
  airmode: 'Status',
  repeattype: 'Status',
  repeat: 'Status',
  nature: 'Status',
  programnature: 'Status',
  status: 'Status',
  mode: 'Status',
  live: 'Status',
  starttime: 'StartTime',
  start: 'StartTime',
  starttm: 'StartTime',
  fromtime: 'StartTime',
  from: 'StartTime',
  begintime: 'StartTime',
  programstart: 'StartTime',
  progstart: 'StartTime',
  telecaststart: 'StartTime',
  telecasttime: 'StartTime',
  time: 'StartTime',
  endtime: 'EndTime',
  end: 'EndTime',
  endtm: 'EndTime',
  totime: 'EndTime',
  to: 'EndTime',
  finishtime: 'EndTime',
  programend: 'EndTime',
  progend: 'EndTime',
  telecastend: 'EndTime',
  duration: 'Duration',
  dur: 'Duration',
  durationmin: 'Duration',
  durationmins: 'Duration',
  durationminutes: 'Duration',
  durationinminutes: 'Duration',
  durationsec: 'Duration',
  durationsecs: 'Duration',
  durationseconds: 'Duration',
  durationhhmmss: 'Duration',
  programduration: 'Duration',
  progduration: 'Duration',
  totalduration: 'Duration',
  airduration: 'Duration',
  minutes: 'Duration',
  min: 'Duration',
  length: 'Duration',
};

export interface ProgramParseResult {
  valid: boolean;
  error?: string;
  summary: ProgramFileSummary | null;
  records: ProgramRecord[];
}

function inferProgramColumnFallback(normKey: string): ProgramColumnKey | null {
  if (!normKey) return null;
  if (normKey.includes('channel') || normKey === 'station') return 'Channel';
  if (normKey === 'date' || normKey.endsWith('date')) return 'Date';
  if (normKey.includes('start') && normKey.includes('time')) return 'StartTime';
  if (normKey.includes('end') && normKey.includes('time')) return 'EndTime';
  if (
    normKey.includes('live') ||
    normKey.includes('record') ||
    normKey === 'recstatus' ||
    (normKey.includes('telecast') && !normKey.includes('time') && !normKey.includes('date')) ||
    normKey.includes('broadcaststatus') ||
    normKey.includes('broadcasttype')
  ) {
    return 'Status';
  }
  if (
    (normKey.includes('prog') || normKey.includes('show')) &&
    (normKey.includes('type') || normKey.includes('cat') || normKey.includes('genre') || normKey.includes('class'))
  ) {
    return 'Category';
  }
  if (normKey.includes('duration') || normKey.startsWith('dur')) return 'Duration';
  if (
    (normKey.includes('prog') || normKey.includes('show')) &&
    (normKey.includes('name') || normKey.includes('title'))
  ) {
    return 'ProgramName';
  }
  return null;
}

function locateProgramHeaders(rows: unknown[][]): {
  headerRowIndex: number;
  columnMap: Partial<Record<ProgramColumnKey, number>>;
  rawHeaders: Partial<Record<ProgramColumnKey, string>>;
} {
  let bestIdx = 0;
  let bestMap: Partial<Record<ProgramColumnKey, number>> = {};
  let bestRaw: Partial<Record<ProgramColumnKey, string>> = {};
  let bestScore = -1;

  const limit = Math.min(rows.length, 30);
  for (let r = 0; r < limit; r++) {
    const row = rows[r] ?? [];
    const currentMap: Partial<Record<ProgramColumnKey, number>> = {};
    const currentRaw: Partial<Record<ProgramColumnKey, string>> = {};
    let score = 0;
    for (let c = 0; c < row.length; c++) {
      const key = normalizeHeaderKey(row[c]);
      const mapped = PROGRAM_COL_ALIASES[key] ?? inferProgramColumnFallback(key);
      if (mapped && currentMap[mapped] === undefined) {
        currentMap[mapped] = c;
        currentRaw[mapped] = cleanDisplayText(row[c]);
        score++;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestIdx = r;
      bestMap = currentMap;
      bestRaw = currentRaw;
    }
  }

  return { headerRowIndex: bestIdx, columnMap: bestMap, rawHeaders: bestRaw };
}

function detectNumericDurationUnit(
  rows: unknown[][],
  headerRowIndex: number,
  durHeader: string | undefined,
  colMap: Partial<Record<ProgramColumnKey, number>>
): 'minutes' | 'seconds' {
  const hdrNorm = normalizeHeaderKey(durHeader ?? '');
  if (hdrNorm.includes('min')) return 'minutes';
  if (hdrNorm.includes('sec')) return 'seconds';

  // Auto-calibrate against (EndTime - StartTime) on sample rows if available
  if (colMap.StartTime !== undefined && colMap.EndTime !== undefined && colMap.Duration !== undefined) {
    let secVotes = 0;
    let minVotes = 0;
    const sampleLimit = Math.min(rows.length, headerRowIndex + 60);
    for (let r = headerRowIndex + 1; r < sampleLimit; r++) {
      const row = rows[r] ?? [];
      const s = normalizeTimeValue(row[colMap.StartTime]);
      const e = normalizeTimeValue(row[colMap.EndTime]);
      const rawDur = row[colMap.Duration];
      if (!s.valid || !e.valid || s.secondsFromMidnight === null || e.secondsFromMidnight === null) continue;
      if (typeof rawDur !== 'number' && !/^\d+(?:\.\d+)?$/.test(String(rawDur ?? '').trim())) continue;
      const num = Number(rawDur);
      if (!Number.isFinite(num) || num <= 0) continue;
      const spanSec = e.secondsFromMidnight - s.secondsFromMidnight;
      if (spanSec <= 0) continue;
      const spanMin = spanSec / 60;
      if (Math.abs(num - spanSec) <= 3) secVotes++;
      if (Math.abs(num - spanMin) <= 0.2) minVotes++;
    }
    if (secVotes > minVotes) return 'seconds';
    if (minVotes > secVotes) return 'minutes';
  }

  // Program logs typically log durations in minutes when numeric without HMS
  return 'minutes';
}

export function parseProgramExcelBuffer(
  buffer: ArrayBuffer,
  filename: string,
  fileId: string,
  existingHashes: Set<string>
): ProgramParseResult {
  try {
    const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
    if (!wb.SheetNames || wb.SheetNames.length === 0) {
      return { valid: false, error: 'Workbook has no worksheets.', summary: null, records: [] };
    }

    let sheetName = wb.SheetNames[0];
    let rows: unknown[][] = [];
    for (const name of wb.SheetNames) {
      const sheetRows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name], {
        header: 1,
        defval: '',
      });
      if (sheetRows.length > 0) {
        sheetName = name;
        rows = sheetRows;
        break;
      }
    }

    if (rows.length === 0) {
      return {
        valid: false,
        error: `Program file "${filename}" is empty.`,
        summary: null,
        records: [],
      };
    }

    const { headerRowIndex, columnMap, rawHeaders } = locateProgramHeaders(rows);
    const missing: string[] = [];
    if (columnMap.Channel === undefined) missing.push('Channel Name');
    if (columnMap.Date === undefined) missing.push('Date');
    if (columnMap.ProgramName === undefined) missing.push('Program Name');
    const hasTiming =
      columnMap.Duration !== undefined ||
      (columnMap.StartTime !== undefined && columnMap.EndTime !== undefined);
    if (!hasTiming) missing.push('Duration or Start_Time + End_Time');

    if (missing.length > 0) {
      return {
        valid: false,
        error: `Missing required program columns in "${filename}": ${missing.join(', ')}`,
        summary: null,
        records: [],
      };
    }

    // Fallback: if Telecast Type (Live/Record) header wasn't matched by name, detect any unmapped column with Live/Record/Repeat values
    if (columnMap.Status === undefined) {
      const mappedCols = new Set(Object.values(columnMap).filter((v): v is number => v !== undefined));
      const maxCols = Math.max(
        (rows[headerRowIndex] ?? []).length,
        (rows[headerRowIndex + 1] ?? []).length
      );
      const sampleEnd = Math.min(rows.length, headerRowIndex + 50);
      let bestStatusCol: number | undefined;
      let bestScore = 0;

      for (let c = 0; c < maxCols; c++) {
        if (mappedCols.has(c)) continue;
        let nonEmpty = 0;
        let statusMatches = 0;
        for (let r = headerRowIndex + 1; r < sampleEnd; r++) {
          const val = cleanDisplayText((rows[r] ?? [])[c]).toLowerCase();
          if (!val) continue;
          nonEmpty++;
          if (
            val === 'live' ||
            val === 'record' ||
            val === 'recorded' ||
            val === 'rec' ||
            val === 'repeat' ||
            val.includes('live') ||
            val.includes('record')
          ) {
            statusMatches++;
          }
        }
        if (nonEmpty > 0 && statusMatches / nonEmpty >= 0.4 && statusMatches > bestScore) {
          bestScore = statusMatches;
          bestStatusCol = c;
        }
      }
      if (bestStatusCol !== undefined) {
        columnMap.Status = bestStatusCol;
      }
    }

    const numericUnit = detectNumericDurationUnit(rows, headerRowIndex, rawHeaders.Duration, columnMap);
    const records: ProgramRecord[] = [];
    const channelSet = new Set<string>();
    let minDate = '';
    let maxDate = '';

    for (let r = headerRowIndex + 1; r < rows.length; r++) {
      const row = rows[r] ?? [];
      const nonEmpty = row.some((c) => c !== null && c !== undefined && String(c).trim() !== '');
      if (!nonEmpty) continue;

      const excelRow = r + 1;
      const channelName = cleanDisplayText(row[columnMap.Channel!]);
      const dateParsed = normalizeDateValue(row[columnMap.Date!]);
      const programName = cleanDisplayText(row[columnMap.ProgramName!]);
      const programCategory =
        columnMap.Category !== undefined ? cleanDisplayText(row[columnMap.Category]) : '';
      const telecastStatus =
        columnMap.Status !== undefined ? cleanDisplayText(row[columnMap.Status]) : '';

      const startParsed =
        columnMap.StartTime !== undefined
          ? normalizeTimeValue(row[columnMap.StartTime])
          : { formatted: '', secondsFromMidnight: null, valid: false };
      const endParsed =
        columnMap.EndTime !== undefined
          ? normalizeTimeValue(row[columnMap.EndTime])
          : { formatted: '', secondsFromMidnight: null, valid: false };

      let durationSec: number | null = null;
      let durationMinutes: number | null = null;
      let durationRaw = '';
      let durationFormatted = '—';

      if (columnMap.Duration !== undefined) {
        const cell = row[columnMap.Duration];
        durationRaw = cleanDisplayText(cell);
        if (durationRaw !== '') {
          // If formatted as HH:MM:SS or MM:SS, normalizeDurationValue gives exact seconds
          const isPlainNum =
            typeof cell === 'number' || /^\d+(?:\.\d+)?$/.test(durationRaw);
          if (isPlainNum) {
            const numVal = Number(cell);
            if (Number.isFinite(numVal) && numVal >= 0) {
              if (numVal > 0 && numVal < 1 && typeof cell === 'number' && !Number.isInteger(cell)) {
                // Excel fractional day time unless numericUnit is minutes with small decimal
                if (
                  startParsed.valid &&
                  endParsed.valid &&
                  startParsed.secondsFromMidnight !== null &&
                  endParsed.secondsFromMidnight !== null
                ) {
                  const spanMin = (endParsed.secondsFromMidnight - startParsed.secondsFromMidnight) / 60;
                  if (Math.abs(numVal - spanMin) < 0.25) {
                    durationMinutes = numVal;
                    durationSec = Math.round(numVal * 60);
                  } else {
                    durationSec = Math.round(numVal * 86400);
                    durationMinutes = durationSec / 60;
                  }
                } else {
                  durationMinutes = numVal;
                  durationSec = Math.round(numVal * 60);
                }
              } else if (numericUnit === 'minutes') {
                durationMinutes = numVal;
                durationSec = Math.round(numVal * 60);
              } else {
                durationSec = Math.round(numVal);
                durationMinutes = durationSec / 60;
              }
            }
          } else {
            const parsedDur = normalizeDurationValue(cell);
            if (parsedDur.valid && parsedDur.seconds !== null) {
              durationSec = parsedDur.seconds;
              durationMinutes = parsedDur.seconds / 60;
            }
          }
        }
      }

      // Derive missing duration from StartTime & EndTime
      if (
        durationSec === null &&
        startParsed.valid &&
        endParsed.valid &&
        startParsed.secondsFromMidnight !== null &&
        endParsed.secondsFromMidnight !== null
      ) {
        const diff = endParsed.secondsFromMidnight - startParsed.secondsFromMidnight;
        if (diff >= 0) {
          durationSec = diff;
          durationMinutes = diff / 60;
        }
      }

      // Derive EndTime if StartTime & Duration exist
      let endTime = endParsed.formatted;
      let endSeconds = endParsed.secondsFromMidnight;
      if (
        (!endParsed.valid || endSeconds === null) &&
        startParsed.valid &&
        startParsed.secondsFromMidnight !== null &&
        durationSec !== null
      ) {
        endSeconds = Math.min(86399, startParsed.secondsFromMidnight + durationSec);
        endTime = formatSecondsToHms(endSeconds);
      }

      if (durationSec !== null) {
        durationFormatted = formatSecondsToHms(durationSec);
      }

      if (channelName) channelSet.add(channelName);
      if (dateParsed.valid && dateParsed.iso) {
        if (!minDate || dateParsed.iso < minDate) minDate = dateParsed.iso;
        if (!maxDate || dateParsed.iso > maxDate) maxDate = dateParsed.iso;
      }

      records.push({
        id: `${fileId}_p${excelRow}`,
        programDate: dateParsed.iso || dateParsed.raw,
        programDateRaw: dateParsed.raw,
        dateValid: dateParsed.valid,
        channelName,
        programName,
        programCategory,
        telecastStatus,
        startTime: startParsed.formatted,
        startSeconds: startParsed.secondsFromMidnight,
        endTime,
        endSeconds,
        durationSec,
        durationMinutes,
        durationFormatted,
        durationRaw,
        sourceFile: filename,
        sheetName,
        excelRow,
      });
    }

    const fileHash = computeBufferHash(buffer);
    const summary: ProgramFileSummary = {
      fileId,
      filename,
      fileHash,
      sheetName,
      recordCount: records.length,
      channelCount: channelSet.size,
      channels: Array.from(channelSet).sort((a, b) => a.localeCompare(b)),
      minDate,
      maxDate,
      isDuplicateFile: existingHashes.has(fileHash),
    };

    return { valid: true, summary, records };
  } catch (err) {
    return {
      valid: false,
      error: err instanceof Error ? err.message : `Failed to parse "${filename}".`,
      summary: null,
      records: [],
    };
  }
}

function matchesKeywordList(text: string, keywords: string[]): string | null {
  const norm = normalizeText(text);
  if (!norm) return null;
  for (const kw of keywords) {
    const k = normalizeText(kw);
    if (!k) continue;
    // Keep standalone "General" distinct from "Program-General"
    if (k === 'general') {
      if (norm === 'general') return kw;
      continue;
    }
    // Word-boundary or prefix match so "Drama" matches "Drama-Serial", "Drama Dubbing-Serial", etc., and "Movie" matches "Movie-Kids"
    const escaped = k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`(?:^|\\b)${escaped}(?:\\b|$)`, 'i');
    if (regex.test(norm)) {
      return kw;
    }
  }
  return null;
}

function normalizeLiveRecordStatus(status: string): 'live' | 'record' | 'other' {
  const s = normalizeText(status);
  if (!s) return 'other';
  if (s === 'live' || /\blive\b/.test(s)) return 'live';
  if (
    s === 'record' ||
    s === 'recorded' ||
    s === 'rec' ||
    s === 'repeat' ||
    /\brecord(?:ed)?\b/.test(s)
  ) {
    return 'record';
  }
  return 'other';
}

const MOVIE_CATEGORY_KEYWORDS = ['Movie', 'Cinema', 'Film'];
const NAME_TIME_TOLERANCE_SEC = 20 * 60; // ±20 minutes around stated slot time
const CLOCK_12H_RE =
  /\b(1[0-2]|0?[1-9])(?::([0-5]\d))?(?::[0-5]\d)?\s*(a\.?m\.?|p\.?m\.?)(?![a-z0-9])/i;

interface ExtractedTitleTime {
  matchedText: string;
  statedSeconds: number;
  ampm: 'AM' | 'PM';
  formatted12h: string;
}

function extractProgramTitleTime(programName: string): ExtractedTitleTime | null {
  const trimmed = cleanDisplayText(programName);
  if (!trimmed) return null;
  const outsideParens = trimmed.replace(/\([^)]*\)/g, ' ');
  const match = CLOCK_12H_RE.exec(outsideParens) ?? CLOCK_12H_RE.exec(trimmed);
  if (!match) return null;

  const hour = Number(match[1]);
  const min = match[2] ? Number(match[2]) : 0;
  const ampm = match[3].replace(/\./g, '').toUpperCase() as 'AM' | 'PM';
  let hour24 = hour % 12;
  if (ampm === 'PM') hour24 += 12;

  return {
    matchedText: match[0].trim(),
    statedSeconds: hour24 * 3600 + min * 60,
    ampm,
    formatted12h: `${String(hour).padStart(2, '0')}:${String(min).padStart(2, '0')} ${ampm}`,
  };
}

function extractMovieTitle(programName: string): string {
  const trimmed = cleanDisplayText(programName);
  if (!trimmed) return '';
  const parenMatches = Array.from(trimmed.matchAll(/\(([^()]+)\)/g));
  for (let i = parenMatches.length - 1; i >= 0; i--) {
    const inner = cleanDisplayText(parenMatches[i][1]);
    if (inner && !/^(a\.?m\.?|p\.?m\.?)$/i.test(inner)) {
      return inner;
    }
  }
  const stripped = cleanDisplayText(
    trimmed.replace(
      /^.*?\b(?:movie|cinema|film)\b(?:\s+at)?\s+\d{1,2}(?::\d{2})?(?::\d{2})?\s*(?:a\.?m\.?|p\.?m\.?)\b[\s\-:–]*/i,
      ''
    )
  );
  if (stripped && stripped !== trimmed) {
    return stripped;
  }
  const dashMatch = trimmed.match(/^.*?\b(?:movie|cinema|film)\b\s*[-:–]\s*(.+)$/i);
  if (dashMatch && cleanDisplayText(dashMatch[1])) {
    return cleanDisplayText(dashMatch[1]);
  }
  return '';
}

const MOVIE_AT_PREFIX_GLOBAL_RE = /\b(?:movie|cinema|film)\s+at\b/gi;
const LANG_MOVIE_PREFIX_GLOBAL_RE =
  /\b(?:bangla|hindi|english|urdu|tamil|indian)\s+(?:movie|cinema|film)\b/gi;
const CLOCK_12H_GLOBAL_RE =
  /\b(?:1[0-2]|0?[1-9])(?::[0-5]\d)?(?::[0-5]\d)?\s*(?:a\.?m\.?|p\.?m\.?)(?![a-z0-9])/gi;
const STANDARD_MOVIE_FORMAT_RE =
  /^(?:[\p{L}\p{N}.'’-]+\s+)*?(?:Movie|Cinema|Film)\s+At\s+(?:1[0-2]|0?[1-9]):[0-5]\d\s*(?:AM|PM)\s*\(([^()]+)\)$/iu;

function countParenIssues(text: string): {
  hasNested: boolean;
  unbalanced: boolean;
  groupCount: number;
} {
  let depth = 0;
  let hasNested = false;
  let unbalanced = false;
  let groupCount = 0;
  for (const ch of text) {
    if (ch === '(') {
      depth++;
      if (depth === 1) groupCount++;
      if (depth > 1) hasNested = true;
    } else if (ch === ')') {
      depth--;
      if (depth < 0) {
        unbalanced = true;
        depth = 0;
      }
    }
  }
  if (depth !== 0) unbalanced = true;
  return { hasNested, unbalanced, groupCount };
}

function validateMovieNameFormat(programName: string): string | null {
  const cleaned = cleanDisplayText(programName);
  if (!cleaned) return null;

  const parenInfo = countParenIssues(cleaned);
  if (parenInfo.hasNested || parenInfo.unbalanced) {
    return 'Contains nested or unbalanced parentheses (e.g., repeated wrapper inside parentheses).';
  }
  if (parenInfo.groupCount > 1) {
    return 'Contains multiple parenthesized sections; expected a single "(Movie Name)".';
  }

  const clockMatches = cleaned.match(CLOCK_12H_GLOBAL_RE) ?? [];
  const movieAtMatches = cleaned.match(MOVIE_AT_PREFIX_GLOBAL_RE) ?? [];
  const langMovieMatches = cleaned.match(LANG_MOVIE_PREFIX_GLOBAL_RE) ?? [];

  if (clockMatches.length > 1 || movieAtMatches.length > 1 || langMovieMatches.length > 1) {
    return 'Movie prefix or time appears more than once in the program name.';
  }

  const usesStructuredMoviePattern =
    parenInfo.groupCount > 0 ||
    clockMatches.length > 0 ||
    movieAtMatches.length > 0 ||
    langMovieMatches.length > 0;

  if (usesStructuredMoviePattern) {
    const match = STANDARD_MOVIE_FORMAT_RE.exec(cleaned);
    if (!match || !cleanDisplayText(match[1])) {
      return 'Must follow the format "Bangla Movie At HH:MM AM/PM(Movie Name)".';
    }
  }

  return null;
}

const WORD_TOKEN_RE = /[\p{L}\p{N}]+(?:['’][\p{L}\p{N}]+)*/gu;
const LOWERCASE_LETTER_RE = /^\p{Ll}/u;

function findLowercaseStartWords(programName: string): string[] {
  const cleaned = cleanDisplayText(programName);
  if (!cleaned) return [];
  const matches = cleaned.match(WORD_TOKEN_RE);
  if (!matches) return [];
  const bad: string[] = [];
  const seen = new Set<string>();
  for (const word of matches) {
    if (LOWERCASE_LETTER_RE.test(word) && !seen.has(word)) {
      seen.add(word);
      bad.push(word);
    }
  }
  return bad;
}

function formatSecondsTo12hSlot(secondsFromMidnight: number): string {
  const norm = ((Math.round(secondsFromMidnight) % 86400) + 86400) % 86400;
  const totalMinutes = Math.round(norm / 60) % 1440;
  const h24 = Math.floor(totalMinutes / 60);
  const m = totalMinutes % 60;
  const ampm = h24 >= 12 ? 'PM' : 'AM';
  const h12 = h24 % 12 === 0 ? 12 : h24 % 12;
  return `${String(h12).padStart(2, '0')}:${String(m).padStart(2, '0')} ${ampm}`;
}

function circularTimeDiffSec(a: number, b: number): number {
  const d = Math.abs(a - b);
  return Math.min(d, 86400 - d);
}

function validateStatedTimeAgainstStart(
  stated: ExtractedTitleTime,
  actualStartSec: number
): { valid: boolean; isAmPmMismatch: boolean } {
  const directDiff = circularTimeDiffSec(actualStartSec, stated.statedSeconds);
  if (directDiff <= NAME_TIME_TOLERANCE_SEC) {
    return { valid: true, isAmPmMismatch: false };
  }
  const flippedSeconds = (stated.statedSeconds + 43200) % 86400;
  const flippedDiff = circularTimeDiffSec(actualStartSec, flippedSeconds);
  return {
    valid: false,
    isAmPmMismatch: flippedDiff <= NAME_TIME_TOLERANCE_SEC,
  };
}

function isProgramNews(rec: ProgramRecord, config: ProgramQcConfig): boolean {
  if (rec.programCategory?.trim()) {
    return matchesKeywordList(rec.programCategory, config.alwaysLiveCategories) !== null;
  }
  return matchesKeywordList(rec.programName, config.alwaysLiveCategories) !== null;
}

function isProgramMovie(rec: ProgramRecord): boolean {
  if (rec.programCategory?.trim()) {
    return matchesKeywordList(rec.programCategory, MOVIE_CATEGORY_KEYWORDS) !== null;
  }
  return matchesKeywordList(rec.programName, MOVIE_CATEGORY_KEYWORDS) !== null;
}

function isProgramGeneral(rec: ProgramRecord): boolean {
  if (rec.programCategory?.trim()) {
    return normalizeText(rec.programCategory) === 'general';
  }
  return normalizeText(rec.programName) === 'general';
}

const AZAN_KEYWORD_RE = /\b(?:azan|azaan|adhan)|(?:azan|azaan|adhan)\b/i;

function isReligiousOrBlankCategory(category: string): boolean {
  const c = normalizeText(category);
  if (!c) return true;
  return c.includes('religi') || AZAN_KEYWORD_RE.test(c);
}

function isAzanProgram(rec: ProgramRecord): boolean {
  const nameNorm = normalizeText(rec.programName);
  const catNorm = normalizeText(rec.programCategory);
  if (AZAN_KEYWORD_RE.test(catNorm)) return true;
  if (AZAN_KEYWORD_RE.test(nameNorm) && isReligiousOrBlankCategory(rec.programCategory)) {
    return true;
  }
  return false;
}

const AZAN_PRAYER_SEQUENCE: Array<{
  order: 1 | 2 | 3 | 4 | 5;
  label: 'Fajr' | 'Zuhr' | 'Asar' | 'Magrib' | 'Isha';
  re: RegExp;
}> = [
  { order: 1, label: 'Fajr', re: /\b(?:fajr|fajar|fazr|fazar|fojor|fojr|fozor)\b/i },
  {
    order: 2,
    label: 'Zuhr',
    re: /\b(?:zuhr|zohr|zohar|zuhar|duhr|dhuhr|dhuhar|johor|johr|joher|juhar|zohor|jumma|jummah)\b/i,
  },
  { order: 3, label: 'Asar', re: /\b(?:asar|asr|ashr|ashor|asor|aasor)\b/i },
  {
    order: 4,
    label: 'Magrib',
    re: /\b(?:magrib|maghrib|magreb|maghreb|magreeb|maghreeb|mogrib)\b/i,
  },
  { order: 5, label: 'Isha', re: /\b(?:isha|eshaa|esha|ishaa|isaa|isha'a|esha'a)\b/i },
];

function detectAzanPrayer(programName: string): {
  order: 1 | 2 | 3 | 4 | 5;
  label: 'Fajr' | 'Zuhr' | 'Asar' | 'Magrib' | 'Isha';
} | null {
  const cleaned = normalizeText(programName).replace(/(?:azan|azaan|adhan)/gi, ' ');
  if (!cleaned) return null;
  for (const item of AZAN_PRAYER_SEQUENCE) {
    if (item.re.test(cleaned)) {
      return { order: item.order, label: item.label };
    }
  }
  return null;
}

export function runProgramQcEngine(
  programs: ProgramRecord[],
  config: ProgramQcConfig
): { findings: ProgramQcFinding[]; summary: ProgramQcSummary } {
  const findings: ProgramQcFinding[] = [];
  let seq = 1;

  const channelSet = new Set<string>();
  const categorySet = new Set<string>();
  const dayGroups = new Map<string, ProgramRecord[]>();

  for (const p of programs) {
    if (p.channelName) channelSet.add(p.channelName);
    if (p.programCategory) categorySet.add(p.programCategory);
    const key = `${p.channelName || 'Unknown'}||${p.programDate || 'Unknown'}`;
    let list = dayGroups.get(key);
    if (!list) {
      list = [];
      dayGroups.set(key, list);
    }
    list.push(p);
  }

  const channelDaySummaries: ProgramChannelDaySummary[] = [];
  let exceeding1440Count = 0;
  let overlapFindingsCount = 0;
  let liveRecordMismatchCount = 0;
  let zeroDurationCount = 0;
  let boundaryViolationCount = 0;
  let invalidTimeOrderCount = 0;
  let nameTimeMismatchCount = 0;
  let nameCapitalizationCount = 0;
  let movieNameFormatErrorCount = 0;
  let azanSequenceErrorCount = 0;
  let generalDuringMovieCount = 0;

  for (const group of dayGroups.values()) {
    const channelName = group[0].channelName || 'Unknown';
    const programDate = group[0].programDate || 'Unknown';

    let totalMinutes = 0;
    let dayOverlapCount = 0;
    let dayZeroCount = 0;
    let dayMismatchCount = 0;
    let dayInvalidTimeOrderCount = 0;
    let dayNameTimeMismatchCount = 0;
    let dayNameCapitalizationCount = 0;
    let dayMovieNameFormatErrorCount = 0;
    let dayAzanSequenceErrorCount = 0;
    let dayGeneralDuringMovieCount = 0;

    // 1. Check Zero Duration, Start < End Time Order, & Live/Record Category Rules per program
    for (const rec of group) {
      if (rec.durationMinutes !== null && Number.isFinite(rec.durationMinutes)) {
        totalMinutes += rec.durationMinutes;
      }

      if (
        rec.startSeconds !== null &&
        rec.endSeconds !== null &&
        rec.startSeconds >= rec.endSeconds
      ) {
        dayInvalidTimeOrderCount++;
        invalidTimeOrderCount++;
        const timeWindow = `${rec.startTime || '—'}–${rec.endTime || '—'}`;
        findings.push({
          id: `pf_${seq++}`,
          channelName,
          programDate,
          timeWindow,
          programName: rec.programName || '(Unnamed Program)',
          programCategory: rec.programCategory || '—',
          telecastStatus: rec.telecastStatus || '—',
          durationMinutes: rec.durationMinutes,
          durationFormatted: rec.durationFormatted,
          issueCategory: 'Invalid Program Time Order',
          severity: 'critical',
          reviewStatus: 'Pending',
          message:
            rec.startSeconds > rec.endSeconds
              ? `Start Time (${rec.startTime}) is after End Time (${rec.endTime}) for "${rec.programName || '(Unnamed)'}". Every program's start time must be strictly before its end time.`
              : `Start Time (${rec.startTime}) equals End Time (${rec.endTime}) for "${rec.programName || '(Unnamed)'}". Start time must be strictly before end time.`,
          sourceFile: rec.sourceFile,
          sheetName: rec.sheetName,
          excelRow: rec.excelRow,
          relatedProgramIds: [rec.id],
        });
      }

      // Zero duration check (0 duration or missing duration / start === end)
      const isZero =
        rec.durationSec === 0 ||
        rec.durationMinutes === 0 ||
        rec.durationSec === null ||
        (rec.startSeconds !== null &&
          rec.endSeconds !== null &&
          rec.startSeconds === rec.endSeconds);

      if (isZero) {
        dayZeroCount++;
        zeroDurationCount++;
        const timeWindow =
          rec.startTime && rec.endTime
            ? `${rec.startTime}–${rec.endTime}`
            : rec.startTime || '—';
        findings.push({
          id: `pf_${seq++}`,
          channelName,
          programDate,
          timeWindow,
          programName: rec.programName || '(Unnamed Program)',
          programCategory: rec.programCategory || '—',
          telecastStatus: rec.telecastStatus || '—',
          durationMinutes: rec.durationMinutes ?? 0,
          durationFormatted: rec.durationFormatted,
          issueCategory: 'Zero Duration Program',
          severity: 'warning',
          reviewStatus: 'Pending',
          message: `Program "${rec.programName || '(Unnamed)'}" has 0 duration logged (${timeWindow}).`,
          sourceFile: rec.sourceFile,
          sheetName: rec.sheetName,
          excelRow: rec.excelRow,
          relatedProgramIds: [rec.id],
        });
      }

      // Live / Record category compliance (evaluate Program Type first; fall back to Program Name only if Program Type is blank)
      const statusNorm = normalizeLiveRecordStatus(rec.telecastStatus);
      if (statusNorm !== 'other') {
        const hasCategory = Boolean(rec.programCategory && rec.programCategory.trim());
        const recordMatch = hasCategory
          ? matchesKeywordList(rec.programCategory, config.alwaysRecordCategories)
          : matchesKeywordList(rec.programName, config.alwaysRecordCategories);
        const liveMatch = hasCategory
          ? matchesKeywordList(rec.programCategory, config.alwaysLiveCategories)
          : matchesKeywordList(rec.programName, config.alwaysLiveCategories);
        const azanRecordMatch = !recordMatch && isAzanProgram(rec) ? 'Azan (Religious)' : null;
        const effectiveRecordMatch = recordMatch ?? azanRecordMatch;

        const timeWindow =
          rec.startTime && rec.endTime
            ? `${rec.startTime}–${rec.endTime}`
            : rec.startTime || '—';

        if (effectiveRecordMatch && statusNorm === 'live') {
          dayMismatchCount++;
          liveRecordMismatchCount++;
          findings.push({
            id: `pf_${seq++}`,
            channelName,
            programDate,
            timeWindow,
            programName: rec.programName || '(Unnamed Program)',
            programCategory: rec.programCategory || effectiveRecordMatch,
            telecastStatus: rec.telecastStatus,
            durationMinutes: rec.durationMinutes,
            durationFormatted: rec.durationFormatted,
            issueCategory: 'Live/Record Category Mismatch',
            severity: 'warning',
            reviewStatus: 'Pending',
            message: azanRecordMatch
              ? `"${rec.programName}" (${rec.programCategory || 'Religious'}) is logged as ${rec.telecastStatus} — Azan in religious programs must always be Record.`
              : `"${rec.programName}" (${rec.programCategory || effectiveRecordMatch}) is logged as ${rec.telecastStatus} — this category should always be Record.`,
            sourceFile: rec.sourceFile,
            sheetName: rec.sheetName,
            excelRow: rec.excelRow,
            relatedProgramIds: [rec.id],
          });
        } else if (liveMatch && statusNorm === 'record') {
          dayMismatchCount++;
          liveRecordMismatchCount++;
          findings.push({
            id: `pf_${seq++}`,
            channelName,
            programDate,
            timeWindow,
            programName: rec.programName || '(Unnamed Program)',
            programCategory: rec.programCategory || liveMatch,
            telecastStatus: rec.telecastStatus,
            durationMinutes: rec.durationMinutes,
            durationFormatted: rec.durationFormatted,
            issueCategory: 'Live/Record Category Mismatch',
            severity: 'warning',
            reviewStatus: 'Pending',
            message: `"${rec.programName}" (${rec.programCategory || liveMatch}) is logged as ${rec.telecastStatus} — this category should always be Live.`,
            sourceFile: rec.sourceFile,
            sheetName: rec.sheetName,
            excelRow: rec.excelRow,
            relatedProgramIds: [rec.id],
          });
        }
      }
      // News title clock-time / AM-PM validation (specific names without time are valid)
      if (isProgramNews(rec, config) && rec.startSeconds !== null) {
        const titleTime = extractProgramTitleTime(rec.programName);
        if (titleTime) {
          const check = validateStatedTimeAgainstStart(titleTime, rec.startSeconds);
          if (!check.valid) {
            dayNameTimeMismatchCount++;
            nameTimeMismatchCount++;
            const actualAmPm = rec.startSeconds >= 43200 ? 'PM' : 'AM';
            const expectedAmPm = titleTime.ampm === 'AM' ? 'PM' : 'AM';
            const timeWindow =
              rec.startTime && rec.endTime
                ? `${rec.startTime}–${rec.endTime}`
                : rec.startTime || '—';
            findings.push({
              id: `pf_${seq++}`,
              channelName,
              programDate,
              timeWindow,
              programName: rec.programName || '(Unnamed Program)',
              programCategory: rec.programCategory || 'News',
              telecastStatus: rec.telecastStatus || '—',
              durationMinutes: rec.durationMinutes,
              durationFormatted: rec.durationFormatted,
              issueCategory: 'Program Name Time Mismatch',
              severity: 'warning',
              reviewStatus: 'Pending',
              message: check.isAmPmMismatch
                ? `News "${rec.programName}" starts at ${rec.startTime} (${actualAmPm}) — program name states "${titleTime.matchedText}", expected "${expectedAmPm}" instead of "${titleTime.ampm}".`
                : `News "${rec.programName}" starts at ${rec.startTime} (${formatSecondsTo12hSlot(rec.startSeconds)}), which does not match "${titleTime.matchedText}" in the program name.`,
              sourceFile: rec.sourceFile,
              sheetName: rec.sheetName,
              excelRow: rec.excelRow,
              relatedProgramIds: [rec.id],
            });
          }
        }
      }
      // Movie format & word capitalization checks
      if (isProgramMovie(rec) && rec.programName && rec.programName.trim()) {
        const formatError = validateMovieNameFormat(rec.programName);
        if (formatError) {
          dayMovieNameFormatErrorCount++;
          movieNameFormatErrorCount++;
          const timeWindow =
            rec.startTime && rec.endTime
              ? `${rec.startTime}–${rec.endTime}`
              : rec.startTime || '—';
          findings.push({
            id: `pf_${seq++}`,
            channelName,
            programDate,
            timeWindow,
            programName: rec.programName,
            programCategory: rec.programCategory || 'Movie',
            telecastStatus: rec.telecastStatus || '—',
            durationMinutes: rec.durationMinutes,
            durationFormatted: rec.durationFormatted,
            issueCategory: 'Movie Name Format Error',
            severity: 'warning',
            reviewStatus: 'Pending',
            message: `Invalid movie name format "${rec.programName}": ${formatError} Expected format: "Bangla Movie At 02:30 AM(Movie Name)".`,
            sourceFile: rec.sourceFile,
            sheetName: rec.sheetName,
            excelRow: rec.excelRow,
            relatedProgramIds: [rec.id],
          });
        }

        const lowercaseWords = findLowercaseStartWords(rec.programName);
        if (lowercaseWords.length > 0) {
          dayNameCapitalizationCount++;
          nameCapitalizationCount++;
          const timeWindow =
            rec.startTime && rec.endTime
              ? `${rec.startTime}–${rec.endTime}`
              : rec.startTime || '—';
          findings.push({
            id: `pf_${seq++}`,
            channelName,
            programDate,
            timeWindow,
            programName: rec.programName,
            programCategory: rec.programCategory || 'Movie',
            telecastStatus: rec.telecastStatus || '—',
            durationMinutes: rec.durationMinutes,
            durationFormatted: rec.durationFormatted,
            issueCategory: 'Program Name Capitalization',
            severity: 'warning',
            reviewStatus: 'Pending',
            message: `Movie name "${rec.programName}" has word(s) not starting with a capital letter: ${lowercaseWords.map((w) => `"${w}"`).join(', ')}. Every word's first letter in a movie name must be capital.`,
            sourceFile: rec.sourceFile,
            sheetName: rec.sheetName,
            excelRow: rec.excelRow,
            relatedProgramIds: [rec.id],
          });
        }
      }
    }

    // 1b. Movie AM/PM + First-Start-Time & Exact Movie Name Continuity + No General Program During Movie
    const namedMovieGroups = new Map<string, { displayTitle: string; segments: ProgramRecord[] }>();
    const unnamedMovies: ProgramRecord[] = [];
    const movieSpans: Array<{
      displayTitle: string;
      spanStart: number;
      spanEnd: number;
      segments: ProgramRecord[];
    }> = [];

    for (const rec of group) {
      if (!isProgramMovie(rec)) continue;
      const title = extractMovieTitle(rec.programName);
      const normTitle = normalizeText(title);
      if (normTitle) {
        let entry = namedMovieGroups.get(normTitle);
        if (!entry) {
          entry = { displayTitle: title, segments: [] };
          namedMovieGroups.set(normTitle, entry);
        }
        entry.segments.push(rec);
      } else {
        unnamedMovies.push(rec);
      }
    }

    for (const rec of unnamedMovies) {
      const normFullName = normalizeText(rec.programName);
      const matchedGroup = normFullName ? namedMovieGroups.get(normFullName) : undefined;
      if (matchedGroup) {
        matchedGroup.segments.push(rec);
        continue;
      }

      // Unnamed movie: still validate clock time in name if present & track its own span
      if (rec.startSeconds !== null) {
        const titleTime = extractProgramTitleTime(rec.programName);
        const isOvernightCarryover =
          rec.startSeconds <= 120 &&
          titleTime !== null &&
          titleTime.statedSeconds >= 18 * 3600;
        if (titleTime && !isOvernightCarryover) {
          const check = validateStatedTimeAgainstStart(titleTime, rec.startSeconds);
          if (!check.valid) {
            dayNameTimeMismatchCount++;
            nameTimeMismatchCount++;
            const actualAmPm = rec.startSeconds >= 43200 ? 'PM' : 'AM';
            const expectedAmPm = titleTime.ampm === 'AM' ? 'PM' : 'AM';
            findings.push({
              id: `pf_${seq++}`,
              channelName,
              programDate,
              timeWindow:
                rec.startTime && rec.endTime
                  ? `${rec.startTime}–${rec.endTime}`
                  : rec.startTime || '—',
              programName: rec.programName || '(Unnamed Movie)',
              programCategory: rec.programCategory || 'Movie',
              telecastStatus: rec.telecastStatus || '—',
              durationMinutes: rec.durationMinutes,
              durationFormatted: rec.durationFormatted,
              issueCategory: 'Program Name Time Mismatch',
              severity: 'warning',
              reviewStatus: 'Pending',
              message: check.isAmPmMismatch
                ? `Movie "${rec.programName}" starts at ${rec.startTime} (${actualAmPm}) — program name states "${titleTime.matchedText}", expected "${expectedAmPm}" instead of "${titleTime.ampm}".`
                : `Movie "${rec.programName}" starts at ${rec.startTime} (${formatSecondsTo12hSlot(rec.startSeconds)}), which does not match "${titleTime.matchedText}" in the program name.`,
              sourceFile: rec.sourceFile,
              sheetName: rec.sheetName,
              excelRow: rec.excelRow,
              relatedProgramIds: [rec.id],
            });
          }
        }
      }
      if (
        rec.startSeconds !== null &&
        rec.endSeconds !== null &&
        rec.endSeconds > rec.startSeconds
      ) {
        movieSpans.push({
          displayTitle: rec.programName || 'Movie',
          spanStart: rec.startSeconds,
          spanEnd: rec.endSeconds,
          segments: [rec],
        });
      }
    }

    for (const { displayTitle, segments } of namedMovieGroups.values()) {
      segments.sort((a, b) => {
        const sa = a.startSeconds ?? Number.MAX_SAFE_INTEGER;
        const sb = b.startSeconds ?? Number.MAX_SAFE_INTEGER;
        return sa !== sb ? sa - sb : a.excelRow - b.excelRow;
      });

      const firstSeg = segments[0];
      const firstTitleTime = extractProgramTitleTime(firstSeg.programName);
      const isOvernightCarryover =
        firstSeg.startSeconds !== null &&
        firstSeg.startSeconds <= 120 &&
        firstTitleTime !== null &&
        firstTitleTime.statedSeconds >= 18 * 3600;

      let firstTitleValid = true;
      if (firstSeg.startSeconds !== null && firstTitleTime && !isOvernightCarryover) {
        const check = validateStatedTimeAgainstStart(firstTitleTime, firstSeg.startSeconds);
        if (!check.valid) {
          firstTitleValid = false;
          dayNameTimeMismatchCount++;
          nameTimeMismatchCount++;
          const actualAmPm = firstSeg.startSeconds >= 43200 ? 'PM' : 'AM';
          const expectedAmPm = firstTitleTime.ampm === 'AM' ? 'PM' : 'AM';
          findings.push({
            id: `pf_${seq++}`,
            channelName,
            programDate,
            timeWindow:
              firstSeg.startTime && firstSeg.endTime
                ? `${firstSeg.startTime}–${firstSeg.endTime}`
                : firstSeg.startTime || '—',
            programName: firstSeg.programName,
            programCategory: firstSeg.programCategory || 'Movie',
            telecastStatus: firstSeg.telecastStatus || '—',
            durationMinutes: firstSeg.durationMinutes,
            durationFormatted: firstSeg.durationFormatted,
            issueCategory: 'Program Name Time Mismatch',
            severity: 'warning',
            reviewStatus: 'Pending',
            message: check.isAmPmMismatch
              ? `Movie "${firstSeg.programName}" starts at ${firstSeg.startTime} (${actualAmPm}) — program name states "${firstTitleTime.matchedText}", expected "${expectedAmPm}" instead of "${firstTitleTime.ampm}".`
              : `Movie "${firstSeg.programName}" starts at ${firstSeg.startTime} (${formatSecondsTo12hSlot(firstSeg.startSeconds)}), which does not match "${firstTitleTime.matchedText}" in the program name.`,
            sourceFile: firstSeg.sourceFile,
            sheetName: firstSeg.sheetName,
            excelRow: firstSeg.excelRow,
            relatedProgramIds: [firstSeg.id],
          });
        }
      }

      // Subsequent segments of the same movie must retain the exact first movie name and first start time until the movie ends
      const firstCleanName = cleanDisplayText(firstSeg.programName);
      for (let i = 1; i < segments.length; i++) {
        const seg = segments[i];
        const segCleanName = cleanDisplayText(seg.programName);
        const segTitleTime = extractProgramTitleTime(seg.programName);

        let timeMismatch = false;
        let isAmPmOnly = false;
        if (segTitleTime) {
          if (firstTitleTime && firstTitleValid) {
            if (segTitleTime.statedSeconds !== firstTitleTime.statedSeconds) {
              timeMismatch = true;
              isAmPmOnly =
                (segTitleTime.statedSeconds + 43200) % 86400 === firstTitleTime.statedSeconds;
            }
          } else if (firstSeg.startSeconds !== null) {
            const check = validateStatedTimeAgainstStart(segTitleTime, firstSeg.startSeconds);
            if (!check.valid) {
              timeMismatch = true;
              isAmPmOnly = check.isAmPmMismatch;
            }
          }
        }

        const nameChanged = segCleanName !== firstCleanName;

        if (timeMismatch && segTitleTime) {
          dayNameTimeMismatchCount++;
          nameTimeMismatchCount++;
          const expectedLabel =
            firstTitleTime && firstTitleValid
              ? firstTitleTime.formatted12h
              : firstSeg.startSeconds !== null
                ? formatSecondsTo12hSlot(firstSeg.startSeconds)
                : 'the first start time';
          findings.push({
            id: `pf_${seq++}`,
            channelName,
            programDate,
            timeWindow:
              seg.startTime && seg.endTime
                ? `${seg.startTime}–${seg.endTime}`
                : seg.startTime || '—',
            programName: seg.programName,
            programCategory: seg.programCategory || 'Movie',
            telecastStatus: seg.telecastStatus || '—',
            durationMinutes: seg.durationMinutes,
            durationFormatted: seg.durationFormatted,
            issueCategory: 'Program Name Time Mismatch',
            severity: 'warning',
            reviewStatus: 'Pending',
            message: isAmPmOnly
              ? `Movie continuation "${seg.programName}" has wrong AM/PM ("${segTitleTime.matchedText}"). "${displayTitle}" first started at ${firstSeg.startTime} (${expectedLabel}), so the movie name must remain "${firstCleanName}" until the end.`
              : `Movie continuation "${seg.programName}" (resuming at ${seg.startTime}) changed its title time to "${segTitleTime.matchedText}". Because "${displayTitle}" first started at ${firstSeg.startTime}, all continuations must preserve "${firstCleanName}" (${expectedLabel}) until the end.`,
            sourceFile: seg.sourceFile,
            sheetName: seg.sheetName,
            excelRow: seg.excelRow,
            relatedProgramIds: [seg.id],
          });
        } else if (nameChanged) {
          dayNameTimeMismatchCount++;
          nameTimeMismatchCount++;
          findings.push({
            id: `pf_${seq++}`,
            channelName,
            programDate,
            timeWindow:
              seg.startTime && seg.endTime
                ? `${seg.startTime}–${seg.endTime}`
                : seg.startTime || '—',
            programName: seg.programName,
            programCategory: seg.programCategory || 'Movie',
            telecastStatus: seg.telecastStatus || '—',
            durationMinutes: seg.durationMinutes,
            durationFormatted: seg.durationFormatted,
            issueCategory: 'Program Name Time Mismatch',
            severity: 'warning',
            reviewStatus: 'Pending',
            message: `Movie continuation "${seg.programName}" (at ${seg.startTime || '—'}) does not match the initial movie name "${firstCleanName}". The exact same movie name and first start time must be preserved until the movie ends.`,
            sourceFile: seg.sourceFile,
            sheetName: seg.sheetName,
            excelRow: seg.excelRow,
            relatedProgramIds: [seg.id],
          });
        }
      }

      const validTimed = segments.filter(
        (s) => s.startSeconds !== null && s.endSeconds !== null && s.endSeconds > s.startSeconds
      );
      if (validTimed.length > 0) {
        movieSpans.push({
          displayTitle,
          spanStart: Math.min(...validTimed.map((s) => s.startSeconds!)),
          spanEnd: Math.max(...validTimed.map((s) => s.endSeconds!)),
          segments: validTimed,
        });
      }
    }

    // Check General programs occurring before an active movie has ended
    for (const rec of group) {
      if (!isProgramGeneral(rec)) continue;
      if (
        rec.startSeconds === null ||
        rec.endSeconds === null ||
        rec.endSeconds <= rec.startSeconds
      ) {
        continue;
      }
      const blockingMovie = movieSpans.find(
        (span) => rec.startSeconds! < span.spanEnd && rec.endSeconds! > span.spanStart
      );
      if (blockingMovie) {
        dayGeneralDuringMovieCount++;
        generalDuringMovieCount++;
        findings.push({
          id: `pf_${seq++}`,
          channelName,
          programDate,
          timeWindow: `${rec.startTime}–${rec.endTime}`,
          programName: rec.programName || 'General',
          programCategory: rec.programCategory || 'General',
          telecastStatus: rec.telecastStatus || '—',
          durationMinutes: rec.durationMinutes,
          durationFormatted: rec.durationFormatted,
          issueCategory: 'General Program During Movie',
          severity: 'warning',
          reviewStatus: 'Pending',
          message: `General program "${rec.programName || 'General'}" (${rec.startTime}–${rec.endTime}) appears before movie "${blockingMovie.displayTitle}" (${formatSecondsToHms(blockingMovie.spanStart)}–${formatSecondsToHms(blockingMovie.spanEnd)}) has ended. No General type program is allowed until the movie ends.`,
          sourceFile: rec.sourceFile,
          sheetName: rec.sheetName,
          excelRow: rec.excelRow,
          relatedProgramIds: [rec.id],
        });
      }
    }

    // 1c. Azan sequential order check (Fajr -> Zuhr -> Asar -> Magrib -> Isha)
    const azanPrograms = group
      .filter((rec) => isAzanProgram(rec))
      .map((rec) => ({ rec, prayer: detectAzanPrayer(rec.programName) }))
      .filter(
        (item): item is {
          rec: ProgramRecord;
          prayer: { order: 1 | 2 | 3 | 4 | 5; label: 'Fajr' | 'Zuhr' | 'Asar' | 'Magrib' | 'Isha' };
        } => item.prayer !== null
      )
      .sort((a, b) => {
        const sa = a.rec.startSeconds ?? Number.MAX_SAFE_INTEGER;
        const sb = b.rec.startSeconds ?? Number.MAX_SAFE_INTEGER;
        return sa !== sb ? sa - sb : a.rec.excelRow - b.rec.excelRow;
      });

    let maxAzanOrder = 0;
    let maxAzanEntry: {
      rec: ProgramRecord;
      prayer: { order: 1 | 2 | 3 | 4 | 5; label: 'Fajr' | 'Zuhr' | 'Asar' | 'Magrib' | 'Isha' };
    } | null = null;

    for (const item of azanPrograms) {
      if (maxAzanEntry && item.prayer.order <= maxAzanOrder) {
        dayAzanSequenceErrorCount++;
        azanSequenceErrorCount++;
        const isDuplicate = item.prayer.order === maxAzanOrder;
        const timeWindow =
          item.rec.startTime && item.rec.endTime
            ? `${item.rec.startTime}–${item.rec.endTime}`
            : item.rec.startTime || '—';
        findings.push({
          id: `pf_${seq++}`,
          channelName,
          programDate,
          timeWindow,
          programName: item.rec.programName,
          programCategory: item.rec.programCategory || 'Program-Religions',
          telecastStatus: item.rec.telecastStatus || '—',
          durationMinutes: item.rec.durationMinutes,
          durationFormatted: item.rec.durationFormatted,
          issueCategory: 'Azan Sequence Error',
          severity: 'warning',
          reviewStatus: 'Pending',
          message: isDuplicate
            ? `Azan sequence violation: "${item.rec.programName}" (${item.prayer.label}) repeated at ${item.rec.startTime || '—'} after "${maxAzanEntry.rec.programName}" (${maxAzanEntry.prayer.label} at ${maxAzanEntry.rec.startTime || '—'}). Azans must premiere once in order: Fajr → Zuhr → Asar → Magrib → Isha.`
            : `Azan sequence violation: "${item.rec.programName}" (${item.prayer.label}) aired at ${item.rec.startTime || '—'} after "${maxAzanEntry.rec.programName}" (${maxAzanEntry.prayer.label} at ${maxAzanEntry.rec.startTime || '—'}). Azans must premiere sequentially: Fajr → Zuhr → Asar → Magrib → Isha.`,
          sourceFile: item.rec.sourceFile,
          sheetName: item.rec.sheetName,
          excelRow: item.rec.excelRow,
          relatedProgramIds: [maxAzanEntry.rec.id, item.rec.id],
        });
      }
      if (item.prayer.order > maxAzanOrder) {
        maxAzanOrder = item.prayer.order;
        maxAzanEntry = item;
      }
    }

    // 2. Overlapping programs within same (Channel, Date)
    const timed = group
      .filter(
        (p) =>
          p.startSeconds !== null &&
          p.endSeconds !== null &&
          p.endSeconds > p.startSeconds
      )
      .sort((a, b) => a.startSeconds! - b.startSeconds! || a.endSeconds! - b.endSeconds!);

    const conflictMap = new Map<string, ProgramRecord[]>();
    for (let i = 0; i < timed.length; i++) {
      const a = timed[i];
      for (let j = i + 1; j < timed.length; j++) {
        const b = timed[j];
        if (b.startSeconds! >= a.endSeconds! - config.overlapToleranceSec) {
          break; // Sorted by startSeconds, no further overlaps with a
        }
        // Overlap confirmed between a and b
        const listA = conflictMap.get(a.id) ?? [];
        listA.push(b);
        conflictMap.set(a.id, listA);

        const listB = conflictMap.get(b.id) ?? [];
        listB.push(a);
        conflictMap.set(b.id, listB);
      }
    }

    for (const rec of timed) {
      const peers = conflictMap.get(rec.id);
      if (!peers || peers.length === 0) continue;
      dayOverlapCount++;
      overlapFindingsCount++;
      const peerDesc = peers
        .map((p) => `"${p.programName}" (${p.startTime}–${p.endTime})`)
        .join(', ');
      findings.push({
        id: `pf_${seq++}`,
        channelName,
        programDate,
        timeWindow: `${rec.startTime}–${rec.endTime}`,
        programName: rec.programName || '(Unnamed Program)',
        programCategory: rec.programCategory || '—',
        telecastStatus: rec.telecastStatus || '—',
        durationMinutes: rec.durationMinutes,
        durationFormatted: rec.durationFormatted,
        issueCategory: 'Program Overlap',
        severity: 'critical',
        reviewStatus: 'Pending',
        message: `Overlaps another program on the same channel: "${rec.programName}" (conflicts with ${peerDesc}).`,
        sourceFile: rec.sourceFile,
        sheetName: rec.sheetName,
        excelRow: rec.excelRow,
        relatedProgramIds: [rec.id, ...peers.map((p) => p.id)],
      });
    }

    // 3. Daily Total Program Duration > 1440 min check
    const roundedTotalMin = Math.round(totalMinutes * 10) / 10;
    const exceeds = roundedTotalMin > config.dailyMaxMinutes;
    const excessMin = Math.max(0, Math.round((roundedTotalMin - config.dailyMaxMinutes) * 10) / 10);

    if (exceeds) {
      exceeding1440Count++;
      findings.push({
        id: `pf_${seq++}`,
        channelName,
        programDate,
        timeWindow: 'Full Day',
        programName: `${group.length} logged programs`,
        programCategory: 'Daily Total',
        telecastStatus: '—',
        durationMinutes: roundedTotalMin,
        durationFormatted: formatSecondsToHms(Math.round(totalMinutes * 60)),
        issueCategory: 'Exceeds 1440 Min Daily Limit',
        severity: 'critical',
        reviewStatus: 'Pending',
        message: `Total logged program duration for this day is ${roundedTotalMin.toFixed(1)} min, exceeding ${config.dailyMaxMinutes} min.`,
        sourceFile: group[0].sourceFile,
        sheetName: group[0].sheetName,
        excelRow: group[0].excelRow,
        relatedProgramIds: group.map((g) => g.id),
      });
    }

    // 4. Strict Channel Start (00:00:01) & End (23:59:59) Boundary Check
    let firstRec: ProgramRecord | null = null;
    for (const rec of group) {
      if (rec.startSeconds === null) continue;
      if (
        !firstRec ||
        rec.startSeconds < firstRec.startSeconds! ||
        (rec.startSeconds === firstRec.startSeconds! && rec.excelRow < firstRec.excelRow)
      ) {
        firstRec = rec;
      }
    }

    let lastRec: ProgramRecord | null = null;
    for (const rec of group) {
      if (rec.endSeconds === null) continue;
      if (
        !lastRec ||
        rec.endSeconds > lastRec.endSeconds! ||
        (rec.endSeconds === lastRec.endSeconds! && rec.excelRow > lastRec.excelRow)
      ) {
        lastRec = rec;
      }
    }

    const firstStartSeconds = firstRec?.startSeconds ?? null;
    const firstStartTime = firstRec?.startTime || '—';
    const lastEndSeconds = lastRec?.endSeconds ?? null;
    const lastEndTime = lastRec?.endTime || '—';

    const startsOk = firstStartSeconds === 1; // strictly 00:00:01
    const endsOk = lastEndSeconds === 86399; // strictly 23:59:59
    const boundaryViolation = !startsOk || !endsOk;

    let boundaryDetails = 'Valid (00:00:01 – 23:59:59)';
    if (boundaryViolation) {
      boundaryViolationCount++;
      const reasons: string[] = [];
      const violatingIds: string[] = [];
      if (!startsOk) {
        reasons.push(`first program starts at ${firstStartTime} (required: 00:00:01)`);
        if (firstRec) violatingIds.push(firstRec.id);
      }
      if (!endsOk) {
        reasons.push(`last program ends at ${lastEndTime} (required: 23:59:59)`);
        if (lastRec && !violatingIds.includes(lastRec.id)) violatingIds.push(lastRec.id);
      }
      boundaryDetails = reasons.join('; ');
      const anchor = (!startsOk ? firstRec : lastRec) ?? group[0];
      const progLabel =
        !startsOk && !endsOk && firstRec && lastRec && firstRec.id !== lastRec.id
          ? `${firstRec.programName} → ${lastRec.programName}`
          : anchor.programName || `${channelName} Schedule`;

      findings.push({
        id: `pf_${seq++}`,
        channelName,
        programDate,
        timeWindow: `${firstStartTime}–${lastEndTime}`,
        programName: progLabel,
        programCategory: anchor.programCategory || 'Schedule Boundary',
        telecastStatus: anchor.telecastStatus || '—',
        durationMinutes: roundedTotalMin,
        durationFormatted: formatSecondsToHms(Math.round(totalMinutes * 60)),
        issueCategory: 'Start/End Boundary Violation',
        severity: 'critical',
        reviewStatus: 'Pending',
        message: `Strict daily boundary violation for ${channelName} on ${programDate}: ${boundaryDetails}.`,
        sourceFile: anchor.sourceFile,
        sheetName: anchor.sheetName,
        excelRow: anchor.excelRow,
        relatedProgramIds: violatingIds.length > 0 ? violatingIds : [anchor.id],
      });
    }

    channelDaySummaries.push({
      channelName,
      programDate,
      programCount: group.length,
      totalMinutes: roundedTotalMin,
      exceeds1440: exceeds,
      excessMinutes: excessMin,
      overlapCount: dayOverlapCount,
      zeroDurationCount: dayZeroCount,
      categoryMismatchCount: dayMismatchCount,
      firstStartTime,
      firstStartSeconds,
      lastEndTime,
      lastEndSeconds,
      boundaryViolation,
      boundaryDetails,
      invalidTimeOrderCount: dayInvalidTimeOrderCount,
      nameTimeMismatchCount: dayNameTimeMismatchCount,
      nameCapitalizationCount: dayNameCapitalizationCount,
      movieNameFormatErrorCount: dayMovieNameFormatErrorCount,
      azanSequenceErrorCount: dayAzanSequenceErrorCount,
      generalDuringMovieCount: dayGeneralDuringMovieCount,
    });
  }

  channelDaySummaries.sort((a, b) =>
    a.programDate === b.programDate
      ? a.channelName.localeCompare(b.channelName)
      : a.programDate.localeCompare(b.programDate)
  );

  // Sort findings with Critical first, then Date, Channel, Time Window
  const sevRank: Record<QcSeverity, number> = { critical: 3, warning: 2, info: 1 };
  findings.sort(
    (a, b) =>
      sevRank[b.severity] - sevRank[a.severity] ||
      a.programDate.localeCompare(b.programDate) ||
      a.channelName.localeCompare(b.channelName) ||
      a.timeWindow.localeCompare(b.timeWindow)
  );

  return {
    findings,
    summary: {
      totalPrograms: programs.length,
      channelDayCount: channelDaySummaries.length,
      exceeding1440Count,
      overlapFindingsCount,
      liveRecordMismatchCount,
      zeroDurationCount,
      boundaryViolationCount,
      invalidTimeOrderCount,
      nameTimeMismatchCount,
      nameCapitalizationCount,
      movieNameFormatErrorCount,
      azanSequenceErrorCount,
      generalDuringMovieCount,
      totalFindings: findings.length,
      channelDaySummaries,
      availableChannels: Array.from(channelSet).sort((a, b) => a.localeCompare(b)),
      availableCategories: Array.from(categorySet).sort((a, b) => a.localeCompare(b)),
    },
  };
}

export function filterProgramFindings(
  findings: ProgramQcFinding[],
  filters: ProgramQcFilters
): ProgramQcFinding[] {
  const q = normalizeText(filters.search);
  return findings.filter((f) => {
    if (filters.dateFrom && f.programDate < filters.dateFrom) return false;
    if (filters.dateTo && f.programDate > filters.dateTo) return false;
    if (filters.channels.length > 0 && !filters.channels.includes(f.channelName)) return false;
    if (filters.categories.length > 0 && !filters.categories.includes(f.programCategory)) return false;
    if (filters.issueCategories.length > 0 && !filters.issueCategories.includes(f.issueCategory))
      return false;
    if (filters.severities.length > 0 && !filters.severities.includes(f.severity)) return false;
    if (filters.reviewStatuses.length > 0 && !filters.reviewStatuses.includes(f.reviewStatus))
      return false;
    if (q) {
      const hay = `${f.channelName} ${f.programName} ${f.programCategory} ${f.message} ${f.sourceFile}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

export function filterProgramRecords(
  records: ProgramRecord[],
  filters: ProgramQcFilters
): ProgramRecord[] {
  const q = normalizeText(filters.search);
  return records.filter((r) => {
    if (filters.dateFrom && r.programDate < filters.dateFrom) return false;
    if (filters.dateTo && r.programDate > filters.dateTo) return false;
    if (filters.channels.length > 0 && !filters.channels.includes(r.channelName)) return false;
    if (filters.categories.length > 0 && !filters.categories.includes(r.programCategory)) return false;
    if (q) {
      const hay = `${r.channelName} ${r.programName} ${r.programCategory} ${r.telecastStatus} ${r.sourceFile}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function addDaysIso(isoDate: string, days: number): string | null {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  d.setUTCDate(d.getUTCDate() + days);
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
}

export function computeProgramCrossDateAnalysis(
  programs: ProgramRecord[],
  programFiles: ProgramFileSummary[],
  channelDaySummaries: ProgramChannelDaySummary[],
  filters?: CrossDateFilters
): ProgramCrossDateAnalysisResult {
  const dateSet = new Set<string>();
  const allChannels = new Set<string>();
  const allCategories = new Set<string>();

  for (const p of programs) {
    if (p.dateValid && p.programDate) dateSet.add(p.programDate);
    if (p.channelName) allChannels.add(p.channelName);
    if (p.programCategory) allCategories.add(p.programCategory);
  }

  const nameQuery = normalizeText(filters?.adName ?? '');
  const catFilters = filters?.programCategories ?? [];
  const filtered = programs.filter((p) => {
    if (filters?.dateFrom && p.programDate < filters.dateFrom) return false;
    if (filters?.dateTo && p.programDate > filters.dateTo) return false;
    if (filters?.channels?.length && !filters.channels.includes(p.channelName)) return false;
    if (catFilters.length > 0 && !catFilters.includes(p.programCategory)) return false;
    if (nameQuery && !normalizeText(p.programName).includes(nameQuery)) return false;
    return true;
  });

  // 1. Daily frequency & Start/End coverage by Channel
  const daySummaryLookup = new Map<string, ProgramChannelDaySummary>();
  for (const d of channelDaySummaries) {
    daySummaryLookup.set(`${d.programDate}||${d.channelName}`, d);
  }

  const chanDateMap = new Map<
    string,
    { date: string; channel: string; programCount: number; totalMinutes: number }
  >();
  for (const p of filtered) {
    if (!p.dateValid || !p.channelName) continue;
    const k = `${p.programDate}||${p.channelName}`;
    let entry = chanDateMap.get(k);
    if (!entry) {
      entry = { date: p.programDate, channel: p.channelName, programCount: 0, totalMinutes: 0 };
      chanDateMap.set(k, entry);
    }
    entry.programCount++;
    if (p.durationMinutes !== null && Number.isFinite(p.durationMinutes)) {
      entry.totalMinutes += p.durationMinutes;
    }
  }

  const channelFrequencies: ProgramCrossDateChannelFrequency[] = Array.from(chanDateMap.values())
    .map((e) => {
      const daySummary = daySummaryLookup.get(`${e.date}||${e.channel}`);
      const roundedMin = Math.round(e.totalMinutes * 10) / 10;
      return {
        date: e.date,
        channel: e.channel,
        programCount: e.programCount,
        totalMinutes: roundedMin,
        firstStartTime: daySummary?.firstStartTime ?? '—',
        lastEndTime: daySummary?.lastEndTime ?? '—',
        boundaryViolation: daySummary?.boundaryViolation ?? false,
        exceeds1440: daySummary?.exceeds1440 ?? roundedMin > 1440,
      };
    })
    .sort((a, b) =>
      a.date === b.date ? a.channel.localeCompare(b.channel) : a.date.localeCompare(b.date)
    );

  // 2. Program frequency across dates
  const progFreqMap = new Map<
    string,
    {
      key: string;
      programName: string;
      programCategory: string;
      telecastStatus: string;
      totalAppearances: number;
      channels: Set<string>;
      dateCounts: Record<string, number>;
    }
  >();

  for (const p of filtered) {
    if (!p.programName) continue;
    const k = `${normalizeText(p.programCategory)}||${normalizeText(p.programName)}`;
    let entry = progFreqMap.get(k);
    if (!entry) {
      entry = {
        key: k,
        programName: p.programName,
        programCategory: p.programCategory || '—',
        telecastStatus: p.telecastStatus || '—',
        totalAppearances: 0,
        channels: new Set(),
        dateCounts: {},
      };
      progFreqMap.set(k, entry);
    }
    entry.totalAppearances++;
    if (p.channelName) entry.channels.add(p.channelName);
    if (p.programDate) {
      entry.dateCounts[p.programDate] = (entry.dateCounts[p.programDate] ?? 0) + 1;
    }
  }

  const threshold = filters?.frequencyThreshold ?? 1;
  const programFrequencies: ProgramCrossDateProgramFrequency[] = Array.from(progFreqMap.values())
    .map((e) => ({
      key: e.key,
      programName: e.programName,
      programCategory: e.programCategory,
      telecastStatus: e.telecastStatus,
      totalAppearances: e.totalAppearances,
      datesCount: Object.keys(e.dateCounts).length,
      channels: Array.from(e.channels).sort((a, b) => a.localeCompare(b)),
      dateCounts: e.dateCounts,
    }))
    .filter((e) => e.totalAppearances >= threshold)
    .sort((a, b) => b.totalAppearances - a.totalAppearances);

  // 3. Program Cross-File Duplicates, Midnight Boundary Checks & Date/Timestamp Consistency
  const anomalies: ProgramCrossDateAnomaly[] = [];
  let seq = 1;
  const byProgChannel = new Map<string, ProgramRecord[]>();

  for (const p of filtered) {
    if (!p.dateValid || p.startSeconds === null || p.endSeconds === null) {
      anomalies.push({
        id: `pcd_${seq++}`,
        type: 'Date/Timestamp Consistency',
        severity: 'warning',
        programName: p.programName || '(Missing Program)',
        programCategory: p.programCategory || '—',
        channelName: p.channelName || '(Missing Channel)',
        dateA: p.programDateRaw || '(Missing)',
        timeA: p.startTime || '(Missing)',
        fileA: p.sourceFile,
        rowA: p.excelRow,
        details: !p.dateValid
          ? `Malformed or missing Date "${p.programDateRaw}".`
          : `Malformed or missing Start/End Time (${p.startTime || '—'} – ${p.endTime || '—'}).`,
      });
      continue;
    }

    if (p.startSeconds >= p.endSeconds) {
      anomalies.push({
        id: `pcd_${seq++}`,
        type: 'Date/Timestamp Consistency',
        severity: 'critical',
        programName: p.programName || '(Unnamed)',
        programCategory: p.programCategory || '—',
        channelName: p.channelName,
        dateA: p.programDate,
        timeA: `${p.startTime}–${p.endTime}`,
        fileA: p.sourceFile,
        rowA: p.excelRow,
        details: `Start Time (${p.startTime}) is not before End Time (${p.endTime}).`,
      });
    }

    const k = `${normalizeText(p.channelName)}||${normalizeText(p.programName)}`;
    let list = byProgChannel.get(k);
    if (!list) {
      list = [];
      byProgChannel.set(k, list);
    }
    list.push(p);
  }

  for (const group of byProgChannel.values()) {
    if (group.length < 2) continue;
    group.sort((a, b) =>
      a.programDate !== b.programDate
        ? a.programDate.localeCompare(b.programDate)
        : (a.startSeconds ?? 0) - (b.startSeconds ?? 0)
    );

    for (let i = 0; i < group.length - 1; i++) {
      const a = group[i];
      const b = group[i + 1];
      if (a.startSeconds === null || a.endSeconds === null || b.startSeconds === null) continue;

      if (a.programDate === b.programDate && a.sourceFile !== b.sourceFile) {
        const delta = Math.abs(b.startSeconds - a.startSeconds);
        if (delta === 0) {
          anomalies.push({
            id: `pcd_${seq++}`,
            type: 'Cross-File Duplicate',
            severity: 'critical',
            programName: a.programName,
            programCategory: a.programCategory || '—',
            channelName: a.channelName,
            dateA: a.programDate,
            timeA: `${a.startTime}–${a.endTime}`,
            fileA: a.sourceFile,
            rowA: a.excelRow,
            dateB: b.programDate,
            timeB: `${b.startTime}–${b.endTime}`,
            fileB: b.sourceFile,
            rowB: b.excelRow,
            deltaSeconds: 0,
            details: `Program appears in both "${a.sourceFile}" (row ${a.excelRow}) and "${b.sourceFile}" (row ${b.excelRow}) at ${a.startTime}.`,
          });
        }
      }

      const nextDay = addDaysIso(a.programDate, 1);
      if (nextDay && b.programDate === nextDay) {
        const gapAcrossMidnight = (86400 - a.endSeconds) + b.startSeconds;
        if (gapAcrossMidnight >= 0 && gapAcrossMidnight <= 180) {
          anomalies.push({
            id: `pcd_${seq++}`,
            type: 'Midnight Boundary Duplicate',
            severity: 'warning',
            programName: a.programName,
            programCategory: a.programCategory || '—',
            channelName: a.channelName,
            dateA: a.programDate,
            timeA: `${a.startTime}–${a.endTime}`,
            fileA: a.sourceFile,
            rowA: a.excelRow,
            dateB: b.programDate,
            timeB: `${b.startTime}–${b.endTime}`,
            fileB: b.sourceFile,
            rowB: b.excelRow,
            deltaSeconds: gapAcrossMidnight,
            details: `Overnight continuation/rollover: ends ${a.programDate} ${a.endTime} and resumes ${b.programDate} ${b.startTime} (${gapAcrossMidnight}s across midnight).`,
          });
        }
      }
    }
  }

  // Channel-level consecutive-date midnight boundary continuity check
  const channelDayList = new Map<string, ProgramChannelDaySummary[]>();
  for (const d of channelDaySummaries) {
    if (filters?.dateFrom && d.programDate < filters.dateFrom) continue;
    if (filters?.dateTo && d.programDate > filters.dateTo) continue;
    if (filters?.channels?.length && !filters.channels.includes(d.channelName)) continue;
    const list = channelDayList.get(d.channelName) ?? [];
    list.push(d);
    channelDayList.set(d.channelName, list);
  }
  for (const [channelName, days] of channelDayList.entries()) {
    days.sort((a, b) => a.programDate.localeCompare(b.programDate));
    for (let i = 0; i < days.length - 1; i++) {
      const d1 = days[i];
      const d2 = days[i + 1];
      const expectedNext = addDaysIso(d1.programDate, 1);
      if (!expectedNext || d2.programDate !== expectedNext) continue;
      if (d1.lastEndSeconds !== 86399 || d2.firstStartSeconds !== 1) {
        const gapSec =
          d1.lastEndSeconds !== null && d2.firstStartSeconds !== null
            ? 86400 - d1.lastEndSeconds + d2.firstStartSeconds - 2
            : undefined;
        anomalies.push({
          id: `pcd_${seq++}`,
          type: 'Midnight Boundary Duplicate',
          severity: 'critical',
          programName: 'Midnight Boundary Continuity',
          programCategory: 'Channel Schedule',
          channelName,
          dateA: d1.programDate,
          timeA: `Ends ${d1.lastEndTime}`,
          fileA: '',
          rowA: 1,
          dateB: d2.programDate,
          timeB: `Starts ${d2.firstStartTime}`,
          fileB: '',
          rowB: 1,
          deltaSeconds: gapSec,
          details: `Midnight boundary break between ${d1.programDate} (ends ${d1.lastEndTime}, expected 23:59:59) and ${d2.programDate} (starts ${d2.firstStartTime}, expected 00:00:01).`,
        });
      }
    }
  }

  for (const f of programFiles) {
    if (f.minDate && f.maxDate && f.minDate !== f.maxDate) {
      const start = Date.parse(f.minDate);
      const end = Date.parse(f.maxDate);
      const daysDiff = Math.round((end - start) / 86400000);
      if (daysDiff > 1) {
        anomalies.push({
          id: `pcd_${seq++}`,
          type: 'Date/Timestamp Consistency',
          severity: 'info',
          programName: 'File Date Span',
          programCategory: 'Program File',
          channelName: f.channels.join(', ') || 'All',
          dateA: f.minDate,
          timeA: '00:00:01',
          fileA: f.filename,
          rowA: 1,
          dateB: f.maxDate,
          timeB: '23:59:59',
          details: `Program file "${f.filename}" spans ${daysDiff + 1} calendar days (${f.minDate} to ${f.maxDate}).`,
        });
      }
    }
  }

  return {
    dates: Array.from(dateSet).sort(),
    channelFrequencies,
    programFrequencies,
    anomalies: anomalies.slice(0, 2000),
    availableChannels: Array.from(allChannels).sort((a, b) => a.localeCompare(b)),
    availableCategories: Array.from(allCategories).sort((a, b) => a.localeCompare(b)),
  };
}
