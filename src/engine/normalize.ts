export const REQUIRED_COLUMNS = [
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
] as const;

export type CanonicalColumnKey = (typeof REQUIRED_COLUMNS)[number] | 'Ad_Qty';

const COLUMN_ALIAS_MAP: Record<string, CanonicalColumnKey> = {
  addate: 'Ad_Date',
  date: 'Ad_Date',
  broadcastdate: 'Ad_Date',
  channelname: 'Channel Name',
  channel: 'Channel Name',
  company: 'Company',
  brand: 'Company',
  client: 'Company',
  adtype: 'Ad_Type',
  advertisementtype: 'Ad_Type',
  type: 'Ad_Type',
  peak: 'Peak',
  telecasttime: 'Telecast_Time',
  time: 'Telecast_Time',
  broadcasttime: 'Telecast_Time',
  duration: 'duration',
  dur: 'duration',
  adname: 'Ad_Name',
  advertisementname: 'Ad_Name',
  creative: 'Ad_Name',
  programtype: 'Program_Type',
  programmetype: 'Program_Type',
  programname: 'Program_Name',
  programmename: 'Program_Name',
  program: 'Program_Name',
  adqty: 'Ad_Qty',
  qty: 'Ad_Qty',
  quantity: 'Ad_Qty',
};

export function normalizeHeaderKey(header: unknown): string {
  return String(header ?? '')
    .normalize('NFKC')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

export function mapHeaderToCanonical(header: unknown): CanonicalColumnKey | null {
  const key = normalizeHeaderKey(header);
  return COLUMN_ALIAS_MAP[key] ?? null;
}

export function normalizeText(value: unknown, caseSensitive = false): string {
  const cleaned = String(value ?? '')
    .normalize('NFKC')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  return caseSensitive ? cleaned : cleaned.toLowerCase();
}

export function cleanDisplayText(value: unknown): string {
  return String(value ?? '')
    .normalize('NFKC')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function isTvcType(adType: string): boolean {
  const norm = normalizeText(adType);
  if (!norm) return false;
  if (norm === 'tvc' || norm === 'tv commercial' || norm === 'commercial') return true;
  // Ensure "Non-TVC", "L-Shape", "Popup", "F-Corner" are never treated as TVC
  if (norm.includes('non-tvc') || norm.includes('non tvc')) return false;
  return /\btvc\b/.test(norm);
}

export const BLANK_COMPANY_OPTION = '(Blank)';

export function isBlankCompanyValue(value: unknown): boolean {
  const cleaned = cleanDisplayText(value);
  return !cleaned || cleaned === '(Missing Company)';
}

export function extractExpectedDurationFromAdName(adName: string): number | null {
  const cleaned = cleanDisplayText(adName);
  if (!cleaned) return null;
  const match = cleaned.match(/-\s*(\d{1,4})\s*(?:s|sec|secs)?$/i);
  if (!match) return null;
  const secs = Number(match[1]);
  if (!Number.isFinite(secs) || secs <= 0 || secs > 1800) return null;
  return secs;
}

export function formatSecondsToHms(totalSeconds: number | null): string {
  if (totalSeconds === null || !Number.isFinite(totalSeconds)) return '—';
  const sign = totalSeconds < 0 ? '-' : '';
  const abs = Math.round(Math.abs(totalSeconds));
  const hrs = Math.floor(abs / 3600);
  const mins = Math.floor((abs % 3600) / 60);
  const secs = abs % 60;
  return `${sign}${String(hrs).padStart(2, '0')}:${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
}

export function computeEndTimeFromStartAndDuration(
  telecastSeconds: number | null,
  durationSec: number | null
): string {
  if (
    telecastSeconds === null ||
    durationSec === null ||
    !Number.isFinite(telecastSeconds) ||
    !Number.isFinite(durationSec) ||
    durationSec < 0
  ) {
    return '';
  }
  const endSeconds = (((Math.round(telecastSeconds) + Math.round(durationSec)) % 86400) + 86400) % 86400;
  return formatSecondsToHms(endSeconds);
}

export function computeEndTimeFromTimeString(
  telecastTime: string,
  durationSec: number | null
): string {
  if (!telecastTime || durationSec === null || !Number.isFinite(durationSec) || durationSec < 0) {
    return '';
  }
  const parsed = normalizeTimeValue(telecastTime);
  if (!parsed.valid || parsed.secondsFromMidnight === null) return '';
  return computeEndTimeFromStartAndDuration(parsed.secondsFromMidnight, durationSec);
}

export function excelSerialToDateParts(serial: number): { year: number; month: number; day: number } {
  // Excel epoch starts 1899-12-30 accounting for the 1900 leap year bug
  const utcDays = Math.floor(serial) - 25569;
  const utcMs = utcDays * 86400 * 1000;
  const date = new Date(utcMs);
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
  };
}

export function normalizeDateValue(value: unknown): { iso: string; raw: string; valid: boolean } {
  if (value === null || value === undefined || value === '') {
    return { iso: '', raw: '', valid: false };
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    if (value > 1 && value < 2958466) {
      const { year, month, day } = excelSerialToDateParts(value);
      const iso = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      return { iso, raw: String(value), valid: true };
    }
    return { iso: '', raw: String(value), valid: false };
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const iso = `${value.getUTCFullYear()}-${String(value.getUTCMonth() + 1).padStart(2, '0')}-${String(value.getUTCDate()).padStart(2, '0')}`;
    return { iso, raw: iso, valid: true };
  }

  const raw = cleanDisplayText(value);
  if (!raw) return { iso: '', raw: '', valid: false };

  // YYYY-MM-DD or YYYY/MM/DD
  let m = raw.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s.*|T.*)?$/);
  if (m) {
    const year = Number(m[1]);
    const month = Number(m[2]);
    const day = Number(m[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return {
        iso: `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
        raw,
        valid: true,
      };
    }
  }

  // DD/MM/YYYY or DD-MM-YYYY (common in broadcast logs)
  m = raw.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (m) {
    const p1 = Number(m[1]);
    const p2 = Number(m[2]);
    const year = Number(m[3]);
    // If p2 > 12, p1 is month, p2 is day; otherwise assume DD/MM/YYYY
    const day = p2 > 12 ? p2 : p1;
    const month = p2 > 12 ? p1 : p2;
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return {
        iso: `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
        raw,
        valid: true,
      };
    }
  }

  // DD-MMM-YYYY e.g. 04-Dec-2026
  const parsed = Date.parse(raw);
  if (!Number.isNaN(parsed)) {
    const d = new Date(parsed);
    const iso = `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
    return { iso, raw, valid: true };
  }

  return { iso: '', raw, valid: false };
}

export function normalizeTimeValue(value: unknown): {
  formatted: string;
  secondsFromMidnight: number | null;
  valid: boolean;
} {
  if (value === null || value === undefined || value === '') {
    return { formatted: '', secondsFromMidnight: null, valid: false };
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    // Excel stores time as fractional day [0, 1) or datetime serial
    const fraction = value >= 1 ? value - Math.floor(value) : value;
    if (fraction >= 0 && fraction < 1) {
      const totalSec = Math.round(fraction * 86400) % 86400;
      return {
        formatted: formatSecondsToHms(totalSec),
        secondsFromMidnight: totalSec,
        valid: true,
      };
    }
    return { formatted: String(value), secondsFromMidnight: null, valid: false };
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const sec = value.getUTCHours() * 3600 + value.getUTCMinutes() * 60 + value.getUTCSeconds();
    return { formatted: formatSecondsToHms(sec), secondsFromMidnight: sec, valid: true };
  }

  const raw = cleanDisplayText(value);
  if (!raw) return { formatted: '', secondsFromMidnight: null, valid: false };

  // HH:MM:SS or HH:MM with optional AM/PM
  const m = raw.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?$/i);
  if (m) {
    let hrs = Number(m[1]);
    const mins = Number(m[2]);
    const secs = Number(m[3] ?? '0');
    const ampm = m[4]?.toUpperCase();
    if (ampm === 'PM' && hrs < 12) hrs += 12;
    if (ampm === 'AM' && hrs === 12) hrs = 0;

    if (hrs >= 0 && hrs <= 23 && mins >= 0 && mins <= 59 && secs >= 0 && secs <= 59) {
      const total = hrs * 3600 + mins * 60 + secs;
      return { formatted: formatSecondsToHms(total), secondsFromMidnight: total, valid: true };
    }
  }

  return { formatted: raw, secondsFromMidnight: null, valid: false };
}

export function normalizeDurationValue(value: unknown): {
  seconds: number | null;
  formatted: string;
  raw: string;
  valid: boolean;
  error?: string;
} {
  if (value === null || value === undefined || value === '') {
    return { seconds: null, formatted: '—', raw: '', valid: false, error: 'Missing duration value' };
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    if (value < 0) {
      return { seconds: null, formatted: '—', raw: String(value), valid: false, error: 'Negative duration' };
    }
    // Note: Excel fractional time durations like 0.00034722 (30 sec / 86400)
    // Only treat as Excel fraction if strictly > 0 and < 1 and has decimal places typical of Excel time
    if (value > 0 && value < 1 && !Number.isInteger(value)) {
      const secs = Math.round(value * 86400);
      if (secs > 0) {
        return { seconds: secs, formatted: formatSecondsToHms(secs), raw: String(value), valid: true };
      }
    }
    const secs = Math.round(value);
    return { seconds: secs, formatted: formatSecondsToHms(secs), raw: String(value), valid: true };
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const secs = value.getUTCHours() * 3600 + value.getUTCMinutes() * 60 + value.getUTCSeconds();
    return { seconds: secs, formatted: formatSecondsToHms(secs), raw: value.toISOString(), valid: true };
  }

  const raw = cleanDisplayText(value);
  if (!raw) {
    return { seconds: null, formatted: '—', raw: '', valid: false, error: 'Empty duration' };
  }

  // Numeric string e.g. "30", "30s", "30 sec", "30.0"
  const numMatch = raw.match(/^(\d+(?:\.\d+)?)\s*(?:s|sec|secs|second|seconds)?$/i);
  if (numMatch) {
    const secs = Math.round(Number(numMatch[1]));
    return { seconds: secs, formatted: formatSecondsToHms(secs), raw, valid: true };
  }

  // HH:MM:SS
  const hmsMatch = raw.match(/^(\d{1,2}):(\d{2}):(\d{2})$/);
  if (hmsMatch) {
    const h = Number(hmsMatch[1]);
    const m = Number(hmsMatch[2]);
    const s = Number(hmsMatch[3]);
    if (m < 60 && s < 60) {
      const secs = h * 3600 + m * 60 + s;
      return { seconds: secs, formatted: formatSecondsToHms(secs), raw, valid: true };
    }
  }

  // MM:SS
  const msMatch = raw.match(/^(\d{1,3}):(\d{2})$/);
  if (msMatch) {
    const m = Number(msMatch[1]);
    const s = Number(msMatch[2]);
    if (s < 60) {
      const secs = m * 60 + s;
      return { seconds: secs, formatted: formatSecondsToHms(secs), raw, valid: true };
    }
  }

  return { seconds: null, formatted: raw, raw, valid: false, error: `Malformed duration "${raw}"` };
}

export function buildPrimaryKey(
  channelName: string,
  company: string,
  adName: string,
  caseSensitive = false
): string {
  return `${normalizeText(channelName, caseSensitive)}||${normalizeText(company, caseSensitive)}||${normalizeText(adName, caseSensitive)}`;
}

export function buildSecondaryKey(company: string, adName: string, caseSensitive = false): string {
  return `${normalizeText(company, caseSensitive)}||${normalizeText(adName, caseSensitive)}`;
}

export function computeBufferHash(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  for (let i = 0; i < bytes.length; i++) {
    h1 ^= bytes[i];
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= bytes[bytes.length - 1 - i];
    h2 = Math.imul(h2, 0x85ebca6b);
  }
  return `${(h1 >>> 0).toString(16).padStart(8, '0')}-${(h2 >>> 0).toString(16).padStart(8, '0')}-${bytes.length}`;
}
