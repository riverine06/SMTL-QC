import * as XLSX from 'xlsx';
import type {
  DailyFileSummary,
  DailyRecord,
  InvalidRowInfo,
  MasterMetadata,
  MasterRecord,
} from '../types/qc';
import {
  CanonicalColumnKey,
  REQUIRED_COLUMNS,
  cleanDisplayText,
  computeBufferHash,
  mapHeaderToCanonical,
  normalizeDateValue,
  normalizeDurationValue,
  normalizeText,
  normalizeTimeValue,
} from './normalize';

export interface MasterParseResult {
  valid: boolean;
  error?: string;
  missingColumns: string[];
  metadata: MasterMetadata | null;
  records: MasterRecord[];
  invalidRows: InvalidRowInfo[];
  uniqueBrands: string[];
  adTypes: string[];
}

export interface DailyParseResult {
  valid: boolean;
  error?: string;
  missingColumns: string[];
  summary: DailyFileSummary | null;
  records: DailyRecord[];
}

function locateHeaderRow(rows: unknown[][]): {
  headerRowIndex: number;
  columnMap: Partial<Record<CanonicalColumnKey, number>>;
  missingColumns: string[];
} {
  let bestRowIndex = 0;
  let bestMap: Partial<Record<CanonicalColumnKey, number>> = {};
  let bestCount = -1;

  const limit = Math.min(rows.length, 15);
  for (let r = 0; r < limit; r++) {
    const row = rows[r] ?? [];
    const currentMap: Partial<Record<CanonicalColumnKey, number>> = {};
    let matchCount = 0;
    for (let c = 0; c < row.length; c++) {
      const canonical = mapHeaderToCanonical(row[c]);
      if (canonical && currentMap[canonical] === undefined) {
        currentMap[canonical] = c;
        matchCount++;
      }
    }
    if (matchCount > bestCount) {
      bestCount = matchCount;
      bestRowIndex = r;
      bestMap = currentMap;
    }
    if (matchCount === REQUIRED_COLUMNS.length + 1) {
      break;
    }
  }

  const missingColumns = REQUIRED_COLUMNS.filter((col) => bestMap[col] === undefined);
  return {
    headerRowIndex: bestRowIndex,
    columnMap: bestMap,
    missingColumns: [...missingColumns],
  };
}

function isRowEmpty(row: unknown[]): boolean {
  for (let i = 0; i < row.length; i++) {
    const cell = row[i];
    if (cell !== null && cell !== undefined && String(cell).trim() !== '') {
      return false;
    }
  }
  return true;
}

function parseQty(value: unknown): { qty: number | null; raw: string } {
  if (value === null || value === undefined || value === '') {
    return { qty: null, raw: '' };
  }
  const raw = cleanDisplayText(value);
  const num = Number(raw);
  return {
    qty: Number.isFinite(num) ? num : null,
    raw,
  };
}

export function parseMasterExcelBuffer(
  buffer: ArrayBuffer,
  filename: string,
  datasetVersion: string
): MasterParseResult {
  try {
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
    if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
      return {
        valid: false,
        error: 'Workbook contains no worksheets.',
        missingColumns: [...REQUIRED_COLUMNS],
        metadata: null,
        records: [],
        invalidRows: [],
        uniqueBrands: [],
        adTypes: [],
      };
    }

    // Pick first worksheet with data
    let chosenSheetName = workbook.SheetNames[0];
    let rows: unknown[][] = [];
    for (const sheetName of workbook.SheetNames) {
      const ws = workbook.Sheets[sheetName];
      const sheetRows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
      if (sheetRows.length > 0) {
        chosenSheetName = sheetName;
        rows = sheetRows;
        break;
      }
    }

    if (rows.length === 0) {
      return {
        valid: false,
        error: 'The selected Master Excel file is empty.',
        missingColumns: [...REQUIRED_COLUMNS],
        metadata: null,
        records: [],
        invalidRows: [],
        uniqueBrands: [],
        adTypes: [],
      };
    }

    const { headerRowIndex, columnMap, missingColumns } = locateHeaderRow(rows);
    if (missingColumns.length > 0) {
      return {
        valid: false,
        error: `Missing required columns: ${missingColumns.join(', ')}`,
        missingColumns,
        metadata: null,
        records: [],
        invalidRows: [],
        uniqueBrands: [],
        adTypes: [],
      };
    }

    const records: MasterRecord[] = [];
    const invalidRows: InvalidRowInfo[] = [];
    const uniqueAdSet = new Set<string>();
    const uniqueBrandSet = new Set<string>();
    const adTypeDistribution: Record<string, number> = {};

    for (let r = headerRowIndex + 1; r < rows.length; r++) {
      const row = rows[r] ?? [];
      if (isRowEmpty(row)) continue;

      const excelRow = r + 1;
      const adDateParsed = normalizeDateValue(row[columnMap.Ad_Date!]);
      const channelName = cleanDisplayText(row[columnMap['Channel Name']!]);
      const company = cleanDisplayText(row[columnMap.Company!]);
      const adType = cleanDisplayText(row[columnMap.Ad_Type!]);
      const peak = cleanDisplayText(row[columnMap.Peak!]);
      const timeParsed = normalizeTimeValue(row[columnMap.Telecast_Time!]);
      const durParsed = normalizeDurationValue(row[columnMap.duration!]);
      const adName = cleanDisplayText(row[columnMap.Ad_Name!]);
      const programType = cleanDisplayText(row[columnMap.Program_Type!]);
      const programName = cleanDisplayText(row[columnMap.Program_Name!]);
      const qtyParsed =
        columnMap.Ad_Qty !== undefined
          ? parseQty(row[columnMap.Ad_Qty])
          : { qty: null, raw: '' };

      if (!adName || !company || !adType) {
        invalidRows.push({
          sourceFile: filename,
          sheetName: chosenSheetName,
          excelRow,
          reason: !adName
            ? 'Missing Ad_Name'
            : !company
              ? 'Missing Company'
              : 'Missing Ad_Type',
          adName,
          channelName,
        });
      }

      const id = `m_${excelRow}`;
      records.push({
        id,
        adDate: adDateParsed.iso || adDateParsed.raw,
        adDateRaw: adDateParsed.raw,
        channelName,
        company,
        adType,
        peak,
        telecastTime: timeParsed.formatted,
        durationSec: durParsed.seconds,
        durationRaw: durParsed.raw,
        durationFormatted: durParsed.formatted,
        adName,
        programType,
        programName,
        adQty: qtyParsed.qty,
        adQtyRaw: qtyParsed.raw,
        excelRow,
        sheetName: chosenSheetName,
      });

      if (adName && company) {
        uniqueAdSet.add(`${normalizeText(company)}||${normalizeText(adName)}`);
      }
      if (company) {
        uniqueBrandSet.add(company);
      }
      if (adType) {
        adTypeDistribution[adType] = (adTypeDistribution[adType] ?? 0) + 1;
      }
    }

    if (records.length === 0) {
      return {
        valid: false,
        error: 'No data rows found beneath the header row.',
        missingColumns: [],
        metadata: null,
        records: [],
        invalidRows,
        uniqueBrands: [],
        adTypes: [],
      };
    }

    const fileHash = computeBufferHash(buffer);
    const metadata: MasterMetadata = {
      datasetVersion,
      filename,
      fileHash,
      fileSizeBytes: buffer.byteLength,
      sheetName: chosenSheetName,
      totalRecords: records.length,
      uniqueAdCount: uniqueAdSet.size,
      uniqueBrandCount: uniqueBrandSet.size,
      chunkCount: Math.ceil(records.length / 400),
      fileChunkCount: 0,
      adTypeDistribution,
    };

    return {
      valid: true,
      missingColumns: [],
      metadata,
      records,
      invalidRows,
      uniqueBrands: Array.from(uniqueBrandSet).sort((a, b) => a.localeCompare(b)),
      adTypes: Object.keys(adTypeDistribution).sort((a, b) => a.localeCompare(b)),
    };
  } catch (err) {
    return {
      valid: false,
      error: err instanceof Error ? err.message : 'Failed to parse Excel workbook.',
      missingColumns: [],
      metadata: null,
      records: [],
      invalidRows: [],
      uniqueBrands: [],
      adTypes: [],
    };
  }
}

export function parseDailyExcelBuffer(
  buffer: ArrayBuffer,
  filename: string,
  fileId: string,
  existingHashes: Set<string>,
  existingFilenames: Set<string>
): DailyParseResult {
  try {
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
    if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
      return {
        valid: false,
        error: 'Workbook contains no worksheets.',
        missingColumns: [...REQUIRED_COLUMNS],
        summary: null,
        records: [],
      };
    }

    let chosenSheetName = workbook.SheetNames[0];
    let rows: unknown[][] = [];
    for (const sheetName of workbook.SheetNames) {
      const ws = workbook.Sheets[sheetName];
      const sheetRows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
      if (sheetRows.length > 0) {
        chosenSheetName = sheetName;
        rows = sheetRows;
        break;
      }
    }

    if (rows.length === 0) {
      return {
        valid: false,
        error: `File "${filename}" contains no data rows.`,
        missingColumns: [...REQUIRED_COLUMNS],
        summary: null,
        records: [],
      };
    }

    const { headerRowIndex, columnMap, missingColumns } = locateHeaderRow(rows);
    if (missingColumns.length > 0) {
      return {
        valid: false,
        error: `Missing required columns in "${filename}": ${missingColumns.join(', ')}`,
        missingColumns,
        summary: null,
        records: [],
      };
    }

    const records: DailyRecord[] = [];
    const invalidRows: InvalidRowInfo[] = [];
    const channelSet = new Set<string>();
    let minDate = '';
    let maxDate = '';
    let validCount = 0;

    for (let r = headerRowIndex + 1; r < rows.length; r++) {
      const row = rows[r] ?? [];
      if (isRowEmpty(row)) continue;

      const excelRow = r + 1;
      const adDateParsed = normalizeDateValue(row[columnMap.Ad_Date!]);
      const channelName = cleanDisplayText(row[columnMap['Channel Name']!]);
      const company = cleanDisplayText(row[columnMap.Company!]);
      const adType = cleanDisplayText(row[columnMap.Ad_Type!]);
      const peak = cleanDisplayText(row[columnMap.Peak!]);
      const timeParsed = normalizeTimeValue(row[columnMap.Telecast_Time!]);
      const durParsed = normalizeDurationValue(row[columnMap.duration!]);
      const adName = cleanDisplayText(row[columnMap.Ad_Name!]);
      const programType = cleanDisplayText(row[columnMap.Program_Type!]);
      const programName = cleanDisplayText(row[columnMap.Program_Name!]);
      const qtyParsed =
        columnMap.Ad_Qty !== undefined
          ? parseQty(row[columnMap.Ad_Qty])
          : { qty: null, raw: '' };

      const reasons: string[] = [];
      if (!adDateParsed.valid) reasons.push('Invalid/missing Ad_Date');
      if (!channelName) reasons.push('Missing Channel Name');
      if (!company) reasons.push('Missing Company');
      if (!adName) reasons.push('Missing Ad_Name');
      if (!adType) reasons.push('Missing Ad_Type');
      if (!durParsed.valid) reasons.push(durParsed.error ?? 'Invalid duration');
      if (!timeParsed.valid) reasons.push('Invalid/missing Telecast_Time');

      if (reasons.length > 0) {
        invalidRows.push({
          sourceFile: filename,
          sheetName: chosenSheetName,
          excelRow,
          reason: reasons.join('; '),
          adName,
          channelName,
        });
      } else {
        validCount++;
      }

      if (channelName) channelSet.add(channelName);
      if (adDateParsed.valid && adDateParsed.iso) {
        if (!minDate || adDateParsed.iso < minDate) minDate = adDateParsed.iso;
        if (!maxDate || adDateParsed.iso > maxDate) maxDate = adDateParsed.iso;
      }

      records.push({
        id: `${fileId}_r${excelRow}`,
        adDate: adDateParsed.iso || adDateParsed.raw,
        adDateRaw: adDateParsed.raw,
        dateValid: adDateParsed.valid,
        channelName,
        company,
        adType,
        peak,
        telecastTime: timeParsed.formatted,
        telecastSeconds: timeParsed.secondsFromMidnight,
        timeValid: timeParsed.valid,
        durationSec: durParsed.seconds,
        durationRaw: durParsed.raw,
        durationFormatted: durParsed.formatted,
        durationValid: durParsed.valid,
        durationError: durParsed.error,
        adName,
        programType,
        programName,
        adQty: qtyParsed.qty,
        adQtyRaw: qtyParsed.raw,
        sourceFile: filename,
        sheetName: chosenSheetName,
        excelRow,
        matchStatus: 'unmatched',
        masterRecordId: null,
      });
    }

    const fileHash = computeBufferHash(buffer);
    let isDuplicateFile = false;
    let duplicateReason: string | undefined;
    if (existingHashes.has(fileHash)) {
      isDuplicateFile = true;
      duplicateReason = 'Identical file content hash already queued in this session.';
    } else if (existingFilenames.has(filename.toLowerCase())) {
      isDuplicateFile = true;
      duplicateReason = `Filename "${filename}" already queued in this session.`;
    }

    const summary: DailyFileSummary = {
      fileId,
      filename,
      fileHash,
      fileSizeBytes: buffer.byteLength,
      sheetName: chosenSheetName,
      recordCount: records.length,
      validRecordCount: validCount,
      invalidRowCount: invalidRows.length,
      channelCount: channelSet.size,
      channels: Array.from(channelSet).sort((a, b) => a.localeCompare(b)),
      minDate,
      maxDate,
      isDuplicateFile,
      duplicateReason,
      invalidRows: invalidRows.slice(0, 200),
    };

    return {
      valid: true,
      missingColumns: [],
      summary,
      records,
    };
  } catch (err) {
    return {
      valid: false,
      error: err instanceof Error ? err.message : `Failed to parse "${filename}".`,
      missingColumns: [],
      summary: null,
      records: [],
    };
  }
}
