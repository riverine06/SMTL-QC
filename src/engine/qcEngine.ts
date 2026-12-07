import type {
  CrossDateAdFrequency,
  CrossDateAnalysisResult,
  CrossDateAnomaly,
  CrossDateChannelFrequency,
  CrossDateFilters,
  DailyFileSummary,
  DailyRecord,
  DashboardFilters,
  DashboardStats,
  FindingsFilters,
  MasterRecord,
  PaginatedFindingsResult,
  QcFinding,
  QcIssueCategory,
  QcSettings,
  QcSeverity,
  SimilarAdMatch,
  SortOption,
} from '../types/qc';
import {
  BLANK_COMPANY_OPTION,
  buildPrimaryKey,
  buildSecondaryKey,
  computeEndTimeFromStartAndDuration,
  extractExpectedDurationFromAdName,
  formatSecondsToHms,
  isBlankCompanyValue,
  isTvcType,
  normalizeText,
} from './normalize';

function formatSignedDiffSeconds(diffSec: number): string {
  if (diffSec === 0) return '0s';
  return `${diffSec > 0 ? '+' : ''}${diffSec}s`;
}

function stripDurationSuffix(adName: string): string {
  return normalizeText(adName.replace(/\s*-\s*\d{1,4}\s*(?:s|sec|secs)?$/i, ''));
}

function buildBigrams(value: string): string[] {
  const compact = value.replace(/\s+/g, ' ').trim();
  if (compact.length < 2) return compact ? [compact] : [];
  const res: string[] = [];
  for (let i = 0; i < compact.length - 1; i++) {
    res.push(compact.slice(i, i + 2));
  }
  return res;
}

function diceSimilarity(a: string, aBigrams: string[], b: string, bBigrams: string[]): number {
  if (!a || !b) return 0;
  if (a === b) return 100;
  if (aBigrams.length === 0 || bBigrams.length === 0) return 0;

  const counts = new Map<string, number>();
  for (const bg of aBigrams) {
    counts.set(bg, (counts.get(bg) ?? 0) + 1);
  }
  let intersection = 0;
  for (const bg of bBigrams) {
    const c = counts.get(bg) ?? 0;
    if (c > 0) {
      intersection++;
      counts.set(bg, c - 1);
    }
  }
  return Math.round(((2 * intersection) / (aBigrams.length + bBigrams.length)) * 100);
}

interface SimilarityCandidate {
  adName: string;
  company: string;
  adType: string;
  durationSec: number | null;
  source: 'Same-Day Ads' | 'Master';
  sameDaySpots: number;
  normName: string;
  strippedName: string;
  normCompany: string;
  bigrams: string[];
  strippedBigrams: string[];
}

function buildSimilarityCandidate(params: {
  adName: string;
  company: string;
  adType: string;
  durationSec: number | null;
  source: 'Same-Day Ads' | 'Master';
  sameDaySpots: number;
}): SimilarityCandidate {
  const normName = normalizeText(params.adName);
  const strippedName = stripDurationSuffix(params.adName);
  return {
    adName: params.adName,
    company: params.company,
    adType: params.adType,
    durationSec: params.durationSec,
    source: params.source,
    sameDaySpots: params.sameDaySpots,
    normName,
    strippedName,
    normCompany: normalizeText(params.company),
    bigrams: buildBigrams(normName),
    strippedBigrams: buildBigrams(strippedName),
  };
}

function computeSimilarAdMatches(
  targetAdName: string,
  targetCompany: string,
  candidates: SimilarityCandidate[]
): SimilarAdMatch[] {
  const qNorm = normalizeText(targetAdName);
  const qStripped = stripDurationSuffix(targetAdName);
  if (!qNorm || qNorm.length < 2) return [];
  const qCompanyNorm = normalizeText(targetCompany);
  const qBigrams = buildBigrams(qNorm);
  const qStrippedBigrams = buildBigrams(qStripped);
  const maxLenDiff = Math.max(5, Math.floor(Math.max(qNorm.length, qStripped.length) * 0.45));

  const scored: SimilarAdMatch[] = [];

  for (const cand of candidates) {
    if (!cand.normName) continue;
    if (cand.normName === qNorm && cand.normCompany === qCompanyNorm) continue;

    const fullLenDiff = Math.abs(cand.normName.length - qNorm.length);
    const strippedLenDiff = Math.abs(cand.strippedName.length - qStripped.length);
    if (fullLenDiff > maxLenDiff && strippedLenDiff > maxLenDiff) continue;

    const fullScore = diceSimilarity(qNorm, qBigrams, cand.normName, cand.bigrams);
    const strippedScore = diceSimilarity(
      qStripped,
      qStrippedBigrams,
      cand.strippedName,
      cand.strippedBigrams
    );
    let score = Math.max(fullScore, strippedScore);

    if (cand.normName === qNorm || (qStripped.length >= 4 && cand.strippedName === qStripped)) {
      score = Math.max(score, 94);
    }

    if (qCompanyNorm && cand.normCompany) {
      if (qCompanyNorm === cand.normCompany) {
        score = Math.min(99, score + 8);
      } else {
        score = Math.max(0, score - 10);
      }
    }

    if (score >= 62) {
      scored.push({
        adName: cand.adName,
        company: cand.company,
        adType: cand.adType,
        durationSec: cand.durationSec,
        similarityPct: score,
        source: cand.source,
        sameDaySpots: cand.sameDaySpots,
      });
    }
  }

  scored.sort((a, b) => {
    if (b.similarityPct !== a.similarityPct) return b.similarityPct - a.similarityPct;
    if (b.sameDaySpots !== a.sameDaySpots) return b.sameDaySpots - a.sameDaySpots;
    return a.adName.localeCompare(b.adName);
  });

  const deduped: SimilarAdMatch[] = [];
  const seen = new Set<string>();
  for (const item of scored) {
    const key = `${normalizeText(item.company)}||${normalizeText(item.adName)}`;
    if (seen.has(key)) continue;
    seen.add(key);
    deduped.push(item);
    if (deduped.length >= 2) break;
  }

  return deduped;
}

export interface QcEngineOutput {
  dailyRecords: DailyRecord[];
  findings: QcFinding[];
  crossDate: CrossDateAnalysisResult;
  matchedCount: number;
  unmatchedCount: number;
  channelMismatchCount: number;
}

function selectBestMasterCandidate(candidates: MasterRecord[], daily: DailyRecord, caseSensitive: boolean): MasterRecord {
  if (candidates.length === 1) return candidates[0];

  let best = candidates[0];
  let bestScore = -1;

  for (const m of candidates) {
    let score = 0;
    if (normalizeText(m.adType, caseSensitive) === normalizeText(daily.adType, caseSensitive)) score += 4;
    if (m.durationSec !== null && daily.durationSec !== null && m.durationSec === daily.durationSec) score += 4;
    if (m.programName && normalizeText(m.programName, caseSensitive) === normalizeText(daily.programName, caseSensitive)) score += 1;
    if (m.programType && normalizeText(m.programType, caseSensitive) === normalizeText(daily.programType, caseSensitive)) score += 1;
    if (m.peak && normalizeText(m.peak, caseSensitive) === normalizeText(daily.peak, caseSensitive)) score += 1;
    if (score > bestScore) {
      bestScore = score;
      best = m;
    }
  }

  return best;
}

function addDaysIso(isoDate: string, days: number): string | null {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + days));
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
}

export function runQcValidationEngine(
  masterRecords: MasterRecord[],
  rawDailyRecords: DailyRecord[],
  dailyFiles: DailyFileSummary[],
  settings: QcSettings,
  onProgress?: (percent: number, stage: string) => void
): QcEngineOutput {
  const caseSensitive = settings.matchingMode === 'strict_exact_case_sensitive';

  onProgress?.(10, 'Indexing Master dataset...');
  const primaryIndex = new Map<string, MasterRecord[]>();
  const secondaryIndex = new Map<string, MasterRecord[]>();

  for (const m of masterRecords) {
    const pKey = buildPrimaryKey(m.channelName, m.company, m.adName, caseSensitive);
    let pList = primaryIndex.get(pKey);
    if (!pList) {
      pList = [];
      primaryIndex.set(pKey, pList);
    }
    pList.push(m);

    const sKey = buildSecondaryKey(m.company, m.adName, caseSensitive);
    let sList = secondaryIndex.get(sKey);
    if (!sList) {
      sList = [];
      secondaryIndex.set(sKey, sList);
    }
    sList.push(m);
  }

  const dailyRecords: DailyRecord[] = rawDailyRecords.map((r) => ({ ...r }));
  const findings: QcFinding[] = [];
  let findingSeq = 1;

  // Pre-compute per-channel appearance counts (Date, Channel, Company, Ad_Name)
  // and whole-day appearance counts (Date, Company, Ad_Name across all channels)
  onProgress?.(25, 'Grouping broadcast appearances...');
  const appearanceGroups = new Map<string, DailyRecord[]>();
  const wholeDayGroups = new Map<string, DailyRecord[]>();
  const dupGroups = new Map<string, DailyRecord[]>();

  for (const d of dailyRecords) {
    const appKey = `${d.adDate}||${normalizeText(d.channelName, caseSensitive)}||${normalizeText(d.company, caseSensitive)}||${normalizeText(d.adName, caseSensitive)}`;
    let list = appearanceGroups.get(appKey);
    if (!list) {
      list = [];
      appearanceGroups.set(appKey, list);
    }
    list.push(d);

    const wholeDayKey = `${d.adDate}||${normalizeText(d.company, caseSensitive)}||${normalizeText(d.adName, caseSensitive)}`;
    let wholeList = wholeDayGroups.get(wholeDayKey);
    if (!wholeList) {
      wholeList = [];
      wholeDayGroups.set(wholeDayKey, wholeList);
    }
    wholeList.push(d);

    const dupKey = `${d.adDate}||${normalizeText(d.channelName, caseSensitive)}||${normalizeText(d.company, caseSensitive)}||${normalizeText(d.adName, caseSensitive)}`;
    let dList = dupGroups.get(dupKey);
    if (!dList) {
      dList = [];
      dupGroups.set(dupKey, dList);
    }
    dList.push(d);
  }

  const getAppearanceCount = (d: DailyRecord): number => {
    const appKey = `${d.adDate}||${normalizeText(d.channelName, caseSensitive)}||${normalizeText(d.company, caseSensitive)}||${normalizeText(d.adName, caseSensitive)}`;
    return appearanceGroups.get(appKey)?.length ?? 1;
  };

  let matchedCount = 0;
  let unmatchedCount = 0;
  let channelMismatchCount = 0;
  const hasMaster = masterRecords.length > 0;

  onProgress?.(45, hasMaster ? 'Validating Type & Duration rules...' : 'Validating daily duration & spot rules...');
  const total = dailyRecords.length || 1;
  for (let i = 0; i < dailyRecords.length; i++) {
    if (i % 5000 === 0) {
      onProgress?.(45 + Math.round((i / total) * 25), `Validating records (${i.toLocaleString()} / ${dailyRecords.length.toLocaleString()})...`);
    }

    const d = dailyRecords[i];
    const appearanceCount = getAppearanceCount(d);

    if (!hasMaster) {
      d.matchStatus = 'unmatched';
      d.masterRecordId = null;
      unmatchedCount++;
      const adNameExpectedSec = extractExpectedDurationFromAdName(d.adName);
      const adNameExpectedFormatted =
        adNameExpectedSec !== null ? formatSecondsToHms(adNameExpectedSec) : '—';

      if (!d.durationValid || d.durationSec === null) {
        findings.push({
          id: `f_${findingSeq++}`,
          dailyRecordId: d.id,
          masterRecordId: null,
          adName: d.adName || '(Missing Ad_Name)',
          company: d.company,
          channelName: d.channelName || '(Missing Channel)',
          adDate: d.adDate,
          telecastTime: d.telecastTime,
          endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
          programName: d.programName,
          masterAdType: 'Pending Master',
          loggedAdType: d.adType || '—',
          expectedDurationSec: adNameExpectedSec,
          expectedDurationFormatted: adNameExpectedFormatted,
          actualDurationSec: null,
          actualDurationFormatted: d.durationRaw || 'Missing',
          durationDiffSec: null,
          durationDiffFormatted: 'Invalid',
          appearanceCount,
          issueCategory: 'Malformed Duration',
          severity: settings.severityOverrides.malformedDuration,
          reviewStatus: 'Pending',
          explanation: `Daily duration value "${d.durationRaw || '(empty)'}" is malformed or missing (${d.durationError ?? 'parse error'}).`,
          expectedValue: adNameExpectedSec !== null ? `${adNameExpectedSec}s` : 'Valid duration',
          actualValue: d.durationRaw || '(Empty)',
          sourceFile: d.sourceFile,
          sheetName: d.sheetName,
          excelRow: d.excelRow,
          relatedRecordIds: [d.id],
        });
      } else if (adNameExpectedSec !== null) {
        const signedDiff = d.durationSec - adNameExpectedSec;
        const absDiff = Math.abs(signedDiff);
        const diffFormatted = formatSignedDiffSeconds(signedDiff);
        const loggedIsTvc = isTvcType(d.adType);
        const tvcTolerance = Math.max(0, Number(settings.tvcDurationToleranceSec ?? 0));

        if (loggedIsTvc && absDiff > tvcTolerance) {
          findings.push({
            id: `f_${findingSeq++}`,
            dailyRecordId: d.id,
            masterRecordId: null,
            adName: d.adName,
            company: d.company,
            channelName: d.channelName,
            adDate: d.adDate,
            telecastTime: d.telecastTime,
            endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
            programName: d.programName,
            masterAdType: 'Pending Master',
            loggedAdType: d.adType || '—',
            expectedDurationSec: adNameExpectedSec,
            expectedDurationFormatted: adNameExpectedFormatted,
            actualDurationSec: d.durationSec,
            actualDurationFormatted: d.durationFormatted,
            durationDiffSec: signedDiff,
            durationDiffFormatted: diffFormatted,
            appearanceCount,
            issueCategory: 'TVC Duration Mismatch',
            severity: settings.severityOverrides.tvcDuration,
            reviewStatus: 'Pending',
            explanation: `Expected duration ${adNameExpectedSec}s extracted from Ad_Name "${d.adName}", logged ${d.durationSec}s (deviation of ${absDiff}s exceeds TVC tolerance of ${tvcTolerance}s).`,
            expectedValue: `${adNameExpectedSec}s`,
            actualValue: `${d.durationSec}s`,
            sourceFile: d.sourceFile,
            sheetName: d.sheetName,
            excelRow: d.excelRow,
            relatedRecordIds: [d.id],
          });
        } else if (!loggedIsTvc && absDiff > settings.nonTvcDurationToleranceSec) {
          findings.push({
            id: `f_${findingSeq++}`,
            dailyRecordId: d.id,
            masterRecordId: null,
            adName: d.adName,
            company: d.company,
            channelName: d.channelName,
            adDate: d.adDate,
            telecastTime: d.telecastTime,
            endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
            programName: d.programName,
            masterAdType: 'Pending Master',
            loggedAdType: d.adType || '—',
            expectedDurationSec: adNameExpectedSec,
            expectedDurationFormatted: adNameExpectedFormatted,
            actualDurationSec: d.durationSec,
            actualDurationFormatted: d.durationFormatted,
            durationDiffSec: signedDiff,
            durationDiffFormatted: diffFormatted,
            appearanceCount,
            issueCategory: 'Non-TVC Duration Warning',
            severity: settings.severityOverrides.nonTvcDuration,
            reviewStatus: 'Pending',
            explanation: `Expected duration ${adNameExpectedSec}s extracted from Ad_Name "${d.adName}", logged ${d.durationSec}s (deviation of ${absDiff}s exceeds tolerance of ${settings.nonTvcDurationToleranceSec}s).`,
            expectedValue: `${adNameExpectedSec}s`,
            actualValue: `${d.durationSec}s`,
            sourceFile: d.sourceFile,
            sheetName: d.sheetName,
            excelRow: d.excelRow,
            relatedRecordIds: [d.id],
          });
        }
      }
      continue;
    }

    const pKey = buildPrimaryKey(d.channelName, d.company, d.adName, caseSensitive);
    let masterCandidates = primaryIndex.get(pKey);
    let channelMismatch = false;

    if (!masterCandidates) {
      const sKey = buildSecondaryKey(d.company, d.adName, caseSensitive);
      const fallbackCandidates = secondaryIndex.get(sKey);
      if (fallbackCandidates && fallbackCandidates.length > 0) {
        masterCandidates = fallbackCandidates;
        channelMismatch = true;
      }
    }

    if (!masterCandidates || masterCandidates.length === 0) {
      d.matchStatus = 'unmatched';
      d.masterRecordId = null;
      unmatchedCount++;
      const adNameExpectedSec = extractExpectedDurationFromAdName(d.adName);
      const unmatchedDiffSec =
        adNameExpectedSec !== null && d.durationSec !== null ? d.durationSec - adNameExpectedSec : null;

      findings.push({
        id: `f_${findingSeq++}`,
        dailyRecordId: d.id,
        masterRecordId: null,
        adName: d.adName || '(Missing Ad_Name)',
        company: d.company,
        channelName: d.channelName || '(Missing Channel)',
        adDate: d.adDate,
        telecastTime: d.telecastTime,
        endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
        programName: d.programName,
        masterAdType: 'Unmatched',
        loggedAdType: d.adType || '—',
        expectedDurationSec: adNameExpectedSec,
        expectedDurationFormatted:
          adNameExpectedSec !== null ? formatSecondsToHms(adNameExpectedSec) : '—',
        actualDurationSec: d.durationSec,
        actualDurationFormatted: d.durationFormatted,
        durationDiffSec: unmatchedDiffSec,
        durationDiffFormatted:
          unmatchedDiffSec !== null ? formatSignedDiffSeconds(unmatchedDiffSec) : '—',
        appearanceCount,
        issueCategory: 'Unmatched Advertisement',
        severity: settings.severityOverrides.unmatched,
        reviewStatus: 'Pending',
        explanation: `No strict normalized exact match found in Master dataset for "${d.company || '(Blank)'} — ${d.adName}".`,
        expectedValue: 'Present in Master dataset',
        actualValue: `${d.channelName} · ${d.company || '(Blank)'} · ${d.adName}`,
        sourceFile: d.sourceFile,
        sheetName: d.sheetName,
        excelRow: d.excelRow,
        relatedRecordIds: [d.id],
      });
      continue;
    }

    const master = selectBestMasterCandidate(masterCandidates, d, caseSensitive);
    d.masterRecordId = master.id;
    if (channelMismatch) {
      d.matchStatus = 'channel_mismatch';
      channelMismatchCount++;
      findings.push({
        id: `f_${findingSeq++}`,
        dailyRecordId: d.id,
        masterRecordId: master.id,
        adName: d.adName,
        company: d.company,
        channelName: d.channelName,
        adDate: d.adDate,
        telecastTime: d.telecastTime,
        endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
        programName: d.programName,
        masterAdType: master.adType,
        loggedAdType: d.adType,
        expectedDurationSec: master.durationSec,
        expectedDurationFormatted: master.durationFormatted,
        actualDurationSec: d.durationSec,
        actualDurationFormatted: d.durationFormatted,
        durationDiffSec:
          master.durationSec !== null && d.durationSec !== null ? d.durationSec - master.durationSec : null,
        durationDiffFormatted:
          master.durationSec !== null && d.durationSec !== null
            ? `${d.durationSec - master.durationSec >= 0 ? '+' : ''}${d.durationSec - master.durationSec}s`
            : '—',
        appearanceCount,
        issueCategory: 'Channel Mismatch',
        severity: settings.severityOverrides.channelMismatch,
        reviewStatus: 'Pending',
        explanation: `Advertisement matched on Company and Ad_Name, but aired on "${d.channelName}" instead of Master channel "${master.channelName}".`,
        expectedValue: master.channelName,
        actualValue: d.channelName,
        sourceFile: d.sourceFile,
        sheetName: d.sheetName,
        excelRow: d.excelRow,
        relatedRecordIds: [d.id],
      });
    } else {
      d.matchStatus = 'matched';
      matchedCount++;
    }

    // Check A: Advertisement Type Mismatch
    const masterTypeNorm = normalizeText(master.adType, caseSensitive);
    const dailyTypeNorm = normalizeText(d.adType, caseSensitive);
    if (masterTypeNorm !== dailyTypeNorm) {
      findings.push({
        id: `f_${findingSeq++}`,
        dailyRecordId: d.id,
        masterRecordId: master.id,
        adName: d.adName,
        company: d.company,
        channelName: d.channelName,
        adDate: d.adDate,
        telecastTime: d.telecastTime,
        endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
        programName: d.programName,
        masterAdType: master.adType,
        loggedAdType: d.adType,
        expectedDurationSec: master.durationSec,
        expectedDurationFormatted: master.durationFormatted,
        actualDurationSec: d.durationSec,
        actualDurationFormatted: d.durationFormatted,
        durationDiffSec:
          master.durationSec !== null && d.durationSec !== null ? d.durationSec - master.durationSec : null,
        durationDiffFormatted:
          master.durationSec !== null && d.durationSec !== null
            ? `${d.durationSec - master.durationSec >= 0 ? '+' : ''}${d.durationSec - master.durationSec}s`
            : '—',
        appearanceCount,
        issueCategory: 'Type Mismatch',
        severity: settings.severityOverrides.typeMismatch,
        reviewStatus: 'Pending',
        explanation: `Master Ad_Type is "${master.adType}", but daily monitoring report logged it as "${d.adType}".`,
        expectedValue: master.adType,
        actualValue: d.adType || '(Empty)',
        sourceFile: d.sourceFile,
        sheetName: d.sheetName,
        excelRow: d.excelRow,
        relatedRecordIds: [d.id],
      });
    }

    // Check B: Duration Mismatch (STRICTLY governed by MASTER Ad_Type)
    const masterIsTvc = isTvcType(master.adType);
    if (!d.durationValid || d.durationSec === null) {
      findings.push({
        id: `f_${findingSeq++}`,
        dailyRecordId: d.id,
        masterRecordId: master.id,
        adName: d.adName,
        company: d.company,
        channelName: d.channelName,
        adDate: d.adDate,
        telecastTime: d.telecastTime,
        endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
        programName: d.programName,
        masterAdType: master.adType,
        loggedAdType: d.adType,
        expectedDurationSec: master.durationSec,
        expectedDurationFormatted: master.durationFormatted,
        actualDurationSec: null,
        actualDurationFormatted: d.durationRaw || 'Missing',
        durationDiffSec: null,
        durationDiffFormatted: 'Invalid',
        appearanceCount,
        issueCategory: 'Malformed Duration',
        severity: masterIsTvc ? 'critical' : settings.severityOverrides.malformedDuration,
        reviewStatus: 'Pending',
        explanation: `Daily duration value "${d.durationRaw || '(empty)'}" is malformed or missing (${d.durationError ?? 'parse error'}).`,
        expectedValue: master.durationFormatted,
        actualValue: d.durationRaw || '(Empty)',
        sourceFile: d.sourceFile,
        sheetName: d.sheetName,
        excelRow: d.excelRow,
        relatedRecordIds: [d.id],
      });
    } else if (master.durationSec !== null) {
      const signedDiff = d.durationSec - master.durationSec;
      const absDiff = Math.abs(signedDiff);
      const diffFormatted = `${signedDiff >= 0 ? '+' : ''}${signedDiff}s`;

      if (masterIsTvc) {
        const tvcTolerance = Math.max(0, Number(settings.tvcDurationToleranceSec ?? 0));
        if (absDiff > tvcTolerance) {
          findings.push({
            id: `f_${findingSeq++}`,
            dailyRecordId: d.id,
            masterRecordId: master.id,
            adName: d.adName,
            company: d.company,
            channelName: d.channelName,
            adDate: d.adDate,
            telecastTime: d.telecastTime,
            endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
            programName: d.programName,
            masterAdType: master.adType,
            loggedAdType: d.adType,
            expectedDurationSec: master.durationSec,
            expectedDurationFormatted: master.durationFormatted,
            actualDurationSec: d.durationSec,
            actualDurationFormatted: d.durationFormatted,
            durationDiffSec: signedDiff,
            durationDiffFormatted: diffFormatted,
            appearanceCount,
            issueCategory: 'TVC Duration Mismatch',
            severity: settings.severityOverrides.tvcDuration,
            reviewStatus: 'Pending',
            explanation: `Master Ad_Type is TVC (${tvcTolerance}s tolerance). Expected ${master.durationSec}s (${master.durationFormatted}), logged ${d.durationSec}s (${d.durationFormatted}) — deviation of ${absDiff}s.${masterTypeNorm !== dailyTypeNorm ? ` Note: Daily report logged type as "${d.adType}", but TVC rules still apply from Master.` : ''}`,
            expectedValue: `${master.durationFormatted} (${master.durationSec}s)`,
            actualValue: `${d.durationFormatted} (${d.durationSec}s)`,
            sourceFile: d.sourceFile,
            sheetName: d.sheetName,
            excelRow: d.excelRow,
            relatedRecordIds: [d.id],
          });
        }
      } else if (absDiff > settings.nonTvcDurationToleranceSec) {
        findings.push({
          id: `f_${findingSeq++}`,
          dailyRecordId: d.id,
          masterRecordId: master.id,
          adName: d.adName,
          company: d.company,
          channelName: d.channelName,
          adDate: d.adDate,
          telecastTime: d.telecastTime,
          endTime: computeEndTimeFromStartAndDuration(d.telecastSeconds, d.durationSec),
          programName: d.programName,
          masterAdType: master.adType,
          loggedAdType: d.adType,
          expectedDurationSec: master.durationSec,
          expectedDurationFormatted: master.durationFormatted,
          actualDurationSec: d.durationSec,
          actualDurationFormatted: d.durationFormatted,
          durationDiffSec: signedDiff,
          durationDiffFormatted: diffFormatted,
          appearanceCount,
          issueCategory: 'Non-TVC Duration Warning',
          severity: settings.severityOverrides.nonTvcDuration,
          reviewStatus: 'Pending',
          explanation: `Non-TVC (${master.adType}) duration deviation of ${absDiff}s exceeds configured tolerance of ${settings.nonTvcDurationToleranceSec}s.`,
          expectedValue: `${master.durationFormatted} (${master.durationSec}s)`,
          actualValue: `${d.durationFormatted} (${d.durationSec}s)`,
          sourceFile: d.sourceFile,
          sheetName: d.sheetName,
          excelRow: d.excelRow,
          relatedRecordIds: [d.id],
        });
      }
    }
  }

  // Check C: Low-Quantity & Single-Appearance Detection
  onProgress?.(72, 'Checking Low-Quantity frequency...');
  const masterLookupByRecordId = new Map<string, MasterRecord>();
  for (const m of masterRecords) masterLookupByRecordId.set(m.id, m);

  // Build deduplicated similarity candidate pools for Single Appearance typo hints
  const masterSimCandidates: SimilarityCandidate[] = [];
  const seenMasterSim = new Set<string>();
  for (const m of masterRecords) {
    if (!m.adName) continue;
    const key = `${normalizeText(m.company)}||${normalizeText(m.adName)}`;
    if (seenMasterSim.has(key)) continue;
    seenMasterSim.add(key);
    masterSimCandidates.push(
      buildSimilarityCandidate({
        adName: m.adName,
        company: m.company,
        adType: m.adType,
        durationSec: m.durationSec,
        source: 'Master',
        sameDaySpots: 0,
      })
    );
  }

  const sameDayMultiCandidatesByDate = new Map<string, SimilarityCandidate[]>();
  for (const wholeGroup of wholeDayGroups.values()) {
    if (wholeGroup.length < 2) continue;
    const rep = wholeGroup[0];
    if (!rep.adName || !rep.adDate) continue;
    let datePool = sameDayMultiCandidatesByDate.get(rep.adDate);
    if (!datePool) {
      datePool = [];
      sameDayMultiCandidatesByDate.set(rep.adDate, datePool);
    }
    datePool.push(
      buildSimilarityCandidate({
        adName: rep.adName,
        company: rep.company,
        adType: rep.adType,
        durationSec: rep.durationSec,
        source: 'Same-Day Ads',
        sameDaySpots: wholeGroup.length,
      })
    );
  }

  for (const group of appearanceGroups.values()) {
    const count = group.length;
    if (count > settings.lowQuantityThreshold) continue;
    const rep = group[0];
    if (!rep.adName || !rep.channelName) continue;

    const wholeDayKey = `${rep.adDate}||${normalizeText(rep.company, caseSensitive)}||${normalizeText(rep.adName, caseSensitive)}`;
    const wholeDayCount = wholeDayGroups.get(wholeDayKey)?.length ?? count;
    const isSingle = wholeDayCount <= settings.singleAppearanceThreshold;
    const category: QcIssueCategory = isSingle ? 'Single Appearance' : 'Low Quantity';
    const severity: QcSeverity = isSingle
      ? settings.severityOverrides.singleAppearance
      : settings.severityOverrides.lowQuantity;
    const master = rep.masterRecordId ? masterLookupByRecordId.get(rep.masterRecordId) ?? null : null;
    const expectedDurSec = master?.durationSec ?? extractExpectedDurationFromAdName(rep.adName);
    const expectedDurFormatted =
      expectedDurSec !== null ? formatSecondsToHms(expectedDurSec) : '—';
    const diffSec =
      expectedDurSec !== null && rep.durationSec !== null ? rep.durationSec - expectedDurSec : null;

    let similarMatches: SimilarAdMatch[] | undefined;
    if (isSingle) {
      const sameDayPool = sameDayMultiCandidatesByDate.get(rep.adDate) ?? [];
      const matches = computeSimilarAdMatches(rep.adName, rep.company, [
        ...sameDayPool,
        ...masterSimCandidates,
      ]);
      if (matches.length > 0) {
        similarMatches = matches;
      }
    }

    findings.push({
      id: `f_${findingSeq++}`,
      dailyRecordId: rep.id,
      masterRecordId: rep.masterRecordId,
      adName: rep.adName,
      company: rep.company,
      channelName: rep.channelName,
      adDate: rep.adDate,
      telecastTime: rep.telecastTime,
      endTime: computeEndTimeFromStartAndDuration(rep.telecastSeconds, rep.durationSec),
      programName: rep.programName,
      masterAdType: master?.adType ?? (hasMaster ? 'Unmatched' : 'Pending Master'),
      loggedAdType: rep.adType,
      expectedDurationSec: expectedDurSec,
      expectedDurationFormatted: expectedDurFormatted,
      actualDurationSec: rep.durationSec,
      actualDurationFormatted: rep.durationFormatted,
      durationDiffSec: diffSec,
      durationDiffFormatted: diffSec !== null ? formatSignedDiffSeconds(diffSec) : '—',
      appearanceCount: count,
      issueCategory: category,
      severity,
      reviewStatus: 'Pending',
      explanation: isSingle
        ? `Advertisement appeared only ${wholeDayCount} time in the whole day on ${rep.adDate} (channel: ${rep.channelName}; single-occurrence threshold <= ${settings.singleAppearanceThreshold}).`
        : `Advertisement appeared only ${count} time${count === 1 ? '' : 's'} on ${rep.channelName} on ${rep.adDate} (low-quantity threshold <= ${settings.lowQuantityThreshold}${wholeDayCount > count ? `; ${wholeDayCount} spots total across all channels on ${rep.adDate}` : ''}).`,
      expectedValue: `> ${settings.lowQuantityThreshold} spots`,
      actualValue: `${count} spot${count === 1 ? '' : 's'}`,
      sourceFile: rep.sourceFile,
      sheetName: rep.sheetName,
      excelRow: rep.excelRow,
      relatedRecordIds: group.map((g) => g.id),
      similarMatches,
    });
  }

  // Check D: Duplicate Entry Detection (same entry at same time in same channel & date)
  onProgress?.(82, 'Detecting duplicate entries...');
  for (const group of dupGroups.values()) {
    if (group.length < 2) continue;

    // Sort by telecastSeconds (nulls last)
    const sorted = [...group].sort((a, b) => {
      if (a.telecastSeconds === null && b.telecastSeconds === null) return a.excelRow - b.excelRow;
      if (a.telecastSeconds === null) return 1;
      if (b.telecastSeconds === null) return -1;
      return a.telecastSeconds - b.telecastSeconds;
    });

    const appearanceCount = group.length;

    for (let i = 0; i < sorted.length - 1; i++) {
      const a = sorted[i];
      const b = sorted[i + 1];
      if (a.adDate !== b.adDate) continue;

      const sameTime =
        a.telecastSeconds !== null && b.telecastSeconds !== null
          ? a.telecastSeconds === b.telecastSeconds
          : Boolean(a.telecastTime && b.telecastTime && a.telecastTime === b.telecastTime);

      if (sameTime) {
        const master = b.masterRecordId ? masterLookupByRecordId.get(b.masterRecordId) ?? null : null;
        const expectedDurSec =
          master?.durationSec ?? extractExpectedDurationFromAdName(b.adName) ?? a.durationSec;
        const expectedDurFormatted =
          expectedDurSec !== null ? formatSecondsToHms(expectedDurSec) : a.durationFormatted;
        findings.push({
          id: `f_${findingSeq++}`,
          dailyRecordId: b.id,
          masterRecordId: b.masterRecordId,
          adName: b.adName,
          company: b.company,
          channelName: b.channelName,
          adDate: b.adDate,
          telecastTime: b.telecastTime,
          endTime: computeEndTimeFromStartAndDuration(b.telecastSeconds, b.durationSec),
          programName: b.programName,
          masterAdType: master?.adType ?? (hasMaster ? 'Unmatched' : 'Pending Master'),
          loggedAdType: b.adType,
          expectedDurationSec: expectedDurSec,
          expectedDurationFormatted: expectedDurFormatted,
          actualDurationSec: b.durationSec,
          actualDurationFormatted: b.durationFormatted,
          durationDiffSec: 0,
          durationDiffFormatted: '0s gap',
          appearanceCount,
          issueCategory: 'Exact Duplicate',
          severity: settings.severityOverrides.exactDuplicate,
          reviewStatus: 'Pending',
          explanation: `Duplicate entry: same entry ("${b.company || '(Blank)'} — ${b.adName}") at the same time (${b.telecastTime}) in the same channel (${b.channelName}) as ${a.sourceFile} row ${a.excelRow}.`,
          expectedValue: `1 entry at ${a.telecastTime}`,
          actualValue: `Duplicate at ${b.telecastTime} (Row ${b.excelRow})`,
          sourceFile: b.sourceFile,
          sheetName: b.sheetName,
          excelRow: b.excelRow,
          relatedRecordIds: [a.id, b.id],
        });
      }
    }
  }

  // Check E: Cross-Date Analysis
  onProgress?.(92, 'Running Cross-Date & Midnight Boundary analysis...');
  const crossDate = computeCrossDateAnalysis(dailyRecords, dailyFiles, settings);

  onProgress?.(100, 'QC validation complete.');
  return {
    dailyRecords,
    findings,
    crossDate,
    matchedCount,
    unmatchedCount,
    channelMismatchCount,
  };
}

export function computeCrossDateAnalysis(
  dailyRecords: DailyRecord[],
  dailyFiles: DailyFileSummary[],
  settings: QcSettings,
  filters?: CrossDateFilters
): CrossDateAnalysisResult {
  const caseSensitive = settings.matchingMode === 'strict_exact_case_sensitive';
  const dateSet = new Set<string>();
  const allChannels = new Set<string>();
  const allBrands = new Set<string>();
  const allAdTypes = new Set<string>();

  for (const r of dailyRecords) {
    if (r.dateValid && r.adDate) dateSet.add(r.adDate);
    if (r.channelName) allChannels.add(r.channelName);
    if (r.company) allBrands.add(r.company);
    if (r.adType) allAdTypes.add(r.adType);
  }

  const filtered = dailyRecords.filter((r) => {
    if (filters?.dateFrom && r.adDate < filters.dateFrom) return false;
    if (filters?.dateTo && r.adDate > filters.dateTo) return false;
    if (filters?.channels?.length && !filters.channels.includes(r.channelName)) return false;
    if (filters?.brands?.length) {
      const matchesBrand = isBlankCompanyValue(r.company)
        ? filters.brands.includes(BLANK_COMPANY_OPTION)
        : filters.brands.includes(r.company);
      if (!matchesBrand) return false;
    }
    if (filters?.adTypes?.length && !filters.adTypes.includes(r.adType)) return false;
    if (filters?.adName && !normalizeText(r.adName).includes(normalizeText(filters.adName))) return false;
    return true;
  });

  const channelFrequencies: CrossDateChannelFrequency[] = [];
  const adFrequencies: CrossDateAdFrequency[] = [];

  // 3. Cross-file duplicates, midnight boundary duplicates, and date/timestamp anomalies
  const anomalies: CrossDateAnomaly[] = [];
  let anomalySeq = 1;

  // Group by (channel, company, adName) for cross-file & midnight boundary checks
  const byAdChannel = new Map<string, DailyRecord[]>();
  for (const r of filtered) {
    if (!r.dateValid || !r.timeValid || r.telecastSeconds === null) {
      anomalies.push({
        id: `cd_${anomalySeq++}`,
        type: 'Date/Timestamp Consistency',
        severity: 'warning',
        adName: r.adName || '(Missing Ad_Name)',
        company: r.company || '(Missing Company)',
        channelName: r.channelName || '(Missing Channel)',
        dateA: r.adDateRaw || '(Missing)',
        timeA: r.telecastTime || '(Missing)',
        fileA: r.sourceFile,
        rowA: r.excelRow,
        details: !r.dateValid
          ? `Malformed or missing Ad_Date "${r.adDateRaw}"`
          : `Malformed or missing Telecast_Time "${r.telecastTime}"`,
      });
      continue;
    }

    const k = `${normalizeText(r.channelName, caseSensitive)}||${normalizeText(r.company, caseSensitive)}||${normalizeText(r.adName, caseSensitive)}`;
    let list = byAdChannel.get(k);
    if (!list) {
      list = [];
      byAdChannel.set(k, list);
    }
    list.push(r);
  }

  for (const group of byAdChannel.values()) {
    if (group.length < 2) continue;
    group.sort((a, b) => {
      if (a.adDate !== b.adDate) return a.adDate.localeCompare(b.adDate);
      return (a.telecastSeconds ?? 0) - (b.telecastSeconds ?? 0);
    });

    for (let i = 0; i < group.length - 1; i++) {
      const a = group[i];
      const b = group[i + 1];
      if (a.telecastSeconds === null || b.telecastSeconds === null) continue;

      // Cross-file duplicate on same date, same channel, same entry, same time
      if (a.adDate === b.adDate && a.sourceFile !== b.sourceFile) {
        const delta = Math.abs(b.telecastSeconds - a.telecastSeconds);
        if (delta === 0) {
          anomalies.push({
            id: `cd_${anomalySeq++}`,
            type: 'Cross-File Duplicate',
            severity: delta === 0 ? 'critical' : 'warning',
            adName: a.adName,
            company: a.company,
            channelName: a.channelName,
            dateA: a.adDate,
            timeA: a.telecastTime,
            fileA: a.sourceFile,
            rowA: a.excelRow,
            dateB: b.adDate,
            timeB: b.telecastTime,
            fileB: b.sourceFile,
            rowB: b.excelRow,
            deltaSeconds: delta,
            details: `Spot appears in both "${a.sourceFile}" (row ${a.excelRow} at ${a.telecastTime}) and "${b.sourceFile}" (row ${b.excelRow} at ${b.telecastTime}), ${delta}s apart.`,
          });
        }
      }

      // Midnight boundary check: Date D near 23:59 and Date D+1 near 00:00
      const nextDay = addDaysIso(a.adDate, 1);
      if (nextDay && b.adDate === nextDay) {
        const deltaAcrossMidnight = (86400 - a.telecastSeconds) + b.telecastSeconds;
        if (deltaAcrossMidnight <= Math.max(settings.duplicateToleranceSec, 180)) {
          anomalies.push({
            id: `cd_${anomalySeq++}`,
            type: 'Midnight Boundary Duplicate',
            severity: 'warning',
            adName: a.adName,
            company: a.company,
            channelName: a.channelName,
            dateA: a.adDate,
            timeA: a.telecastTime,
            fileA: a.sourceFile,
            rowA: a.excelRow,
            dateB: b.adDate,
            timeB: b.telecastTime,
            fileB: b.sourceFile,
            rowB: b.excelRow,
            deltaSeconds: deltaAcrossMidnight,
            details: `Midnight rollover pair: ${a.adDate} ${a.telecastTime} (${a.sourceFile} row ${a.excelRow}) and ${b.adDate} ${b.telecastTime} (${b.sourceFile} row ${b.excelRow}) are ${deltaAcrossMidnight}s apart across midnight.`,
          });
        }
      }
    }
  }

  // Also check if an uploaded file spans unexpected multi-day drift (> 2 days)
  for (const f of dailyFiles) {
    if (f.minDate && f.maxDate && f.minDate !== f.maxDate) {
      const start = Date.parse(f.minDate);
      const end = Date.parse(f.maxDate);
      const daysDiff = Math.round((end - start) / 86400000);
      if (daysDiff > 1) {
        anomalies.push({
          id: `cd_${anomalySeq++}`,
          type: 'Date/Timestamp Consistency',
          severity: 'info',
          adName: 'File Date Span',
          company: 'All Brands',
          channelName: f.channels.join(', ') || 'All',
          dateA: f.minDate,
          timeA: '00:00:00',
          fileA: f.filename,
          rowA: 1,
          dateB: f.maxDate,
          timeB: '23:59:59',
          details: `Daily file "${f.filename}" spans ${daysDiff + 1} calendar days (${f.minDate} to ${f.maxDate}). Verify if overnight broadcast rollovers or stray date rows exist.`,
        });
      }
    }
  }

  return {
    dates: Array.from(dateSet).sort(),
    channelFrequencies,
    adFrequencies,
    anomalies: anomalies.slice(0, 2000),
    availableChannels: Array.from(allChannels).sort((a, b) => a.localeCompare(b)),
    availableBrands: Array.from(allBrands).sort((a, b) => a.localeCompare(b)),
    availableAdTypes: Array.from(allAdTypes).sort((a, b) => a.localeCompare(b)),
  };
}

export function filterFindingsList(findings: QcFinding[], filters: FindingsFilters): QcFinding[] {
  const searchNorm = normalizeText(filters.search);
  const adNameNorm = normalizeText(filters.adName);

  return findings.filter((f) => {
    if (filters.dateFrom && f.adDate < filters.dateFrom) return false;
    if (filters.dateTo && f.adDate > filters.dateTo) return false;
    if (filters.channels.length > 0 && !filters.channels.includes(f.channelName)) return false;
    if (filters.brands.length > 0) {
      const matchesBrand = isBlankCompanyValue(f.company)
        ? filters.brands.includes(BLANK_COMPANY_OPTION)
        : filters.brands.includes(f.company);
      if (!matchesBrand) return false;
    }
    if (adNameNorm && !normalizeText(f.adName).includes(adNameNorm)) return false;
    if (filters.masterAdTypes.length > 0 && !filters.masterAdTypes.includes(f.masterAdType)) return false;
    if (filters.loggedAdTypes.length > 0 && !filters.loggedAdTypes.includes(f.loggedAdType)) return false;
    if (filters.issueCategories.length > 0 && !filters.issueCategories.includes(f.issueCategory)) return false;
    if (filters.severities.length > 0 && !filters.severities.includes(f.severity)) return false;
    if (filters.reviewStatuses.length > 0 && !filters.reviewStatuses.includes(f.reviewStatus)) return false;
    if (filters.onlyWithSimilarMatch && (!f.similarMatches || f.similarMatches.length === 0)) {
      return false;
    }
    if (searchNorm) {
      const hay = `${f.adName} ${f.company} ${f.channelName} ${f.programName ?? ''} ${f.issueCategory} ${f.sourceFile}`.toLowerCase();
      if (!hay.includes(searchNorm)) return false;
    }
    return true;
  });
}

const SEVERITY_RANK: Record<QcSeverity, number> = {
  critical: 3,
  warning: 2,
  info: 1,
};

export function queryPaginatedFindings(
  findings: QcFinding[],
  filters: FindingsFilters,
  sort: SortOption,
  page: number,
  pageSize: number
): PaginatedFindingsResult {
  const channels = new Set<string>();
  const brands = new Set<string>();
  const masterTypes = new Set<string>();
  const loggedTypes = new Set<string>();

  for (const f of findings) {
    if (f.channelName) channels.add(f.channelName);
    if (f.company) brands.add(f.company);
    if (f.masterAdType) masterTypes.add(f.masterAdType);
    if (f.loggedAdType) loggedTypes.add(f.loggedAdType);
  }

  // Compute error group counts after all non-category / non-tab-specific filters (channel, brand, severity, search, etc.)
  const scopedWithoutCategory = filterFindingsList(findings, {
    ...filters,
    issueCategories: [],
    onlyWithSimilarMatch: false,
  });

  const catCountsMap = new Map<
    QcIssueCategory,
    { count: number; critical: number; warning: number; info: number }
  >();
  for (const f of scopedWithoutCategory) {
    const entry = catCountsMap.get(f.issueCategory) ?? {
      count: 0,
      critical: 0,
      warning: 0,
      info: 0,
    };
    entry.count++;
    if (f.severity === 'critical') entry.critical++;
    else if (f.severity === 'warning') entry.warning++;
    else entry.info++;
    catCountsMap.set(f.issueCategory, entry);
  }

  const categoryCounts = Array.from(catCountsMap.entries())
    .map(([category, counts]) => ({ category, ...counts }))
    .sort((a, b) => {
      if (b.critical !== a.critical) return b.critical - a.critical;
      if (b.warning !== a.warning) return b.warning - a.warning;
      return b.count - a.count;
    });

  const filtered = scopedWithoutCategory.filter((f) => {
    if (filters.issueCategories.length > 0 && !filters.issueCategories.includes(f.issueCategory)) {
      return false;
    }
    if (filters.onlyWithSimilarMatch && (!f.similarMatches || f.similarMatches.length === 0)) {
      return false;
    }
    return true;
  });

  filtered.sort((a, b) => {
    let cmp = 0;
    switch (sort.field) {
      case 'severity':
        cmp = SEVERITY_RANK[a.severity] - SEVERITY_RANK[b.severity];
        break;
      case 'adDate':
        cmp = a.adDate.localeCompare(b.adDate);
        break;
      case 'adName':
        cmp = a.adName.localeCompare(b.adName);
        break;
      case 'company':
        cmp = a.company.localeCompare(b.company);
        break;
      case 'channelName':
        cmp = a.channelName.localeCompare(b.channelName);
        break;
      case 'issueCategory':
        cmp = a.issueCategory.localeCompare(b.issueCategory);
        break;
      case 'durationDiffSec':
        cmp = (a.durationDiffSec ?? -999999) - (b.durationDiffSec ?? -999999);
        break;
      case 'appearanceCount':
        cmp = a.appearanceCount - b.appearanceCount;
        break;
      case 'reviewStatus':
        cmp = a.reviewStatus.localeCompare(b.reviewStatus);
        break;
    }
    return sort.direction === 'asc' ? cmp : -cmp;
  });

  const totalCount = filtered.length;
  const totalPages = Math.max(1, Math.ceil(totalCount / pageSize));
  const safePage = Math.min(Math.max(1, page), totalPages);
  const start = (safePage - 1) * pageSize;
  const rows = filtered.slice(start, start + pageSize);

  const pageRecordIds = new Set<string>();
  for (const r of rows) {
    pageRecordIds.add(r.dailyRecordId);
  }

  const recordIssueSets = new Map<
    string,
    { categories: Set<QcIssueCategory>; maxSeverity: QcSeverity }
  >();
  for (const f of findings) {
    const linkedIds = new Set<string>([f.dailyRecordId, ...f.relatedRecordIds]);
    for (const rid of linkedIds) {
      if (!pageRecordIds.has(rid)) continue;
      let entry = recordIssueSets.get(rid);
      if (!entry) {
        entry = { categories: new Set(), maxSeverity: f.severity };
        recordIssueSets.set(rid, entry);
      }
      entry.categories.add(f.issueCategory);
      if (SEVERITY_RANK[f.severity] > SEVERITY_RANK[entry.maxSeverity]) {
        entry.maxSeverity = f.severity;
      }
    }
  }

  const multiIssueMap: PaginatedFindingsResult['multiIssueMap'] = {};
  for (const r of rows) {
    const entry = recordIssueSets.get(r.dailyRecordId);
    if (!entry || entry.categories.size <= 1) continue;
    const allCategories = Array.from(entry.categories);
    const otherCategories = allCategories.filter((c) => c !== r.issueCategory);
    if (otherCategories.length > 0) {
      multiIssueMap[r.id] = {
        otherCategories,
        allCategories,
        maxSeverity: entry.maxSeverity,
      };
    }
  }

  return {
    rows,
    totalCount,
    unfilteredIssueTotal: scopedWithoutCategory.length,
    categoryCounts,
    multiIssueMap,
    page: safePage,
    pageSize,
    totalPages,
    availableChannels: Array.from(channels).sort((a, b) => a.localeCompare(b)),
    availableBrands: Array.from(brands).sort((a, b) => a.localeCompare(b)),
    availableMasterAdTypes: Array.from(masterTypes).sort((a, b) => a.localeCompare(b)),
    availableLoggedAdTypes: Array.from(loggedTypes).sort((a, b) => a.localeCompare(b)),
  };
}

export function computeDashboardStats(
  dailyRecords: DailyRecord[],
  findings: QcFinding[],
  filters: DashboardFilters
): DashboardStats {
  const availableChannels = new Set<string>();
  const availableBrands = new Set<string>();
  const availableAdTypes = new Set<string>();
  let minDate = '';
  let maxDate = '';

  for (const r of dailyRecords) {
    if (r.channelName) availableChannels.add(r.channelName);
    if (r.company) availableBrands.add(r.company);
    if (r.adType) availableAdTypes.add(r.adType);
    if (r.dateValid && r.adDate) {
      if (!minDate || r.adDate < minDate) minDate = r.adDate;
      if (!maxDate || r.adDate > maxDate) maxDate = r.adDate;
    }
  }

  const scopedDaily = dailyRecords.filter((r) => {
    if (filters.dateFrom && r.adDate < filters.dateFrom) return false;
    if (filters.dateTo && r.adDate > filters.dateTo) return false;
    if (filters.channels.length > 0 && !filters.channels.includes(r.channelName)) return false;
    if (filters.brands.length > 0) {
      const matchesBrand = isBlankCompanyValue(r.company)
        ? filters.brands.includes(BLANK_COMPANY_OPTION)
        : filters.brands.includes(r.company);
      if (!matchesBrand) return false;
    }
    if (filters.adTypes.length > 0 && !filters.adTypes.includes(r.adType)) return false;
    return true;
  });

  const scopedDailyIds = new Set(scopedDaily.map((r) => r.id));
  const scopedFindings = findings.filter((f) => scopedDailyIds.has(f.dailyRecordId));

  let matchedRecords = 0;
  let unmatchedRecords = 0;
  let channelMismatches = 0;
  const channelSpotMap = new Map<string, { totalSpots: number; issues: number }>();
  const typeSpotMap = new Map<string, { totalSpots: number; issues: number }>();

  for (const r of scopedDaily) {
    if (r.matchStatus === 'matched') matchedRecords++;
    else if (r.matchStatus === 'unmatched') unmatchedRecords++;
    else if (r.matchStatus === 'channel_mismatch') {
      matchedRecords++;
      channelMismatches++;
    }

    const ch = r.channelName || 'Unknown';
    const cEntry = channelSpotMap.get(ch) ?? { totalSpots: 0, issues: 0 };
    cEntry.totalSpots++;
    channelSpotMap.set(ch, cEntry);

    const tp = r.adType || 'Unknown';
    const tEntry = typeSpotMap.get(tp) ?? { totalSpots: 0, issues: 0 };
    tEntry.totalSpots++;
    typeSpotMap.set(tp, tEntry);
  }

  let criticalErrors = 0;
  let warnings = 0;
  let infoFindings = 0;
  let typeMismatches = 0;
  let durationMismatches = 0;
  let singleAppearanceAds = 0;
  let lowQuantityAds = 0;
  let duplicateEntries = 0;

  const catMap = new Map<string, { count: number; critical: number; warning: number }>();

  for (const f of scopedFindings) {
    if (f.severity === 'critical') criticalErrors++;
    else if (f.severity === 'warning') warnings++;
    else infoFindings++;

    if (f.issueCategory === 'Type Mismatch') typeMismatches++;
    if (
      f.issueCategory === 'TVC Duration Mismatch' ||
      f.issueCategory === 'Non-TVC Duration Warning' ||
      f.issueCategory === 'Malformed Duration'
    ) {
      durationMismatches++;
    }
    if (f.issueCategory === 'Single Appearance') singleAppearanceAds++;
    if (f.issueCategory === 'Low Quantity') lowQuantityAds++;
    if (f.issueCategory === 'Exact Duplicate' || f.issueCategory === 'Potential Duplicate') {
      duplicateEntries++;
    }

    const cStat = catMap.get(f.issueCategory) ?? { count: 0, critical: 0, warning: 0 };
    cStat.count++;
    if (f.severity === 'critical') cStat.critical++;
    if (f.severity === 'warning') cStat.warning++;
    catMap.set(f.issueCategory, cStat);

    const ch = f.channelName || 'Unknown';
    const chEntry = channelSpotMap.get(ch);
    if (chEntry) chEntry.issues++;

    const tp = f.loggedAdType || 'Unknown';
    const tpEntry = typeSpotMap.get(tp);
    if (tpEntry) tpEntry.issues++;
  }

  return {
    totalDailyRecords: scopedDaily.length,
    matchedRecords,
    unmatchedRecords,
    criticalErrors,
    warnings,
    infoFindings,
    typeMismatches,
    durationMismatches,
    singleAppearanceAds,
    lowQuantityAds,
    duplicateEntries,
    channelMismatches,
    categoryBreakdown: Array.from(catMap.entries())
      .map(([category, v]) => ({ category, ...v }))
      .sort((a, b) => b.count - a.count),
    channelBreakdown: Array.from(channelSpotMap.entries())
      .map(([channel, v]) => ({ channel, ...v }))
      .sort((a, b) => b.totalSpots - a.totalSpots),
    adTypeBreakdown: Array.from(typeSpotMap.entries())
      .map(([adType, v]) => ({ adType, ...v }))
      .sort((a, b) => b.totalSpots - a.totalSpots),
    availableChannels: Array.from(availableChannels).sort((a, b) => a.localeCompare(b)),
    availableBrands: Array.from(availableBrands).sort((a, b) => a.localeCompare(b)),
    availableAdTypes: Array.from(availableAdTypes).sort((a, b) => a.localeCompare(b)),
    minDate,
    maxDate,
  };
}

export { formatSecondsToHms };
