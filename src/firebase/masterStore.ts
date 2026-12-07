import type { User } from 'firebase/auth';
import {
  collection,
  doc,
  getDoc,
  getDocs,
  query,
  serverTimestamp,
  setDoc,
  where,
  writeBatch,
} from 'firebase/firestore';
import type { MasterMetadata, MasterRecord, QcSettings } from '../types/qc';
import { DEFAULT_QC_SETTINGS } from '../types/qc';
import { OperationType, db, handleFirestoreError } from './firebaseClient';

const RECORD_CHUNK_SIZE = 400;
const BASE64_CHUNK_SIZE = 600000;

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunk = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunk) {
    parts.push(String.fromCharCode(...bytes.subarray(i, i + chunk)));
  }
  return btoa(parts.join(''));
}

function base64ToUint8Array(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export async function ensureUserProfile(user: User): Promise<void> {
  const path = `users/${user.uid}`;
  try {
    const ref = doc(db, 'users', user.uid);
    const snap = await getDoc(ref);
    if (!snap.exists()) {
      const displayName = (user.displayName || user.email || 'Analyst').slice(0, 120);
      await setDoc(ref, {
        uid: user.uid,
        displayName,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function loadMasterDatasetFromFirestore(
  uid: string,
  onProgress?: (percent: number, stage: string) => void
): Promise<{ metadata: MasterMetadata | null; records: MasterRecord[] }> {
  const metaPath = `users/${uid}/masterMeta/active`;
  let metadata: MasterMetadata | null = null;
  try {
    onProgress?.(10, 'Checking persistent Master metadata...');
    const metaSnap = await getDoc(doc(db, 'users', uid, 'masterMeta', 'active'));
    if (!metaSnap.exists()) {
      return { metadata: null, records: [] };
    }
    const raw = metaSnap.data();
    metadata = {
      datasetVersion: String(raw.datasetVersion),
      filename: String(raw.filename),
      fileHash: String(raw.fileHash),
      fileSizeBytes: Number(raw.fileSizeBytes),
      sheetName: String(raw.sheetName),
      totalRecords: Number(raw.totalRecords),
      uniqueAdCount: Number(raw.uniqueAdCount),
      uniqueBrandCount: Number(raw.uniqueBrandCount),
      chunkCount: Number(raw.chunkCount),
      fileChunkCount: Number(raw.fileChunkCount),
      adTypeDistribution: (raw.adTypeDistribution as Record<string, number>) ?? {},
      uploadedAt: raw.uploadedAt?.toDate ? raw.uploadedAt.toDate().toISOString() : undefined,
    };
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, metaPath);
  }

  const chunksPath = `users/${uid}/masterChunks`;
  try {
    onProgress?.(40, 'Loading Master advertisement records...');
    const q = query(collection(db, 'users', uid, 'masterChunks'), where('ownerId', '==', uid));
    const snap = await getDocs(q);
    const matchingChunks = snap.docs
      .map((d) => d.data())
      .filter((d) => d.datasetVersion === metadata?.datasetVersion)
      .sort((a, b) => Number(a.chunkIndex) - Number(b.chunkIndex));

    const records: MasterRecord[] = [];
    for (const chunk of matchingChunks) {
      const list = chunk.records as MasterRecord[];
      if (Array.isArray(list)) {
        for (const item of list) {
          records.push(item);
        }
      }
    }

    onProgress?.(100, 'Master dataset restored.');
    return { metadata, records };
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, chunksPath);
  }
}

export async function saveMasterDatasetToFirestore(
  uid: string,
  metadata: MasterMetadata,
  records: MasterRecord[],
  originalBuffer: ArrayBuffer,
  onProgress?: (percent: number, stage: string) => void
): Promise<MasterMetadata> {
  const version = metadata.datasetVersion;
  const totalRecordChunks = Math.ceil(records.length / RECORD_CHUNK_SIZE);
  const base64String = arrayBufferToBase64(originalBuffer);
  const fileSlices: string[] = [];
  for (let i = 0; i < base64String.length; i += BASE64_CHUNK_SIZE) {
    fileSlices.push(base64String.slice(i, i + BASE64_CHUNK_SIZE));
  }

  const finalMeta: MasterMetadata = {
    ...metadata,
    chunkCount: totalRecordChunks,
    fileChunkCount: fileSlices.length,
  };

  // 1. Write new record chunks in batches
  const chunksPath = `users/${uid}/masterChunks`;
  try {
    for (let i = 0; i < totalRecordChunks; i += 10) {
      const batch = writeBatch(db);
      const end = Math.min(i + 10, totalRecordChunks);
      for (let idx = i; idx < end; idx++) {
        const slice = records.slice(idx * RECORD_CHUNK_SIZE, (idx + 1) * RECORD_CHUNK_SIZE);
        const chunkId = `mc_${version}_${idx}`;
        batch.set(doc(db, 'users', uid, 'masterChunks', chunkId), {
          ownerId: uid,
          datasetVersion: version,
          chunkIndex: idx,
          recordCount: slice.length,
          records: slice,
          createdAt: serverTimestamp(),
        });
      }
      await batch.commit();
      onProgress?.(
        15 + Math.round(((i + 10) / Math.max(1, totalRecordChunks)) * 45),
        `Persisting Master records (${Math.min(end * RECORD_CHUNK_SIZE, records.length).toLocaleString()} / ${records.length.toLocaleString()})...`
      );
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, chunksPath);
  }

  // 2. Write original Master Excel binary chunks
  const fileChunksPath = `users/${uid}/masterFileChunks`;
  try {
    for (let i = 0; i < fileSlices.length; i += 5) {
      const batch = writeBatch(db);
      const end = Math.min(i + 5, fileSlices.length);
      for (let idx = i; idx < end; idx++) {
        const chunkId = `mf_${version}_${idx}`;
        batch.set(doc(db, 'users', uid, 'masterFileChunks', chunkId), {
          ownerId: uid,
          datasetVersion: version,
          chunkIndex: idx,
          dataBase64: fileSlices[idx],
          createdAt: serverTimestamp(),
        });
      }
      await batch.commit();
      onProgress?.(
        60 + Math.round(((i + 5) / Math.max(1, fileSlices.length)) * 25),
        'Saving original Master Excel file...'
      );
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, fileChunksPath);
  }

  // 3. Atomically switch active Master metadata pointer
  const metaPath = `users/${uid}/masterMeta/active`;
  try {
    onProgress?.(88, 'Activating Master dataset...');
    await setDoc(doc(db, 'users', uid, 'masterMeta', 'active'), {
      ownerId: uid,
      datasetVersion: version,
      filename: finalMeta.filename.slice(0, 255),
      fileHash: finalMeta.fileHash.slice(0, 128),
      fileSizeBytes: finalMeta.fileSizeBytes,
      sheetName: finalMeta.sheetName.slice(0, 128),
      totalRecords: finalMeta.totalRecords,
      uniqueAdCount: finalMeta.uniqueAdCount,
      uniqueBrandCount: finalMeta.uniqueBrandCount,
      chunkCount: finalMeta.chunkCount,
      fileChunkCount: finalMeta.fileChunkCount,
      adTypeDistribution: finalMeta.adTypeDistribution,
      uploadedAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, metaPath);
  }

  // 4. Clean up superseded version chunks so only the active Master remains
  try {
    onProgress?.(94, 'Cleaning superseded Master chunks...');
    const oldChunksSnap = await getDocs(
      query(collection(db, 'users', uid, 'masterChunks'), where('ownerId', '==', uid))
    );
    const staleChunks = oldChunksSnap.docs.filter((d) => d.data().datasetVersion !== version);
    for (let i = 0; i < staleChunks.length; i += 20) {
      const batch = writeBatch(db);
      staleChunks.slice(i, i + 20).forEach((d) => batch.delete(d.ref));
      await batch.commit();
    }

    const oldFileSnap = await getDocs(
      query(collection(db, 'users', uid, 'masterFileChunks'), where('ownerId', '==', uid))
    );
    const staleFiles = oldFileSnap.docs.filter((d) => d.data().datasetVersion !== version);
    for (let i = 0; i < staleFiles.length; i += 20) {
      const batch = writeBatch(db);
      staleFiles.slice(i, i + 20).forEach((d) => batch.delete(d.ref));
      await batch.commit();
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, chunksPath);
  }

  onProgress?.(100, 'Master dataset active.');
  return { ...finalMeta, uploadedAt: new Date().toISOString() };
}

export async function downloadOriginalMasterFile(
  uid: string,
  metadata: MasterMetadata
): Promise<{ bytes: Uint8Array; filename: string }> {
  const path = `users/${uid}/masterFileChunks`;
  try {
    const q = query(collection(db, 'users', uid, 'masterFileChunks'), where('ownerId', '==', uid));
    const snap = await getDocs(q);
    const slices = snap.docs
      .map((d) => d.data())
      .filter((d) => d.datasetVersion === metadata.datasetVersion)
      .sort((a, b) => Number(a.chunkIndex) - Number(b.chunkIndex))
      .map((d) => String(d.dataBase64));

    if (slices.length === 0) {
      throw new Error('Original Master Excel binary chunks were not found.');
    }

    const combinedBase64 = slices.join('');
    return {
      bytes: base64ToUint8Array(combinedBase64),
      filename: metadata.filename,
    };
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function loadQcSettingsFromFirestore(uid: string): Promise<QcSettings> {
  const path = `users/${uid}/settings/qcConfig`;
  try {
    const snap = await getDoc(doc(db, 'users', uid, 'settings', 'qcConfig'));
    if (!snap.exists()) {
      return { ...DEFAULT_QC_SETTINGS };
    }
    const raw = snap.data();
    const rawProgram = (raw.programConfig as Record<string, unknown>) ?? {};
    return {
      singleAppearanceThreshold: Number(raw.singleAppearanceThreshold ?? DEFAULT_QC_SETTINGS.singleAppearanceThreshold),
      lowQuantityThreshold: Number(raw.lowQuantityThreshold ?? DEFAULT_QC_SETTINGS.lowQuantityThreshold),
      tvcDurationToleranceSec: Math.max(
        0,
        Number(raw.tvcDurationToleranceSec ?? DEFAULT_QC_SETTINGS.tvcDurationToleranceSec)
      ),
      nonTvcDurationToleranceSec: Number(raw.nonTvcDurationToleranceSec ?? DEFAULT_QC_SETTINGS.nonTvcDurationToleranceSec),
      duplicateToleranceSec: Number(raw.duplicateToleranceSec ?? DEFAULT_QC_SETTINGS.duplicateToleranceSec),
      matchingMode: raw.matchingMode === 'strict_exact_case_sensitive' ? 'strict_exact_case_sensitive' : 'strict_exact',
      fuzzySensitivity: Number(raw.fuzzySensitivity ?? DEFAULT_QC_SETTINGS.fuzzySensitivity),
      severityOverrides: {
        ...DEFAULT_QC_SETTINGS.severityOverrides,
        ...(raw.severityOverrides ?? {}),
      },
      programConfig: {
        dailyMaxMinutes: Number(rawProgram.dailyMaxMinutes ?? DEFAULT_QC_SETTINGS.programConfig.dailyMaxMinutes),
        overlapToleranceSec: Number(rawProgram.overlapToleranceSec ?? DEFAULT_QC_SETTINGS.programConfig.overlapToleranceSec),
        alwaysRecordCategories: Array.isArray(rawProgram.alwaysRecordCategories)
          ? (rawProgram.alwaysRecordCategories as string[])
          : [...DEFAULT_QC_SETTINGS.programConfig.alwaysRecordCategories],
        alwaysLiveCategories: Array.isArray(rawProgram.alwaysLiveCategories)
          ? (rawProgram.alwaysLiveCategories as string[])
          : [...DEFAULT_QC_SETTINGS.programConfig.alwaysLiveCategories],
      },
    };
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

export async function saveQcSettingsToFirestore(uid: string, settings: QcSettings): Promise<void> {
  const path = `users/${uid}/settings/qcConfig`;
  try {
    await setDoc(doc(db, 'users', uid, 'settings', 'qcConfig'), {
      ownerId: uid,
      singleAppearanceThreshold: settings.singleAppearanceThreshold,
      lowQuantityThreshold: settings.lowQuantityThreshold,
      tvcDurationToleranceSec: Math.max(0, Math.min(600, Number(settings.tvcDurationToleranceSec ?? 0))),
      nonTvcDurationToleranceSec: settings.nonTvcDurationToleranceSec,
      duplicateToleranceSec: settings.duplicateToleranceSec,
      matchingMode: settings.matchingMode,
      fuzzySensitivity: settings.fuzzySensitivity,
      severityOverrides: settings.severityOverrides,
      programConfig: settings.programConfig,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export interface TeamPasscodeHashRecord {
  salt: string;
  hash: string;
  updatedAt: string;
}

export async function loadTeamPasscodeHashFromFirestore(
  uid: string
): Promise<TeamPasscodeHashRecord | null> {
  const path = `users/${uid}/teamAccess/passcode`;
  try {
    const snap = await getDoc(doc(db, 'users', uid, 'teamAccess', 'passcode'));
    if (!snap.exists()) return null;
    const raw = snap.data();
    if (
      typeof raw.salt === 'string' &&
      typeof raw.hash === 'string' &&
      typeof raw.passcodeUpdatedAt === 'string'
    ) {
      return {
        salt: raw.salt,
        hash: raw.hash,
        updatedAt: raw.passcodeUpdatedAt,
      };
    }
    return null;
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

export async function saveTeamPasscodeHashToFirestore(
  uid: string,
  record: TeamPasscodeHashRecord
): Promise<void> {
  const path = `users/${uid}/teamAccess/passcode`;
  try {
    await setDoc(doc(db, 'users', uid, 'teamAccess', 'passcode'), {
      ownerId: uid,
      salt: record.salt,
      hash: record.hash,
      passcodeUpdatedAt: record.updatedAt,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}
