import type { MasterMetadata, MasterRecord, QcSettings } from '../types/qc';
import { DEFAULT_QC_SETTINGS } from '../types/qc';

const DB_NAME = 'broadcast_ad_qc_local_v1';
const DB_VERSION = 1;
const STORE_NAME = 'workspace';
const KEY_MASTER = 'active_master';
const KEY_SETTINGS = 'qc_settings';

interface StoredLocalMaster {
  metadata: MasterMetadata;
  records: MasterRecord[];
  buffer: ArrayBuffer;
  savedAt: string;
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB is unavailable in this browser.'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error('Failed to open local workspace store.'));
  });
}

async function idbGet<T>(key: string): Promise<T | null> {
  try {
    const db = await openDb();
    return await new Promise<T | null>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(key);
      req.onsuccess = () => resolve((req.result as T | undefined) ?? null);
      req.onerror = () => reject(req.error);
      tx.oncomplete = () => db.close();
    });
  } catch {
    return null;
  }
}

async function idbSet<T>(key: string, value: T): Promise<void> {
  const db = await openDb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    store.put(value, key);
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => {
      db.close();
      reject(tx.error ?? new Error('Failed to save to local workspace store.'));
    };
  });
}

export async function loadLocalMasterDataset(): Promise<{
  metadata: MasterMetadata | null;
  records: MasterRecord[];
  buffer: ArrayBuffer | null;
}> {
  const stored = await idbGet<StoredLocalMaster>(KEY_MASTER);
  if (!stored || !stored.metadata || !Array.isArray(stored.records)) {
    return { metadata: null, records: [], buffer: null };
  }
  return {
    metadata: stored.metadata,
    records: stored.records,
    buffer: stored.buffer ?? null,
  };
}

export async function saveLocalMasterDataset(
  metadata: MasterMetadata,
  records: MasterRecord[],
  buffer: ArrayBuffer
): Promise<void> {
  await idbSet<StoredLocalMaster>(KEY_MASTER, {
    metadata,
    records,
    buffer: buffer.slice(0),
    savedAt: new Date().toISOString(),
  });
}

export async function loadLocalQcSettings(): Promise<QcSettings> {
  const stored = await idbGet<Partial<QcSettings>>(KEY_SETTINGS);
  if (!stored) return { ...DEFAULT_QC_SETTINGS };
  return {
    ...DEFAULT_QC_SETTINGS,
    ...stored,
    tvcDurationToleranceSec: Math.max(
      0,
      Number(stored.tvcDurationToleranceSec ?? DEFAULT_QC_SETTINGS.tvcDurationToleranceSec) || 0
    ),
    severityOverrides: {
      ...DEFAULT_QC_SETTINGS.severityOverrides,
      ...(stored.severityOverrides ?? {}),
    },
    programConfig: {
      ...DEFAULT_QC_SETTINGS.programConfig,
      ...(stored.programConfig ?? {}),
    },
  };
}

export async function saveLocalQcSettings(settings: QcSettings): Promise<void> {
  await idbSet<QcSettings>(KEY_SETTINGS, settings);
}
