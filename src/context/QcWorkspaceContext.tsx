import type { User } from 'firebase/auth';
import { onAuthStateChanged, signInWithPopup, signOut } from 'firebase/auth';
import React, { createContext, useCallback, useContext, useEffect, useRef, useState } from 'react';
import { auth, googleProvider, testConnection } from '../firebase/firebaseClient';
import {
  downloadOriginalMasterFile,
  ensureUserProfile,
  loadMasterDatasetFromFirestore,
  loadQcSettingsFromFirestore,
  loadTeamPasscodeHashFromFirestore,
  saveMasterDatasetToFirestore,
  saveQcSettingsToFirestore,
  saveTeamPasscodeHashToFirestore,
  type TeamPasscodeHashRecord,
} from '../firebase/masterStore';
import type { DailyParseResult } from '../engine/excelParser';
import type { ProgramParseResult } from '../engine/programQcEngine';
import type {
  ColumnVisibilityState,
  CrossDateFilters,
  DailyFileSummary,
  DashboardFilters,
  FindingsFilters,
  MasterMetadata,
  MasterRecord,
  ProgramQcFilters,
  QcSettings,
  SortOption,
} from '../types/qc';
import { DEFAULT_COLUMN_VISIBILITY, DEFAULT_QC_SETTINGS } from '../types/qc';
import { qcWorker } from '../workers/qcWorkerClient';
import {
  loadLocalMasterDataset,
  loadLocalQcSettings,
  saveLocalMasterDataset,
  saveLocalQcSettings,
} from '../utils/localWorkspaceStore';

export interface QueuedDailyItem {
  fileId: string;
  filename: string;
  parsed: DailyParseResult;
}

export interface LoadedProgramFile {
  fileId: string;
  filename: string;
  parsed: ProgramParseResult;
}

export const DEFAULT_DASHBOARD_FILTERS: DashboardFilters = {
  dateFrom: '',
  dateTo: '',
  channels: [],
  adTypes: [],
  brands: [],
};

export const DEFAULT_FINDINGS_FILTERS: FindingsFilters = {
  search: '',
  dateFrom: '',
  dateTo: '',
  channels: [],
  brands: [],
  adName: '',
  masterAdTypes: [],
  loggedAdTypes: [],
  issueCategories: [],
  severities: [],
  reviewStatuses: [],
};

export const DEFAULT_CROSS_DATE_FILTERS: CrossDateFilters = {
  dateFrom: '',
  dateTo: '',
  channels: [],
  brands: [],
  adName: '',
  adTypes: [],
  programCategories: [],
  analysisCategory: 'all',
  frequencyThreshold: 1,
};

export const DEFAULT_SORT_OPTION: SortOption = {
  field: 'severity',
  direction: 'desc',
};

export const DEFAULT_PROGRAM_FILTERS: ProgramQcFilters = {
  search: '',
  dateFrom: '',
  dateTo: '',
  channels: [],
  categories: [],
  issueCategories: [],
  severities: [],
  reviewStatuses: [],
};

export interface QcRunSummary {
  totalDailyRecords: number;
  totalFindings: number;
  matchedCount: number;
  unmatchedCount: number;
  channelMismatchCount: number;
  ranAt: string;
}

interface ProgressState {
  active: boolean;
  percent: number;
  stage: string;
}

export interface PasscodeSession {
  label: string;
  permanent: true;
}

export interface PasscodeStatus {
  loading: boolean;
  configured: boolean;
  viaEnv: boolean;
  hasCustomPasscode: boolean;
  canSetup: boolean;
}

interface QcWorkspaceContextValue {
  user: User | null;
  passcodeSession: PasscodeSession | null;
  authMode: 'google' | 'passcode' | null;
  isAuthenticated: boolean;
  canManagePasscode: boolean;
  passcodeStatus: PasscodeStatus;
  refreshPasscodeStatus: () => Promise<void>;
  authReady: boolean;
  authError: string | null;
  firebaseOffline: boolean;
  signInWithGoogle: () => Promise<void>;
  signInWithPasscode: (passcode: string, displayName?: string) => Promise<void>;
  setupPasscode: (
    passcode: string,
    confirmPasscode: string,
    displayName?: string,
    autoSignIn?: boolean
  ) => Promise<void>;
  changePasscode: (newPasscode: string, confirmPasscode: string) => Promise<void>;
  logout: () => Promise<void>;

  masterMetadata: MasterMetadata | null;
  masterBootstrapping: boolean;
  masterSyncVersion: number;
  commitMasterDataset: (
    metadata: MasterMetadata,
    records: MasterRecord[],
    buffer: ArrayBuffer
  ) => Promise<void>;
  downloadMasterOriginal: () => Promise<void>;

  dailyFiles: DailyFileSummary[];
  setDailyFiles: React.Dispatch<React.SetStateAction<DailyFileSummary[]>>;
  queuedDailyFiles: QueuedDailyItem[];
  setQueuedDailyFiles: React.Dispatch<React.SetStateAction<QueuedDailyItem[]>>;
  hasRunQc: boolean;
  setHasRunQc: React.Dispatch<React.SetStateAction<boolean>>;
  qcRunSummary: QcRunSummary | null;
  setQcRunSummary: React.Dispatch<React.SetStateAction<QcRunSummary | null>>;
  qcDataVersion: number;
  bumpQcDataVersion: () => void;
  setQcExecutionResult: (summary: QcRunSummary) => void;

  settings: QcSettings;
  saveSettings: (next: QcSettings, rerunIfActive?: boolean) => Promise<void>;

  dashboardFilters: DashboardFilters;
  setDashboardFilters: React.Dispatch<React.SetStateAction<DashboardFilters>>;

  findingsFilters: FindingsFilters;
  setFindingsFilters: React.Dispatch<React.SetStateAction<FindingsFilters>>;

  findingsSort: SortOption;
  setFindingsSort: React.Dispatch<React.SetStateAction<SortOption>>;

  columnVisibility: ColumnVisibilityState;
  setColumnVisibility: React.Dispatch<React.SetStateAction<ColumnVisibilityState>>;

  crossDateFilters: CrossDateFilters;
  setCrossDateFilters: React.Dispatch<React.SetStateAction<CrossDateFilters>>;

  masterFilterState: { search: string; brand: string; adType: string };
  setMasterFilterState: React.Dispatch<
    React.SetStateAction<{ search: string; brand: string; adType: string }>
  >;

  hasRunProgramQc: boolean;
  setHasRunProgramQc: React.Dispatch<React.SetStateAction<boolean>>;
  loadedProgramFiles: LoadedProgramFile[];
  setLoadedProgramFiles: React.Dispatch<React.SetStateAction<LoadedProgramFile[]>>;
  programDataVersion: number;
  bumpProgramDataVersion: () => void;
  programFilters: ProgramQcFilters;
  setProgramFilters: React.Dispatch<React.SetStateAction<ProgramQcFilters>>;

  rightPanelOpen: boolean;
  setRightPanelOpen: React.Dispatch<React.SetStateAction<boolean>>;

  progress: ProgressState;
  setProgress: React.Dispatch<React.SetStateAction<ProgressState>>;

  statusNotice: { type: 'success' | 'error' | 'info'; text: string } | null;
  showNotice: (type: 'success' | 'error' | 'info', text: string) => void;
  clearNotice: () => void;

  clearWorkspace: () => Promise<void>;
}

const QcWorkspaceContext = createContext<QcWorkspaceContextValue | null>(null);

export function QcWorkspaceProvider({ children }: { children: React.ReactNode }) {
  const [user, setUser] = useState<User | null>(null);
  const [passcodeSession, setPasscodeSession] = useState<PasscodeSession | null>(null);
  const passcodeSessionRef = useRef<PasscodeSession | null>(null);
  const firebaseAuthCheckedRef = useRef(false);
  const passcodeAuthCheckedRef = useRef(false);
  const localMasterBufferRef = useRef<ArrayBuffer | null>(null);
  const [canManagePasscode, setCanManagePasscode] = useState(false);
  const [passcodeStatus, setPasscodeStatus] = useState<PasscodeStatus>({
    loading: true,
    configured: false,
    viaEnv: false,
    hasCustomPasscode: false,
    canSetup: false,
  });
  const [authReady, setAuthReady] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [firebaseOffline, setFirebaseOffline] = useState(false);

  useEffect(() => {
    passcodeSessionRef.current = passcodeSession;
  }, [passcodeSession]);

  const [masterMetadata, setMasterMetadata] = useState<MasterMetadata | null>(null);
  const [masterBootstrapping, setMasterBootstrapping] = useState(false);
  const [masterSyncVersion, setMasterSyncVersion] = useState(0);

  const [dailyFiles, setDailyFiles] = useState<DailyFileSummary[]>([]);
  const [queuedDailyFiles, setQueuedDailyFiles] = useState<QueuedDailyItem[]>([]);
  const [hasRunQc, setHasRunQc] = useState(false);
  const [qcRunSummary, setQcRunSummary] = useState<QcRunSummary | null>(null);
  const [qcDataVersion, setQcDataVersion] = useState(0);

  const [settings, setSettings] = useState<QcSettings>({ ...DEFAULT_QC_SETTINGS });
  const [dashboardFilters, setDashboardFilters] = useState<DashboardFilters>({
    ...DEFAULT_DASHBOARD_FILTERS,
  });
  const [findingsFilters, setFindingsFilters] = useState<FindingsFilters>({
    ...DEFAULT_FINDINGS_FILTERS,
  });
  const [findingsSort, setFindingsSort] = useState<SortOption>({ ...DEFAULT_SORT_OPTION });
  const [columnVisibility, setColumnVisibility] = useState<ColumnVisibilityState>({
    ...DEFAULT_COLUMN_VISIBILITY,
  });
  const [crossDateFilters, setCrossDateFilters] = useState<CrossDateFilters>({
    ...DEFAULT_CROSS_DATE_FILTERS,
  });
  const [masterFilterState, setMasterFilterState] = useState({
    search: '',
    brand: '',
    adType: '',
  });
  const [hasRunProgramQc, setHasRunProgramQc] = useState(false);
  const [loadedProgramFiles, setLoadedProgramFiles] = useState<LoadedProgramFile[]>([]);
  const [programDataVersion, setProgramDataVersion] = useState(0);
  const [programFilters, setProgramFilters] = useState<ProgramQcFilters>({
    ...DEFAULT_PROGRAM_FILTERS,
  });

  const bumpProgramDataVersion = useCallback(() => {
    setProgramDataVersion((v) => v + 1);
  }, []);

  const [rightPanelOpen, setRightPanelOpen] = useState(true);
  const [progress, setProgress] = useState<ProgressState>({
    active: false,
    percent: 0,
    stage: '',
  });
  const [statusNotice, setStatusNotice] = useState<{
    type: 'success' | 'error' | 'info';
    text: string;
  } | null>(null);

  const showNotice = useCallback((type: 'success' | 'error' | 'info', text: string) => {
    setStatusNotice({ type, text });
  }, []);

  const clearNotice = useCallback(() => {
    setStatusNotice(null);
  }, []);

  const bumpQcDataVersion = useCallback(() => {
    setQcDataVersion((v) => v + 1);
  }, []);

  const hydrateLocalPasscodeWorkspace = useCallback(async () => {
    if (auth.currentUser) return;
    setMasterBootstrapping(true);
    try {
      const [localMaster, localSettings] = await Promise.all([
        loadLocalMasterDataset(),
        loadLocalQcSettings(),
      ]);
      setSettings(localSettings);
      localMasterBufferRef.current = localMaster.buffer;
      setMasterMetadata(localMaster.metadata);
      await qcWorker.setMasterData(localMaster.records, localMaster.metadata);
      setMasterSyncVersion((v) => v + 1);
    } finally {
      setMasterBootstrapping(false);
    }
  }, []);

  const refreshPasscodeStatus = useCallback(async () => {
    try {
      const res = await fetch('/api/auth/passcode-status', { credentials: 'include' });
      if (!res.ok) {
        throw new Error('Unable to check passcode login status.');
      }
      const data = (await res.json()) as {
        configured?: boolean;
        viaEnv?: boolean;
        hasCustomPasscode?: boolean;
        canSetup?: boolean;
      };
      setPasscodeStatus({
        loading: false,
        configured: Boolean(data.configured),
        viaEnv: Boolean(data.viaEnv),
        hasCustomPasscode: Boolean(data.hasCustomPasscode),
        canSetup: Boolean(data.canSetup),
      });
    } catch {
      setPasscodeStatus((prev) => ({ ...prev, loading: false }));
    }
  }, []);

  useEffect(() => {
    refreshPasscodeStatus();
  }, [refreshPasscodeStatus]);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const res = await fetch('/api/auth/session', { credentials: 'include' });
        if (res.ok) {
          const data = (await res.json()) as {
            authenticated?: boolean;
            label?: string;
            permanent?: boolean;
          };
          if (!cancelled && data.authenticated) {
            const restored: PasscodeSession = {
              label: data.label || 'Team Member',
              permanent: true,
            };
            passcodeSessionRef.current = restored;
            setPasscodeSession(restored);
            if (!auth.currentUser) {
              await hydrateLocalPasscodeWorkspace();
            }
          }
        }
      } catch {
        // Ignore transient network errors during initial auth probe.
      } finally {
        if (!cancelled) {
          passcodeAuthCheckedRef.current = true;
          if (firebaseAuthCheckedRef.current) {
            setAuthReady(true);
          }
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [hydrateLocalPasscodeWorkspace]);

  useEffect(() => {
    testConnection().then((ok) => {
      if (!ok) setFirebaseOffline(true);
    });
  }, []);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, async (nextUser) => {
      firebaseAuthCheckedRef.current = true;
      setUser(nextUser);
      if (passcodeAuthCheckedRef.current) {
        setAuthReady(true);
      }
      if (!nextUser) {
        setCanManagePasscode(false);
        if (passcodeAuthCheckedRef.current && !passcodeSessionRef.current) {
          setMasterMetadata(null);
          localMasterBufferRef.current = null;
          await qcWorker.setMasterData([], null);
          setMasterSyncVersion((v) => v + 1);
        }
        return;
      }

      setMasterBootstrapping(true);
      try {
        await ensureUserProfile(nextUser);
        const [loadedMaster, loadedSettings, idToken] = await Promise.all([
          loadMasterDatasetFromFirestore(nextUser.uid, (percent, stage) => {
            setProgress({ active: true, percent, stage });
          }),
          loadQcSettingsFromFirestore(nextUser.uid),
          nextUser.getIdToken(),
        ]);
        setSettings(loadedSettings);
        setMasterMetadata(loadedMaster.metadata);
        await qcWorker.setMasterData(loadedMaster.records, loadedMaster.metadata);
        setMasterSyncVersion((v) => v + 1);

        try {
          const ownerRes = await fetch('/api/auth/owner-status', {
            credentials: 'include',
            headers: {
              Authorization: `Bearer ${idToken}`,
            },
          });
          if (ownerRes.ok) {
            const ownerData = (await ownerRes.json()) as { canManagePasscode?: boolean };
            const isOwnerUser = Boolean(ownerData.canManagePasscode);
            setCanManagePasscode(isOwnerUser);
            if (isOwnerUser) {
              const savedHash = await loadTeamPasscodeHashFromFirestore(nextUser.uid);
              if (savedHash) {
                await fetch('/api/auth/sync-passcode', {
                  method: 'POST',
                  credentials: 'include',
                  headers: {
                    'Content-Type': 'application/json',
                    'X-Requested-With': 'XMLHttpRequest',
                    Authorization: `Bearer ${idToken}`,
                  },
                  body: JSON.stringify(savedHash),
                });
                await refreshPasscodeStatus();
              }
            }
          }
        } catch {
          setCanManagePasscode(false);
        }
      } catch (err) {
        showNotice(
          'error',
          err instanceof Error ? err.message : 'Failed to load persistent Master data from Firestore.'
        );
      } finally {
        setMasterBootstrapping(false);
        setProgress({ active: false, percent: 0, stage: '' });
      }
    });
    return () => unsub();
  }, [refreshPasscodeStatus, showNotice]);

  const signInWithGoogle = useCallback(async () => {
    setAuthError(null);
    try {
      if (passcodeSessionRef.current) {
        passcodeSessionRef.current = null;
        setPasscodeSession(null);
        fetch('/api/auth/logout', {
          method: 'POST',
          credentials: 'include',
          headers: { 'X-Requested-With': 'XMLHttpRequest' },
        }).catch(() => {});
      }
      await signInWithPopup(auth, googleProvider);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : 'Google sign-in failed.');
    }
  }, []);

  const signInWithPasscode = useCallback(
    async (passcode: string, displayName?: string) => {
      setAuthError(null);
      const res = await fetch('/api/auth/passcode-login', {
        method: 'POST',
        credentials: 'include',
        headers: {
          'Content-Type': 'application/json',
          'X-Requested-With': 'XMLHttpRequest',
        },
        body: JSON.stringify({ passcode, displayName }),
      });
      const data = (await res.json().catch(() => ({}))) as {
        error?: string;
        auth?: PasscodeSession;
      };
      if (!res.ok || !data.auth) {
        const message = data.error || 'Passcode login failed.';
        setAuthError(message);
        throw new Error(message);
      }
      passcodeSessionRef.current = data.auth;
      setPasscodeSession(data.auth);
      await hydrateLocalPasscodeWorkspace();
    },
    [hydrateLocalPasscodeWorkspace]
  );

  const setupPasscode = useCallback(
    async (
      passcode: string,
      confirmPasscode: string,
      displayName?: string,
      autoSignIn = true
    ) => {
      setAuthError(null);
      const res = await fetch('/api/auth/setup-passcode', {
        method: 'POST',
        credentials: 'include',
        headers: {
          'Content-Type': 'application/json',
          'X-Requested-With': 'XMLHttpRequest',
        },
        body: JSON.stringify({ passcode, confirmPasscode, displayName, autoSignIn }),
      });
      const data = (await res.json().catch(() => ({}))) as {
        error?: string;
        auth?: PasscodeSession;
      };
      if (!res.ok) {
        const message = data.error || 'Failed to set up team passcode.';
        setAuthError(message);
        throw new Error(message);
      }
      await refreshPasscodeStatus();
      if (autoSignIn && data.auth) {
        passcodeSessionRef.current = data.auth;
        setPasscodeSession(data.auth);
        await hydrateLocalPasscodeWorkspace();
      } else {
        showNotice(
          'success',
          'Team passcode saved permanently. It will remain active until changed.'
        );
      }
    },
    [hydrateLocalPasscodeWorkspace, refreshPasscodeStatus, showNotice]
  );

  const changePasscode = useCallback(
    async (newPasscode: string, confirmPasscode: string) => {
      const currentUser = auth.currentUser;
      if (!currentUser) {
        throw new Error('Sign in with Gmail to change the team password.');
      }
      const idToken = await currentUser.getIdToken();
      const res = await fetch('/api/auth/change-passcode', {
        method: 'POST',
        credentials: 'include',
        headers: {
          'Content-Type': 'application/json',
          'X-Requested-With': 'XMLHttpRequest',
          Authorization: `Bearer ${idToken}`,
        },
        body: JSON.stringify({ newPasscode, confirmPasscode }),
      });
      const data = (await res.json().catch(() => ({}))) as {
        error?: string;
        record?: TeamPasscodeHashRecord;
      };
      if (!res.ok) {
        throw new Error(data.error || 'Failed to update password.');
      }
      if (data.record) {
        await saveTeamPasscodeHashToFirestore(currentUser.uid, data.record);
      }
      await refreshPasscodeStatus();
      showNotice(
        'success',
        'Team password updated. Previous password logins have been signed out and must use the new password.'
      );
    },
    [refreshPasscodeStatus, showNotice]
  );

  const logout = useCallback(async () => {
    await qcWorker.clearWorkspace();
    setDailyFiles([]);
    setQueuedDailyFiles([]);
    setHasRunQc(false);
    setQcRunSummary(null);
    setQcDataVersion((v) => v + 1);
    setHasRunProgramQc(false);
    setLoadedProgramFiles([]);
    setProgramDataVersion((v) => v + 1);
    setAuthError(null);

    if (passcodeSessionRef.current) {
      passcodeSessionRef.current = null;
      setPasscodeSession(null);
      localMasterBufferRef.current = null;
      setMasterMetadata(null);
      setSettings({ ...DEFAULT_QC_SETTINGS });
      await qcWorker.setMasterData([], null);
      setMasterSyncVersion((v) => v + 1);
      await fetch('/api/auth/logout', {
        method: 'POST',
        credentials: 'include',
        headers: { 'X-Requested-With': 'XMLHttpRequest' },
      }).catch(() => {});
    }

    if (auth.currentUser) {
      await signOut(auth);
    }
  }, []);

  const commitMasterDataset = useCallback(
    async (metadata: MasterMetadata, records: MasterRecord[], buffer: ArrayBuffer) => {
      if (!user && !passcodeSession) {
        throw new Error('Authentication required to save Master dataset.');
      }

      if (!user && passcodeSession) {
        setProgress({ active: true, percent: 45, stage: 'Saving Master dataset...' });
        try {
          const bufferCopy = buffer.slice(0);
          localMasterBufferRef.current = bufferCopy;
          await saveLocalMasterDataset(metadata, records, bufferCopy);
          await qcWorker.setMasterData(records, metadata);
          setMasterMetadata(metadata);
          setMasterSyncVersion((v) => v + 1);
          if (hasRunQc) {
            const out = await qcWorker.rerunQc(settings, (percent, stage) =>
              setProgress({ active: true, percent, stage })
            );
            setQcRunSummary({ ...out, ranAt: new Date().toISOString() });
            setQcDataVersion((v) => v + 1);
            showNotice(
              'success',
              `Master dataset "${metadata.filename}" saved persistently and active Daily QC re-evaluated (${out.totalFindings.toLocaleString()} findings).`
            );
          } else {
            showNotice(
              'success',
              `Master dataset "${metadata.filename}" (${metadata.totalRecords.toLocaleString()} records) saved persistently.`
            );
          }
        } finally {
          setProgress({ active: false, percent: 0, stage: '' });
        }
        return;
      }

      setProgress({ active: true, percent: 5, stage: 'Saving Master dataset to Firestore...' });
      try {
        const savedMeta = await saveMasterDatasetToFirestore(
          user!.uid,
          metadata,
          records,
          buffer,
          (percent, stage) => setProgress({ active: true, percent, stage })
        );
        await qcWorker.setMasterData(records, savedMeta);
        setMasterMetadata(savedMeta);
        setMasterSyncVersion((v) => v + 1);
        if (hasRunQc) {
          const out = await qcWorker.rerunQc(settings, (percent, stage) =>
            setProgress({ active: true, percent, stage })
          );
          setQcRunSummary({ ...out, ranAt: new Date().toISOString() });
          setQcDataVersion((v) => v + 1);
          showNotice(
            'success',
            `Master dataset "${savedMeta.filename}" saved and active Daily QC re-evaluated (${out.totalFindings.toLocaleString()} findings).`
          );
        } else {
          showNotice(
            'success',
            `Master dataset "${savedMeta.filename}" (${savedMeta.totalRecords.toLocaleString()} records) saved persistently.`
          );
        }
      } finally {
        setProgress({ active: false, percent: 0, stage: '' });
      }
    },
    [user, passcodeSession, hasRunQc, settings, showNotice]
  );

  const downloadMasterOriginal = useCallback(async () => {
    if (!masterMetadata || (!user && !passcodeSession)) return;
    if (!user && passcodeSession) {
      let localBuf = localMasterBufferRef.current;
      if (!localBuf) {
        const stored = await loadLocalMasterDataset();
        localBuf = stored.buffer;
        localMasterBufferRef.current = localBuf;
      }
      if (!localBuf) {
        showNotice('error', 'No saved Master Excel binary was found locally.');
        return;
      }
      const blob = new Blob([localBuf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = masterMetadata.filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      return;
    }

    setProgress({ active: true, percent: 30, stage: 'Downloading original Master Excel...' });
    try {
      const { bytes, filename } = await downloadOriginalMasterFile(user!.uid, masterMetadata);
      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      showNotice(
        'error',
        err instanceof Error ? err.message : 'Could not download original Master Excel file.'
      );
    } finally {
      setProgress({ active: false, percent: 0, stage: '' });
    }
  }, [user, passcodeSession, masterMetadata, showNotice]);

  const setQcExecutionResult = useCallback((summary: QcRunSummary) => {
    setHasRunQc(true);
    setQcRunSummary(summary);
    setFindingsFilters({ ...DEFAULT_FINDINGS_FILTERS });
    setQcDataVersion((v) => v + 1);
  }, []);

  const saveSettings = useCallback(
    async (next: QcSettings, rerunIfActive = false) => {
      if (!user && !passcodeSession) throw new Error('Sign in required to save settings.');
      if (user) {
        await saveQcSettingsToFirestore(user.uid, next);
      } else {
        await saveLocalQcSettings(next);
      }
      setSettings(next);

      if (rerunIfActive && (hasRunQc || hasRunProgramQc)) {
        setProgress({ active: true, percent: 15, stage: 'Re-running QC rules with updated settings...' });
        try {
          if (hasRunQc) {
            const out = await qcWorker.rerunQc(next, (percent, stage) =>
              setProgress({ active: true, percent, stage })
            );
            setQcRunSummary({ ...out, ranAt: new Date().toISOString() });
            setQcDataVersion((v) => v + 1);
          }
          if (hasRunProgramQc) {
            await qcWorker.rerunProgramQc(next.programConfig, (percent, stage) =>
              setProgress({ active: true, percent, stage })
            );
            setProgramDataVersion((v) => v + 1);
          }
          showNotice('success', 'QC settings saved and analysis refreshed.');
        } finally {
          setProgress({ active: false, percent: 0, stage: '' });
        }
      } else {
        showNotice('success', 'QC settings saved.');
      }
    },
    [user, passcodeSession, hasRunQc, hasRunProgramQc, showNotice]
  );

  const clearWorkspace = useCallback(async () => {
    await qcWorker.clearWorkspace();
    setDailyFiles([]);
    setQueuedDailyFiles([]);
    setHasRunQc(false);
    setQcRunSummary(null);
    setDashboardFilters({ ...DEFAULT_DASHBOARD_FILTERS });
    setFindingsFilters({ ...DEFAULT_FINDINGS_FILTERS });
    setCrossDateFilters({ ...DEFAULT_CROSS_DATE_FILTERS });
    setFindingsSort({ ...DEFAULT_SORT_OPTION });
    setQcDataVersion((v) => v + 1);
    setHasRunProgramQc(false);
    setLoadedProgramFiles([]);
    setProgramFilters({ ...DEFAULT_PROGRAM_FILTERS });
    setProgramDataVersion((v) => v + 1);
    showNotice(
      'info',
      'Temporary daily files, program logs, findings, analysis results, and filters cleared. Active Master dataset preserved.'
    );
  }, [showNotice]);

  return (
    <QcWorkspaceContext.Provider
      value={{
        user,
        passcodeSession,
        authMode: user ? 'google' : passcodeSession ? 'passcode' : null,
        isAuthenticated: Boolean(user || passcodeSession),
        canManagePasscode,
        passcodeStatus,
        refreshPasscodeStatus,
        authReady,
        authError,
        firebaseOffline,
        signInWithGoogle,
        signInWithPasscode,
        setupPasscode,
        changePasscode,
        logout,
        masterMetadata,
        masterBootstrapping,
        masterSyncVersion,
        commitMasterDataset,
        downloadMasterOriginal,
        dailyFiles,
        setDailyFiles,
        queuedDailyFiles,
        setQueuedDailyFiles,
        hasRunQc,
        setHasRunQc,
        qcRunSummary,
        setQcRunSummary,
        qcDataVersion,
        bumpQcDataVersion,
        setQcExecutionResult,
        settings,
        saveSettings,
        dashboardFilters,
        setDashboardFilters,
        findingsFilters,
        setFindingsFilters,
        findingsSort,
        setFindingsSort,
        columnVisibility,
        setColumnVisibility,
        crossDateFilters,
        setCrossDateFilters,
        masterFilterState,
        setMasterFilterState,
        hasRunProgramQc,
        setHasRunProgramQc,
        loadedProgramFiles,
        setLoadedProgramFiles,
        programDataVersion,
        bumpProgramDataVersion,
        programFilters,
        setProgramFilters,
        rightPanelOpen,
        setRightPanelOpen,
        progress,
        setProgress,
        statusNotice,
        showNotice,
        clearNotice,
        clearWorkspace,
      }}
    >
      {children}
    </QcWorkspaceContext.Provider>
  );
}

export function useQcWorkspace(): QcWorkspaceContextValue {
  const ctx = useContext(QcWorkspaceContext);
  if (!ctx) {
    throw new Error('useQcWorkspace must be used inside QcWorkspaceProvider');
  }
  return ctx;
}
