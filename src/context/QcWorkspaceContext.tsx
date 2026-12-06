import type { User } from 'firebase/auth';
import { onAuthStateChanged, signInWithPopup, signOut } from 'firebase/auth';
import React, { createContext, useCallback, useContext, useEffect, useRef, useState } from 'react';
import { auth, googleProvider, testConnection } from '../firebase/firebaseClient';
import {
  downloadOriginalMasterFile,
  ensureUserProfile,
  loadMasterDatasetFromFirestore,
  loadQcSettingsFromFirestore,
  saveMasterDatasetToFirestore,
  saveQcSettingsToFirestore,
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
  token: string;
  label: string;
  expiresAt: number;
}

export interface PasscodeStatus {
  loading: boolean;
  configured: boolean;
  viaEnv: boolean;
  canSetup: boolean;
}

interface QcWorkspaceContextValue {
  user: User | null;
  passcodeSession: PasscodeSession | null;
  authMode: 'google' | 'passcode' | null;
  isAuthenticated: boolean;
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
  changePasscode: (
    currentPasscode: string,
    newPasscode: string,
    confirmPasscode: string
  ) => Promise<void>;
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
  const localMasterBufferRef = useRef<ArrayBuffer | null>(null);
  const [passcodeStatus, setPasscodeStatus] = useState<PasscodeStatus>({
    loading: true,
    configured: false,
    viaEnv: false,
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

  const refreshPasscodeStatus = useCallback(async () => {
    try {
      const res = await fetch('/api/auth/passcode-status');
      if (!res.ok) {
        throw new Error('Unable to check passcode login status.');
      }
      const data = (await res.json()) as {
        configured?: boolean;
        viaEnv?: boolean;
        canSetup?: boolean;
      };
      setPasscodeStatus({
        loading: false,
        configured: Boolean(data.configured),
        viaEnv: Boolean(data.viaEnv),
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
    testConnection().then((ok) => {
      if (!ok) setFirebaseOffline(true);
    });
  }, []);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, async (nextUser) => {
      setUser(nextUser);
      setAuthReady(true);
      if (!nextUser) {
        if (!passcodeSessionRef.current) {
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
        const [loadedMaster, loadedSettings] = await Promise.all([
          loadMasterDatasetFromFirestore(nextUser.uid, (percent, stage) => {
            setProgress({ active: true, percent, stage });
          }),
          loadQcSettingsFromFirestore(nextUser.uid),
        ]);
        setSettings(loadedSettings);
        setMasterMetadata(loadedMaster.metadata);
        await qcWorker.setMasterData(loadedMaster.records, loadedMaster.metadata);
        setMasterSyncVersion((v) => v + 1);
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
  }, [showNotice]);

  const signInWithGoogle = useCallback(async () => {
    setAuthError(null);
    try {
      if (passcodeSessionRef.current) {
        const token = passcodeSessionRef.current.token;
        setPasscodeSession(null);
        fetch('/api/auth/logout', {
          method: 'POST',
          headers: { Authorization: `Bearer ${token}` },
        }).catch(() => {});
      }
      await signInWithPopup(auth, googleProvider);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : 'Google sign-in failed.');
    }
  }, []);

  const signInWithPasscode = useCallback(async (passcode: string, displayName?: string) => {
    setAuthError(null);
    const res = await fetch('/api/auth/passcode-login', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ passcode, displayName }),
    });
    const data = (await res.json().catch(() => ({}))) as {
      error?: string;
      session?: PasscodeSession;
    };
    if (!res.ok || !data.session) {
      const message = data.error || 'Passcode login failed.';
      setAuthError(message);
      throw new Error(message);
    }
    setPasscodeSession(data.session);
  }, []);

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
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ passcode, confirmPasscode, displayName, autoSignIn }),
      });
      const data = (await res.json().catch(() => ({}))) as {
        error?: string;
        session?: PasscodeSession;
      };
      if (!res.ok) {
        const message = data.error || 'Failed to set up team passcode.';
        setAuthError(message);
        throw new Error(message);
      }
      await refreshPasscodeStatus();
      if (autoSignIn && data.session) {
        setPasscodeSession(data.session);
      } else {
        showNotice('success', 'Team passcode is now active. Share it with your teammate to sign in.');
      }
    },
    [refreshPasscodeStatus, showNotice]
  );

  const changePasscode = useCallback(
    async (currentPasscode: string, newPasscode: string, confirmPasscode: string) => {
      const res = await fetch('/api/auth/change-passcode', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ currentPasscode, newPasscode, confirmPasscode }),
      });
      const data = (await res.json().catch(() => ({}))) as { error?: string };
      if (!res.ok) {
        throw new Error(data.error || 'Failed to update passcode.');
      }
      await refreshPasscodeStatus();
      if (passcodeSessionRef.current) {
        setPasscodeSession(null);
      }
      showNotice(
        'success',
        'Team passcode updated. Previous passcode sessions have been signed out.'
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
      const token = passcodeSessionRef.current.token;
      setPasscodeSession(null);
      localMasterBufferRef.current = null;
      setMasterMetadata(null);
      setSettings({ ...DEFAULT_QC_SETTINGS });
      await qcWorker.setMasterData([], null);
      setMasterSyncVersion((v) => v + 1);
      await fetch('/api/auth/logout', {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}` },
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
        setProgress({ active: true, percent: 45, stage: 'Loading Master dataset into session...' });
        try {
          localMasterBufferRef.current = buffer.slice(0);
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
              `Master dataset "${metadata.filename}" loaded for this session and active Daily QC re-evaluated (${out.totalFindings.toLocaleString()} findings).`
            );
          } else {
            showNotice(
              'success',
              `Master dataset "${metadata.filename}" (${metadata.totalRecords.toLocaleString()} records) loaded for this session.`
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
      const localBuf = localMasterBufferRef.current;
      if (!localBuf) {
        showNotice('error', 'No local Master file buffer available in this session.');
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
          showNotice(
            'success',
            user
              ? 'QC settings saved and analysis refreshed.'
              : 'QC settings applied for this session and analysis refreshed.'
          );
        } finally {
          setProgress({ active: false, percent: 0, stage: '' });
        }
      } else {
        showNotice('success', user ? 'QC settings saved.' : 'QC settings applied for this session.');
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
