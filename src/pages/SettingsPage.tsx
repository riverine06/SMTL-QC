import { Eye, EyeOff, KeyRound } from 'lucide-react';
import React, { useEffect, useState } from 'react';
import { MasterDatasetSection } from '../components/MasterDatasetSection';
import { useQcWorkspace } from '../context/QcWorkspaceContext';
import type { QcSettings, QcSeverity } from '../types/qc';
import { DEFAULT_PROGRAM_QC_CONFIG, DEFAULT_QC_SETTINGS } from '../types/qc';

function parseCsvCategories(raw: string): string[] {
  return raw
    .split(',')
    .map((s) => s.trim())
    .filter((s) => s.length > 0)
    .slice(0, 60);
}

export function SettingsPage() {
  const {
    user,
    canManagePasscode,
    settings,
    saveSettings,
    hasRunQc,
    hasRunProgramQc,
    passcodeStatus,
    changePasscode,
  } = useQcWorkspace();
  const [draft, setDraft] = useState<QcSettings>(settings);
  const [recordCatsInput, setRecordCatsInput] = useState(
    settings.programConfig.alwaysRecordCategories.join(', ')
  );
  const [liveCatsInput, setLiveCatsInput] = useState(
    settings.programConfig.alwaysLiveCategories.join(', ')
  );
  const [saving, setSaving] = useState(false);

  const [newPasscode, setNewPasscode] = useState('');
  const [confirmNewPasscode, setConfirmNewPasscode] = useState('');
  const [showNewPasscode, setShowNewPasscode] = useState(false);
  const [passcodeSaving, setPasscodeSaving] = useState(false);
  const [passcodeMsg, setPasscodeMsg] = useState<{ type: 'error' | 'success'; text: string } | null>(
    null
  );

  useEffect(() => {
    setDraft(settings);
    setRecordCatsInput(settings.programConfig.alwaysRecordCategories.join(', '));
    setLiveCatsInput(settings.programConfig.alwaysLiveCategories.join(', '));
  }, [settings]);

  const anyActiveQc = hasRunQc || hasRunProgramQc;

  const handleSave = async () => {
    setSaving(true);
    try {
      const next: QcSettings = {
        ...draft,
        programConfig: {
          ...draft.programConfig,
          alwaysRecordCategories: parseCsvCategories(recordCatsInput),
          alwaysLiveCategories: parseCsvCategories(liveCatsInput),
        },
      };
      await saveSettings(next, anyActiveQc);
    } finally {
      setSaving(false);
    }
  };

  const handleReset = async () => {
    setSaving(true);
    try {
      const defaults: QcSettings = {
        ...DEFAULT_QC_SETTINGS,
        programConfig: { ...DEFAULT_PROGRAM_QC_CONFIG },
      };
      setDraft(defaults);
      setRecordCatsInput(defaults.programConfig.alwaysRecordCategories.join(', '));
      setLiveCatsInput(defaults.programConfig.alwaysLiveCategories.join(', '));
      await saveSettings(defaults, anyActiveQc);
    } finally {
      setSaving(false);
    }
  };

  const handlePasscodeAction = async (e: React.FormEvent) => {
    e.preventDefault();
    setPasscodeMsg(null);
    if (newPasscode.trim().length < 4) {
      setPasscodeMsg({ type: 'error', text: 'Password must be at least 4 characters.' });
      return;
    }
    if (newPasscode !== confirmNewPasscode) {
      setPasscodeMsg({ type: 'error', text: 'Password confirmation does not match.' });
      return;
    }
    setPasscodeSaving(true);
    try {
      await changePasscode(newPasscode, confirmNewPasscode);
      setPasscodeMsg({
        type: 'success',
        text: 'Team password updated. Anyone signing in with the password must now use the new password.',
      });
      setNewPasscode('');
      setConfirmNewPasscode('');
    } catch (err) {
      setPasscodeMsg({
        type: 'error',
        text: err instanceof Error ? err.message : 'Unable to update password.',
      });
    } finally {
      setPasscodeSaving(false);
    }
  };

  return (
    <div className="space-y-8 max-w-5xl">
      <div>
        <h2 className="text-lg font-semibold text-slate-900">Settings &amp; Master Data</h2>
        <p className="text-xs text-slate-500">
          Manage Master Advertisement Excel, QC thresholds, Program rules, and team passcode access.
        </p>
      </div>

      {/* Master Advertisement Upload & Table */}
      <MasterDatasetSection />

      {/* QC Engine Settings */}
      <div className="space-y-3">
        <div>
          <h3 className="text-base font-semibold text-slate-900">QC Engine Settings</h3>
          <p className="text-xs text-slate-500">
            {user
              ? 'Thresholds, tolerances, matching strictness, and severity overrides persisted in Firestore.'
              : 'Thresholds, tolerances, matching strictness, and severity overrides saved persistently in this browser.'}
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-5 text-xs">
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <div>
            <label className="block font-medium text-slate-800 mb-1">
              Single-Appearance Threshold
            </label>
            <input
              type="number"
              min={1}
              max={10}
              value={draft.singleAppearanceThreshold}
              onChange={(e) =>
                setDraft({
                  ...draft,
                  singleAppearanceThreshold: Math.max(1, Number(e.target.value) || 1),
                })
              }
              className="w-full px-3 py-2 font-mono bg-white border border-slate-200 rounded"
            />
            <p className="text-[11px] text-slate-500 mt-1">
              Default: 1 spot in the whole day (date/brand/ad across all channels).
            </p>
          </div>

          <div>
            <label className="block font-medium text-slate-800 mb-1">
              Low-Quantity Threshold
            </label>
            <input
              type="number"
              min={1}
              max={20}
              value={draft.lowQuantityThreshold}
              onChange={(e) =>
                setDraft({
                  ...draft,
                  lowQuantityThreshold: Math.max(1, Number(e.target.value) || 2),
                })
              }
              className="w-full px-3 py-2 font-mono bg-white border border-slate-200 rounded"
            />
            <p className="text-[11px] text-slate-500 mt-1">
              Default: ≤ 2 spots triggers Low Quantity warning.
            </p>
          </div>

          <div>
            <label className="block font-medium text-slate-800 mb-1">
              TVC Duration Tolerance (seconds)
            </label>
            <input
              type="number"
              min={0}
              max={600}
              value={draft.tvcDurationToleranceSec}
              onChange={(e) =>
                setDraft({
                  ...draft,
                  tvcDurationToleranceSec: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="w-full px-3 py-2 font-mono bg-white border border-slate-200 rounded"
            />
            <p className="text-[11px] text-slate-500 mt-1">
              Default: 0s (strict exact). Set &gt; 0 to allow ±N seconds on TVC spots.
            </p>
          </div>

          <div>
            <label className="block font-medium text-slate-800 mb-1">
              Non-TVC Duration Tolerance (seconds)
            </label>
            <input
              type="number"
              min={0}
              max={600}
              value={draft.nonTvcDurationToleranceSec}
              onChange={(e) =>
                setDraft({
                  ...draft,
                  nonTvcDurationToleranceSec: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="w-full px-3 py-2 font-mono bg-white border border-slate-200 rounded"
            />
            <p className="text-[11px] text-slate-500 mt-1">
              Tolerance applied to non-TVC spots (L-Shape, Popup, Scroll, etc.).
            </p>
          </div>

          <div>
            <label className="block font-medium text-slate-800 mb-1">
              Duplicate Detection Tolerance (seconds)
            </label>
            <input
              type="number"
              min={0}
              max={3600}
              value={draft.duplicateToleranceSec}
              onChange={(e) =>
                setDraft({
                  ...draft,
                  duplicateToleranceSec: Math.max(0, Number(e.target.value) || 0),
                })
              }
              className="w-full px-3 py-2 font-mono bg-white border border-slate-200 rounded"
            />
            <p className="text-[11px] text-slate-500 mt-1">
              Time window for flagging Potential Duplicates.
            </p>
          </div>
        </div>

        <div className="pt-4 border-t border-slate-200 space-y-3">
          <h3 className="text-sm font-semibold text-slate-900">Advertisement Matching</h3>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block font-medium text-slate-800 mb-1">Matching Mode</label>
              <select
                value={draft.matchingMode}
                onChange={(e) =>
                  setDraft({
                    ...draft,
                    matchingMode: e.target.value as QcSettings['matchingMode'],
                  })
                }
                className="w-full px-3 py-2 bg-white border border-slate-200 rounded"
              >
                <option value="strict_exact">Strict Normalized Exact (Case-Insensitive)</option>
                <option value="strict_exact_case_sensitive">Strict Exact (Case-Sensitive)</option>
              </select>
            </div>
            <div>
              <label className="block font-medium text-slate-800 mb-1">
                Matching Sensitivity ({draft.fuzzySensitivity}%)
              </label>
              <input
                type="range"
                min={80}
                max={100}
                value={draft.fuzzySensitivity}
                onChange={(e) =>
                  setDraft({ ...draft, fuzzySensitivity: Number(e.target.value) })
                }
                className="w-full accent-blue-600 mt-2"
              />
            </div>
          </div>
        </div>

        <div className="pt-4 border-t border-slate-200 space-y-3">
          <h3 className="text-sm font-semibold text-slate-900">QC Severity Overrides</h3>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            {(
              [
                ['typeMismatch', 'Type Mismatch'],
                ['tvcDuration', 'TVC Duration Mismatch'],
                ['nonTvcDuration', 'Non-TVC Duration Warning'],
                ['malformedDuration', 'Malformed Duration'],
                ['channelMismatch', 'Channel Mismatch'],
                ['unmatched', 'Unmatched Advertisement'],
                ['singleAppearance', 'Single Appearance'],
                ['lowQuantity', 'Low Quantity'],
                ['exactDuplicate', 'Exact Duplicate'],
                ['potentialDuplicate', 'Potential Duplicate'],
              ] as const
            ).map(([key, label]) => (
              <div
                key={key}
                className="flex items-center justify-between gap-3 border border-slate-200 rounded px-3 py-2"
              >
                <span className="font-medium text-slate-700">{label}</span>
                <select
                  value={draft.severityOverrides[key]}
                  onChange={(e) =>
                    setDraft({
                      ...draft,
                      severityOverrides: {
                        ...draft.severityOverrides,
                        [key]: e.target.value as QcSeverity,
                      },
                    })
                  }
                  className="px-2 py-1 bg-white border border-slate-200 rounded"
                >
                  <option value="critical">Critical</option>
                  <option value="warning">Warning</option>
                  <option value="info">Info</option>
                </select>
              </div>
            ))}
          </div>
        </div>

        <div className="pt-4 border-t border-slate-200 space-y-4">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">Program QC Rules</h3>
            <p className="text-[11px] text-slate-500">
              Validation limits and Live/Record category rules applied to Program monitoring Excel
              files.
            </p>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block font-medium text-slate-800 mb-1">
                Daily Maximum Program Duration (minutes)
              </label>
              <input
                type="number"
                min={60}
                max={2880}
                value={draft.programConfig.dailyMaxMinutes}
                onChange={(e) =>
                  setDraft({
                    ...draft,
                    programConfig: {
                      ...draft.programConfig,
                      dailyMaxMinutes: Math.max(60, Number(e.target.value) || 1440),
                    },
                  })
                }
                className="w-full px-3 py-2 font-mono bg-white border border-slate-200 rounded"
              />
              <p className="text-[11px] text-slate-500 mt-1">
                Default: 1440 min (24 hours) per channel/date.
              </p>
            </div>

            <div>
              <label className="block font-medium text-slate-800 mb-1">
                Program Overlap Tolerance (seconds)
              </label>
              <input
                type="number"
                min={0}
                max={300}
                value={draft.programConfig.overlapToleranceSec}
                onChange={(e) =>
                  setDraft({
                    ...draft,
                    programConfig: {
                      ...draft.programConfig,
                      overlapToleranceSec: Math.max(0, Number(e.target.value) || 0),
                    },
                  })
                }
                className="w-full px-3 py-2 font-mono bg-white border border-slate-200 rounded"
              />
              <p className="text-[11px] text-slate-500 mt-1">
                Allowed gap/overlap in seconds before flagging slot conflicts (default 0s).
              </p>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block font-medium text-slate-800 mb-1">
                Always-Record Program Categories
              </label>
              <textarea
                rows={3}
                value={recordCatsInput}
                onChange={(e) => setRecordCatsInput(e.target.value)}
                placeholder="Movie, Bangla Movie, Drama, Cartoon..."
                className="w-full px-3 py-2 bg-white border border-slate-200 rounded"
              />
              <p className="text-[11px] text-slate-500 mt-1">
                Comma-separated categories/keywords flagged if logged as Live.
              </p>
            </div>
            <div>
              <label className="block font-medium text-slate-800 mb-1">
                Always-Live Program Categories
              </label>
              <textarea
                rows={3}
                value={liveCatsInput}
                onChange={(e) => setLiveCatsInput(e.target.value)}
                placeholder="News, Bulletin, Headlines..."
                className="w-full px-3 py-2 bg-white border border-slate-200 rounded"
              />
              <p className="text-[11px] text-slate-500 mt-1">
                Comma-separated categories/keywords flagged if logged as Record.
              </p>
            </div>
          </div>
        </div>

        <div className="pt-4 border-t border-slate-200 flex flex-wrap gap-3">
          <button
            type="button"
            disabled={saving}
            onClick={handleSave}
            className="px-4 py-2 font-medium text-white bg-blue-600 rounded hover:bg-blue-700 disabled:opacity-50"
          >
            {saving ? 'Saving...' : anyActiveQc ? 'Save & Re-run Active QC' : 'Save Settings'}
          </button>
          <button
            type="button"
            disabled={saving}
            onClick={handleReset}
            className="px-4 py-2 font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50"
          >
            Reset to Defaults
          </button>
        </div>
        </div>
      </div>

      {/* Team Password Access */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4 text-xs">
        <div className="flex items-start justify-between gap-3">
          <div className="flex items-center gap-2">
            <KeyRound className="w-4 h-4 text-blue-600 shrink-0" />
            <div>
              <h3 className="text-sm font-semibold text-slate-900">Team Password Access</h3>
              <p className="text-[11px] text-slate-500">
                Use the shared team password to sign in anytime from anywhere. Only the owner Gmail
                account can set or change the password.
              </p>
            </div>
          </div>
          <span
            className={`px-2 py-0.5 rounded font-medium text-[11px] whitespace-nowrap ${
              passcodeStatus.configured
                ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                : 'bg-amber-50 text-amber-800 border border-amber-200'
            }`}
          >
            {passcodeStatus.loading
              ? 'Checking...'
              : passcodeStatus.configured
                ? passcodeStatus.hasCustomPasscode
                  ? 'Active · Custom Password'
                  : 'Active'
                : 'Not Set'}
          </span>
        </div>

        {passcodeMsg && (
          <div
            className={`p-3 rounded border text-xs ${
              passcodeMsg.type === 'error'
                ? 'bg-red-50 border-red-200 text-red-800'
                : 'bg-emerald-50 border-emerald-200 text-emerald-800'
            }`}
          >
            {passcodeMsg.text}
          </div>
        )}

        {!user ? (
          <p className="text-slate-600 bg-slate-50 border border-slate-200 rounded p-3">
            You are currently signed in with the team password. Password changes are only available
            while signed in with Gmail.
          </p>
        ) : !canManagePasscode ? (
          <p className="text-slate-600 bg-slate-50 border border-slate-200 rounded p-3">
            Only the authorized workspace owner Gmail account can change the team password.
          </p>
        ) : (
          <form onSubmit={handlePasscodeAction} className="space-y-3">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 max-w-xl">
              <div>
                <label className="block font-medium text-slate-800 mb-1">
                  {passcodeStatus.configured ? 'New Team Password' : 'Set Team Password'}
                </label>
                <div className="relative">
                  <input
                    type={showNewPasscode ? 'text' : 'password'}
                    value={newPasscode}
                    onChange={(e) => setNewPasscode(e.target.value)}
                    autoComplete="new-password"
                    placeholder="At least 4 characters"
                    className="w-full pl-3 pr-9 py-2 bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
                    required
                  />
                  <button
                    type="button"
                    onClick={() => setShowNewPasscode((s) => !s)}
                    aria-label={showNewPasscode ? 'Hide password' : 'Show password'}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                  >
                    {showNewPasscode ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
              </div>
              <div>
                <label className="block font-medium text-slate-800 mb-1">
                  Confirm New Password
                </label>
                <input
                  type={showNewPasscode ? 'text' : 'password'}
                  value={confirmNewPasscode}
                  onChange={(e) => setConfirmNewPasscode(e.target.value)}
                  autoComplete="new-password"
                  placeholder="Re-enter password"
                  className="w-full px-3 py-2 bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
                  required
                />
              </div>
            </div>

            <button
              type="submit"
              disabled={passcodeSaving}
              className="px-4 py-2 font-medium text-white bg-slate-900 rounded hover:bg-slate-800 disabled:opacity-50"
            >
              {passcodeSaving
                ? 'Saving...'
                : passcodeStatus.configured
                  ? 'Change Team Password'
                  : 'Set Team Password'}
            </button>
          </form>
        )}
      </div>
    </div>
  );
}
