import { Eye, EyeOff, KeyRound, ShieldCheck } from 'lucide-react';
import React, { useState } from 'react';
import { useQcWorkspace } from '../context/QcWorkspaceContext';

export function LoginPage() {
  const {
    signInWithGoogle,
    signInWithPasscode,
    setupPasscode,
    passcodeStatus,
    authError,
  } = useQcWorkspace();

  const [passcode, setPasscode] = useState('');
  const [confirmPasscode, setConfirmPasscode] = useState('');
  const [displayName, setDisplayName] = useState('');
  const [showPasscode, setShowPasscode] = useState(false);
  const [localError, setLocalError] = useState<string | null>(null);
  const [submitting, setSubmitting] = useState(false);

  const isSetupMode = !passcodeStatus.loading && !passcodeStatus.configured && passcodeStatus.canSetup;

  const handlePasscodeSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalError(null);

    const trimmed = passcode.trim();
    if (trimmed.length < 4) {
      setLocalError('Password must be at least 4 characters.');
      return;
    }

    if (isSetupMode && passcode !== confirmPasscode) {
      setLocalError('Password confirmation does not match.');
      return;
    }

    setSubmitting(true);
    try {
      if (isSetupMode) {
        await setupPasscode(passcode, confirmPasscode, displayName, true);
      } else {
        await signInWithPasscode(passcode, displayName);
      }
    } catch (err) {
      setLocalError(err instanceof Error ? err.message : 'Unable to sign in with password.');
    } finally {
      setSubmitting(false);
    }
  };

  const displayError = localError || authError;

  return (
    <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
      <div className="max-w-md w-full bg-white border border-slate-200 rounded-lg p-7 space-y-6">
        <div className="space-y-2">
          <div className="flex items-center gap-2 text-slate-900">
            <ShieldCheck className="w-5 h-5 text-blue-600" />
            <h1 className="text-lg font-bold tracking-tight">Broadcast Ad QC</h1>
          </div>
          <p className="text-sm text-slate-600 leading-relaxed">
            Sign in with the team password anytime from anywhere without Gmail, or sign in with
            Gmail to sync your saved Master dataset and manage the team password.
          </p>
        </div>

        {displayError && (
          <div className="p-3 bg-red-50 border border-red-200 rounded text-xs text-red-800">
            {displayError}
          </div>
        )}

        {/* Password Login / First-Run Setup */}
        <div className="border border-slate-200 rounded-md p-4 bg-slate-50/60 space-y-3.5">
          <div className="flex items-center gap-2 text-slate-900">
            <KeyRound className="w-4 h-4 text-blue-600 shrink-0" />
            <h2 className="text-sm font-semibold">
              {isSetupMode ? 'Set Up Team Password' : 'Password Login'}
            </h2>
          </div>

          {passcodeStatus.loading ? (
            <p className="text-xs text-slate-500">Checking password configuration...</p>
          ) : (
            <form onSubmit={handlePasscodeSubmit} className="space-y-3">
              {isSetupMode && (
                <p className="text-xs text-slate-600 leading-relaxed">
                  No team password is set yet. Create one below so you and your team stay signed in
                  permanently until the password is changed.
                </p>
              )}

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Your Name (optional)
                </label>
                <input
                  type="text"
                  value={displayName}
                  onChange={(e) => setDisplayName(e.target.value)}
                  maxLength={48}
                  placeholder="e.g. QC Reviewer"
                  className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-blue-500"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  {isSetupMode ? 'Create Password' : 'Password'}
                </label>
                <div className="relative">
                  <input
                    type={showPasscode ? 'text' : 'password'}
                    value={passcode}
                    onChange={(e) => setPasscode(e.target.value)}
                    autoComplete={isSetupMode ? 'new-password' : 'current-password'}
                    placeholder={isSetupMode ? 'At least 4 characters' : 'Enter team password'}
                    className="w-full pl-3 pr-9 py-2 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-blue-500"
                    required
                  />
                  <button
                    type="button"
                    onClick={() => setShowPasscode((s) => !s)}
                    aria-label={showPasscode ? 'Hide password' : 'Show password'}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                  >
                    {showPasscode ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
              </div>

              {isSetupMode && (
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Confirm Password
                  </label>
                  <input
                    type={showPasscode ? 'text' : 'password'}
                    value={confirmPasscode}
                    onChange={(e) => setConfirmPasscode(e.target.value)}
                    autoComplete="new-password"
                    placeholder="Re-enter password"
                    className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-blue-500"
                    required
                  />
                </div>
              )}

              <button
                type="submit"
                disabled={submitting}
                className="w-full py-2.5 px-4 text-sm font-medium text-white bg-slate-900 rounded-md hover:bg-slate-800 disabled:opacity-50 transition-colors"
              >
                {submitting
                  ? 'Verifying...'
                  : isSetupMode
                    ? 'Save Password & Sign In'
                    : 'Sign in with Password'}
              </button>
            </form>
          )}
        </div>

        <div className="relative flex items-center">
          <div className="flex-grow border-t border-slate-200" />
          <span className="px-3 text-[11px] uppercase tracking-wider text-slate-400">or</span>
          <div className="flex-grow border-t border-slate-200" />
        </div>

        <div className="space-y-2">
          <button
            type="button"
            onClick={signInWithGoogle}
            className="w-full py-2.5 px-4 text-sm font-medium text-white bg-blue-600 rounded-md hover:bg-blue-700 transition-colors"
          >
            Sign in with Gmail (Google)
          </button>
          <p className="text-[11px] text-center text-slate-500">
            Owner Gmail sign-in for password management, persistent Cloud Master data, and preferences.
          </p>
        </div>
      </div>
    </div>
  );
}
