import {
  Activity,
  AlertTriangle,
  CalendarRange,
  ChevronLeft,
  ChevronRight,
  FileSpreadsheet,
  LayoutDashboard,
  LogOut,
  Menu,
  Settings,
  SlidersHorizontal,
  Trash2,
  Tv,
  X,
} from 'lucide-react';
import React, { useState } from 'react';
import { NavLink, useLocation } from 'react-router-dom';
import { useQcWorkspace } from '../context/QcWorkspaceContext';
import { FiltersOptionsPanel } from './FiltersOptionsPanel';

const NAV_ITEMS = [
  { to: '/dashboard', label: 'Dashboard & Upload', icon: LayoutDashboard },
  { to: '/qc-analysis', label: 'QC Analysis', icon: Activity },
  { to: '/qc-findings', label: 'QC Findings', icon: AlertTriangle },
  { to: '/cross-date-analysis', label: 'Cross-Date Analysis', icon: CalendarRange },
  { to: '/program-qc', label: 'Program QC', icon: Tv },
  { to: '/reports', label: 'Reports', icon: FileSpreadsheet },
  { to: '/settings', label: 'Settings', icon: Settings },
];

export function AppShell({ children }: { children: React.ReactNode }) {
  const { pathname } = useLocation();
  const {
    user,
    passcodeSession,
    logout,
    masterMetadata,
    hasRunQc,
    hasRunProgramQc,
    dailyFiles,
    rightPanelOpen,
    setRightPanelOpen,
    progress,
    statusNotice,
    clearNotice,
    clearWorkspace,
    firebaseOffline,
  } = useQcWorkspace();

  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [mobileNavOpen, setMobileNavOpen] = useState(false);
  const [mobilePanelOpen, setMobilePanelOpen] = useState(false);
  const [clearModalOpen, setClearModalOpen] = useState(false);

  const currentNav = NAV_ITEMS.find((item) => pathname.startsWith(item.to)) ?? NAV_ITEMS[0];

  return (
    <div className="h-screen overflow-hidden flex bg-slate-50 text-slate-900">
      {/* Desktop Left Sidebar */}
      <aside
        className={`hidden lg:flex flex-col h-full shrink-0 bg-white border-r border-slate-200 transition-all duration-150 ${
          sidebarCollapsed ? 'w-16' : 'w-60'
        }`}
      >
        <div className="h-14 shrink-0 flex items-center justify-between px-3.5 border-b border-slate-200">
          {!sidebarCollapsed && (
            <span className="text-sm font-bold tracking-tight text-slate-900 whitespace-nowrap truncate">
              Broadcast Ad QC
            </span>
          )}
          <button
            type="button"
            onClick={() => setSidebarCollapsed((c) => !c)}
            aria-label={sidebarCollapsed ? 'Expand sidebar' : 'Collapse sidebar'}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded hover:bg-slate-100 ml-auto"
          >
            {sidebarCollapsed ? (
              <ChevronRight className="w-4 h-4" />
            ) : (
              <ChevronLeft className="w-4 h-4" />
            )}
          </button>
        </div>

        <nav className="flex-1 min-h-0 py-3 px-2 space-y-0.5 overflow-y-auto">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            return (
              <NavLink
                key={item.to}
                to={item.to}
                title={sidebarCollapsed ? item.label : undefined}
                className={({ isActive }) =>
                  `flex items-center gap-2.5 px-2.5 py-2 rounded-md text-xs font-medium transition-colors whitespace-nowrap ${
                    isActive
                      ? 'bg-blue-50 text-blue-700 font-semibold'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                  }`
                }
              >
                <Icon className="w-4 h-4 shrink-0" />
                {!sidebarCollapsed && <span className="truncate">{item.label}</span>}
              </NavLink>
            );
          })}
        </nav>

        <div className="p-2.5 border-t border-slate-200 space-y-1.5 shrink-0">
          {!sidebarCollapsed && (user || passcodeSession) && (
            <div className="px-2 py-1 text-[11px] text-slate-500 truncate">
              {user
                ? user.displayName || user.email
                : `${passcodeSession?.label ?? 'Team Member'} (Passcode)`}
            </div>
          )}
          <button
            type="button"
            onClick={logout}
            title="Sign Out"
            className="w-full flex items-center gap-2 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-md whitespace-nowrap"
          >
            <LogOut className="w-4 h-4 shrink-0" />
            {!sidebarCollapsed && <span>Sign Out</span>}
          </button>
        </div>
      </aside>

      {/* Mobile Nav Drawer */}
      {mobileNavOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobileNavOpen(false)}
          />
          <aside className="relative w-64 max-w-[80vw] bg-white h-full flex flex-col border-r border-slate-200 z-10">
            <div className="h-14 flex items-center justify-between px-4 border-b border-slate-200">
              <span className="text-sm font-bold text-slate-900">Broadcast Ad QC</span>
              <button
                type="button"
                onClick={() => setMobileNavOpen(false)}
                className="p-1.5 text-slate-500 hover:text-slate-900"
                aria-label="Close navigation"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <nav className="flex-1 p-2 space-y-0.5 overflow-y-auto">
              {NAV_ITEMS.map((item) => {
                const Icon = item.icon;
                return (
                  <NavLink
                    key={item.to}
                    to={item.to}
                    onClick={() => setMobileNavOpen(false)}
                    className={({ isActive }) =>
                      `flex items-center gap-2.5 px-3 py-2.5 rounded-md text-sm font-medium whitespace-nowrap ${
                        isActive ? 'bg-blue-50 text-blue-700' : 'text-slate-700 hover:bg-slate-100'
                      }`
                    }
                  >
                    <Icon className="w-4 h-4 shrink-0" />
                    <span>{item.label}</span>
                  </NavLink>
                );
              })}
            </nav>
            <div className="p-3 border-t border-slate-200">
              <button
                type="button"
                onClick={logout}
                className="w-full flex items-center gap-2 px-3 py-2 text-sm text-slate-700 hover:bg-slate-100 rounded-md"
              >
                <LogOut className="w-4 h-4" />
                <span>Sign Out</span>
              </button>
            </div>
          </aside>
        </div>
      )}

      {/* Main Column */}
      <div className="flex-1 min-w-0 min-h-0 flex flex-col">
        {/* Top Bar */}
        <header className="h-14 bg-white border-b border-slate-200 px-4 lg:px-6 flex items-center justify-between gap-4 shrink-0 z-30">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileNavOpen(true)}
              className="lg:hidden p-1.5 text-slate-600 hover:text-slate-900 rounded hover:bg-slate-100"
              aria-label="Open navigation"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="min-w-0">
              <div className="flex items-center gap-2 text-sm">
                <h1 className="font-semibold text-slate-900 truncate">{currentNav.label}</h1>
                <span className="hidden sm:inline text-slate-300">/</span>
                <span className="hidden sm:inline text-xs text-slate-500 truncate">
                  {masterMetadata
                    ? `Master: ${masterMetadata.filename} (${masterMetadata.totalRecords.toLocaleString()} rows)`
                    : 'No Master dataset active'}
                </span>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {(hasRunQc || hasRunProgramQc || dailyFiles.length > 0) && (
              <button
                type="button"
                onClick={() => setClearModalOpen(true)}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 flex items-center gap-1.5 whitespace-nowrap shrink-0"
              >
                <Trash2 className="w-3.5 h-3.5 text-slate-500" />
                <span className="hidden sm:inline">Clear Workspace</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => {
                if (window.innerWidth >= 1024) {
                  setRightPanelOpen((o) => !o);
                } else {
                  setMobilePanelOpen(true);
                }
              }}
              className={`px-3 py-1.5 text-xs font-medium rounded border flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors ${
                rightPanelOpen
                  ? 'bg-slate-900 text-white border-slate-900 hover:bg-slate-800'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" />
              <span>Filters &amp; Options</span>
            </button>
          </div>
        </header>

        {/* Progress Bar */}
        {progress.active && (
          <div className="bg-blue-50 border-b border-blue-200 px-4 lg:px-6 py-2">
            <div className="flex items-center justify-between text-xs text-blue-900 mb-1">
              <span>{progress.stage}</span>
              <span className="font-mono font-medium">{progress.percent}%</span>
            </div>
            <div className="w-full h-1.5 bg-blue-100 rounded overflow-hidden">
              <div
                className="h-full bg-blue-600 transition-all duration-150"
                style={{ width: `${Math.min(100, Math.max(2, progress.percent))}%` }}
              />
            </div>
          </div>
        )}

        {/* Offline / Notice Banner */}
        {firebaseOffline && user && (
          <div className="bg-amber-50 border-b border-amber-200 px-4 lg:px-6 py-2 text-xs text-amber-900">
            Firestore appears offline. Persistent Master sync will resume when connection is restored.
          </div>
        )}

        {statusNotice && (
          <div
            className={`border-b px-4 lg:px-6 py-2 flex items-center justify-between text-xs ${
              statusNotice.type === 'error'
                ? 'bg-red-50 border-red-200 text-red-900'
                : statusNotice.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                  : 'bg-slate-100 border-slate-200 text-slate-800'
            }`}
          >
            <span>{statusNotice.text}</span>
            <button
              type="button"
              onClick={clearNotice}
              className="text-current opacity-70 hover:opacity-100 ml-4"
            >
              Dismiss
            </button>
          </div>
        )}

        {/* Workspace + Right Panel Row */}
        <div className="flex-1 min-h-0 flex">
          <main className="flex-1 min-w-0 min-h-0 overflow-y-auto p-4 lg:p-6">{children}</main>

          {/* Desktop Docked Right-Side Panel */}
          {rightPanelOpen && (
            <aside className="hidden lg:flex flex-col w-80 h-full shrink-0 border-l border-slate-200 bg-white overflow-hidden">
              <FiltersOptionsPanel />
            </aside>
          )}
        </div>
      </div>

      {/* Mobile Slide-In Filters & Options Drawer */}
      {mobilePanelOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex justify-end">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobilePanelOpen(false)}
          />
          <aside className="relative w-80 max-w-[90vw] bg-white h-full border-l border-slate-200 z-10">
            <FiltersOptionsPanel onCloseMobile={() => setMobilePanelOpen(false)} />
          </aside>
        </div>
      )}

      {/* Clear Workspace Confirmation Modal */}
      {clearModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50">
          <div className="bg-white border border-slate-200 rounded-lg max-w-md w-full p-5 space-y-4">
            <h3 className="text-base font-semibold text-slate-900">Clear Daily QC Workspace?</h3>
            <p className="text-xs text-slate-600 leading-relaxed">
              This will clear all uploaded daily files, imported daily records, QC findings,
              cross-date analysis results, and active filter selections from this session.
            </p>
            <p className="text-xs font-medium text-slate-800 bg-slate-50 border border-slate-200 rounded p-2.5">
              {user
                ? 'Your active Master Advertisement Excel dataset and metadata in Firestore will NOT be deleted.'
                : 'Your session Master Advertisement dataset (if loaded) will be preserved.'}
            </p>
            <div className="flex items-center justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setClearModalOpen(false)}
                className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={async () => {
                  setClearModalOpen(false);
                  await clearWorkspace();
                }}
                className="px-3.5 py-2 text-xs font-medium text-white bg-red-600 rounded hover:bg-red-700"
              >
                Confirm Clear Workspace
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
