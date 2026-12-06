import { BrowserRouter, Navigate, Route, Routes } from 'react-router-dom';
import { AppShell } from './components/AppShell';
import { ErrorBoundary } from './components/ErrorBoundary';
import { QcWorkspaceProvider, useQcWorkspace } from './context/QcWorkspaceContext';
import { CrossDateAnalysisPage } from './pages/CrossDateAnalysisPage';
import { DashboardPage } from './pages/DashboardPage';
import { LoginPage } from './pages/LoginPage';
import { ProgramQcPage } from './pages/ProgramQcPage';
import { QcAnalysisPage } from './pages/QcAnalysisPage';
import { QcFindingsPage } from './pages/QcFindingsPage';
import { ReportsPage } from './pages/ReportsPage';
import { SettingsPage } from './pages/SettingsPage';

function AuthenticatedRoutes() {
  const { isAuthenticated, authReady, masterBootstrapping } = useQcWorkspace();

  if (!authReady) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center text-xs text-slate-500">
        Initializing authentication...
      </div>
    );
  }

  if (!isAuthenticated) {
    return <LoginPage />;
  }

  return (
    <AppShell>
      {masterBootstrapping ? (
        <div className="bg-white border border-slate-200 rounded-lg p-8 text-center text-xs text-slate-600">
          Loading persistent Master Advertisement dataset from Firestore...
        </div>
      ) : (
        <Routes>
          <Route path="/" element={<Navigate to="/dashboard" replace />} />
          <Route path="/dashboard" element={<DashboardPage />} />
          <Route path="/master-data" element={<Navigate to="/settings" replace />} />
          <Route path="/daily-upload" element={<Navigate to="/dashboard" replace />} />
          <Route path="/qc-analysis" element={<QcAnalysisPage />} />
          <Route path="/qc-findings" element={<QcFindingsPage />} />
          <Route path="/cross-date-analysis" element={<CrossDateAnalysisPage />} />
          <Route path="/program-qc" element={<ProgramQcPage />} />
          <Route path="/reports" element={<ReportsPage />} />
          <Route path="/settings" element={<SettingsPage />} />
          <Route path="*" element={<Navigate to="/dashboard" replace />} />
        </Routes>
      )}
    </AppShell>
  );
}

export default function App() {
  return (
    <ErrorBoundary>
      <QcWorkspaceProvider>
        <BrowserRouter>
          <AuthenticatedRoutes />
        </BrowserRouter>
      </QcWorkspaceProvider>
    </ErrorBoundary>
  );
}
