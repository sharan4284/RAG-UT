import React, { useState, useEffect, useCallback, useRef } from 'react';
import { Routes, Route, NavLink, useLocation, Link } from 'react-router-dom';
import {
  LayoutDashboard,
  UploadCloud,
  Activity,
  Table2,
  Cpu,
  FileSpreadsheet,
  Sheet,
  Download,
  History,
  Settings,
  Menu,
  User,
  LogOut,
  ExternalLink,
  ShieldAlert,
  RotateCcw,
  Database,
  BookOpen,
  GitBranch,
} from 'lucide-react';

import { getBasicHealth, getDetailedHealth, getCurrentUser, logoutUser, getEffectiveApiOrigin, setRuntimeApiUrl } from './services/api';
import AuthModal from './components/AuthModal';

import DashboardPage from './pages/DashboardPage';
import UploadExtractPage from './pages/UploadExtractPage';
import LiveProcessingPage from './pages/LiveProcessingPage';
import ExtractionResultsPage from './pages/ExtractionResultsPage';
import RailwayGraphWorkspacePage from './pages/RailwayGraphWorkspacePage';
import RagProcessingPage from './pages/RagProcessingPage';
import DatasetsPage from './pages/DatasetsPage';
import SkillsLibraryPage from './pages/SkillsLibraryPage';
import ExcelPreviewPage from './pages/ExcelPreviewPage';
import ExcelConnectionPage from './pages/ExcelConnectionPage';
import DownloadCenterPage from './pages/DownloadCenterPage';
import HistoryPage from './pages/HistoryPage';
import SettingsPage from './pages/SettingsPage';

const NAV_SECTIONS = [
  {
    title: 'Workspace',
    items: [
      { path: '/', label: 'Overview', icon: LayoutDashboard },
      { path: '/upload', label: 'Document Upload', icon: UploadCloud },
      { path: '/excel', label: 'Excel Automation', icon: FileSpreadsheet },
      { path: '/excel-preview', label: 'Excel Preview', icon: Sheet },
    ],
  },
  {
    title: 'Intelligence',
    items: [
      { path: '/extracted-data', label: 'Extracted & Signals', icon: Table2 },
      { path: '/railway-graph', label: 'Railway Graph', icon: GitBranch },
      { path: '/rag', label: 'RAG Search', icon: Cpu },
      { path: '/datasets', label: 'Dataset Intelligence', icon: Database },
      { path: '/skills', label: 'Excel Skills Library', icon: BookOpen },
      { path: '/processing', label: 'Live Processing', icon: Activity },
    ],
  },
  {
    title: 'Operations',
    items: [
      { path: '/downloads', label: 'Download Center', icon: Download },
      { path: '/history', label: 'Processing History', icon: History },
      { path: '/settings', label: 'Settings', icon: Settings },
    ],
  },
];

const NAV_ITEMS = NAV_SECTIONS.flatMap((s) => s.items);

class AppErrorBoundary extends React.Component {
  constructor(props) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error) {
    return { hasError: true, message: error?.message || 'Unexpected rendering error.' };
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="card" style={{ maxWidth: 560, margin: '48px auto', textAlign: 'center' }}>
          <div style={{ display: 'inline-flex', padding: 10, borderRadius: 999, background: 'var(--danger-bg)', color: 'var(--danger)', marginBottom: 12 }}>
            <ShieldAlert size={22} />
          </div>
          <h3 className="card-title">Something went wrong on this view</h3>
          <p style={{ fontSize: '0.85rem', color: 'var(--text-secondary)', marginBottom: 16 }}>
            {this.state.message}
          </p>
          <div style={{ display: 'flex', gap: 10, justifyContent: 'center' }}>
            <button className="btn btn-primary btn-sm" onClick={() => window.location.reload()}>
              <RotateCcw size={14} /> Reload App
            </button>
            <a href="/" className="btn btn-secondary btn-sm">
              Return to Overview
            </a>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

export default function App() {
  const [menuOpen, setMenuOpen] = useState(false);
  const [health, setHealth] = useState(null);
  const [offline, setOffline] = useState(false);
  const [authInfo, setAuthInfo] = useState(null);
  const [authModalOpen, setAuthModalOpen] = useState(false);
  const [backendInput, setBackendInput] = useState(() => getEffectiveApiOrigin());
  const location = useLocation();

  useEffect(() => {
    setMenuOpen(false);
  }, [location.pathname]);

  const hasHealthRef = useRef(false);
  const healthFailuresRef = useRef(0);
  const healthInFlightRef = useRef(false);

  const pollHealth = useCallback(async () => {
    if (healthInFlightRef.current) return;
    healthInFlightRef.current = true;
    try {
      const [h, me] = await Promise.all([
        getDetailedHealth(),
        getCurrentUser().catch(() => null),
      ]);
      hasHealthRef.current = true;
      healthFailuresRef.current = 0;
      setHealth(h);
      if (me) setAuthInfo(me);
      setOffline(false);
      return;
    } catch {
      // /api/health/detailed can stall briefly while heavy RAG/OCR runs; check fast /health before flagging offline
      try {
        const fast = await getBasicHealth();
        if (fast?.status) {
          hasHealthRef.current = true;
          healthFailuresRef.current = 0;
          setOffline(false);
          return;
        }
      } catch {
        // Handled below
      }
      healthFailuresRef.current += 1;
      if (healthFailuresRef.current >= 2) {
        setOffline(true);
      }
    } finally {
      healthInFlightRef.current = false;
    }
  }, []);

  useEffect(() => {
    pollHealth();
    const intervalMs = offline ? 4000 : 25000;
    const timer = setInterval(pollHealth, intervalMs);
    const onRecoverSignal = () => {
      if (typeof document === 'undefined' || document.visibilityState !== 'hidden') {
        pollHealth();
      }
    };
    window.addEventListener('online', onRecoverSignal);
    window.addEventListener('focus', onRecoverSignal);
    window.addEventListener('excelflow:online-status-changed', onRecoverSignal);
    document.addEventListener('visibilitychange', onRecoverSignal);
    return () => {
      clearInterval(timer);
      window.removeEventListener('online', onRecoverSignal);
      window.removeEventListener('focus', onRecoverSignal);
      window.removeEventListener('excelflow:online-status-changed', onRecoverSignal);
      document.removeEventListener('visibilitychange', onRecoverSignal);
    };
  }, [pollHealth, offline]);

  const handleLogout = async () => {
    await logoutUser().catch(() => {});
    setAuthInfo(null);
    await pollHealth();
    window.location.reload();
  };

  const handleConnectBackend = (e) => {
    e.preventDefault();
    setRuntimeApiUrl(backendInput);
    window.location.reload();
  };

  const isLocalHost =
    typeof window !== 'undefined' &&
    (['localhost', '127.0.0.1'].includes(window.location.hostname) || /\.run\.app$/i.test(window.location.hostname));

  const activeNav = NAV_ITEMS.find((n) => n.path === location.pathname) || NAV_ITEMS[0];
  const onlineExcel = health?.excel_online;
  const excelAgent = health?.excel_agent;

  return (
    <div className="app-shell">
      {menuOpen && (
        <div
          onClick={() => setMenuOpen(false)}
          style={{ position: 'fixed', inset: 0, background: 'rgba(15, 23, 42, 0.35)', zIndex: 35 }}
        />
      )}

      <aside className={`sidebar ${menuOpen ? 'open' : ''}`}>
        <Link to="/" className="sidebar-brand">
          <div className="brand-mark">
            <FileSpreadsheet size={17} />
          </div>
          <div>
            <div className="brand-name">ExcelFlow</div>
            <div className="brand-tag">RAG Automation Platform</div>
          </div>
        </Link>

        <nav className="sidebar-nav">
          {NAV_SECTIONS.map((section) => (
            <div key={section.title}>
              <div className="nav-section-label">{section.title}</div>
              {section.items.map((item) => {
                const Icon = item.icon;
                return (
                  <NavLink
                    key={item.path}
                    to={item.path}
                    end={item.path === '/'}
                    className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`}
                  >
                    <Icon size={17} style={{ flexShrink: 0 }} />
                    <span>{item.label}</span>
                  </NavLink>
                );
              })}
            </div>
          ))}
        </nav>

        <div className="sidebar-footer">
          <div style={{ display: 'flex', justifyContent: 'space-between' }}>
            <span>RAG Vector DB</span>
            <strong style={{ color: 'var(--text-secondary)' }}>
              {offline ? 'Offline' : (health?.rag_engine?.status || '—')}
            </strong>
          </div>
          <div style={{ display: 'flex', justifyContent: 'space-between' }}>
            <span>OCR Engine</span>
            <strong style={{ color: 'var(--text-secondary)' }}>
              {offline ? 'Offline' : (health?.ocr_engine?.status || '—')}
            </strong>
          </div>
          <div style={{ display: 'flex', justifyContent: 'space-between' }}>
            <span>Excel Online</span>
            <strong style={{ color: 'var(--text-secondary)' }}>
              {offline
                ? 'Offline'
                : onlineExcel?.connected && onlineExcel?.workbook_selected
                  ? 'Graph Live'
                  : onlineExcel?.connected
                    ? 'Select Book'
                    : onlineExcel?.configured !== false
                      ? 'Graph Ready'
                      : 'Setup Needed'}
            </strong>
          </div>
        </div>
      </aside>

      <div className="main-area">
        <header className="topbar">
          <div className="topbar-left">
            <button className="menu-btn" onClick={() => setMenuOpen((o) => !o)} aria-label="Toggle menu">
              <Menu size={17} />
            </button>
            <h1 className="topbar-title">{activeNav.label}</h1>
          </div>

          <div className="topbar-right" style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
            {offline ? (
              <button
                type="button"
                className="badge badge-danger"
                onClick={pollHealth}
                style={{ cursor: 'pointer', border: '1px solid var(--danger-border)' }}
                title="Click to retry backend connection now"
              >
                Backend Offline · Retry
              </button>
            ) : onlineExcel?.connected && onlineExcel?.workbook_selected ? (
              <Link to="/excel" className="badge badge-success" style={{ textDecoration: 'none' }}>
                Excel Online · {onlineExcel.workbook_name}
              </Link>
            ) : onlineExcel?.connected ? (
              <Link to="/excel" className="badge badge-warning" style={{ textDecoration: 'none' }}>
                Microsoft Connected · Select Workbook
              </Link>
            ) : (
              <Link to="/excel" className="badge badge-neutral" style={{ textDecoration: 'none' }}>
                Excel Online: Not Connected
              </Link>
            )}

            <a
              href={onlineExcel?.selected_workbook_url || 'https://excel.cloud.microsoft/'}
              target="_blank"
              rel="noopener noreferrer"
              className="btn btn-secondary btn-sm"
              style={{ textDecoration: 'none' }}
              title="Open Microsoft Excel Online in a new tab"
            >
              <ExternalLink size={13} /> Open Excel Online
            </a>

            {authInfo?.authenticated && authInfo.user ? (
              <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                <span className="meta-tag">
                  <User size={12} /> {authInfo.user.username}
                </span>
                <button className="btn btn-secondary btn-sm" onClick={handleLogout} title="Sign Out">
                  <LogOut size={13} />
                </button>
              </div>
            ) : (
              <button className="btn btn-secondary btn-sm" onClick={() => setAuthModalOpen(true)}>
                <User size={13} /> Sign In
              </button>
            )}
          </div>
        </header>

        <main className="page-content">
          {offline && !isLocalHost && (
            <div className="card" style={{ marginBottom: 16, borderColor: !health ? 'var(--primary-border)' : 'rgba(220, 38, 38, 0.25)' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12, flexWrap: 'wrap', marginBottom: 8 }}>
                <div>
                  <strong style={{ fontSize: '0.94rem' }}>
                    {!health ? 'Waking Cloud AI Backend (~20–40s on free tier)...' : 'Connect Public Cloud Backend'}
                  </strong>
                  <div style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', marginTop: 2 }}>
                    {!health
                      ? 'Automatic health retry runs every 6s while the Render backend wakes from idle. You can also connect a custom backend URL below.'
                      : 'This Vercel site hosts the UI. Paste your deployed Render backend URL below so uploads, RAG search, and Excel exports run for everyone.'}
                  </div>
                </div>
                <a
                  href="https://render.com/deploy?repo=https://github.com/sharan4284/RAG-UT"
                  target="_blank"
                  rel="noopener noreferrer"
                  className="btn btn-secondary btn-sm"
                  style={{ textDecoration: 'none' }}
                >
                  Deploy Backend on Render
                </a>
              </div>
              <form onSubmit={handleConnectBackend} style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                <input
                  id="cloud-backend-url"
                  name="cloud_backend_url"
                  aria-label="Deployed Backend API URL"
                  className="input"
                  style={{ flex: 1, minWidth: 240 }}
                  value={backendInput}
                  onChange={(e) => setBackendInput(e.target.value)}
                  placeholder="https://excelflow-backend.onrender.com"
                />
                <button type="submit" className="btn btn-primary btn-sm">
                  Connect Backend
                </button>
              </form>
            </div>
          )}
          <AppErrorBoundary key={location.pathname}>
            <Routes>
              <Route path="/" element={<DashboardPage />} />
              <Route path="/upload" element={<UploadExtractPage />} />
              <Route path="/processing" element={<LiveProcessingPage />} />
              <Route path="/extracted-data" element={<ExtractionResultsPage />} />
              <Route path="/railway-graph" element={<RailwayGraphWorkspacePage />} />
              <Route path="/rag" element={<RagProcessingPage />} />
              <Route path="/datasets" element={<DatasetsPage />} />
              <Route path="/skills" element={<SkillsLibraryPage />} />
              <Route path="/excel-preview" element={<ExcelPreviewPage />} />
              <Route path="/excel" element={<ExcelConnectionPage />} />
              <Route path="/downloads" element={<DownloadCenterPage />} />
              <Route path="/history" element={<HistoryPage />} />
              <Route path="/settings" element={<SettingsPage />} />
            </Routes>
          </AppErrorBoundary>
        </main>
      </div>

      <AuthModal
        open={authModalOpen}
        onClose={() => setAuthModalOpen(false)}
        onSuccess={() => window.location.reload()}
      />
    </div>
  );
}
