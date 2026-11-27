import React, { useState, useEffect, useCallback } from 'react';
import { Routes, Route, NavLink, useLocation } from 'react-router-dom';
import {
  LayoutDashboard,
  Upload,
  FileText,
  Cpu,
  GitBranch,
  Database,
  Table2,
  Layers,
  FileSpreadsheet,
  FolderOpen,
  Clock,
  Settings,
  Sun,
  Moon,
  Menu,
  Zap,
} from 'lucide-react';

import Dashboard from './pages/Dashboard';
import UploadPage from './pages/Upload';
import Documents from './pages/Documents';
import Processing from './pages/Processing';
import ExtractedData from './pages/ExtractedData';
import TableExtraction from './pages/TableExtraction';
import DiagramAnalysis from './pages/DiagramAnalysis';
import RagPipeline from './pages/RagPipeline';
import ExcelAutomation from './pages/ExcelAutomation';
import WorkbookManager from './pages/WorkbookManager';
import ExcelPreview from './pages/ExcelPreview';
import Assistant from './pages/Assistant';
import History from './pages/History';
import SettingsPage from './pages/Settings';

const NAV_ITEMS = [
  { path: '/', label: '1. Dashboard', icon: LayoutDashboard },
  { path: '/upload', label: '2. Document Upload', icon: Upload },
  { path: '/processing', label: '3. Real-Time Pipeline', icon: Cpu },
  { path: '/extracted-data', label: '4. Extracted Information', icon: Database },
  { path: '/tables', label: '5. Table Extraction', icon: Table2 },
  { path: '/diagrams', label: '6. Diagram Analysis', icon: GitBranch },
  { path: '/rag-pipeline', label: '7. RAG Pipeline', icon: Layers },
  { path: '/excel-automation', label: '8. Excel Automation', icon: FileSpreadsheet },
  { path: '/workbook-manager', label: '9. Workbook Manager', icon: FolderOpen },
  { path: '/documents', label: 'Document Library', icon: FileText },
  { path: '/excel-preview', label: 'Excel Studio Preview', icon: FileSpreadsheet },
  { path: '/history', label: '10. Processing History', icon: Clock },
  { path: '/settings', label: '11. Settings', icon: Settings },
];

export default function App() {
  const [theme, setTheme] = useState(() => localStorage.getItem('theme') || 'dark');
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [mobileSidebarOpen, setMobileSidebarOpen] = useState(false);
  const location = useLocation();

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem('theme', theme);
  }, [theme]);

  useEffect(() => {
    setMobileSidebarOpen(false);
  }, [location.pathname]);

  const toggleTheme = useCallback(() => {
    setTheme((prev) => (prev === 'dark' ? 'light' : 'dark'));
  }, []);

  const currentPage = NAV_ITEMS.find(
    (item) => item.path === location.pathname
  ) || NAV_ITEMS[0];

  return (
    <div className="app-layout">
      {mobileSidebarOpen && (
        <div className="sidebar-overlay" onClick={() => setMobileSidebarOpen(false)} />
      )}

      <aside className={`sidebar ${sidebarOpen ? 'expanded' : 'collapsed'} ${mobileSidebarOpen ? 'mobile-open' : ''}`}>
        <div className="sidebar-header">
          <div className="sidebar-logo">
            <Zap size={22} className="logo-icon" />
            {sidebarOpen && <span className="logo-text">Document Intel</span>}
          </div>
          <button
            className="sidebar-toggle desktop-only"
            onClick={() => setSidebarOpen(!sidebarOpen)}
            aria-label="Toggle sidebar"
          >
            <Menu size={18} />
          </button>
        </div>

        <nav className="sidebar-nav">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            return (
              <NavLink
                key={item.path}
                to={item.path}
                end={item.path === '/'}
                className={({ isActive }) =>
                  `nav-item ${isActive ? 'active' : ''}`
                }
                title={item.label}
              >
                <Icon size={18} />
                {sidebarOpen && <span>{item.label}</span>}
              </NavLink>
            );
          })}
        </nav>

        <div className="sidebar-footer">
          <div className="system-status">
            <div className="status-dot" />
            {sidebarOpen && <span>Engine Online (v2.0)</span>}
          </div>
        </div>
      </aside>

      <div className="main-wrapper">
        <header className="top-header">
          <div className="header-left">
            <button
              className="sidebar-toggle mobile-only"
              onClick={() => setMobileSidebarOpen(true)}
              aria-label="Open sidebar"
            >
              <Menu size={20} />
            </button>
            <h1 className="page-title">{currentPage.label}</h1>
          </div>

          <div className="header-actions">
            <button
              className="theme-toggle-btn"
              onClick={toggleTheme}
              aria-label="Toggle theme"
            >
              {theme === 'dark' ? <Sun size={18} /> : <Moon size={18} />}
            </button>
          </div>
        </header>

        <main className="main-content">
          <Routes>
            <Route path="/" element={<Dashboard />} />
            <Route path="/upload" element={<UploadPage />} />
            <Route path="/processing" element={<Processing />} />
            <Route path="/extracted-data" element={<ExtractedData />} />
            <Route path="/tables" element={<TableExtraction />} />
            <Route path="/diagrams" element={<DiagramAnalysis />} />
            <Route path="/rag-pipeline" element={<RagPipeline />} />
            <Route path="/excel-automation" element={<ExcelAutomation />} />
            <Route path="/workbook-manager" element={<WorkbookManager />} />
            <Route path="/documents" element={<Documents />} />
            <Route path="/excel-preview" element={<ExcelPreview />} />
            <Route path="/assistant" element={<Assistant />} />
            <Route path="/history" element={<History />} />
            <Route path="/settings" element={<SettingsPage />} />
          </Routes>
        </main>
      </div>
    </div>
  );
}
