import React, { useState, useEffect, useRef } from 'react';
import { Link } from 'react-router-dom';
import {
  CheckCircle2, AlertCircle, UploadCloud, FileSpreadsheet, ArrowRight, RefreshCw,
  Play, Laptop, BookOpen, Download, ExternalLink, FileText, Database, Table2, Cpu, Sheet
} from 'lucide-react';
import {
  getDashboardSummary, autoConnectExcel, openWorkbookInDesktop,
  downloadActiveExcel, formatApiError
} from '../services/api';
import VisualQueueDisplay from '../components/VisualQueueDisplay';

export default function DashboardPage() {
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);
  const [connecting, setConnecting] = useState(false);
  const [queueRefreshKey, setQueueRefreshKey] = useState(0);
  const [error, setError] = useState(null);
  const autoTriedRef = useRef(false);

  const loadDashboard = async () => {
    try {
      setLoading(true);
      setError(null);
      let d = await getDashboardSummary();
      if (
        !d.workbook_connected &&
        !d.excel_disconnected &&
        !autoTriedRef.current
      ) {
        autoTriedRef.current = true;
        try {
          await autoConnectExcel(false);
          d = await getDashboardSummary();
        } catch {
          // Leave user able to trigger manual connect if auto-attach fails
        }
      }
      setData(d);
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadDashboard();
    const timer = setInterval(loadDashboard, 20000);
    return () => clearInterval(timer);
  }, []);

  const handleAutoConnectAndLaunch = async () => {
    try {
      setConnecting(true);
      setError(null);
      await autoConnectExcel(true);
      await loadDashboard();
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setConnecting(false);
    }
  };

  const handleOpenExcel = async () => {
    if (!data?.workbook_path) return;
    try {
      await openWorkbookInDesktop(data.workbook_path);
      await loadDashboard();
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  const step1Done = Boolean(data?.excel_online?.connected && data?.excel_online?.workbook_selected);
  const step2Done = Boolean((data?.documents_processed ?? 0) > 0);
  const step3Done = Boolean((data?.rows_inserted_excel ?? 0) > 0 || data?.excel_online?.last_synced_at);

  return (
    <div>
      {/* Executive Launchpad Hero */}
      <div className="hero-banner">
        <div style={{ minWidth: 260, flex: '1 1 420px' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', marginBottom: 8 }}>
            <span className="badge badge-info">ExcelFlow Workspace</span>
            <span className={`badge ${step1Done ? 'badge-success' : 'badge-neutral'}`}>
              {step1Done ? 'Graph Live Sync Ready' : 'Cloud & Local Ready'}
            </span>
          </div>
          <h2 className="hero-title">Turn Documents &amp; Railway Signals into Live Excel Sheets</h2>
          <p className="hero-subtitle">
            Upload PDFs, scans, spreadsheets, or railway signal images. Extract structured tables and signal aspects with local AI &amp; computer vision, then sync verified rows directly into Microsoft Excel Online.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', alignItems: 'center' }}>
          <Link to="/upload" className="btn btn-primary">
            <UploadCloud size={15} /> Upload &amp; Extract
          </Link>
          <a
            href={data?.excel_online?.selected_workbook_url || 'https://excel.cloud.microsoft/'}
            target="_blank"
            rel="noopener noreferrer"
            className="btn btn-secondary"
            style={{ textDecoration: 'none' }}
          >
            <ExternalLink size={15} /> Open Excel Online
          </a>
          <Link to="/excel-preview" className="btn btn-secondary">
            <Sheet size={15} /> Preview Sheet
          </Link>
          <button className="btn btn-secondary" onClick={() => { setQueueRefreshKey((k) => k + 1); loadDashboard(); }} disabled={loading} title="Refresh Dashboard">
            <RefreshCw size={15} className={loading ? 'animate-spin' : ''} />
          </button>
        </div>
      </div>

      {error && <div className="alerts alert-danger">{error}</div>}

      {/* Microsoft Excel Online (Graph API) Connection Card */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 14 }}>
          <div style={{ minWidth: 0, flex: '1 1 260px', maxWidth: '100%' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
              <FileSpreadsheet size={18} color="var(--primary)" />
              <span style={{ fontWeight: 600, fontSize: '0.98rem' }}>Microsoft Excel Online (Graph API)</span>
              <span
                className={`badge ${
                  data?.excel_online?.connected && data?.excel_online?.workbook_selected
                    ? 'badge-success'
                    : data?.excel_online?.connected
                      ? 'badge-warning'
                      : data?.excel_online?.configured
                        ? 'badge-neutral'
                        : 'badge-warning'
                }`}
              >
                {data?.excel_online?.connected && data?.excel_online?.workbook_selected ? (
                  <CheckCircle2 size={12} />
                ) : (
                  <AlertCircle size={12} />
                )}
                {data?.excel_online?.connected && data?.excel_online?.workbook_selected
                  ? 'Connected (Live Microsoft Graph)'
                  : data?.excel_online?.connected
                    ? 'Signed In · Select Workbook'
                    : data?.excel_online?.configured
                      ? 'Not Connected'
                      : 'OAuth Setup Required'}
              </span>
              {data?.operating_mode && (
                <span className="badge badge-neutral">
                  Mode: {data.operating_mode === 'auto' ? 'Automatic' : 'Review'}
                </span>
              )}
            </div>
            <div style={{ marginTop: 8, display: 'flex', flexWrap: 'wrap', gap: '8px 24px', fontSize: '0.84rem', color: 'var(--text-secondary)' }}>
              <span>
                Microsoft Account:{' '}
                <strong style={{ color: 'var(--text-primary)' }}>
                  {data?.excel_online?.account_email || 'Not signed in'}
                </strong>
              </span>
              <span>
                OneDrive Workbook:{' '}
                <strong style={{ color: 'var(--text-primary)' }}>
                  {data?.excel_online?.workbook_name || 'None selected'}
                </strong>
              </span>
              <span>
                Worksheet:{' '}
                <strong style={{ color: 'var(--text-primary)' }}>
                  {data?.excel_online?.worksheet_name || '—'}
                </strong>
              </span>
              <span>
                Last Verified Sync:{' '}
                <strong style={{ color: 'var(--text-primary)' }}>
                  {data?.excel_online?.last_synced_at
                    ? new Date(data.excel_online.last_synced_at).toLocaleString()
                    : 'Never synced yet'}
                </strong>
              </span>
            </div>
            {data?.excel_online?.last_error && (
              <div style={{ marginTop: 6, fontSize: '0.78rem', color: 'var(--danger)' }}>
                Last Graph Error: {data.excel_online.last_error}
              </div>
            )}
            {data?.workbook_connected && (
              <div style={{ marginTop: 6, fontSize: '0.76rem', color: 'var(--text-muted)' }}>
                Optional Local Backup (.xlsx): <strong>{data.workbook_name}</strong> ({data.worksheet_name}) — backup only, not a substitute for Microsoft Excel Online sync.
              </div>
            )}
          </div>

          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <a
              href={data?.excel_online?.selected_workbook_url || 'https://excel.cloud.microsoft/'}
              target="_blank"
              rel="noopener noreferrer"
              className="btn btn-secondary btn-sm"
              style={{ textDecoration: 'none' }}
            >
              <ExternalLink size={14} /> Open in Excel Online
            </a>
            <Link to="/excel" className="btn btn-primary btn-sm">
              {data?.excel_online?.connected ? 'Manage Excel Online' : 'Connect Microsoft Excel'} <ArrowRight size={14} />
            </Link>
            {data?.workbook_connected && (
              <button
                type="button"
                className="btn btn-secondary btn-sm"
                onClick={() =>
                  downloadActiveExcel(data.workbook_path, data.workbook_name || 'ExcelFlow_Workbook.xlsx').catch((err) =>
                    setError(formatApiError(err))
                  )
                }
              >
                <Download size={14} /> Backup XLSX
              </button>
            )}
          </div>
        </div>
        {data?.pending_updates_count > 0 && (
          <div style={{ marginTop: 12, paddingTop: 10, borderTop: '1px solid var(--glass-border)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '0.82rem', color: 'var(--warning-text)' }}>
            <span><strong>{data.pending_updates_count}</strong> pending Excel update(s) queued safely while disconnected/busy.</span>
            <Link to="/excel" className="btn btn-secondary btn-sm">Reconnect & Flush Queue</Link>
          </div>
        )}
      </div>

      {/* How to Use ExcelFlow & Automated Sync Guide */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12, flexWrap: 'wrap', marginBottom: 12 }}>
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
            <BookOpen size={17} color="var(--primary)" /> Real-Time Microsoft Excel Automation Workflow
          </div>
          <span className={`badge ${data?.excel_online?.connected && data?.excel_online?.workbook_selected ? 'badge-success' : 'badge-warning'}`}>
            <Laptop size={12} />{' '}
            {data?.excel_online?.connected && data?.excel_online?.workbook_selected
              ? 'Microsoft Graph Live Auto-Sync Active'
              : data?.excel_online?.configured
                ? 'Connect Microsoft Account to Enable Live Sync'
                : 'Configure Entra ID OAuth to Enable Live Sync'}
          </span>
        </div>

        <div className="step-grid">
          <div className={`step-card ${step1Done ? 'step-card-done' : ''}`}>
            <div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 6 }}>
                <span className="step-num">{step1Done ? '✓' : '1'}</span>
                <span style={{ fontWeight: 700, fontSize: '0.88rem' }}>Connect Microsoft Account</span>
              </div>
              <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
                Sign in via Microsoft OAuth / Device Code and pick or create your real OneDrive <code>.xlsx</code> workbook.
              </p>
            </div>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <Link to="/excel" className="btn btn-secondary btn-sm">
                {step1Done ? 'Workbook Ready' : 'Connect Excel Online'} <ArrowRight size={13} />
              </Link>
            </div>
          </div>
          <div className={`step-card ${step2Done ? 'step-card-done' : ''}`}>
            <div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 6 }}>
                <span className="step-num">{step2Done ? '✓' : '2'}</span>
                <span style={{ fontWeight: 700, fontSize: '0.88rem' }}>Upload PDF, Image, or Signal</span>
              </div>
              <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
                Upload digital/scanned PDFs, spreadsheets, or railway signal photos. Local RAG + CV extract structured rows safely.
              </p>
            </div>
            <div>
              <Link to="/upload" className="btn btn-secondary btn-sm">
                Upload Document <ArrowRight size={13} />
              </Link>
            </div>
          </div>
          <div className={`step-card ${step3Done ? 'step-card-done' : ''}`}>
            <div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 6 }}>
                <span className="step-num">{step3Done ? '✓' : '3'}</span>
                <span style={{ fontWeight: 700, fontSize: '0.88rem' }}>Sync &amp; Verify in Excel Online</span>
              </div>
              <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
                Rows write to Microsoft Graph sessions with duplicate protection and cell-by-cell read-back verification.
              </p>
            </div>
            <div>
              <Link to="/excel-preview" className="btn btn-secondary btn-sm">
                Inspect Live Sheet <ArrowRight size={13} />
              </Link>
            </div>
          </div>
        </div>
      </div>

      {/* Real Persistent KPIs */}
      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-card-top">
            <div className="kpi-label">Documents Processed</div>
            <span className="kpi-icon"><FileText size={15} /></span>
          </div>
          <div className="kpi-value">{data?.documents_processed ?? 0}</div>
          <div className="kpi-sub">{data?.total_documents ?? 0} uploaded</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-card-top">
            <div className="kpi-label">Records Extracted</div>
            <span className="kpi-icon"><Database size={15} /></span>
          </div>
          <div className="kpi-value">{data?.records_extracted ?? 0}</div>
          <div className="kpi-sub">Tables, signals &amp; specifications</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-card-top">
            <div className="kpi-label">Rows Inserted into Excel</div>
            <span className="kpi-icon"><Table2 size={15} /></span>
          </div>
          <div className="kpi-value">{data?.rows_inserted_excel ?? 0}</div>
          <div className="kpi-sub">Verified written &amp; saved</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-card-top">
            <div className="kpi-label">RAG Vector Chunks</div>
            <span className="kpi-icon"><Cpu size={15} /></span>
          </div>
          <div className="kpi-value">{data?.rag_chunks_indexed ?? 0}</div>
          <div className="kpi-sub">{data?.rag_retrievals_count ?? 0} hybrid retrievals</div>
        </div>
      </div>

      {/* Live Background Task Queue */}
      <VisualQueueDisplay
        compact
        title="Live Document & Signal Queue"
        refreshKey={queueRefreshKey}
      />

      {/* Recent Processing Activity */}
      <div className="card">
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 14 }}>
          <h3 className="card-title" style={{ marginBottom: 0 }}>Recent Processing Activity</h3>
          <Link to="/history" style={{ fontSize: '0.83rem', color: 'var(--primary)', textDecoration: 'none', fontWeight: 500 }}>
            Full history →
          </Link>
        </div>

        {(data?.recent_activity || []).length === 0 ? (
          <div className="empty-state">
            <p style={{ marginBottom: 12 }}>No documents processed yet.</p>
            <Link to="/upload" className="btn btn-primary btn-sm">Upload First Document</Link>
          </div>
        ) : (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Document</th>
                  <th>Extraction Status</th>
                  <th>Records</th>
                  <th>Excel Sync</th>
                  <th>Uploaded</th>
                  <th style={{ textAlign: 'right' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {data.recent_activity.map((item) => (
                  <tr key={item.document_id}>
                    <td style={{ fontWeight: 600 }}>{item.filename}</td>
                    <td><span className={`badge badge-${item.status}`}>{item.status}</span></td>
                    <td>{item.records_extracted}</td>
                    <td><span className={`badge badge-${item.sync_status}`}>{item.sync_status.replace(/_/g, ' ')}</span></td>
                    <td style={{ color: 'var(--text-muted)', fontSize: '0.8rem' }}>{new Date(item.upload_time).toLocaleString()}</td>
                    <td style={{ textAlign: 'right' }}>
                      <Link to={`/extracted-data?id=${item.document_id}`} className="btn btn-secondary btn-sm">Inspect</Link>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
