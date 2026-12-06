import React, { useState, useEffect, useRef } from 'react';
import { Link } from 'react-router-dom';
import {
  CheckCircle2,
  AlertCircle,
  UploadCloud,
  FileSpreadsheet,
  ArrowRight,
  RefreshCw,
  BookOpen,
  Download,
  Server,
  Cpu,
  Database,
  Clock,
  AlertTriangle,
} from 'lucide-react';
import {
  getDashboardSummary,
  autoConnectExcel,
  downloadActiveExcel,
  getWebSocketGlobalUrl,
  createReconnectingWebSocket,
  formatApiError,
} from '../services/api';
import VisualQueueDisplay from '../components/VisualQueueDisplay';

function formatMs(ms) {
  const n = Number(ms || 0);
  if (!n || n <= 0) return '—';
  return n >= 1000 ? `${(n / 1000).toFixed(2)}s` : `${Math.round(n)}ms`;
}

export default function DashboardPage() {
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);
  const [queueRefreshKey, setQueueRefreshKey] = useState(0);
  const [error, setError] = useState(null);
  const autoTriedRef = useRef(false);

  const loadDashboard = async () => {
    try {
      setLoading(true);
      setError(null);
      let d = await getDashboardSummary();
      if (!d.workbook_connected && !d.excel_disconnected && !autoTriedRef.current) {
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
    let closed = false;
    let debounceTimer = null;
    const disposeWs = createReconnectingWebSocket(getWebSocketGlobalUrl, {
      onMessage: (evt) => {
        try {
          const msg = JSON.parse(evt.data);
          const isTerminal =
            msg?.stage === 'completed' ||
            msg?.stage === 'error' ||
            msg?.stage === 'cancelled' ||
            msg?.type === 'job_completed' ||
            msg?.type === 'job_failed' ||
            msg?.type === 'excel_sync';
          if (isTerminal || msg?.stage || msg?.type === 'job_stage') {
            setQueueRefreshKey((k) => k + 1);
            if (isTerminal) {
              clearTimeout(debounceTimer);
              debounceTimer = setTimeout(() => {
                if (!closed) loadDashboard();
              }, 350);
            }
          }
        } catch {
          // Ignore malformed keepalive frames
        }
      },
    });
    return () => {
      closed = true;
      clearInterval(timer);
      clearTimeout(debounceTimer);
      disposeWs();
    };
  }, []);

  const backendHealthy = data?.backend_health?.status === 'healthy';
  const onlineConnected = Boolean(data?.excel_online?.connected && data?.excel_online?.workbook_selected);

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Operational Overview</h2>
          <p className="page-desc">
            Backend health, AI extraction engines, dataset intelligence, processing metrics, and live Excel synchronization.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap' }}>
          <button
            className="btn btn-secondary"
            onClick={() => {
              setQueueRefreshKey((k) => k + 1);
              loadDashboard();
            }}
            disabled={loading}
          >
            <RefreshCw size={15} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
          <Link to="/upload" className="btn btn-primary">
            <UploadCloud size={15} /> Upload Documents
          </Link>
        </div>
      </div>

      {error && <div className="alerts alert-danger">{error}</div>}

      {/* Platform Health, AI Pipeline & Dataset Intelligence Telemetry Strip */}
      <div className="ops-grid">
        <div className="ops-tile">
          <div className="ops-tile-header">
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
              <Server size={14} color="var(--primary)" /> Backend Health
            </span>
            <span className={`badge ${backendHealthy ? 'badge-success' : 'badge-neutral'}`}>
              {backendHealthy ? 'Healthy' : 'Checking'}
            </span>
          </div>
          <div className="ops-tile-value">
            Worker: {String(data?.backend_health?.worker_status || 'running').toUpperCase()}
          </div>
          <div className="ops-tile-detail">
            Active: {data?.backend_health?.active_jobs ?? 0} · Queued: {data?.backend_health?.queued_jobs ?? 0} · Uptime: {data?.backend_health?.uptime_seconds ?? 0}s
          </div>
        </div>

        <div className="ops-tile">
          <div className="ops-tile-header">
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
              <Cpu size={14} color="var(--primary)" /> AI Processing Status
            </span>
            <span className="badge badge-success">Ready</span>
          </div>
          <div className="ops-tile-value" style={{ fontSize: '0.94rem' }}>
            {data?.ai_status?.vision_model || 'local-cv-v2'}
          </div>
          <div className="ops-tile-detail">
            OCR: {data?.ai_status?.ocr_engine || 'pdfjs-sharp'} · Vectors: {data?.ai_status?.embedding_model || '384-d'}
          </div>
        </div>

        <div className="ops-tile">
          <div className="ops-tile-header">
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
              <Database size={14} color="var(--primary)" /> Dataset Indexing
            </span>
            <Link to="/datasets" style={{ fontSize: '0.75rem', color: 'var(--primary)', fontWeight: 600, textDecoration: 'none' }}>
              Manage →
            </Link>
          </div>
          <div className="ops-tile-value">
            {data?.datasets_summary?.approved ?? 0} / {data?.datasets_summary?.total ?? 0} Approved
          </div>
          <div className="ops-tile-detail">
            {data?.datasets_summary?.reference_vectors ?? 0} ref vectors · {data?.skills_summary?.approved ?? 0} active Excel skill(s)
          </div>
        </div>

        <div className="ops-tile">
          <div className="ops-tile-header">
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
              <Clock size={14} color="var(--primary)" /> Processing Duration
            </span>
            {data?.failed_jobs > 0 ? (
              <span className="badge badge-danger">{data.failed_jobs} Failed</span>
            ) : (
              <span className="badge badge-success">0 Failed</span>
            )}
          </div>
          <div className="ops-tile-value">Avg {formatMs(data?.avg_processing_ms)}</div>
          <div className="ops-tile-detail">
            Last run: {formatMs(data?.last_processing_ms)} · Mode: {data?.operating_mode === 'auto' ? 'Automatic' : 'Review'}
          </div>
        </div>
      </div>

      {/* Connected Workbook & Excel Online Sync Card */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 14 }}>
          <div style={{ minWidth: 0, flex: '1 1 260px', maxWidth: '100%' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
              <FileSpreadsheet size={18} color="var(--primary)" />
              <span style={{ fontWeight: 600, fontSize: '0.98rem' }}>Connected Microsoft Excel Workbook</span>
              <span
                className={`badge ${
                  onlineConnected
                    ? 'badge-success'
                    : data?.excel_online?.connected
                      ? 'badge-warning'
                      : 'badge-neutral'
                }`}
              >
                {onlineConnected ? <CheckCircle2 size={12} /> : <AlertCircle size={12} />}
                {onlineConnected
                  ? 'Connected (Microsoft Graph Live)'
                  : data?.excel_online?.connected
                    ? 'Signed In · Select Workbook'
                    : data?.workbook_connected
                      ? 'Local .xlsx Active'
                      : 'Not Connected'}
              </span>
            </div>
            <div style={{ marginTop: 8, display: 'flex', flexWrap: 'wrap', gap: '8px 24px', fontSize: '0.84rem', color: 'var(--text-secondary)' }}>
              <span>
                Account:{' '}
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
                Local Backup:{' '}
                <strong style={{ color: 'var(--text-primary)' }}>
                  {data?.workbook_connected ? `${data.workbook_name} (${data.worksheet_name})` : 'None'}
                </strong>
              </span>
              <span>
                Last Sync:{' '}
                <strong style={{ color: 'var(--text-primary)' }}>
                  {data?.excel_online?.last_synced_at
                    ? new Date(data.excel_online.last_synced_at).toLocaleString()
                    : data?.last_saved_at
                      ? new Date(data.last_saved_at).toLocaleString()
                      : 'Never synced yet'}
                </strong>
              </span>
            </div>
            {data?.excel_online?.last_error && (
              <div style={{ marginTop: 6, fontSize: '0.78rem', color: 'var(--danger-text)', display: 'flex', alignItems: 'center', gap: 6 }}>
                <AlertTriangle size={13} /> Last Graph Error: {data.excel_online.last_error}
              </div>
            )}
          </div>

          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <Link to="/excel" className="btn btn-primary btn-sm">
              {data?.excel_online?.connected ? 'Manage Excel Online' : 'Connect Excel'} <ArrowRight size={14} />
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
                <Download size={14} /> Download XLSX
              </button>
            )}
          </div>
        </div>
        {data?.pending_updates_count > 0 && (
          <div style={{ marginTop: 12, paddingTop: 10, borderTop: '1px solid var(--glass-border)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '0.82rem', color: 'var(--warning-text)' }}>
            <span><strong>{data.pending_updates_count}</strong> pending Excel update(s) queued safely while disconnected.</span>
            <Link to="/excel" className="btn btn-secondary btn-sm">Reconnect &amp; Flush Queue</Link>
          </div>
        )}
      </div>

      {/* Key Operational Metrics */}
      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-label">Documents Processed</div>
          <div className="kpi-value">{data?.documents_processed ?? 0}</div>
          <div className="kpi-sub">{data?.total_documents ?? 0} total uploaded</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Records Extracted</div>
          <div className="kpi-value">{data?.records_extracted ?? 0}</div>
          <div className="kpi-sub">{data?.rag_chunks_indexed ?? 0} RAG chunks indexed</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Successful Excel Writes</div>
          <div className="kpi-value" style={{ color: 'var(--success-text)' }}>{data?.successful_excel_writes ?? 0}</div>
          <div className="kpi-sub">{data?.rows_inserted_excel ?? 0} verified row(s) · {data?.worksheets_created ?? 0} worksheet(s)</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Failed Jobs</div>
          <div className="kpi-value" style={{ color: (data?.failed_jobs ?? 0) > 0 ? 'var(--danger-text)' : 'var(--text-primary)' }}>
            {data?.failed_jobs ?? 0}
          </div>
          <div className="kpi-sub">{data?.rag_retrievals_count ?? 0} hybrid RAG retrievals</div>
        </div>
      </div>

      {/* Live Background Task Queue */}
      <VisualQueueDisplay
        compact
        title="Live Document & Signal Queue"
        refreshKey={queueRefreshKey}
      />

      {/* Quick Workflow Reference + Recent Processing History */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12, flexWrap: 'wrap', marginBottom: 12 }}>
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
            <BookOpen size={17} color="var(--primary)" /> Automated Document-to-Excel Workflow
          </div>
          <Link to="/skills" style={{ fontSize: '0.82rem', color: 'var(--primary)', textDecoration: 'none', fontWeight: 600 }}>
            Configure Excel Skills ({data?.skills_summary?.approved ?? 0} active) →
          </Link>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: 12 }}>
          <div style={{ padding: '12px 14px', borderRadius: 10, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)' }}>
            <div style={{ fontWeight: 700, fontSize: '0.86rem', marginBottom: 4 }}>1. Connect Microsoft Excel</div>
            <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
              Link OneDrive / SharePoint via OAuth 2.0 + PKCE or use the workspace <code>.xlsx</code> workbook with schema matching.
            </p>
          </div>
          <div style={{ padding: '12px 14px', borderRadius: 10, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)' }}>
            <div style={{ fontWeight: 700, fontSize: '0.86rem', marginBottom: 4 }}>2. Ingest Reference Datasets &amp; Files</div>
            <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
              Upload PDF, DOCX, spreadsheets, cost sheets, or railway signal images. Local CV, OCR, and hybrid RAG verify values against approved standards.
            </p>
          </div>
          <div style={{ padding: '12px 14px', borderRadius: 10, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)' }}>
            <div style={{ fontWeight: 700, fontSize: '0.86rem', marginBottom: 4 }}>3. Verified Write &amp; Read-Back</div>
            <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
              Every write preserves existing formulas, prevents duplicates, applies learned skill styles, and verifies written cells via read-back.
            </p>
          </div>
        </div>
      </div>

      {/* Recent Processing Activity */}
      <div className="card">
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 14 }}>
          <h3 className="card-title" style={{ marginBottom: 0 }}>Recent Uploads &amp; Processing History</h3>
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
                  <th>Status</th>
                  <th>Records</th>
                  <th>Duration</th>
                  <th>Target Sheet</th>
                  <th>Excel Sync</th>
                  <th>Uploaded</th>
                  <th style={{ textAlign: 'right' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {data.recent_activity.map((item) => (
                  <tr key={item.document_id}>
                    <td>
                      <div style={{ fontWeight: 600 }}>{item.filename}</div>
                      {item.error_message && (
                        <div style={{ fontSize: '0.72rem', color: 'var(--danger-text)', marginTop: 2 }}>
                          {item.error_message}
                        </div>
                      )}
                    </td>
                    <td><span className={`badge badge-${item.status}`}>{item.status}</span></td>
                    <td>{item.records_extracted}</td>
                    <td style={{ fontFamily: 'JetBrains Mono, monospace', fontSize: '0.78rem' }}>
                      {formatMs(item.processing_time_ms)}
                    </td>
                    <td style={{ fontSize: '0.78rem', color: 'var(--text-secondary)' }}>
                      {item.destination_worksheet || '—'}
                    </td>
                    <td><span className={`badge badge-${item.sync_status}`}>{item.sync_status.replace(/_/g, ' ')}</span></td>
                    <td style={{ color: 'var(--text-muted)', fontSize: '0.8rem', whiteSpace: 'nowrap' }}>
                      {new Date(item.upload_time).toLocaleString()}
                    </td>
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
