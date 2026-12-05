import React, { useState, useEffect, useRef } from 'react';
import { Link } from 'react-router-dom';
import {
  CheckCircle2, AlertCircle, UploadCloud, FileSpreadsheet, ArrowRight, RefreshCw,
  Play, Laptop, BookOpen, Download
} from 'lucide-react';
import {
  getDashboardSummary, autoConnectExcel, openWorkbookInDesktop,
  downloadActiveExcel, formatApiError
} from '../services/api';

export default function DashboardPage() {
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);
  const [connecting, setConnecting] = useState(false);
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
        (d.detected_open_workbook || d.excel_installed || d.agent_online) &&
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

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Dashboard</h2>
          <p className="page-desc">Document extraction progress and real Microsoft Excel workbook synchronization status.</p>
        </div>
        <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap' }}>
          <button className="btn btn-secondary" onClick={loadDashboard} disabled={loading}>
            <RefreshCw size={15} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
          <Link to="/upload" className="btn btn-primary">
            <UploadCloud size={15} /> Upload Documents
          </Link>
        </div>
      </div>

      {error && <div className="alerts alert-danger">{error}</div>}

      {/* Microsoft Excel Connection Card */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 14 }}>
          <div style={{ minWidth: 0, flex: '1 1 260px', maxWidth: '100%' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
              <FileSpreadsheet size={18} color="var(--primary)" />
              <span style={{ fontWeight: 600, fontSize: '0.98rem' }}>Microsoft Excel Connection</span>
              <span className={`badge ${data?.workbook_connected ? 'badge-success' : 'badge-neutral'}`}>
                {data?.workbook_connected ? <CheckCircle2 size={12} /> : <AlertCircle size={12} />}
                {data?.workbook_connected ? (data.workbook_live_open ? 'Connected (Live in Excel)' : 'Connected (Saved File)') : 'Not Connected'}
              </span>
              {data?.operating_mode && (
                <span className="badge badge-neutral">
                  Mode: {data.operating_mode === 'auto' ? 'Automatic' : 'Review'}
                </span>
              )}
            </div>
            <div style={{ marginTop: 8, display: 'flex', flexWrap: 'wrap', gap: '8px 24px', fontSize: '0.84rem', color: 'var(--text-secondary)' }}>
              <span>Workbook: <strong style={{ color: 'var(--text-primary)' }}>{data?.workbook_name || 'None selected'}</strong></span>
              <span>Worksheet: <strong style={{ color: 'var(--text-primary)' }}>{data?.worksheet_name || '—'}</strong></span>
              <span>Last Saved: <strong style={{ color: 'var(--text-primary)' }}>{data?.last_saved_at ? new Date(data.last_saved_at).toLocaleString() : 'Never saved yet'}</strong></span>
            </div>
            {data?.workbook_path && (
              <div style={{ marginTop: 4, fontSize: '0.76rem', color: 'var(--text-muted)', fontFamily: 'monospace', overflowWrap: 'anywhere', wordBreak: 'break-all' }}>
                {data.workbook_path}
              </div>
            )}
          </div>

          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            {data?.workbook_connected ? (
              <>
                <button className="btn btn-primary btn-sm" onClick={handleOpenExcel}>
                  Open Workbook in Excel
                </button>
                <button
                  type="button"
                  className="btn btn-secondary btn-sm"
                  onClick={() =>
                    downloadActiveExcel(data.workbook_path, data.workbook_name || 'ExcelFlow_Workbook.xlsx').catch((err) =>
                      setError(formatApiError(err))
                    )
                  }
                >
                  <Download size={14} /> Download Excel
                </button>
              </>
            ) : (
              <button className="btn btn-primary btn-sm" onClick={handleAutoConnectAndLaunch} disabled={connecting}>
                <Play size={14} /> {connecting ? 'Connecting Excel...' : 'Auto-Connect & Open Excel'}
              </button>
            )}
            <Link to="/excel" className="btn btn-secondary btn-sm">
              Manage Workbook <ArrowRight size={14} />
            </Link>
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
            <BookOpen size={17} color="var(--primary)" /> How to Use ExcelFlow & Automated Sync
          </div>
          <span className={`badge ${data?.agent_online || data?.excel_installed ? 'badge-success' : 'badge-neutral'}`}>
            <Laptop size={12} />{' '}
            {data?.excel_installed
              ? 'Microsoft Excel Desktop Ready (Auto COM)'
              : 'Cloud Server Mode — Excel (.xlsx) Export Ready'}
          </span>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: 12 }}>
          <div style={{ padding: '12px 14px', borderRadius: 10, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)' }}>
            <div style={{ fontWeight: 700, fontSize: '0.86rem', marginBottom: 4 }}>1. Connect Microsoft Excel</div>
            <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
              Open any workbook in Excel Desktop (ExcelFlow auto-connects it) or click <strong>Auto-Connect & Open Excel</strong> above to create and launch <code>ExcelFlow_Auto_Output.xlsx</code>.
            </p>
          </div>
          <div style={{ padding: '12px 14px', borderRadius: 10, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)' }}>
            <div style={{ fontWeight: 700, fontSize: '0.86rem', marginBottom: 4 }}>2. Upload PDF or Image</div>
            <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
              Drop PDFs (digital, scanned, or password-protected) or JPG/PNG/TIFF files on <strong>Upload & Extract</strong> and click <strong>EXTRACT AND UPDATE EXCEL</strong>.
            </p>
          </div>
          <div style={{ padding: '12px 14px', borderRadius: 10, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)' }}>
            <div style={{ fontWeight: 700, fontSize: '0.86rem', marginBottom: 4 }}>3. Automatic Excel & RAG Sync</div>
            <p style={{ fontSize: '0.79rem', color: 'var(--text-secondary)', margin: 0 }}>
              ExcelFlow indexes chunks into ChromaDB, maps columns automatically, inserts & saves rows in Microsoft Excel, verifies cells, and lets you <strong>Download</strong> or pull manual Excel edits anytime.
            </p>
          </div>
        </div>
      </div>

      {/* Real Persistent KPIs */}
      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-label">Documents Processed</div>
          <div className="kpi-value">{data?.documents_processed ?? 0}</div>
          <div className="kpi-sub">{data?.total_documents ?? 0} uploaded</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Records Extracted</div>
          <div className="kpi-value">{data?.records_extracted ?? 0}</div>
          <div className="kpi-sub">Tables, signals & specifications</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Rows Inserted into Excel</div>
          <div className="kpi-value">{data?.rows_inserted_excel ?? 0}</div>
          <div className="kpi-sub">Verified written & saved</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">RAG Vector Chunks</div>
          <div className="kpi-value">{data?.rag_chunks_indexed ?? 0}</div>
          <div className="kpi-sub">{data?.rag_retrievals_count ?? 0} hybrid retrievals</div>
        </div>
      </div>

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
