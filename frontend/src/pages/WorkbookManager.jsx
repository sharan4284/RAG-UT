import React, { useState } from 'react';
import {
  FileSpreadsheet, PlusCircle, CheckCircle2, AlertCircle,
  RefreshCw, Search, ShieldCheck, Database, Table2
} from 'lucide-react';
import { inspectLocalExcel, createLocalExcel } from '../services/api';

export default function WorkbookManager() {
  const [filePath, setFilePath] = useState('demo_data/Enterprise_Ledger.xlsx');
  const [workbookData, setWorkbookData] = useState(null);
  const [activeSheetIndex, setActiveSheetIndex] = useState(0);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);

  // New Workbook Form Modal / State
  const [showCreateModal, setShowCreateModal] = useState(false);
  const [newFilePath, setNewFilePath] = useState('demo_data/New_Audit_Master.xlsx');
  const [newSheetName, setNewSheetName] = useState('Transactions');
  const [newHeaders, setNewHeaders] = useState('Date, Reference, Particulars, Debit, Credit, Balance');
  const [creating, setCreating] = useState(false);

  const handleInspect = async () => {
    if (!filePath.trim()) return;
    try {
      setLoading(true);
      setError(null);
      const data = await inspectLocalExcel(filePath);
      setWorkbookData(data);
      setActiveSheetIndex(0);
    } catch (err) {
      setError(err.response?.data?.detail || err.message);
      setWorkbookData(null);
    } finally {
      setLoading(false);
    }
  };

  const handleCreateNew = async () => {
    if (!newFilePath.trim()) return;
    try {
      setCreating(true);
      setError(null);
      const headerList = newHeaders.split(',').map(h => h.strip ? h.strip() : h.trim()).filter(Boolean);
      const res = await createLocalExcel(newFilePath, newSheetName, headerList);
      setWorkbookData(res);
      setFilePath(newFilePath);
      setShowCreateModal(false);
      alert('Local Excel workbook created successfully!');
    } catch (err) {
      setError(err.response?.data?.detail || err.message);
    } finally {
      setCreating(false);
    }
  };

  const currentSheet = workbookData?.sheets?.[activeSheetIndex];

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Local Excel Workbook Manager</h1>
          <p className="page-subheading">
            Connect, inspect, verify, and initialize physical Microsoft Excel (.xlsx) files on your computer
          </p>
        </div>
        <button className="btn btn-primary" onClick={() => setShowCreateModal(true)}>
          <PlusCircle size={16} /> Create New Workbook
        </button>
      </div>

      {error && (
        <div style={{
          backgroundColor: 'var(--danger-bg)',
          color: 'var(--danger-text)',
          border: '1px solid var(--danger-border)',
          borderRadius: 'var(--radius-md)',
          padding: '12px 16px',
          marginBottom: '20px',
          display: 'flex',
          alignItems: 'center',
          gap: '8px'
        }}>
          <AlertCircle size={18} />
          <span>{error}</span>
        </div>
      )}

      {/* Connection Bar */}
      <div className="card" style={{ marginBottom: '24px', padding: '16px' }}>
        <div style={{ display: 'flex', gap: '12px', alignItems: 'center', flexWrap: 'wrap' }}>
          <label style={{ fontWeight: 600, fontSize: '0.9rem' }}>Local File Path:</label>
          <input
            type="text"
            className="chat-input"
            style={{ flex: 1, minWidth: '320px' }}
            value={filePath}
            onChange={(e) => setFilePath(e.target.value)}
            placeholder="e.g. C:/Users/Documents/Ledger.xlsx or relative path demo_data/..."
          />
          <button className="btn btn-primary" onClick={handleInspect} disabled={loading || !filePath.trim()}>
            {loading ? <RefreshCw size={16} className="animate-spin" /> : <Search size={16} />}
            {loading ? 'Inspecting...' : 'Connect Workbook'}
          </button>
        </div>
      </div>

      {/* Workbook Info */}
      {workbookData ? (
        <div>
          {/* Metadata Card */}
          <div className="card" style={{ marginBottom: '20px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px' }}>
              <div>
                <h2 style={{ fontSize: '1.15rem', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <FileSpreadsheet size={20} color="#059669" />
                  {workbookData.file_name}
                </h2>
                <div style={{ fontSize: '0.825rem', color: 'var(--text-muted)', marginTop: '4px' }}>
                  Location: <code>{workbookData.file_path}</code>
                </div>
              </div>
              <div style={{ display: 'flex', gap: '10px' }}>
                <span className="badge badge-success">
                  {workbookData.sheets.length} Worksheet(s)
                </span>
                <span className="badge badge-secondary">
                  {(workbookData.file_size / 1024).toFixed(1)} KB
                </span>
              </div>
            </div>
          </div>

          {/* Sheet Tabs */}
          <div style={{ display: 'flex', gap: '6px', borderBottom: '2px solid var(--border-color)', marginBottom: '16px', overflowX: 'auto' }}>
            {workbookData.sheets.map((s, idx) => (
              <button
                key={s.sheet_name}
                onClick={() => setActiveSheetIndex(idx)}
                style={{
                  padding: '10px 18px',
                  background: activeSheetIndex === idx ? 'var(--bg-secondary)' : 'transparent',
                  color: activeSheetIndex === idx ? 'var(--primary)' : 'var(--text-secondary)',
                  fontWeight: activeSheetIndex === idx ? 600 : 500,
                  fontSize: '0.875rem',
                  border: 'none',
                  borderTop: activeSheetIndex === idx ? '2px solid var(--primary)' : '2px solid transparent',
                  borderLeft: activeSheetIndex === idx ? '1px solid var(--border-color)' : 'none',
                  borderRight: activeSheetIndex === idx ? '1px solid var(--border-color)' : 'none',
                  borderTopLeftRadius: 'var(--radius-sm)',
                  borderTopRightRadius: 'var(--radius-sm)',
                  cursor: 'pointer'
                }}
              >
                {s.sheet_name} ({s.row_count} rows)
              </button>
            ))}
          </div>

          {/* Active Sheet Table Preview */}
          {currentSheet && (
            <div className="table-container">
              <table className="custom-table">
                <thead>
                  <tr style={{ backgroundColor: '#1E3A8A' }}>
                    {currentSheet.headers.map((h, i) => (
                      <th key={i} style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {currentSheet.sample_rows.length === 0 ? (
                    <tr>
                      <td colSpan={Math.max(currentSheet.headers.length, 1)} style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                        Worksheet contains no data rows yet. Ready for automated record insertion.
                      </td>
                    </tr>
                  ) : (
                    currentSheet.sample_rows.map((row, rIdx) => (
                      <tr key={rIdx}>
                        {row.map((cell, cIdx) => (
                          <td key={cIdx}>{cell !== null ? String(cell) : ''}</td>
                        ))}
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          )}
        </div>
      ) : (
        <div className="card" style={{ textAlign: 'center', padding: '60px 0' }}>
          <FileSpreadsheet size={48} style={{ opacity: 0.3, margin: '0 auto 12px', color: 'var(--text-muted)' }} />
          <h3 style={{ fontSize: '1.1rem', fontWeight: 600 }}>No Local Workbook Connected</h3>
          <p style={{ color: 'var(--text-secondary)', maxWidth: '460px', margin: '8px auto 0' }}>
            Enter a local Excel path above or click "Create New Workbook" to create a fresh workbook for data automation.
          </p>
        </div>
      )}

      {/* Create New Workbook Modal */}
      {showCreateModal && (
        <div style={{
          position: 'fixed', top: 0, left: 0, right: 0, bottom: 0,
          backgroundColor: 'rgba(0,0,0,0.6)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 100
        }}>
          <div className="card" style={{ width: '520px', maxWidth: '90%' }}>
            <h3 style={{ fontSize: '1.15rem', fontWeight: 700, marginBottom: '16px' }}>
              Create New Local Excel Workbook
            </h3>

            <div style={{ marginBottom: '14px' }}>
              <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 600, marginBottom: '4px' }}>
                Target File Path:
              </label>
              <input
                type="text"
                className="chat-input"
                style={{ width: '100%' }}
                value={newFilePath}
                onChange={(e) => setNewFilePath(e.target.value)}
                placeholder="e.g. demo_data/New_Ledger.xlsx"
              />
            </div>

            <div style={{ marginBottom: '14px' }}>
              <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 600, marginBottom: '4px' }}>
                Initial Worksheet Name:
              </label>
              <input
                type="text"
                className="chat-input"
                style={{ width: '100%' }}
                value={newSheetName}
                onChange={(e) => setNewSheetName(e.target.value)}
              />
            </div>

            <div style={{ marginBottom: '20px' }}>
              <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 600, marginBottom: '4px' }}>
                Column Headers (Comma separated):
              </label>
              <textarea
                className="chat-input"
                style={{ width: '100%', height: '80px', fontFamily: 'monospace' }}
                value={newHeaders}
                onChange={(e) => setNewHeaders(e.target.value)}
              />
            </div>

            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
              <button className="btn btn-secondary" onClick={() => setShowCreateModal(false)}>
                Cancel
              </button>
              <button className="btn btn-primary" onClick={handleCreateNew} disabled={creating || !newFilePath.trim()}>
                {creating ? 'Creating...' : 'Initialize Workbook'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
