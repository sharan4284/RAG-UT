import React, { useState, useEffect } from 'react';
import { useSearchParams } from 'react-router-dom';
import {
  Table2, Database, Play, CheckCircle2, AlertCircle,
  FileSpreadsheet, ArrowRight, RefreshCw, Sparkles, FolderOpen
} from 'lucide-react';
import {
  listDocuments, getDocumentDomain, inspectLocalExcel,
  updateLocalExcel, getExtractedData
} from '../services/api';

export default function ExcelAutomation() {
  const [searchParams, setSearchParams] = useSearchParams();
  const selectedDocId = searchParams.get('id');

  const [documents, setDocuments] = useState([]);
  const [domainInfo, setDomainInfo] = useState(null);
  const [localFilePath, setLocalFilePath] = useState('demo_data/Target_Master_Tracker.xlsx');
  const [workbookInfo, setWorkbookInfo] = useState(null);
  const [selectedSheet, setSelectedSheet] = useState('');
  const [columnMapping, setColumnMapping] = useState({});
  const [syncing, setSyncing] = useState(false);
  const [syncResult, setSyncResult] = useState(null);
  const [inspecting, setInspecting] = useState(false);
  const [error, setError] = useState(null);

  useEffect(() => {
    loadDocs();
  }, []);

  const loadDocs = async () => {
    try {
      const docs = await listDocuments();
      setDocuments(docs);
      if (!selectedDocId && docs.length > 0) {
        setSearchParams({ id: docs[0].id });
      }
    } catch (err) {
      console.error('Error loading documents:', err);
    }
  };

  useEffect(() => {
    if (selectedDocId) {
      loadDomain(selectedDocId);
    }
  }, [selectedDocId]);

  const loadDomain = async (id) => {
    try {
      const info = await getDocumentDomain(id);
      setDomainInfo(info);
    } catch (err) {
      console.error('Error fetching domain:', err);
    }
  };

  const handleInspectWorkbook = async () => {
    if (!localFilePath.trim()) return;
    try {
      setInspecting(true);
      setError(null);
      const info = await inspectLocalExcel(localFilePath);
      setWorkbookInfo(info);
      if (info.sheets && info.sheets.length > 0) {
        setSelectedSheet(info.sheets[0].sheet_name);
      }
    } catch (err) {
      setError(err.response?.data?.detail || err.message);
    } finally {
      setInspecting(false);
    }
  };

  const handleSyncToExcel = async () => {
    if (!selectedDocId || !localFilePath) return;
    try {
      setSyncing(true);
      setError(null);
      setSyncResult(null);

      const targetSheet = selectedSheet || (domainInfo ? domainInfo.domain_label : 'Extracted_Data');
      const res = await updateLocalExcel(
        Number(selectedDocId),
        localFilePath,
        targetSheet,
        columnMapping
      );
      setSyncResult(res);
      // Re-inspect workbook to show updated rows
      await handleInspectWorkbook();
    } catch (err) {
      setError(err.response?.data?.detail || err.message);
    } finally {
      setSyncing(false);
    }
  };

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Real-Time Local Excel Automation</h1>
          <p className="page-subheading">
            Live bi-directional integration with your actual physical Excel workbooks on disk
          </p>
        </div>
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

      {/* Sync Success Banner */}
      {syncResult && (
        <div className="card" style={{
          backgroundColor: 'var(--success-bg)',
          borderColor: 'var(--success-border)',
          marginBottom: '24px'
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', color: 'var(--success-text)', marginBottom: '8px' }}>
            <CheckCircle2 size={22} />
            <h3 style={{ fontWeight: 600, fontSize: '1.05rem' }}>
              Successfully Updated Local Excel File!
            </h3>
          </div>
          <p style={{ fontSize: '0.9rem', color: 'var(--success-text)', lineHeight: '1.6' }}>
            Target: <strong>{syncResult.file_path}</strong> (Sheet: <em>{syncResult.sheet_name}</em>)<br />
            Rows Appended: <strong>{syncResult.rows_added}</strong> | Duplicates Prevented: <strong>{syncResult.duplicates_skipped}</strong> | Total Current Rows: <strong>{syncResult.total_rows}</strong><br />
            Safety Backup Generated: <code>{syncResult.backup_created}</code>
            {syncResult.live_excel_updated && <><br /><strong>Live Excel COM Sync:</strong> Pushed directly to open Excel application window.</>}
          </p>
        </div>
      )}

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '24px' }}>
        {/* Left: Source Document & Domain Intelligence */}
        <div className="card">
          <h3 style={{ fontSize: '1.05rem', fontWeight: 600, marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <Database size={18} color="var(--primary)" />
            Step 1: Source Document & Domain Intelligence
          </h3>

          <div style={{ marginBottom: '16px' }}>
            <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 600, marginBottom: '6px' }}>
              Select Uploaded Document:
            </label>
            <select
              className="chat-input"
              style={{ width: '100%' }}
              value={selectedDocId || ''}
              onChange={(e) => setSearchParams({ id: e.target.value })}
            >
              {documents.map((d) => (
                <option key={d.id} value={d.id}>
                  #{d.id} - {d.filename} ({d.status.toUpperCase()})
                </option>
              ))}
            </select>
          </div>

          {domainInfo && (
            <div style={{
              backgroundColor: 'var(--bg-tertiary)',
              padding: '16px',
              borderRadius: 'var(--radius-md)',
              marginBottom: '16px'
            }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                <span style={{ fontSize: '0.85rem', fontWeight: 600 }}>Detected Domain Strategy:</span>
                <span className="badge badge-success">{domainInfo.domain_label}</span>
              </div>
              <p style={{ fontSize: '0.825rem', color: 'var(--text-secondary)', marginBottom: '10px' }}>
                Classification confidence: <strong>{(domainInfo.confidence * 100).toFixed(0)}%</strong>.
              </p>

              <div style={{ fontSize: '0.8rem', fontWeight: 600, color: 'var(--text-secondary)', marginBottom: '4px' }}>
                Target Mapped Excel Columns:
              </div>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                {domainInfo.target_columns.map((c, i) => (
                  <span key={i} className="badge badge-secondary">{c}</span>
                ))}
              </div>
            </div>
          )}
        </div>

        {/* Right: Target Local Excel File */}
        <div className="card">
          <h3 style={{ fontSize: '1.05rem', fontWeight: 600, marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <FileSpreadsheet size={18} color="#059669" />
            Step 2: Connect Local Excel File (.xlsx)
          </h3>

          <div style={{ marginBottom: '16px' }}>
            <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 600, marginBottom: '6px' }}>
              Local Excel File Path:
            </label>
            <div style={{ display: 'flex', gap: '8px' }}>
              <input
                type="text"
                className="chat-input"
                style={{ flex: 1 }}
                value={localFilePath}
                onChange={(e) => setLocalFilePath(e.target.value)}
                placeholder="e.g. C:/Users/Documents/Ledger.xlsx"
              />
              <button
                className="btn btn-secondary"
                onClick={handleInspectWorkbook}
                disabled={inspecting || !localFilePath.trim()}
              >
                {inspecting ? 'Connecting...' : 'Inspect File'}
              </button>
            </div>
            <p style={{ fontSize: '0.75rem', color: 'var(--text-muted)', marginTop: '4px' }}>
              Enter the path to any existing or target Excel spreadsheet on your computer.
            </p>
          </div>

          {workbookInfo && (
            <div style={{
              backgroundColor: 'var(--bg-tertiary)',
              padding: '16px',
              borderRadius: 'var(--radius-md)',
              marginBottom: '16px'
            }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                <span style={{ fontSize: '0.85rem', fontWeight: 600 }}>Connected File:</span>
                <span className="badge badge-success">READY</span>
              </div>
              <div style={{ fontSize: '0.85rem', marginBottom: '8px' }}>
                <strong>{workbookInfo.file_name}</strong> ({(workbookInfo.file_size / 1024).toFixed(1)} KB)
              </div>

              <div style={{ marginBottom: '8px' }}>
                <label style={{ fontSize: '0.8rem', fontWeight: 600, display: 'block', marginBottom: '4px' }}>
                  Target Worksheet:
                </label>
                <select
                  className="chat-input"
                  style={{ width: '100%' }}
                  value={selectedSheet}
                  onChange={(e) => setSelectedSheet(e.target.value)}
                >
                  {workbookInfo.sheets.map((s) => (
                    <option key={s.sheet_name} value={s.sheet_name}>
                      {s.sheet_name} ({s.row_count} rows, {s.column_count} cols)
                    </option>
                  ))}
                  <option value="__NEW__">+ Create New Domain Sheet ({domainInfo?.domain_label || 'Data'})</option>
                </select>
              </div>
            </div>
          )}

          {/* Action Trigger */}
          <button
            className="btn btn-primary"
            style={{ width: '100%', padding: '12px', fontSize: '1rem' }}
            onClick={handleSyncToExcel}
            disabled={syncing || !selectedDocId || !localFilePath}
          >
            {syncing ? (
              <>
                <RefreshCw size={18} className="animate-spin" /> Inserting Extracted Data into Excel...
              </>
            ) : (
              <>
                <Play size={18} /> Sync Document Data to Local Excel
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
}
