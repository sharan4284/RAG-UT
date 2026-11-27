import React, { useState, useEffect } from 'react';
import { useSearchParams } from 'react-router-dom';
import {
  Table2, Download, RefreshCw, FileSpreadsheet, CheckCircle2,
  Layers, ShieldAlert, Sparkles
} from 'lucide-react';
import { listDocuments, getExtractedData, generateExcel, getExcelDownloadUrl } from '../services/api';

export default function ExcelPreview() {
  const [searchParams, setSearchParams] = useSearchParams();
  const selectedDocId = searchParams.get('id');

  const [documents, setDocuments] = useState([]);
  const [records, setRecords] = useState([]);
  const [activeSheet, setActiveSheet] = useState('All Extracted Data');
  const [loading, setLoading] = useState(false);
  const [generating, setGenerating] = useState(false);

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
      console.error('Error fetching docs:', err);
    }
  };

  const loadData = async (docId) => {
    if (!docId) return;
    try {
      setLoading(true);
      const data = await getExtractedData(docId);
      setRecords(data);
    } catch (err) {
      console.error('Error fetching data for Excel preview:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (selectedDocId) {
      loadData(selectedDocId);
    }
  }, [selectedDocId]);

  const handleRegenerateExcel = async () => {
    if (!selectedDocId) return;
    try {
      setGenerating(true);
      await generateExcel(selectedDocId);
      alert('Excel workbook successfully regenerated from latest database records!');
    } catch (err) {
      alert('Error: ' + err.message);
    } finally {
      setGenerating(false);
    }
  };

  const currentDoc = documents.find(d => String(d.id) === String(selectedDocId));

  // Determine categories for sheets
  const rawCategories = Array.from(new Set(records.map(r => r.category || 'General')));
  const sheets = [
    'Executive Summary',
    'All Extracted Data',
    ...rawCategories,
    'Verification Audit'
  ];

  // Filter records based on selected sheet
  let displayRecords = records;
  if (activeSheet === 'Verification Audit') {
    displayRecords = records.filter(r => r.confidence < 0.80 || !r.value);
  } else if (activeSheet !== 'Executive Summary' && activeSheet !== 'All Extracted Data') {
    displayRecords = records.filter(r => r.category === activeSheet);
  }

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Automated Excel Workbook Studio</h1>
          <p className="page-subheading">
            Live preview of multi-tab structured spreadsheets formatted with corporate styling and confidence audits
          </p>
        </div>
        {selectedDocId && (
          <div style={{ display: 'flex', gap: '10px' }}>
            <button
              className="btn btn-secondary"
              onClick={handleRegenerateExcel}
              disabled={generating}
            >
              <RefreshCw size={16} className={generating ? 'animate-spin' : ''} />
              {generating ? 'Compiling...' : 'Regenerate Excel'}
            </button>
            <a
              href={getExcelDownloadUrl(selectedDocId)}
              className="btn btn-primary"
              download
            >
              <Download size={16} /> Download .XLSX
            </a>
          </div>
        )}
      </div>

      {/* Document Selector */}
      <div className="card" style={{ marginBottom: '20px', padding: '16px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '16px' }}>
          <label style={{ fontWeight: 600, fontSize: '0.9rem' }}>Active Document:</label>
          <select
            className="chat-input"
            style={{ maxWidth: '420px' }}
            value={selectedDocId || ''}
            onChange={(e) => setSearchParams({ id: e.target.value })}
          >
            {documents.map((d) => (
              <option key={d.id} value={d.id}>
                #{d.id} - {d.filename}
              </option>
            ))}
          </select>
          <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)', marginLeft: 'auto' }}>
            File Format: Microsoft Excel OpenXML (.xlsx)
          </span>
        </div>
      </div>

      {/* Excel Sheet Tabs */}
      <div style={{ display: 'flex', gap: '4px', overflowX: 'auto', borderBottom: '2px solid var(--border-color)', marginBottom: '16px' }}>
        {sheets.map((sheet) => (
          <button
            key={sheet}
            onClick={() => setActiveSheet(sheet)}
            style={{
              padding: '10px 18px',
              border: 'none',
              background: activeSheet === sheet ? 'var(--bg-secondary)' : 'transparent',
              color: activeSheet === sheet ? 'var(--primary)' : 'var(--text-secondary)',
              fontWeight: activeSheet === sheet ? 600 : 500,
              fontSize: '0.875rem',
              cursor: 'pointer',
              borderTop: activeSheet === sheet ? '2px solid var(--primary)' : '2px solid transparent',
              borderLeft: activeSheet === sheet ? '1px solid var(--border-color)' : 'none',
              borderRight: activeSheet === sheet ? '1px solid var(--border-color)' : 'none',
              borderTopLeftRadius: 'var(--radius-sm)',
              borderTopRightRadius: 'var(--radius-sm)',
              display: 'flex',
              alignItems: 'center',
              gap: '6px'
            }}
          >
            {sheet === 'Executive Summary' && <FileSpreadsheet size={14} />}
            {sheet === 'All Extracted Data' && <Table2 size={14} />}
            {sheet === 'Verification Audit' && <ShieldAlert size={14} color="#EF4444" />}
            {sheet}
          </button>
        ))}
      </div>

      {/* Sheet Content Preview */}
      {activeSheet === 'Executive Summary' ? (
        <div className="card" style={{ maxWidth: '850px' }}>
          <div style={{ borderBottom: '2px solid var(--primary)', paddingBottom: '12px', marginBottom: '20px' }}>
            <h2 style={{ fontSize: '1.25rem', fontWeight: 700, color: '#1E3A8A' }}>
              EXECUTIVE DATA EXTRACTION REPORT
            </h2>
            <div style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>
              Source: {currentDoc?.filename} | Format: {currentDoc?.file_type.toUpperCase()}
            </div>
          </div>

          <table className="custom-table" style={{ marginBottom: '24px' }}>
            <thead>
              <tr style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Metric Indicator</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Value</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Description</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td><strong>Total Structured Records</strong></td>
                <td><span className="badge badge-success">{records.length}</span></td>
                <td>Total categorized rows mapped across document</td>
              </tr>
              <tr>
                <td><strong>Distinct Categories</strong></td>
                <td>{rawCategories.length}</td>
                <td>Components, Measurements, Specs, Connections, etc.</td>
              </tr>
              <tr>
                <td><strong>Verification Audit Flags</strong></td>
                <td>
                  <span className="badge badge-warning">
                    {records.filter(r => r.confidence < 0.80).length} records
                  </span>
                </td>
                <td>Extractions requiring human inspection</td>
              </tr>
            </tbody>
          </table>

          <h3 style={{ fontSize: '1rem', fontWeight: 600, marginBottom: '12px', color: '#1E3A8A' }}>
            Worksheet Index
          </h3>
          <ul style={{ paddingLeft: '20px', fontSize: '0.9rem', lineHeight: '1.8' }}>
            {sheets.filter(s => s !== 'Executive Summary').map(s => (
              <li key={s}>
                <strong>{s}</strong>: {records.filter(r => s === 'All Extracted Data' || r.category === s || (s === 'Verification Audit' && r.confidence < 0.80)).length} rows
              </li>
            ))}
          </ul>
        </div>
      ) : (
        <div className="table-container">
          <table className="custom-table">
            <thead>
              <tr style={{ backgroundColor: '#1E3A8A' }}>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Record ID</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Category</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Field Name</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Extracted Value</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Unit</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Confidence</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Page Ref</th>
                <th style={{ backgroundColor: '#1E3A8A', color: '#FFF' }}>Source Type</th>
              </tr>
            </thead>
            <tbody>
              {displayRecords.length === 0 ? (
                <tr>
                  <td colSpan="8" style={{ textAlign: 'center', padding: '36px', color: 'var(--text-muted)' }}>
                    No rows present for sheet '{activeSheet}'.
                  </td>
                </tr>
              ) : (
                displayRecords.map((r) => (
                  <tr key={r.id}>
                    <td>{r.id}</td>
                    <td><span className="badge badge-secondary">{r.category}</span></td>
                    <td style={{ fontWeight: 600 }}>{r.field_name}</td>
                    <td>{r.value || <em>Empty</em>}</td>
                    <td>{r.unit || '-'}</td>
                    <td>
                      <span className={`badge ${r.confidence >= 0.8 ? 'badge-success' : 'badge-warning'}`}>
                        {(r.confidence * 100).toFixed(0)}%
                      </span>
                    </td>
                    <td>Page {r.page_number}</td>
                    <td>{r.source_type?.toUpperCase()}</td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
