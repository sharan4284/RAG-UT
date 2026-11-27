import React, { useState, useEffect } from 'react';
import { useSearchParams } from 'react-router-dom';
import {
  Table2, Database, Download, RefreshCw, Layers,
  FileSpreadsheet, ArrowRight, CheckCircle2
} from 'lucide-react';
import { listDocuments, getExtractedData, getExcelDownloadUrl } from '../services/api';

export default function TableExtraction() {
  const [searchParams, setSearchParams] = useSearchParams();
  const selectedDocId = searchParams.get('id');

  const [documents, setDocuments] = useState([]);
  const [tableRecords, setTableRecords] = useState([]);
  const [loading, setLoading] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');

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

  const loadTableData = async (docId) => {
    if (!docId) return;
    try {
      setLoading(true);
      const data = await getExtractedData(docId);
      // Filter records sourced from tables
      const tbls = data.filter(r => r.source_type === 'table' || (r.category && r.category.toLowerCase().includes('table')) || r.category === 'Bill of Materials' || r.category === 'Banking Transactions');
      setTableRecords(tbls);
    } catch (err) {
      console.error('Error fetching table records:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (selectedDocId) {
      loadTableData(selectedDocId);
    }
  }, [selectedDocId]);

  const filtered = tableRecords.filter(r =>
    r.field_name.toLowerCase().includes(searchTerm.toLowerCase()) ||
    (r.value && r.value.toLowerCase().includes(searchTerm.toLowerCase()))
  );

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Table Extraction & Matrix Parsing</h1>
          <p className="page-subheading">
            Automatic table detection, row/column structure preservation, and merged cell mapping
          </p>
        </div>
        {selectedDocId && (
          <a
            href={getExcelDownloadUrl(selectedDocId)}
            className="btn btn-primary"
            download
          >
            <Download size={16} /> Export Tabular Dataset
          </a>
        )}
      </div>

      {/* Document Selector & Filter */}
      <div className="card" style={{ marginBottom: '20px', padding: '16px' }}>
        <div style={{ display: 'flex', gap: '16px', alignItems: 'center', flexWrap: 'wrap' }}>
          <label style={{ fontWeight: 600, fontSize: '0.9rem' }}>Select Document:</label>
          <select
            className="chat-input"
            style={{ maxWidth: '380px' }}
            value={selectedDocId || ''}
            onChange={(e) => setSearchParams({ id: e.target.value })}
          >
            {documents.map((d) => (
              <option key={d.id} value={d.id}>
                #{d.id} - {d.filename}
              </option>
            ))}
          </select>

          <input
            type="text"
            className="chat-input"
            style={{ flex: 1, minWidth: '220px' }}
            placeholder="Search rows or cell values..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />

          <button className="btn btn-secondary btn-sm" onClick={() => loadTableData(selectedDocId)} disabled={loading}>
            <RefreshCw size={14} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
        </div>
      </div>

      {/* Summary KPI */}
      <div className="grid-stats" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', marginBottom: '20px' }}>
        <div className="card stat-card">
          <div className="stat-icon" style={{ backgroundColor: '#EFF6FF', color: '#2563EB' }}>
            <Table2 size={24} />
          </div>
          <div>
            <div className="stat-value">{tableRecords.length}</div>
            <div className="stat-label">Mapped Table Cells</div>
          </div>
        </div>

        <div className="card stat-card">
          <div className="stat-icon" style={{ backgroundColor: '#ECFDF5', color: '#059669' }}>
            <CheckCircle2 size={24} />
          </div>
          <div>
            <div className="stat-value">
              {new Set(tableRecords.map(r => r.category)).size}
            </div>
            <div className="stat-label">Tabular Categories</div>
          </div>
        </div>
      </div>

      {/* Data Table */}
      <div className="table-container">
        <table className="custom-table">
          <thead>
            <tr>
              <th style={{ width: '70px' }}>ID</th>
              <th>Category</th>
              <th>Header / Field Reference</th>
              <th>Extracted Value</th>
              <th>Unit</th>
              <th>Confidence</th>
              <th>Page</th>
            </tr>
          </thead>
          <tbody>
            {loading ? (
              <tr>
                <td colSpan="7" style={{ textAlign: 'center', padding: '36px', color: 'var(--text-muted)' }}>
                  Extracting table data...
                </td>
              </tr>
            ) : filtered.length === 0 ? (
              <tr>
                <td colSpan="7" style={{ textAlign: 'center', padding: '36px', color: 'var(--text-muted)' }}>
                  No table records detected for this document.
                </td>
              </tr>
            ) : (
              filtered.map((r) => (
                <tr key={r.id}>
                  <td style={{ color: 'var(--text-muted)', fontSize: '0.8rem' }}>#{r.id}</td>
                  <td>
                    <span className="badge badge-secondary">{r.category}</span>
                  </td>
                  <td style={{ fontWeight: 600 }}>{r.field_name}</td>
                  <td>{r.value || <em>Empty</em>}</td>
                  <td>{r.unit || '-'}</td>
                  <td>
                    <span className={`badge ${r.confidence >= 0.8 ? 'badge-success' : 'badge-warning'}`}>
                      {(r.confidence * 100).toFixed(0)}%
                    </span>
                  </td>
                  <td>Page {r.page_number}</td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}
