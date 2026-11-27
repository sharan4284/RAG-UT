import React, { useState, useEffect } from 'react';
import { useSearchParams } from 'react-router-dom';
import {
  Database, Search, Filter, Edit3, Check, X,
  Download, RefreshCw, AlertCircle, ArrowUpDown
} from 'lucide-react';
import { listDocuments, getExtractedData, updateExtractedRecord, getExcelDownloadUrl } from '../services/api';

export default function ExtractedData() {
  const [searchParams, setSearchParams] = useSearchParams();
  const selectedDocId = searchParams.get('id');

  const [documents, setDocuments] = useState([]);
  const [records, setRecords] = useState([]);
  const [activeCategory, setActiveCategory] = useState('ALL');
  const [searchTerm, setSearchTerm] = useState('');
  const [loading, setLoading] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [editForm, setEditForm] = useState({ value: '', unit: '', field_name: '' });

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

  const loadRecords = async (docId) => {
    if (!docId) return;
    try {
      setLoading(true);
      const data = await getExtractedData(docId);
      setRecords(data);
    } catch (err) {
      console.error('Error loading extracted data:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (selectedDocId) {
      loadRecords(selectedDocId);
    }
  }, [selectedDocId]);

  const categories = ['ALL', ...Array.from(new Set(records.map(r => r.category || 'General')))];

  const startEdit = (rec) => {
    setEditingId(rec.id);
    setEditForm({
      value: rec.value || '',
      unit: rec.unit || '',
      field_name: rec.field_name || ''
    });
  };

  const saveEdit = async (recId) => {
    try {
      const updated = await updateExtractedRecord(selectedDocId, recId, editForm);
      setRecords(prev => prev.map(r => r.id === recId ? updated : r));
      setEditingId(null);
    } catch (err) {
      alert('Save failed: ' + err.message);
    }
  };

  const filtered = records.filter(r => {
    const matchCat = activeCategory === 'ALL' || r.category === activeCategory;
    const matchSearch =
      r.field_name.toLowerCase().includes(searchTerm.toLowerCase()) ||
      (r.value && r.value.toLowerCase().includes(searchTerm.toLowerCase()));
    return matchCat && matchSearch;
  });

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Extracted Structured Records</h1>
          <p className="page-subheading">
            Review, audit, search, and edit automatically classified parameters, components, and measurements
          </p>
        </div>
        {selectedDocId && (
          <a
            href={getExcelDownloadUrl(selectedDocId)}
            className="btn btn-primary"
            download
          >
            <Download size={16} /> Export to Excel
          </a>
        )}
      </div>

      {/* Document Selector & Controls */}
      <div className="card" style={{ marginBottom: '20px', padding: '16px' }}>
        <div style={{ display: 'flex', gap: '16px', flexWrap: 'wrap', alignItems: 'center' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <label style={{ fontWeight: 600, fontSize: '0.9rem' }}>Document:</label>
            <select
              className="chat-input"
              style={{ minWidth: '320px' }}
              value={selectedDocId || ''}
              onChange={(e) => setSearchParams({ id: e.target.value })}
            >
              {documents.map((d) => (
                <option key={d.id} value={d.id}>
                  #{d.id} - {d.filename}
                </option>
              ))}
            </select>
          </div>

          <div style={{ flex: 1, minWidth: '220px', position: 'relative' }}>
            <Search size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
            <input
              type="text"
              className="chat-input"
              style={{ width: '100%', paddingLeft: '36px' }}
              placeholder="Filter fields or values..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
            />
          </div>

          <button className="btn btn-secondary btn-sm" onClick={() => loadRecords(selectedDocId)} disabled={loading}>
            <RefreshCw size={14} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
        </div>
      </div>

      {/* Category Pills */}
      <div style={{ display: 'flex', gap: '8px', overflowX: 'auto', paddingBottom: '12px', marginBottom: '16px' }}>
        {categories.map((cat) => (
          <button
            key={cat}
            className={`btn btn-sm ${activeCategory === cat ? 'btn-primary' : 'btn-secondary'}`}
            onClick={() => setActiveCategory(cat)}
            style={{ borderRadius: 'var(--radius-full)' }}
          >
            {cat} {cat === 'ALL' ? `(${records.length})` : `(${records.filter(r => r.category === cat).length})`}
          </button>
        ))}
      </div>

      {/* Data Table */}
      <div className="table-container">
        <table className="custom-table">
          <thead>
            <tr>
              <th style={{ width: '60px' }}>ID</th>
              <th>Category</th>
              <th>Field / Parameter</th>
              <th>Value</th>
              <th>Unit</th>
              <th>Confidence</th>
              <th>Page</th>
              <th>Source</th>
              <th style={{ textAlign: 'right', width: '100px' }}>Actions</th>
            </tr>
          </thead>
          <tbody>
            {loading ? (
              <tr>
                <td colSpan="9" style={{ textAlign: 'center', padding: '36px', color: 'var(--text-muted)' }}>
                  Loading extracted records...
                </td>
              </tr>
            ) : filtered.length === 0 ? (
              <tr>
                <td colSpan="9" style={{ textAlign: 'center', padding: '36px', color: 'var(--text-muted)' }}>
                  No records match your criteria.
                </td>
              </tr>
            ) : (
              filtered.map((r) => {
                const isEditing = editingId === r.id;
                const confColor = r.confidence >= 0.8 ? 'badge-success' : (r.confidence >= 0.5 ? 'badge-warning' : 'badge-danger');

                return (
                  <tr key={r.id}>
                    <td style={{ color: 'var(--text-muted)', fontSize: '0.8rem' }}>{r.id}</td>
                    <td>
                      <span className="badge badge-secondary">{r.category}</span>
                    </td>
                    <td style={{ fontWeight: 600 }}>
                      {isEditing ? (
                        <input
                          type="text"
                          className="chat-input"
                          value={editForm.field_name}
                          onChange={(e) => setEditForm(prev => ({ ...prev, field_name: e.target.value }))}
                        />
                      ) : (
                        r.field_name
                      )}
                    </td>
                    <td>
                      {isEditing ? (
                        <input
                          type="text"
                          className="chat-input"
                          value={editForm.value}
                          onChange={(e) => setEditForm(prev => ({ ...prev, value: e.target.value }))}
                        />
                      ) : (
                        r.value || <em style={{ color: 'var(--text-muted)' }}>Missing</em>
                      )}
                    </td>
                    <td>
                      {isEditing ? (
                        <input
                          type="text"
                          className="chat-input"
                          style={{ width: '80px' }}
                          value={editForm.unit}
                          onChange={(e) => setEditForm(prev => ({ ...prev, unit: e.target.value }))}
                        />
                      ) : (
                        r.unit || '-'
                      )}
                    </td>
                    <td>
                      <span className={`badge ${confColor}`}>
                        {(r.confidence * 100).toFixed(0)}%
                      </span>
                    </td>
                    <td>P. {r.page_number}</td>
                    <td>
                      <span className="badge badge-secondary">{r.source_type}</span>
                    </td>
                    <td>
                      <div style={{ display: 'flex', gap: '6px', justifyContent: 'flex-end' }}>
                        {isEditing ? (
                          <>
                            <button className="btn btn-primary btn-sm" onClick={() => saveEdit(r.id)} title="Save">
                              <Check size={12} />
                            </button>
                            <button className="btn btn-secondary btn-sm" onClick={() => setEditingId(null)} title="Cancel">
                              <X size={12} />
                            </button>
                          </>
                        ) : (
                          <button className="btn btn-secondary btn-sm" onClick={() => startEdit(r)} title="Edit inline">
                            <Edit3 size={12} />
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}
