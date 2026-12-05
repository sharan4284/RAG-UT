import React, { useState, useEffect, useCallback } from 'react';
import {
  Database,
  UploadCloud,
  CheckCircle2,
  XCircle,
  RefreshCw,
  Trash2,
  Search,
  ChevronRight,
} from 'lucide-react';
import {
  listDatasets,
  getDatasetDetails,
  uploadReferenceDataset,
  approveDataset,
  rejectDataset,
  reindexDataset,
  searchDatasets,
  deleteDataset,
  formatApiError,
} from '../services/api';

const CATEGORY_OPTIONS = [
  { value: 'all', label: 'All Categories' },
  { value: 'railway_signal', label: 'Railway Signal Reference' },
  { value: 'cost_dataset', label: 'Cost Estimation Reference' },
  { value: 'professional_excel', label: 'Professional Excel Reference' },
];

const CATEGORY_LABELS = {
  railway_signal: 'Railway Signal Reference',
  cost_dataset: 'Cost Estimation Reference',
  professional_excel: 'Professional Excel Reference',
};

const APPROVAL_COLORS = {
  approved: 'var(--success-text)',
  pending_review: 'var(--warning-text)',
  rejected: 'var(--danger-text)',
};

export default function DatasetsPage() {
  const [datasets, setDatasets] = useState([]);
  const [summary, setSummary] = useState({ total: 0, approved: 0, pending_review: 0, rejected: 0, reference_vectors: 0 });
  const [categoryFilter, setCategoryFilter] = useState('all');
  const [loading, setLoading] = useState(true);
  const [banner, setBanner] = useState(null);

  // Upload state
  const [uploadFile, setUploadFile] = useState(null);
  const [uploadName, setUploadName] = useState('');
  const [uploadCategory, setUploadCategory] = useState('railway_signal');
  const [autoApprove, setAutoApprove] = useState(false);
  const [uploading, setUploading] = useState(false);

  // Selected inspection drawer/panel
  const [selectedDetail, setSelectedDetail] = useState(null);
  const [busyId, setBusyId] = useState(null);

  // Approved Reference Search state
  const [searchQuery, setSearchQuery] = useState('');
  const [searchCategory, setSearchCategory] = useState('all');
  const [searching, setSearching] = useState(false);
  const [searchResult, setSearchResult] = useState(null);

  const refresh = useCallback(async () => {
    try {
      setLoading(true);
      const res = await listDatasets(categoryFilter, 'all');
      setDatasets(res.datasets || []);
      setSummary(res.summary || { total: 0, approved: 0, pending_review: 0, rejected: 0, reference_vectors: 0 });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setLoading(false);
    }
  }, [categoryFilter]);

  useEffect(() => {
    refresh();
  }, [refresh]);

  const handleUploadDataset = async (e) => {
    e.preventDefault();
    if (!uploadFile) {
      setBanner({ type: 'warning', text: 'Select a PDF, image, CSV, or XLSX reference dataset file first.' });
      return;
    }
    try {
      setUploading(true);
      setBanner(null);
      const res = await uploadReferenceDataset(uploadFile, {
        category: uploadCategory,
        name: uploadName.trim(),
        autoApprove,
      });
      const ds = res.dataset;
      setUploadFile(null);
      setUploadName('');
      const inp = document.getElementById('dataset-file-input');
      if (inp) inp.value = '';
      setBanner({
        type: 'success',
        text: `Ingested "${ds.name}" v${ds.version} (${ds.records_count} items, ${ds.chunks_count} vectors). ${
          ds.approval_status === 'approved' ? 'Marked approved for RAG retrieval.' : 'Awaiting operator approval before active retrieval.'
        }`,
      });
      await refresh();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setUploading(false);
    }
  };

  const handleAction = async (datasetId, fn, label) => {
    try {
      setBusyId(datasetId);
      setBanner(null);
      await fn(datasetId);
      setBanner({ type: 'success', text: label });
      await refresh();
      if (selectedDetail?.dataset?.id === datasetId) {
        if (fn === deleteDataset) {
          setSelectedDetail(null);
        } else {
          const det = await getDatasetDetails(datasetId).catch(() => null);
          setSelectedDetail(det);
        }
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusyId(null);
    }
  };

  const handleInspect = async (datasetId) => {
    try {
      const det = await getDatasetDetails(datasetId);
      setSelectedDetail(det);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleSearch = async (e) => {
    e.preventDefault();
    if (!searchQuery.trim()) return;
    try {
      setSearching(true);
      const res = await searchDatasets(searchQuery.trim(), searchCategory, 6);
      setSearchResult(res);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSearching(false);
    }
  };

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Dataset Intelligence</h2>
          <p className="page-desc">
            Manage authoritative reference datasets separately from live document uploads. Only approved datasets ground RAG extraction.
          </p>
        </div>
        <button className="btn btn-secondary" onClick={refresh} disabled={loading}>
          <RefreshCw size={15} className={loading ? 'animate-spin' : ''} /> Refresh
        </button>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      {/* Real Session Reference Metrics */}
      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-label">Reference Datasets</div>
          <div className="kpi-value">{summary.total}</div>
          <div className="kpi-sub">Versioned & SHA-256 checked</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Approved Authoritative</div>
          <div className="kpi-value" style={{ color: 'var(--success-text)' }}>{summary.approved}</div>
          <div className="kpi-sub">Active in RAG vector retrieval</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Pending Approval</div>
          <div className="kpi-value" style={{ color: 'var(--warning-text)' }}>{summary.pending_review}</div>
          <div className="kpi-sub">Quarantined until operator sign-off</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Indexed Reference Vectors</div>
          <div className="kpi-value">{summary.reference_vectors}</div>
          <div className="kpi-sub">384-d embeddings in local store</div>
        </div>
      </div>

      <div className="two-col" style={{ marginBottom: 18 }}>
        {/* Upload Reference Dataset */}
        <div className="card">
          <h3 className="card-title">Ingest Reference Dataset</h3>
          <form onSubmit={handleUploadDataset} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
            <div>
              <label className="field-label" htmlFor="dataset-category">Dataset Category</label>
              <select
                id="dataset-category"
                className="input"
                value={uploadCategory}
                onChange={(e) => setUploadCategory(e.target.value)}
              >
                <option value="railway_signal">Railway Signal Standards & Manuals</option>
                <option value="cost_dataset">Cost & BOQ Reference Catalog</option>
                <option value="professional_excel">Professional Excel Template Dataset</option>
              </select>
            </div>

            <div>
              <label className="field-label" htmlFor="dataset-name">Dataset Label (optional — increments version on match)</label>
              <input
                id="dataset-name"
                className="input"
                value={uploadName}
                onChange={(e) => setUploadName(e.target.value)}
                placeholder="e.g. RDSO Signal Aspects Manual"
              />
            </div>

            <div>
              <label className="field-label" htmlFor="dataset-file-input">Reference Document / Spreadsheet / Image</label>
              <input
                id="dataset-file-input"
                type="file"
                className="input"
                accept=".pdf,.xlsx,.xlsm,.xls,.csv,.txt,.docx,.doc,.png,.jpg,.jpeg,.webp,.tiff,.tif"
                onChange={(e) => setUploadFile(e.target.files?.[0] || null)}
              />
            </div>

            <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.84rem', color: 'var(--text-secondary)', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={autoApprove}
                onChange={(e) => setAutoApprove(e.target.checked)}
              />
              Approve immediately after indexing (otherwise queued as Pending Review)
            </label>

            <div>
              <button type="submit" className="btn btn-primary" disabled={uploading}>
                <UploadCloud size={15} /> {uploading ? 'Parsing & Indexing...' : 'Ingest Reference Dataset'}
              </button>
            </div>
          </form>
        </div>

        {/* Search Approved Reference Knowledge */}
        <div className="card">
          <h3 className="card-title">Query Approved Reference Datasets</h3>
          <p style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', marginBottom: 12 }}>
            Verifies strict approval gating — unapproved or rejected datasets will never appear in retrieval hits.
          </p>
          <form onSubmit={handleSearch} style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <input
                className="input"
                style={{ flex: 1, minWidth: 200 }}
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Query approved reference rules, BOQ units, or signal IDs..."
              />
              <select
                className="input"
                style={{ width: 'auto' }}
                value={searchCategory}
                onChange={(e) => setSearchCategory(e.target.value)}
              >
                {CATEGORY_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>{opt.label}</option>
                ))}
              </select>
              <button type="submit" className="btn btn-primary" disabled={searching}>
                <Search size={14} /> {searching ? 'Searching...' : 'Search'}
              </button>
            </div>
          </form>

          {searchResult && (
            <div style={{ marginTop: 12, maxHeight: 240, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 8 }}>
              <div style={{ fontSize: '0.78rem', color: 'var(--text-muted)' }}>
                {searchResult.count} approved reference hit(s) for "{searchResult.query}"
              </div>
              {searchResult.results.length === 0 ? (
                <div style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', padding: '8px 0' }}>
                  No matching chunks found in approved datasets.
                </div>
              ) : (
                searchResult.results.map((hit, idx) => (
                  <div key={idx} style={{ border: '1px solid var(--border)', borderRadius: 8, padding: 10, background: 'var(--bg-surface-solid)' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.78rem', marginBottom: 4 }}>
                      <strong>{hit.dataset_name} · Page {hit.page_number}</strong>
                      <code style={{ color: 'var(--primary)' }}>score={hit.score}</code>
                    </div>
                    <div style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', whiteSpace: 'pre-wrap' }}>
                      {hit.content.slice(0, 260)}
                    </div>
                  </div>
                ))
              )}
            </div>
          )}
        </div>
      </div>

      {/* Category Filter Tabs */}
      <div className="tabs">
        {CATEGORY_OPTIONS.map((opt) => (
          <button
            key={opt.value}
            className={`tab ${categoryFilter === opt.value ? 'active' : ''}`}
            onClick={() => setCategoryFilter(opt.value)}
          >
            {opt.label}
          </button>
        ))}
      </div>

      {/* Datasets Table */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div className="table-wrap">
          <table className="data-table">
            <thead>
              <tr>
                <th>Dataset Name</th>
                <th>Category</th>
                <th>Version & Hash</th>
                <th>Extracted Index</th>
                <th>Approval Status</th>
                <th style={{ textAlign: 'right' }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {datasets.length === 0 ? (
                <tr>
                  <td colSpan={6} className="empty-state">
                    No reference datasets ingested for this filter yet.
                  </td>
                </tr>
              ) : (
                datasets.map((ds) => (
                  <tr key={ds.id}>
                    <td>
                      <button
                        type="button"
                        onClick={() => handleInspect(ds.id)}
                        style={{ background: 'none', border: 'none', padding: 0, textAlign: 'left', cursor: 'pointer', fontWeight: 600, color: 'var(--primary)', display: 'inline-flex', alignItems: 'center', gap: 4 }}
                      >
                        <Database size={14} /> {ds.name} <ChevronRight size={13} />
                      </button>
                      <div style={{ fontSize: '0.74rem', color: 'var(--text-muted)' }}>
                        {ds.filename} · {(ds.file_size / 1024).toFixed(1)} KB
                        {ds.duplicate_of_id ? ` · Matches Dataset #${ds.duplicate_of_id}` : ''}
                      </div>
                    </td>
                    <td style={{ fontSize: '0.82rem', color: 'var(--text-secondary)' }}>
                      {CATEGORY_LABELS[ds.category] || ds.category}
                    </td>
                    <td style={{ fontFamily: 'JetBrains Mono, monospace', fontSize: '0.78rem' }}>
                      v{ds.version} · {ds.content_hash.slice(0, 10)}
                    </td>
                    <td style={{ fontFamily: 'JetBrains Mono, monospace', fontSize: '0.78rem' }}>
                      {ds.records_count} items · {ds.tables_count} tables · {ds.chunks_count} vectors
                    </td>
                    <td style={{ fontSize: '0.8rem', fontWeight: 600, color: APPROVAL_COLORS[ds.approval_status] || 'var(--text-secondary)' }}>
                      <div>{ds.approval_status.replace(/_/g, ' ').toUpperCase()}</div>
                      <div style={{ fontSize: '0.72rem', fontWeight: 400, color: 'var(--text-muted)' }}>
                        Index: {ds.status || 'ready'}
                        {ds.approved_by ? ` · by ${ds.approved_by}` : ''}
                      </div>
                      {ds.error_message && (
                        <div style={{ fontSize: '0.72rem', fontWeight: 500, color: 'var(--danger-text)', marginTop: 2 }}>
                          {ds.error_message}
                        </div>
                      )}
                    </td>
                    <td>
                      <div style={{ display: 'flex', gap: 6, justifyContent: 'flex-end' }}>
                        {ds.approval_status !== 'approved' && (
                          <button
                            type="button"
                            className="btn btn-primary btn-sm"
                            disabled={busyId === ds.id}
                            onClick={() => handleAction(ds.id, approveDataset, `Approved dataset "${ds.name}" for live RAG retrieval.`)}
                          >
                            <CheckCircle2 size={12} /> Approve
                          </button>
                        )}
                        {ds.approval_status !== 'rejected' && (
                          <button
                            type="button"
                            className="btn btn-secondary btn-sm"
                            disabled={busyId === ds.id}
                            onClick={() => handleAction(ds.id, rejectDataset, `Marked dataset "${ds.name}" as rejected.`)}
                          >
                            <XCircle size={12} /> Reject
                          </button>
                        )}
                        <button
                          type="button"
                          className="btn btn-secondary btn-sm"
                          disabled={busyId === ds.id}
                          onClick={() => handleAction(ds.id, reindexDataset, `Re-indexed vectors for "${ds.name}".`)}
                          title="Rebuild vector index"
                        >
                          <RefreshCw size={12} /> Re-index
                        </button>
                        <button
                          type="button"
                          className="btn btn-danger btn-sm"
                          disabled={busyId === ds.id}
                          onClick={() => handleAction(ds.id, deleteDataset, `Deleted dataset "${ds.name}".`)}
                          title="Delete dataset"
                        >
                          <Trash2 size={12} />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Selected Dataset Inspector */}
      {selectedDetail && (
        <div className="card">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12 }}>
            <div>
              <h3 className="card-title" style={{ marginBottom: 2 }}>
                {selectedDetail.dataset.name} · Inspection ({selectedDetail.total_items} items)
              </h3>
              <div style={{ fontSize: '0.78rem', color: 'var(--text-muted)' }}>
                v{selectedDetail.dataset.version} · {selectedDetail.dataset.domain} · Index: {selectedDetail.dataset.status || 'ready'} · {(selectedDetail.dataset.processing_history || []).length} lifecycle event(s)
              </div>
            </div>
            <button type="button" className="btn btn-secondary btn-sm" onClick={() => setSelectedDetail(null)}>
              Close
            </button>
          </div>

          {selectedDetail.dataset.error_message && (
            <div className="alerts alert-danger" style={{ marginBottom: 12 }}>
              {selectedDetail.dataset.error_message}
            </div>
          )}

          {(selectedDetail.dataset.processing_history || []).length > 0 && (
            <div style={{ marginBottom: 14, padding: '10px 12px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--border)' }}>
              <div style={{ fontSize: '0.76rem', fontWeight: 700, color: 'var(--text-secondary)', marginBottom: 6 }}>
                Dataset Processing &amp; Indexing History
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                {(selectedDetail.dataset.processing_history || []).map((ev, idx) => (
                  <div key={idx} style={{ display: 'flex', gap: 10, fontSize: '0.76rem', alignItems: 'baseline', flexWrap: 'wrap' }}>
                    <span className="meta-tag">{ev.action || ev.stage || 'event'}</span>
                    <span style={{ color: 'var(--text-primary)' }}>{ev.details || ev.message || ''}</span>
                    <span style={{ color: 'var(--text-muted)', marginLeft: 'auto', fontFamily: 'JetBrains Mono, monospace', fontSize: '0.71rem' }}>
                      {ev.timestamp ? new Date(ev.timestamp).toLocaleString() : ''}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          )}

          <div className="table-wrap" style={{ maxHeight: 300, overflowY: 'auto' }}>
            <table className="data-table">
              <thead>
                <tr>
                  <th>Key / Code</th>
                  <th>Field / Title</th>
                  <th>Value</th>
                  <th>Source Ref</th>
                </tr>
              </thead>
              <tbody>
                {(selectedDetail.items || []).map((item) => (
                  <tr key={item.id}>
                    <td><code>{item.key_code}</code></td>
                    <td>{item.title}</td>
                    <td>{item.value}{item.unit ? ` ${item.unit}` : ''}</td>
                    <td style={{ fontSize: '0.76rem', color: 'var(--text-muted)' }}>{item.source_ref}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
