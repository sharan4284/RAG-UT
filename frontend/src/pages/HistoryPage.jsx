import React, { useState, useEffect } from 'react';
import { Link } from 'react-router-dom';
import {
  RefreshCw, Search, ChevronDown, ChevronRight, ExternalLink,
  CheckCircle2, AlertCircle, Clock, Eye, Download, Trash2
} from 'lucide-react';
import {
  getProcessingHistory, openWorkbookInDesktop, downloadActiveExcel,
  downloadDocumentExcel, clearWorkspace, formatApiError
} from '../services/api';

function statusBadgeClass(val) {
  if (val === 'completed' || val === 'synchronized' || val === 'Synchronized') return 'badge-success';
  if (val === 'failed' || val === 'Failed') return 'badge-danger';
  if (val === 'awaiting_review' || val === 'awaiting_approval' || val === 'needs_review') return 'badge-warning';
  return 'badge-neutral';
}

export default function HistoryPage() {
  const [items, setItems] = useState([]);
  const [loading, setLoading] = useState(true);
  const [search, setSearch] = useState('');
  const [syncFilter, setSyncFilter] = useState('all');
  const [expanded, setExpanded] = useState({});
  const [confirmClear, setConfirmClear] = useState(false);
  const [clearing, setClearing] = useState(false);
  const [notice, setNotice] = useState(null);
  const [error, setError] = useState(null);

  const loadHistory = async () => {
    try {
      setLoading(true);
      setError(null);
      setItems(await getProcessingHistory(100));
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadHistory();
  }, []);

  const handleOpenBook = async (filePath) => {
    try {
      await openWorkbookInDesktop(filePath);
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  const toggleExpand = (docId) => {
    setExpanded((prev) => ({ ...prev, [docId]: !prev[docId] }));
  };

  const filtered = items.filter((it) => {
    const matchesText =
      !search.trim() ||
      it.filename.toLowerCase().includes(search.toLowerCase()) ||
      (it.destination_workbook || '').toLowerCase().includes(search.toLowerCase()) ||
      (it.destination_worksheet || '').toLowerCase().includes(search.toLowerCase());
    const matchesSync = syncFilter === 'all' || it.sync_status === syncFilter;
    return matchesText && matchesSync;
  });

  const synchronizedCount = items.filter((i) => i.sync_status === 'synchronized').length;
  const reviewCount = items.filter((i) => i.sync_status === 'awaiting_review' || i.sync_status === 'awaiting_approval').length;
  const failedCount = items.filter((i) => i.extraction_status === 'failed' || i.sync_status === 'failed').length;

  const handleClearAll = async () => {
    try {
      setClearing(true);
      setError(null);
      setNotice(null);
      const res = await clearWorkspace({ include_workbooks: true });
      setConfirmClear(false);
      setExpanded({});
      setNotice(`Cleared ${res.documents ?? 0} document(s), ${res.records ?? 0} record(s), and ${res.workbooks ?? 0} workbook(s).`);
      await loadHistory();
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setClearing(false);
    }
  };

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Processing & Excel Sync History</h2>
          <p className="page-desc">Complete audit trail of uploaded documents, extracted records, and Microsoft Excel updates.</p>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          {items.length > 0 && (
            confirmClear ? (
              <>
                <button className="btn btn-danger btn-sm" onClick={handleClearAll} disabled={clearing}>
                  <Trash2 size={14} /> {clearing ? 'Clearing...' : 'Confirm Clear All'}
                </button>
                <button className="btn btn-secondary btn-sm" onClick={() => setConfirmClear(false)} disabled={clearing}>
                  Cancel
                </button>
              </>
            ) : (
              <button className="btn btn-secondary btn-sm" onClick={() => setConfirmClear(true)} disabled={loading}>
                <Trash2 size={14} /> Clear All
              </button>
            )
          )}
          <button className="btn btn-secondary" onClick={loadHistory} disabled={loading}>
            <RefreshCw size={15} /> Refresh
          </button>
        </div>
      </div>

      {notice && <div className="alerts alert-success">{notice}</div>}
      {error && <div className="alerts alert-danger">{error}</div>}

      {/* Summary & Filters */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12 }}>
          <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', fontSize: '0.84rem' }}>
            <span className="badge badge-neutral">Total Runs: {items.length}</span>
            <span className="badge badge-success">Synchronized: {synchronizedCount}</span>
            <span className="badge badge-warning">Review Pending: {reviewCount}</span>
            <span className="badge badge-danger">Failed: {failedCount}</span>
          </div>

          <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', alignItems: 'center' }}>
            <div style={{ position: 'relative' }}>
              <Search size={14} style={{ position: 'absolute', left: 10, top: 11, color: 'var(--text-muted)' }} />
              <input
                id="history-search-input"
                name="history_search"
                aria-label="Search document or workbook"
                className="input"
                style={{ paddingLeft: 30, minWidth: 220 }}
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search document or workbook..."
              />
            </div>
            <select id="history-sync-filter" name="history_sync_filter" aria-label="Filter by sync status" className="input" style={{ width: 'auto' }} value={syncFilter} onChange={(e) => setSyncFilter(e.target.value)}>
              <option value="all">All Sync Statuses</option>
              <option value="synchronized">Synchronized</option>
              <option value="awaiting_review">Awaiting Review</option>
              <option value="awaiting_approval">Awaiting Column Approval</option>
              <option value="failed">Failed</option>
              <option value="pending">Pending</option>
            </select>
          </div>
        </div>
      </div>

      <div className="card">
        {filtered.length === 0 ? (
          <div className="empty-state">
            {items.length === 0
              ? 'No documents processed yet. Upload a PDF or image to start.'
              : 'No history records match your current filter.'}
          </div>
        ) : (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th></th>
                  <th>Document Name</th>
                  <th>Upload Time</th>
                  <th>Extraction</th>
                  <th>Excel Sync</th>
                  <th>Records</th>
                  <th>Rows Inserted</th>
                  <th>Destination Workbook & Sheet</th>
                  <th>Errors</th>
                  <th>Actions</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((item) => {
                  const isOpen = Boolean(expanded[item.document_id]);
                  return (
                    <React.Fragment key={item.document_id}>
                      <tr>
                        <td>
                          <button
                            className="btn btn-secondary btn-sm"
                            style={{ padding: '4px 6px' }}
                            onClick={() => toggleExpand(item.document_id)}
                            title="Show stage details"
                          >
                            {isOpen ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
                          </button>
                        </td>
                        <td>
                          <div style={{ fontWeight: 600 }}>{item.filename}</div>
                          <div style={{ fontSize: '0.76rem', color: 'var(--text-muted)' }}>
                            {item.file_type.toUpperCase()} · {item.page_count} page(s)
                          </div>
                        </td>
                        <td style={{ whiteSpace: 'nowrap', fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
                          {new Date(item.upload_time).toLocaleString()}
                        </td>
                        <td>
                          <span className={`badge ${statusBadgeClass(item.extraction_status)}`}>
                            {item.extraction_status}
                          </span>
                        </td>
                        <td>
                          <span className={`badge ${statusBadgeClass(item.sync_status)}`}>
                            {item.sync_status === 'synchronized' && <CheckCircle2 size={11} />}
                            {item.sync_status === 'failed' && <AlertCircle size={11} />}
                            {item.sync_status === 'awaiting_review' && <Clock size={11} />}
                            {item.sync_status}
                          </span>
                        </td>
                        <td>
                          <strong>{item.records_extracted}</strong>
                          <span style={{ fontSize: '0.76rem', color: 'var(--text-muted)' }}>
                            {' '}({item.tables_detected} tbl)
                          </span>
                        </td>
                        <td><strong>{item.rows_inserted}</strong></td>
                        <td>
                          {item.destination_workbook ? (
                            <div>
                              <div style={{ fontWeight: 600, fontSize: '0.84rem' }}>{item.destination_workbook}</div>
                              <div style={{ fontSize: '0.76rem', color: 'var(--text-secondary)' }}>
                                {item.destination_worksheet} · <span style={{ fontFamily: 'monospace' }}>{item.engine_used}</span>
                              </div>
                            </div>
                          ) : (
                            <span style={{ color: 'var(--text-muted)' }}>—</span>
                          )}
                        </td>
                        <td style={{ maxWidth: 220, fontSize: '0.8rem', color: item.error ? 'var(--danger)' : 'var(--text-muted)' }}>
                          {item.error || 'None'}
                        </td>
                        <td>
                          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                            <Link to={`/extracted-data?id=${item.document_id}`} className="btn btn-secondary btn-sm">
                              <Eye size={13} /> Inspect
                            </Link>
                            {item.extraction_status === 'completed' && (
                              <button
                                type="button"
                                className="btn btn-primary btn-sm"
                                onClick={() => {
                                  const fn = item.destination_path
                                    ? downloadActiveExcel(item.destination_path, item.destination_workbook || 'ExcelFlow_Workbook.xlsx')
                                    : downloadDocumentExcel(item.document_id, item.filename);
                                  fn.catch((err) => setError(formatApiError(err)));
                                }}
                                title="Download Excel (.xlsx)"
                              >
                                <Download size={13} /> Excel
                              </button>
                            )}
                            {item.destination_path && (
                              <button
                                className="btn btn-secondary btn-sm"
                                onClick={() => handleOpenBook(item.destination_path)}
                                title="Open target workbook in Microsoft Excel"
                              >
                                <ExternalLink size={13} />
                              </button>
                            )}
                          </div>
                        </td>
                      </tr>
                      {isOpen && (
                        <tr>
                          <td colSpan={10} style={{ background: 'var(--bg-subtle)', padding: '12px 18px' }}>
                            <div style={{ fontWeight: 600, fontSize: '0.82rem', marginBottom: 8 }}>
                              Pipeline Stage Log ({item.details?.length || 0} events)
                            </div>
                            {!item.details || item.details.length === 0 ? (
                              <div style={{ fontSize: '0.8rem', color: 'var(--text-muted)' }}>No detailed stage logs captured.</div>
                            ) : (
                              <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                                {item.details.map((st, idx) => (
                                  <div
                                    key={idx}
                                    style={{
                                      display: 'flex',
                                      gap: 12,
                                      fontSize: '0.8rem',
                                      alignItems: 'center',
                                      flexWrap: 'wrap',
                                    }}
                                  >
                                    <span style={{ color: 'var(--text-muted)', fontFamily: 'monospace', fontSize: '0.75rem' }}>
                                      {new Date(st.timestamp).toLocaleTimeString()}
                                    </span>
                                    <span className={`badge ${st.status === 'failed' ? 'badge-danger' : st.status === 'completed' ? 'badge-success' : 'badge-neutral'}`}>
                                      {st.stage} ({st.status})
                                    </span>
                                    <span style={{ color: 'var(--text-secondary)' }}>{st.message}</span>
                                  </div>
                                ))}
                              </div>
                            )}
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
