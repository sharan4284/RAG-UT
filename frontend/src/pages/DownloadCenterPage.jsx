import React, { useState, useEffect } from 'react';
import {
  Download, FileSpreadsheet, FolderOpen, RefreshCw, CheckSquare, CheckCircle2, Layers
} from 'lucide-react';
import {
  listDocuments, getDashboardSummary, downloadActiveExcel, downloadActiveCsv,
  downloadDocumentExcel, downloadDocumentCsv, downloadDataset,
  updateAuthorizedWorkbookBytes, formatApiError
} from '../services/api';
import {
  isFileSystemAccessSupported, pickAndAuthorizeLocalWorkbook,
  getSavedWorkbookHandle, readFileFromHandle, writeBlobToAuthorizedHandle
} from '../services/browserExcelHandle';

export default function DownloadCenterPage() {
  const [documents, setDocuments] = useState([]);
  const [dash, setDash] = useState(null);
  const [selectedDocs, setSelectedDocs] = useState([]);
  const [savedHandle, setSavedHandle] = useState(null);
  const [loading, setLoading] = useState(true);
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState(null);

  const loadData = async () => {
    try {
      setLoading(true);
      const [docs, d, h] = await Promise.all([
        listDocuments(),
        getDashboardSummary(),
        getSavedWorkbookHandle().catch(() => null),
      ]);
      setDocuments(docs);
      setDash(d);
      setSavedHandle(h);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadData();
  }, []);

  const toggleDoc = (docId) => {
    setSelectedDocs((prev) => (prev.includes(docId) ? prev.filter((x) => x !== docId) : [...prev, docId]));
  };

  const completedDocs = documents.filter((d) => d.status === 'completed');

  const handleAuthorizeLocalFile = async () => {
    try {
      setBusy(true);
      setBanner(null);
      const handle = await pickAndAuthorizeLocalWorkbook();
      setSavedHandle(handle);
      setBanner({ type: 'success', text: `Authorized "${handle.name}" cleanly. Permission is remembered in this browser.` });
    } catch (err) {
      if (err?.name !== 'AbortError') {
        setBanner({ type: 'danger', text: formatApiError(err) });
      }
    } finally {
      setBusy(false);
    }
  };

  const handleWriteToAuthorizedHandle = async () => {
    if (!savedHandle) return;
    try {
      setBusy(true);
      setBanner(null);
      const fileObj = await readFileFromHandle(savedHandle);
      const docIds = selectedDocs.length > 0 ? selectedDocs : completedDocs.map((d) => d.id);
      const { blob, stats } = await updateAuthorizedWorkbookBytes(fileObj, {
        documentIds: docIds,
        worksheetName: null,
      });
      await writeBlobToAuthorizedHandle(savedHandle, blob);
      const sheetsMsg = stats?.worksheets_written?.length
        ? ` [${stats.worksheets_written.join(', ')}]`
        : '';
      setBanner({
        type: 'success',
        text: `Saved directly into "${savedHandle.name}"${sheetsMsg} (${stats?.rows_added ?? 0} rows added, ${stats?.rows_updated ?? 0} updated).`,
      });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Download &amp; Export Center</h2>
          <p className="page-desc">
            Export connected workbooks, multi-document datasets, or individual extractions as validated `.xlsx` or `.csv`.
          </p>
        </div>
        <button className="btn btn-secondary" onClick={loadData} disabled={loading}>
          <RefreshCw size={15} className={loading ? 'animate-spin' : ''} /> Refresh
        </button>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      <div className="two-col" style={{ marginBottom: 18 }}>
        {/* Connected Excel Workbook Export */}
        <div className="card">
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <FileSpreadsheet size={17} color="var(--primary)" /> Connected Excel Workbook
          </div>
          {dash?.workbook_connected ? (
            <div>
              <div style={{ fontWeight: 600 }}>{dash.workbook_name}</div>
              <div style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', marginTop: 4 }}>
                Worksheet: <strong>{dash.worksheet_name}</strong> · Synced rows: <strong>{dash.rows_inserted_excel ?? 0}</strong>
              </div>
              <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 14 }}>
                <button
                  className="btn btn-primary btn-sm"
                  onClick={() => downloadActiveExcel(dash.workbook_path, dash.workbook_name).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
                >
                  <Download size={14} /> Download Workbook (.xlsx)
                </button>
                <button
                  className="btn btn-secondary btn-sm"
                  onClick={() => downloadActiveCsv(dash.workbook_path, dash.worksheet_name, `${dash.workbook_name}.csv`).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
                >
                  <Download size={14} /> Download Sheet (.csv)
                </button>
              </div>
            </div>
          ) : (
            <div style={{ fontSize: '0.84rem', color: 'var(--text-secondary)' }}>
              No persistent workbook attached yet. Upload any document or export directly below as `.xlsx` or `.csv`.
            </div>
          )}
        </div>

        {/* Multi-Document Dataset Export & Persistent Browser File Access */}
        <div className="card">
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <Layers size={17} color="var(--primary)" /> Dataset Export &amp; Authorized Local File
          </div>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBottom: 12 }}>
            <button
              className="btn btn-primary btn-sm"
              disabled={completedDocs.length === 0}
              onClick={() => downloadDataset('xlsx', selectedDocs.length ? selectedDocs : null).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
            >
              <Download size={14} /> {selectedDocs.length ? `Export ${selectedDocs.length} Selected (.xlsx)` : 'Export Complete Dataset (.xlsx)'}
            </button>
            <button
              className="btn btn-secondary btn-sm"
              disabled={completedDocs.length === 0}
              onClick={() => downloadDataset('csv', selectedDocs.length ? selectedDocs : null).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
            >
              <Download size={14} /> {selectedDocs.length ? `Export ${selectedDocs.length} Selected (.csv)` : 'Export Complete Dataset (.csv)'}
            </button>
          </div>

          {isFileSystemAccessSupported() && (
            <div style={{ paddingTop: 10, borderTop: '1px solid var(--glass-border)', display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
              <button className="btn btn-secondary btn-sm" onClick={handleAuthorizeLocalFile} disabled={busy}>
                <FolderOpen size={14} /> {savedHandle ? `Change File (${savedHandle.name})` : 'Authorize Local .xlsx Once'}
              </button>
              {savedHandle && (
                <button className="btn btn-primary btn-sm" onClick={handleWriteToAuthorizedHandle} disabled={busy || completedDocs.length === 0}>
                  <CheckCircle2 size={14} /> Save to "{savedHandle.name}"
                </button>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Per-Document Export Table */}
      <div className="card">
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12, flexWrap: 'wrap', gap: 8 }}>
          <div className="card-title" style={{ marginBottom: 0 }}>Document Downloads ({completedDocs.length} ready)</div>
          {completedDocs.length > 0 && (
            <button
              className="btn btn-secondary btn-sm"
              onClick={() => setSelectedDocs(selectedDocs.length === completedDocs.length ? [] : completedDocs.map((d) => d.id))}
            >
              <CheckSquare size={14} /> {selectedDocs.length === completedDocs.length ? 'Clear Selection' : 'Select All Completed'}
            </button>
          )}
        </div>

        {documents.length === 0 ? (
          <div className="empty-state">No processed documents yet.</div>
        ) : (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th style={{ width: 42 }}></th>
                  <th>Document</th>
                  <th>Type</th>
                  <th>Classification</th>
                  <th>Sync Status</th>
                  <th style={{ textAlign: 'right' }}>Download Formats</th>
                </tr>
              </thead>
              <tbody>
                {documents.map((d) => (
                  <tr key={d.id}>
                    <td>
                      <input
                        type="checkbox"
                        checked={selectedDocs.includes(d.id)}
                        disabled={d.status !== 'completed'}
                        onChange={() => toggleDoc(d.id)}
                      />
                    </td>
                    <td style={{ fontWeight: 600 }}>{d.filename}</td>
                    <td><span className="meta-tag">{(d.file_type || 'doc').toUpperCase()}</span></td>
                    <td style={{ fontSize: '0.82rem', color: 'var(--text-secondary)' }}>{d.domain || 'general'}</td>
                    <td><span className={`badge badge-${d.sync_status}`}>{d.sync_status.replace(/_/g, ' ')}</span></td>
                    <td>
                      <div style={{ display: 'flex', gap: 6, justifyContent: 'flex-end' }}>
                        <button
                          className="btn btn-primary btn-sm"
                          disabled={d.status !== 'completed'}
                          onClick={() => downloadDocumentExcel(d.id, d.filename).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
                        >
                          <Download size={13} /> XLSX
                        </button>
                        <button
                          className="btn btn-secondary btn-sm"
                          disabled={d.status !== 'completed'}
                          onClick={() => downloadDocumentCsv(d.id, d.filename).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
                        >
                          <Download size={13} /> CSV
                        </button>
                      </div>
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
