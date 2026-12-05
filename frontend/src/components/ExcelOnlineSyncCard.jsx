import React, { useState, useEffect } from 'react';
import {
  Cloud, FileSpreadsheet, RefreshCw, Play, CheckCircle2, AlertCircle,
  Plus, ExternalLink, Unplug, RotateCcw
} from 'lucide-react';
import {
  getExcelOnlineStatus, getExcelOnlineAuthUrl, disconnectExcelOnline,
  listOnlineWorkbooks, createOnlineWorkbook, selectOnlineWorkbook,
  listOnlineWorksheets, discoverOnlineWorksheetHeaders, createOnlineWorksheet, getUnifiedSyncStatus,
  triggerUnifiedSync, retryUnifiedSync, listDocuments, updateUserSettings,
  formatApiError
} from '../services/api';

function StatusBadge({ status }) {
  const s = String(status || 'PENDING').toUpperCase();
  let cls = 'badge-neutral';
  if (s === 'SYNCED' || s === 'CONNECTED' || s === 'CONFIGURED') cls = 'badge-success';
  else if (s === 'FAILED') cls = 'badge-danger';
  else if (s === 'RETRYING' || s === 'REVIEW_REQUIRED' || s === 'SYNCING' || s === 'NOT_CONFIGURED') cls = 'badge-warning';
  return <span className={`badge ${cls}`}>{s.replace(/_/g, ' ')}</span>;
}

export default function ExcelOnlineSyncCard({ settings, onSettingsUpdated, onGlobalBanner }) {
  const [onlineStatus, setOnlineStatus] = useState(null);
  const [workbooks, setWorkbooks] = useState([]);
  const [worksheets, setWorksheets] = useState([]);
  const [discoveredHeaders, setDiscoveredHeaders] = useState(null);
  const [syncStatuses, setSyncStatuses] = useState([]);
  const [documents, setDocuments] = useState([]);
  const [selectedDocId, setSelectedDocId] = useState('');
  const [newWbName, setNewWbName] = useState('ExcelFlow_Online_Output.xlsx');
  const [newSheetName, setNewSheetName] = useState('Extracted_Data');
  const [busy, setBusy] = useState(false);

  const loadOnlineAndSync = async () => {
    try {
      const [st, syncRes, docs] = await Promise.all([
        getExcelOnlineStatus().catch(() => null),
        getUnifiedSyncStatus().catch(() => ({ statuses: [] })),
        listDocuments().catch(() => []),
      ]);
      setOnlineStatus(st);
      setSyncStatuses(syncRes?.statuses || []);
      setDocuments(docs || []);
      if (!selectedDocId && docs?.length > 0) {
        setSelectedDocId(String(docs[0].id));
      }
      if (st?.connected) {
        const wbs = await listOnlineWorkbooks().catch(() => ({ workbooks: [] }));
        setWorkbooks(wbs.workbooks || []);
        if (st.connection?.selected_item_id) {
          const wss = await listOnlineWorksheets(st.connection.selected_item_id).catch(() => ({ worksheets: [] }));
          setWorksheets(wss.worksheets || []);
          const sheetName = st.connection.selected_worksheet_name || wss.worksheets?.[0]?.name;
          if (sheetName) {
            const hdrs = await discoverOnlineWorksheetHeaders(sheetName, st.connection.selected_item_id).catch(() => null);
            setDiscoveredHeaders(hdrs);
          }
        }
      } else {
        setWorkbooks([]);
        setWorksheets([]);
        setDiscoveredHeaders(null);
      }
    } catch (err) {
      if (onGlobalBanner) onGlobalBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  useEffect(() => {
    loadOnlineAndSync();
    const params = new URLSearchParams(window.location.search);
    if (params.get('online_connected') === '1' && onGlobalBanner) {
      onGlobalBanner({ type: 'success', text: 'Microsoft Excel Online account connected securely.' });
    } else if (params.get('online_error') && onGlobalBanner) {
      onGlobalBanner({ type: 'danger', text: `Microsoft OAuth error: ${params.get('online_error')}` });
    }

    const handleOAuthMessage = (event) => {
      if (event.data?.type === 'OAUTH_AUTH_SUCCESS') {
        onGlobalBanner?.({ type: 'success', text: 'Microsoft Excel Online account connected securely via OAuth 2.0.' });
        loadOnlineAndSync();
      } else if (event.data?.type === 'OAUTH_AUTH_ERROR') {
        onGlobalBanner?.({ type: 'danger', text: `Microsoft OAuth failed: ${event.data.message || 'Authorization declined.'}` });
      }
    };
    window.addEventListener('message', handleOAuthMessage);
    return () => window.removeEventListener('message', handleOAuthMessage);
  }, []);

  const handleConnectOAuth = async () => {
    try {
      setBusy(true);
      const res = await getExcelOnlineAuthUrl();
      if (res?.authorize_url) {
        const popup = window.open(res.authorize_url, 'ms_excel_oauth', 'width=620,height=720');
        if (!popup) {
          onGlobalBanner?.({ type: 'warning', text: 'Allow popups for this site to complete Microsoft OAuth sign-in.' });
        }
      }
    } catch (err) {
      onGlobalBanner?.({ type: 'warning', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleDisconnectOAuth = async () => {
    try {
      setBusy(true);
      await disconnectExcelOnline();
      onGlobalBanner?.({ type: 'info', text: 'Disconnected Microsoft Excel Online account and cleared tokens.' });
      await loadOnlineAndSync();
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleCreateOnlineWb = async (e) => {
    e.preventDefault();
    try {
      setBusy(true);
      const res = await createOnlineWorkbook({
        filename: newWbName.trim() || 'ExcelFlow_Online_Output.xlsx',
        worksheet_name: newSheetName.trim() || 'Extracted_Data',
      });
      onGlobalBanner?.({ type: 'success', text: `Created OneDrive workbook "${res.workbook?.name}".` });
      await loadOnlineAndSync();
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleSelectOnlineWb = async (wb) => {
    try {
      setBusy(true);
      await selectOnlineWorkbook({
        item_id: wb.item_id,
        drive_id: wb.drive_id,
        workbook_name: wb.name,
        worksheet_name: onlineStatus?.connection?.selected_worksheet_name || 'Extracted_Data',
      });
      onGlobalBanner?.({ type: 'success', text: `Selected Excel Online workbook "${wb.name}".` });
      await loadOnlineAndSync();
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleSelectWorksheet = async (sheetName) => {
    const conn = onlineStatus?.connection;
    if (!conn?.selected_item_id) return;
    try {
      setBusy(true);
      await selectOnlineWorkbook({
        item_id: conn.selected_item_id,
        drive_id: conn.selected_drive_id,
        workbook_name: conn.selected_workbook_name,
        worksheet_name: sheetName,
      });
      await loadOnlineAndSync();
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleCreateOnlineSheet = async () => {
    if (!newSheetName.trim()) return;
    try {
      setBusy(true);
      await createOnlineWorksheet({
        item_id: onlineStatus?.connection?.selected_item_id,
        worksheet_name: newSheetName.trim(),
      });
      await loadOnlineAndSync();
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleToggleAutoSync = async (field, nextVal) => {
    try {
      const updated = await updateUserSettings({ [field]: nextVal });
      onSettingsUpdated?.(updated);
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleTriggerSync = async (destinations) => {
    if (!selectedDocId) return;
    try {
      setBusy(true);
      const res = await triggerUnifiedSync({
        document_id: Number(selectedDocId),
        destinations,
        force: true,
      });
      const summary = Object.entries(res?.destinations || {})
        .map(([k, v]) => `${k.toUpperCase()}: ${v.status}${v.rows_synced ? ` (+${v.rows_synced})` : ''}${v.error ? ` (${v.error})` : ''}`)
        .join(' | ');
      const anyFailed = Object.values(res?.destinations || {}).some((v) => v.status === 'FAILED');
      onGlobalBanner?.({ type: anyFailed ? 'warning' : 'success', text: `Sync complete — ${summary}` });
      await loadOnlineAndSync();
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleRetryFailed = async (docId, dest) => {
    try {
      setBusy(true);
      await retryUnifiedSync({ document_id: docId, destinations: [dest] });
      await loadOnlineAndSync();
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const conn = onlineStatus?.connection;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 18, marginBottom: 18 }}>
      {/* Microsoft Excel Online (Microsoft Graph OAuth) */}
      <div className="card" style={{ background: 'rgba(255, 255, 255, 0.78)', backdropFilter: 'blur(12px)' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10, marginBottom: 12 }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <Cloud size={19} color="var(--primary)" />
            <div>
              <div className="card-title" style={{ marginBottom: 2 }}>Microsoft Excel Online (Microsoft Graph API)</div>
              <div style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
                Real OneDrive / SharePoint OAuth 2.0 integration with persistent workbook sessions & encrypted tokens at rest.
              </div>
            </div>
          </div>
          <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
            <StatusBadge status={onlineStatus?.connected ? 'CONNECTED' : (onlineStatus?.status || 'NOT_CONFIGURED')} />
            {onlineStatus?.connected ? (
              <button className="btn btn-secondary btn-sm" onClick={handleDisconnectOAuth} disabled={busy}>
                <Unplug size={13} /> Disconnect Account
              </button>
            ) : (
              <button
                className="btn btn-primary btn-sm"
                onClick={handleConnectOAuth}
                disabled={busy || !onlineStatus?.configured}
                title={onlineStatus?.configured ? 'Sign in with Microsoft' : onlineStatus?.message}
              >
                <ExternalLink size={13} /> Connect Microsoft Account
              </button>
            )}
            <button className="btn btn-secondary btn-sm" onClick={loadOnlineAndSync} disabled={busy}>
              <RefreshCw size={13} />
            </button>
          </div>
        </div>

        {!onlineStatus?.configured && (
          <div className="alerts alert-warning" style={{ marginBottom: 10 }}>
            {onlineStatus?.message || 'MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET are not configured on the backend server.'}
          </div>
        )}

        {onlineStatus?.connected && conn && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10, fontSize: '0.82rem', padding: '10px 12px', background: 'var(--bg-subtle)', borderRadius: 8, border: '1px solid var(--border)' }}>
              <span><strong>Account:</strong> {conn.microsoft_user_name || 'Microsoft User'} ({conn.microsoft_user_email || '—'})</span>
              <span><strong>Drive:</strong> {conn.drive_type || 'personal'}</span>
              <span><strong>Workbook:</strong> {conn.selected_workbook_name || 'None selected'}</span>
              <span><strong>Worksheet:</strong> {conn.selected_worksheet_name || 'Extracted_Data'}</span>
              <span><strong>Last Synced:</strong> {conn.last_synced_at ? new Date(conn.last_synced_at).toLocaleString() : 'Never'}</span>
            </div>

            {discoveredHeaders && (
              <div style={{ fontSize: '0.78rem', padding: '8px 12px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--border)', display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 6 }}>
                <strong>Discovered Headers ({discoveredHeaders.row_count} existing rows):</strong>
                {(discoveredHeaders.headers || []).length > 0 ? (
                  discoveredHeaders.headers.map((h) => (
                    <span key={h} className="badge badge-neutral" style={{ fontFamily: 'monospace', fontSize: '0.72rem' }}>{h}</span>
                  ))
                ) : (
                  <span style={{ color: 'var(--text-muted)' }}>Empty worksheet — headers will be auto-created on first sync</span>
                )}
              </div>
            )}

            {conn.last_error && <div className="alerts alert-danger">Last Online Sync Error: {conn.last_error}</div>}

            <div className="two-col" style={{ gap: 12 }}>
              <div>
                <label className="field-label">Select Existing OneDrive Workbook ({workbooks.length})</label>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6, maxHeight: 170, overflowY: 'auto' }}>
                  {workbooks.map((wb) => (
                    <button
                      key={wb.item_id}
                      type="button"
                      className={`btn btn-sm ${conn.selected_item_id === wb.item_id ? 'btn-primary' : 'btn-secondary'}`}
                      style={{ justifyContent: 'space-between' }}
                      onClick={() => handleSelectOnlineWb(wb)}
                      disabled={busy}
                    >
                      <span><FileSpreadsheet size={13} /> {wb.name}</span>
                      <span style={{ fontSize: '0.72rem', opacity: 0.85 }}>{conn.selected_item_id === wb.item_id ? 'Active' : 'Select'}</span>
                    </button>
                  ))}
                  {workbooks.length === 0 && <span style={{ fontSize: '0.78rem', color: 'var(--text-muted)' }}>No .xlsx workbooks found in OneDrive root.</span>}
                </div>
              </div>

              <div>
                <form onSubmit={handleCreateOnlineWb} style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                  <label className="field-label">Create New OneDrive Workbook / Worksheet</label>
                  <div style={{ display: 'flex', gap: 6 }}>
                    <input className="input" value={newWbName} onChange={(e) => setNewWbName(e.target.value)} placeholder="ExcelFlow_Online_Output.xlsx" />
                    <button type="submit" className="btn btn-secondary btn-sm" disabled={busy}>
                      <Plus size={13} /> New Book
                    </button>
                  </div>
                  {conn.selected_item_id && (
                    <div style={{ display: 'flex', gap: 6 }}>
                      <select className="input" value={conn.selected_worksheet_name || ''} onChange={(e) => handleSelectWorksheet(e.target.value)}>
                        {worksheets.map((ws) => (
                          <option key={ws.id || ws.name} value={ws.name}>{ws.name}</option>
                        ))}
                      </select>
                      <input className="input" value={newSheetName} onChange={(e) => setNewSheetName(e.target.value)} placeholder="New Sheet" />
                      <button type="button" className="btn btn-secondary btn-sm" onClick={handleCreateOnlineSheet} disabled={busy}>
                        <Plus size={13} /> Sheet
                      </button>
                    </div>
                  )}
                </form>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Unified Dual-Destination Sync Manager & Auto-Sync Controls */}
      <div className="card" style={{ background: 'rgba(255, 255, 255, 0.78)', backdropFilter: 'blur(12px)' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10, marginBottom: 12 }}>
          <div className="card-title" style={{ marginBottom: 0 }}>Unified Excel Sync Manager (Desktop + Online)</div>
          <div style={{ display: 'flex', gap: 14, flexWrap: 'wrap', fontSize: '0.82rem' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={settings?.auto_sync_desktop !== false}
                onChange={(e) => handleToggleAutoSync('auto_sync_desktop', e.target.checked)}
              />
              Auto-Sync Desktop Excel
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={Boolean(settings?.auto_sync_online)}
                onChange={(e) => handleToggleAutoSync('auto_sync_online', e.target.checked)}
              />
              Auto-Sync Excel Online
            </label>
          </div>
        </div>

        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBottom: 14, alignItems: 'center' }}>
          <select
            className="input"
            style={{ maxWidth: 340 }}
            value={selectedDocId}
            onChange={(e) => setSelectedDocId(e.target.value)}
          >
            {documents.map((d) => (
              <option key={d.id} value={d.id}>#{d.id} — {d.filename}</option>
            ))}
          </select>
          <button className="btn btn-primary btn-sm" disabled={busy || !selectedDocId} onClick={() => handleTriggerSync(['desktop'])}>
            <Play size={13} /> Sync Desktop
          </button>
          <button className="btn btn-secondary btn-sm" disabled={busy || !selectedDocId || !onlineStatus?.connected} onClick={() => handleTriggerSync(['online'])}>
            <Cloud size={13} /> Sync Online
          </button>
          <button className="btn btn-secondary btn-sm" disabled={busy || !selectedDocId} onClick={() => handleTriggerSync(['desktop', 'online'])}>
            Sync Both
          </button>
        </div>

        {syncStatuses.length > 0 && (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Document</th>
                  <th>Destination</th>
                  <th>Target</th>
                  <th>Status</th>
                  <th>Rows</th>
                  <th>Last Synced / Error</th>
                  <th style={{ textAlign: 'right' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {syncStatuses.slice(0, 12).map((st) => (
                  <tr key={st.id}>
                    <td><strong>Doc #{st.document_id}</strong></td>
                    <td style={{ textTransform: 'uppercase', fontSize: '0.75rem', fontWeight: 600 }}>{st.destination}</td>
                    <td style={{ fontSize: '0.8rem' }}>{st.target_workbook || '—'} · {st.target_worksheet || '—'}</td>
                    <td><StatusBadge status={st.status} /></td>
                    <td>{st.rows_synced} inserted / {st.duplicates_skipped} skipped</td>
                    <td style={{ fontSize: '0.78rem', color: st.last_error ? 'var(--danger)' : 'var(--text-muted)' }}>
                      {st.last_error || (st.last_synced_at ? new Date(st.last_synced_at).toLocaleString() : '—')}
                    </td>
                    <td style={{ textAlign: 'right' }}>
                      {st.status === 'FAILED' && (
                        <button className="btn btn-secondary btn-sm" onClick={() => handleRetryFailed(st.document_id, st.destination)} disabled={busy}>
                          <RotateCcw size={12} /> Retry
                        </button>
                      )}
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
