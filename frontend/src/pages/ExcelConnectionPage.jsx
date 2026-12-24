import React, { useState, useEffect, useRef } from 'react';
import {
  FileSpreadsheet, FolderOpen, Plus, RefreshCw, ExternalLink, Download,
  Trash2, CheckCircle2, AlertCircle, Layers, ShieldCheck, Unplug, Play,
  Folder, ArrowUp, X, ArrowRightLeft, BookOpen
} from 'lucide-react';
import {
  getExcelEnvironment, browseExcelFilesystem, browseExcelDialog, connectExcelWorkbook,
  autoConnectExcel, createExcelWorkbook, createExcelWorksheet, openWorkbookInDesktop,
  downloadActiveExcel, downloadActiveCsv, listConnectedWorkbooks, disconnectWorkbook,
  disconnectActiveExcel, listPendingExcelUpdates, retryPendingExcelUpdates, listExcelAudits,
  syncFromWorkbook, syncFromWorkbookBytes, listSyncConflicts, resolveSyncConflict, listDocuments,
  updateAuthorizedWorkbookBytes, getUserSettings, formatApiError
} from '../services/api';
import {
  isFileSystemAccessSupported, pickAndAuthorizeLocalWorkbook,
  getSavedWorkbookHandle, clearSavedWorkbookHandle, readFileFromHandle, writeBlobToAuthorizedHandle
} from '../services/browserExcelHandle';
import ExcelOnlineSyncCard from '../components/ExcelOnlineSyncCard';

function parseSheets(sheetsJson) {
  if (!sheetsJson) return [];
  try {
    const parsed = JSON.parse(sheetsJson);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export default function ExcelConnectionPage() {
  const [env, setEnv] = useState(null);
  const [workbooks, setWorkbooks] = useState([]);
  const [pendingQueue, setPendingQueue] = useState([]);
  const [audits, setAudits] = useState([]);
  const [conflicts, setConflicts] = useState([]);
  const [settings, setSettings] = useState(null);
  const [livePreview, setLivePreview] = useState(null);
  const [browserHandle, setBrowserHandle] = useState(null);
  const [onlineWorkbookUrl, setOnlineWorkbookUrl] = useState('');

  const [modeTab, setModeTab] = useState('connect'); // connect | new_book | new_sheet
  const [connectPath, setConnectPath] = useState('');
  const [connectSheet, setConnectSheet] = useState('');
  const [operatingMode, setOperatingMode] = useState('auto');
  const [separateTabPerDoc, setSeparateTabPerDoc] = useState(true);
  const [duplicateHandling, setDuplicateHandling] = useState('update_existing');
  const [createMissingCols, setCreateMissingCols] = useState(true);

  const [newBookPath, setNewBookPath] = useState('');
  const [newBookSheet, setNewBookSheet] = useState('Extracted_Data');
  const [newBookHeaders, setNewBookHeaders] = useState('');

  const [targetSheetBookPath, setTargetSheetBookPath] = useState('');
  const [newSheetName, setNewSheetName] = useState('');
  const [newSheetHeaders, setNewSheetHeaders] = useState('');

  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState(null);

  const [fsModalOpen, setFsModalOpen] = useState(false);
  const [fsPurpose, setFsPurpose] = useState('connect'); // connect | new_book_folder | new_sheet_book
  const [fsData, setFsData] = useState(null);
  const [fsLoading, setFsLoading] = useState(false);
  const autoConnectTriedRef = useRef(false);

  const loadAll = async (forceRefresh = false) => {
    try {
      const [envData, wbList0, pendingList, auditList, cfg, conflictList] = await Promise.all([
        getExcelEnvironment(forceRefresh),
        listConnectedWorkbooks(),
        listPendingExcelUpdates().catch(() => []),
        listExcelAudits(25),
        getUserSettings(),
        listSyncConflicts('open').catch(() => []),
      ]);
      let wbList = wbList0;
      if (
        wbList.length === 0 &&
        !cfg.excel_disconnected &&
        !autoConnectTriedRef.current
      ) {
        autoConnectTriedRef.current = true;
        try {
          const ac = await autoConnectExcel(false);
          wbList = await listConnectedWorkbooks();
          if (ac?.workbook_name) {
            setBanner({
              type: 'success',
              text: `Connected Microsoft Excel workbook "${ac.workbook_name}" (worksheet "${ac.active_worksheet}") for automatic real-time row insertion & cell verification.`,
            });
          }
        } catch {
          // Leave user able to connect manually
        }
      }
      setEnv(envData);
      setWorkbooks(wbList);
      setPendingQueue(pendingList);
      setAudits(auditList);
      setSettings(cfg);
      setConflicts(Array.isArray(conflictList) ? conflictList : []);
      setOperatingMode(cfg.operating_mode || 'auto');
      setSeparateTabPerDoc(Boolean(cfg.separate_worksheet_per_doc));
      setDuplicateHandling(cfg.duplicate_handling || 'update_existing');
      setCreateMissingCols(cfg.create_missing_columns !== false);

      const active = wbList.find((w) => w.is_active) || wbList[0];
      if (active) {
        if (!connectPath) setConnectPath(active.file_path);
        if (!connectSheet) setConnectSheet(active.default_worksheet || '');
        if (!targetSheetBookPath) setTargetSheetBookPath(active.file_path);
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  useEffect(() => {
    loadAll();
    getSavedWorkbookHandle().then((h) => h && setBrowserHandle(h)).catch(() => {});
  }, []);

  const handleAuthorizeBrowserFile = async () => {
    try {
      setBusy(true);
      setBanner(null);
      const handle = await pickAndAuthorizeLocalWorkbook();
      setBrowserHandle(handle);
      setBanner({
        type: 'success',
        text: `Authorized local Excel file "${handle.name}". Permission is stored in this browser without re-prompting.`,
      });
    } catch (err) {
      if (err?.name !== 'AbortError') {
        setBanner({ type: 'danger', text: formatApiError(err) });
      }
    } finally {
      setBusy(false);
    }
  };

  const handleSyncToBrowserHandle = async () => {
    if (!browserHandle) return;
    try {
      setBusy(true);
      setBanner(null);
      const docs = await listDocuments();
      const docIds = docs.filter((d) => d.status === 'completed').map((d) => d.id);
      if (docIds.length === 0) {
        setBanner({ type: 'warning', text: 'Upload and process a document first before writing rows.' });
        return;
      }
      const fileObj = await readFileFromHandle(browserHandle);
      const explicitSheet =
        !separateTabPerDoc && connectSheet && connectSheet !== activeWb?.default_worksheet
          ? connectSheet
          : !separateTabPerDoc
            ? connectSheet || activeWb?.default_worksheet || 'Extracted_Data'
            : null;
      const { blob, stats } = await updateAuthorizedWorkbookBytes(fileObj, {
        documentIds: docIds,
        worksheetName: explicitSheet,
        duplicateHandling,
      });
      await writeBlobToAuthorizedHandle(browserHandle, blob);
      const writtenTabs = stats?.worksheets_written?.length
        ? ` across worksheet(s): ${stats.worksheets_written.join(', ')}`
        : stats?.worksheet_name
          ? ` [${stats.worksheet_name}]`
          : '';
      setBanner({
        type: 'success',
        text: `Updated "${browserHandle.name}"${writtenTabs} cleanly (${stats?.rows_added ?? 0} added, ${stats?.rows_updated ?? 0} updated).`,
      });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleSyncFromBrowserHandle = async () => {
    if (!browserHandle) return;
    try {
      setBusy(true);
      setBanner(null);
      const fileObj = await readFileFromHandle(browserHandle);
      const res = await syncFromWorkbookBytes(fileObj, connectSheet || activeWb?.default_worksheet || null);
      const updated = res.records_updated_in_app ?? 0;
      const scanned = res.rows_scanned ?? 0;
      const conflictsOpened = res.conflicts_created ?? 0;
      setBanner({
        type: conflictsOpened > 0 ? 'warning' : 'success',
        text: `Pulled changes from "${browserHandle.name}" (${scanned} rows scanned): ${updated} record(s) synced to App, ${conflictsOpened} conflict(s) flagged.`,
      });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleSyncFromWorkbook = async () => {
    const preferBrowserHandle = Boolean(
      browserHandle && (!activeWb || (!env?.open_workbooks?.length && !env?.agent_online && !env?.excel_installed))
    );
    if (preferBrowserHandle) {
      await handleSyncFromBrowserHandle();
      return;
    }
    try {
      setBusy(true);
      setBanner(null);
      const res = await syncFromWorkbook();
      const updated = res.records_updated_in_app ?? 0;
      const scanned = res.rows_scanned ?? 0;
      const conflictsOpened = res.conflicts_created ?? 0;
      setBanner({
        type: conflictsOpened > 0 ? 'warning' : 'success',
        text: `Pulled Excel changes (${scanned} rows scanned): ${updated} record(s) synced to App, ${conflictsOpened} conflict(s) flagged.`,
      });
      await loadAll();
    } catch (err) {
      if (browserHandle && err?.response?.status === 404) {
        await handleSyncFromBrowserHandle();
        return;
      }
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleResolveConflict = async (conflictId, resolution) => {
    try {
      setBusy(true);
      await resolveSyncConflict(conflictId, resolution);
      setBanner({
        type: 'success',
        text: `Resolved conflict #${conflictId} (${resolution === 'keep_excel' ? 'kept Microsoft Excel cell value' : 'pushed App value to Excel'}).`,
      });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const openWorkbookBrowser = async (purpose = 'connect', targetDir = null) => {
    setFsPurpose(purpose);
    setFsModalOpen(true);
    try {
      setFsLoading(true);
      const res = await browseExcelFilesystem(targetDir);
      setFsData(res);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setFsLoading(false);
    }
  };

  const handleBrowseDialog = async () => {
    try {
      setBusy(true);
      setBanner(null);
      const res = await browseExcelDialog();
      if (res.cancelled) {
        setBanner({ type: 'info', text: 'OS file dialog cancelled. You can also browse folders directly inside ExcelFlow.' });
        return;
      }
      setFsModalOpen(false);
      setConnectPath(res.file_path);
      setConnectSheet(res.active_worksheet || '');
      setTargetSheetBookPath(res.file_path);
      setLivePreview(res);
      const rep = res.pending_replayed?.succeeded ? ` Replayed ${res.pending_replayed.succeeded} queued update(s).` : '';
      setBanner({
        type: 'success',
        text: `Connected to ${res.workbook_name} (${res.is_open_in_excel ? 'Open in Microsoft Excel' : 'Local file ready'}).${rep}`,
      });
      await loadAll(true);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleSmartConnect = async () => {
    if (connectPath.trim()) {
      await handleConnect(null, connectPath, connectSheet);
      return;
    }
    try {
      setBusy(true);
      setBanner(null);
      const res = await autoConnectExcel(true);
      setConnectPath(res.file_path);
      setConnectSheet(res.active_worksheet || '');
      setTargetSheetBookPath(res.file_path);
      setLivePreview(res);
      setBanner({
        type: 'success',
        text: `Connected "${res.workbook_name}" (${res.active_worksheet})${res.opened_in_desktop ? ' and opened in Microsoft Excel Desktop.' : '.'}`,
      });
      await loadAll(true);
    } catch (err) {
      setBanner({ type: 'info', text: 'Select an existing Excel workbook below or create a new workbook to connect.' });
      await openWorkbookBrowser('connect');
    } finally {
      setBusy(false);
    }
  };

  const handleQuickCreateDefault = async (targetDir = null) => {
    try {
      setBusy(true);
      setBanner(null);
      let baseDir = targetDir;
      if (!baseDir) {
        const fs = fsData || await browseExcelFilesystem(null);
        baseDir = fs?.quick_places?.[0]?.path || fs?.current_dir;
      }
      const sep = baseDir && baseDir.includes('\\') ? '\\' : '/';
      const destPath = baseDir ? `${baseDir}${sep}ExcelFlow_Workbook.xlsx` : 'ExcelFlow_Workbook.xlsx';
      const res = await createExcelWorkbook({
        file_path: destPath,
        worksheet_name: 'Extracted_Data',
        headers: null,
        operating_mode: operatingMode,
      });
      setFsModalOpen(false);
      setLivePreview(res);
      setConnectPath(res.file_path);
      setConnectSheet(res.active_worksheet || '');
      setTargetSheetBookPath(res.file_path);
      setBanner({
        type: 'success',
        text: `Created & connected "${res.workbook_name}" (sheet "${res.active_worksheet}").`,
      });
      await loadAll(true);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleConnect = async (e, overridePath = null, overrideSheet = null) => {
    if (e) e.preventDefault();
    const targetPath = (overridePath ?? connectPath).trim();
    const targetSheet = (overrideSheet ?? connectSheet).trim() || null;
    if (!targetPath) {
      setBanner({ type: 'danger', text: 'Select or enter a valid .xlsx / .xlsm workbook path.' });
      return;
    }
    try {
      setBusy(true);
      setBanner(null);
      const res = await connectExcelWorkbook({
        file_path: targetPath,
        worksheet_name: targetSheet,
        operating_mode: operatingMode,
        separate_worksheet_per_doc: separateTabPerDoc,
        duplicate_handling: duplicateHandling,
        create_missing_columns: createMissingCols,
      });
      setLivePreview(res);
      setConnectPath(res.file_path);
      setConnectSheet(res.active_worksheet || '');
      setTargetSheetBookPath(res.file_path);
      const rep = res.pending_replayed?.succeeded ? ` Automatically replayed ${res.pending_replayed.succeeded} pending update(s).` : '';
      setBanner({
        type: 'success',
        text: `Connected "${res.workbook_name}" → worksheet "${res.active_worksheet}".${rep}`,
      });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleCreateWorkbook = async (e) => {
    e.preventDefault();
    let targetNewPath = newBookPath.trim();
    if (!targetNewPath) {
      setBanner({ type: 'danger', text: 'Enter a filename or destination path for the new .xlsx workbook.' });
      return;
    }
    if (!targetNewPath.includes('.')) {
      targetNewPath = `${targetNewPath}.xlsx`;
    }
    const headersList = newBookHeaders.split(',').map((h) => h.trim()).filter(Boolean);
    try {
      setBusy(true);
      setBanner(null);
      const res = await createExcelWorkbook({
        file_path: targetNewPath,
        worksheet_name: newBookSheet.trim() || 'Extracted_Data',
        headers: headersList.length > 0 ? headersList : null,
        operating_mode: operatingMode,
      });
      setLivePreview(res);
      setConnectPath(res.file_path);
      setConnectSheet(res.active_worksheet || '');
      setTargetSheetBookPath(res.file_path);
      setBanner({
        type: 'success',
        text: `Created Microsoft Excel workbook "${res.workbook_name}" with sheet "${res.active_worksheet}".`,
      });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleCreateWorksheet = async (e) => {
    e.preventDefault();
    if (!targetSheetBookPath.trim() || !newSheetName.trim()) {
      setBanner({ type: 'danger', text: 'Select a target workbook path and enter a worksheet name.' });
      return;
    }
    const headersList = newSheetHeaders.split(',').map((h) => h.trim()).filter(Boolean);
    try {
      setBusy(true);
      setBanner(null);
      const res = await createExcelWorksheet({
        file_path: targetSheetBookPath.trim(),
        worksheet_name: newSheetName.trim(),
        headers: headersList.length > 0 ? headersList : null,
      });
      setLivePreview(res);
      setNewSheetName('');
      setNewSheetHeaders('');
      setBanner({
        type: 'success',
        text: `Added worksheet "${res.active_worksheet}" to "${res.workbook_name}".`,
      });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleOpenDesktop = async (filePath) => {
    const p = filePath || connectPath;
    if (!p) {
      setBanner({ type: 'warning', text: 'Select a workbook first before opening in Microsoft Excel.' });
      return;
    }
    try {
      setBanner(null);
      const res = await openWorkbookInDesktop(p);
      setBanner({
        type: 'success',
        text: `Opened workbook in Microsoft Excel (${res.method}).`,
      });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleDisconnectActive = async () => {
    try {
      setBusy(true);
      const res = await disconnectActiveExcel();
      setBanner({ type: 'info', text: res.message });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleDeleteWorkbook = async (wbId) => {
    try {
      await disconnectWorkbook(wbId);
      setBanner({ type: 'info', text: 'Workbook removed from connection list.' });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleRetryPending = async () => {
    try {
      setBusy(true);
      const res = await retryPendingExcelUpdates();
      setBanner({
        type: res.failed > 0 ? 'warning' : 'success',
        text: `Pending queue replay complete: ${res.succeeded} succeeded, ${res.failed} remaining.`,
      });
      await loadAll();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const activeWb = workbooks.find((w) => w.is_active) || null;
  const inspectedSheets =
    livePreview && activeWb && livePreview.file_path === activeWb.file_path
      ? livePreview.sheets || []
      : parseSheets(activeWb?.sheets_json);

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Microsoft Excel Automation</h2>
          <p className="page-desc">
            Real-time Microsoft Excel Online (Microsoft Graph API v1.0 + OneDrive / SharePoint OAuth 2.0) with read-back verification and optional local .xlsx backup.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          <a
            href={onlineWorkbookUrl || 'https://excel.cloud.microsoft/'}
            target="_blank"
            rel="noopener noreferrer"
            className="btn btn-primary"
            style={{ textDecoration: 'none' }}
            title={onlineWorkbookUrl ? 'Open the active synced workbook directly in Microsoft Excel Online' : 'Open Microsoft Excel Online in a new browser tab'}
          >
            <ExternalLink size={14} /> Open Excel Online
          </a>
          <button className="btn btn-secondary" onClick={handleSmartConnect} disabled={busy}>
            <CheckCircle2 size={14} /> Connect Local Backup
          </button>
          <button className="btn btn-secondary" onClick={() => openWorkbookBrowser('connect')} disabled={busy}>
            <FolderOpen size={14} /> Browse Local Files
          </button>
          {activeWb && (
            <button
              type="button"
              className="btn btn-secondary"
              onClick={() =>
                downloadActiveExcel(activeWb.file_path, activeWb.workbook_name || 'ExcelFlow_Workbook.xlsx').catch((err) =>
                  setBanner({ type: 'danger', text: formatApiError(err) })
                )
              }
            >
              <Download size={14} /> Download Backup
            </button>
          )}
          <button className="btn btn-danger" onClick={handleDisconnectActive} disabled={busy || !activeWb}>
            <Unplug size={14} /> Disconnect Backup
          </button>
          <button className="btn btn-secondary" onClick={() => loadAll(true)} disabled={busy} title="Refresh Excel Status">
            <RefreshCw size={14} />
          </button>
        </div>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      {/* PRIMARY: Microsoft Excel Online (Microsoft Graph API v1.0) & Unified Sync */}
      <ExcelOnlineSyncCard
        settings={settings}
        onSettingsUpdated={(updated) => setSettings(updated)}
        onGlobalBanner={setBanner}
        onOnlineStatusChange={(st) => setOnlineWorkbookUrl(st?.connection?.selected_workbook_url || '')}
      />

      {/* Secondary: Optional Local Backup Workbook Summary */}
      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-label">Local Backup (.xlsx)</div>
          <div className="kpi-value" style={{ fontSize: '1.15rem' }}>
            {activeWb ? (env?.open_workbooks?.some((b) => b.file_path.toLowerCase() === activeWb.file_path.toLowerCase()) ? 'Connected (Live COM)' : 'Backup Ready') : 'Not Attached'}
          </div>
          <div className="kpi-sub">
            {env?.excel_installed ? `Excel Desktop Installed (${env?.execution_mode || 'local'})` : 'Optional Backup Only'}
          </div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Local Workbook & Sheet</div>
          <div className="kpi-value" style={{ fontSize: '1.05rem', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {activeWb ? activeWb.workbook_name : 'None Selected'}
          </div>
          <div className="kpi-sub">
            Sheet: <strong>{activeWb?.default_worksheet || '—'}</strong> · Inserted: <strong>{activeWb?.total_rows_inserted ?? 0}</strong> rows
          </div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Last Local Backup Save</div>
          <div className="kpi-value" style={{ fontSize: '1rem' }}>
            {activeWb?.last_saved_at ? new Date(activeWb.last_saved_at).toLocaleString() : 'Never saved yet'}
          </div>
          <div className="kpi-sub" style={{ fontFamily: 'monospace', fontSize: '0.72rem', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {activeWb?.file_path || 'No path selected'}
          </div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Pending Retry Queue</div>
          <div className="kpi-value">{pendingQueue.length}</div>
          <div className="kpi-sub">
            {pendingQueue.length > 0 ? 'Waiting to flush on reconnect' : 'All updates synchronized'}
          </div>
        </div>
      </div>

      {/* Pending Updates Queue (Shown whenever items await retry) */}
      {pendingQueue.length > 0 && (
        <div className="card" style={{ marginBottom: 18, borderColor: 'var(--warning-border)' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10, flexWrap: 'wrap', gap: 10 }}>
            <div className="card-title" style={{ marginBottom: 0 }}>
              Pending Excel Updates ({pendingQueue.length})
            </div>
            <button className="btn btn-primary btn-sm" onClick={handleRetryPending} disabled={busy || !activeWb}>
              <Play size={13} /> Retry Pending Updates
            </button>
          </div>
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Document ID</th>
                  <th>Target Worksheet</th>
                  <th>Attempts</th>
                  <th>Reason / Last Error</th>
                </tr>
              </thead>
              <tbody>
                {pendingQueue.map((pq) => (
                  <tr key={pq.id}>
                    <td><strong>Doc #{pq.document_id}</strong></td>
                    <td>{pq.worksheet_name || activeWb?.default_worksheet || 'Default'}</td>
                    <td>{pq.attempts}</td>
                    <td style={{ color: 'var(--text-secondary)', fontSize: '0.8rem' }}>{pq.last_error || 'Excel disconnected'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Microsoft Excel Desktop Running Instances */}
      {env?.open_workbooks && env.open_workbooks.length > 0 && (
        <div className="card" style={{ marginBottom: 18 }}>
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <FileSpreadsheet size={17} color="var(--primary)" /> Open Workbooks Detected in Microsoft Excel Desktop ({env.open_workbooks.length})
          </div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
            {env.open_workbooks.map((bk) => (
              <div
                key={bk.file_path}
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  flexWrap: 'wrap',
                  gap: 10,
                  padding: '10px 12px',
                  borderRadius: 8,
                  border: '1px solid var(--glass-border)',
                  background: 'var(--bg-subtle)',
                }}
              >
                <div>
                  <div style={{ fontWeight: 600, fontSize: '0.88rem' }}>{bk.name}</div>
                  <div style={{ fontSize: '0.76rem', color: 'var(--text-muted)', fontFamily: 'monospace' }}>{bk.file_path}</div>
                  <div style={{ fontSize: '0.78rem', color: 'var(--text-secondary)', marginTop: 2 }}>
                    Active sheet: <strong>{bk.active_sheet}</strong> · Sheets: {(bk.sheets || []).join(', ')}
                  </div>
                </div>
                <button className="btn btn-primary btn-sm" disabled={busy} onClick={() => handleConnect(null, bk.file_path, bk.active_sheet)}>
                  Connect Open Workbook
                </button>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Connect / Create Workbook / Add Worksheet + Saved Connections */}
      <div className="two-col" style={{ marginBottom: 18 }}>
        <div className="card">
          <div style={{ display: 'flex', gap: 8, marginBottom: 16, flexWrap: 'wrap', borderBottom: '1px solid var(--border)', paddingBottom: 12 }}>
            <button className={`btn btn-sm ${modeTab === 'connect' ? 'btn-primary' : 'btn-secondary'}`} onClick={() => setModeTab('connect')}>
              Connect Existing
            </button>
            <button className={`btn btn-sm ${modeTab === 'new_book' ? 'btn-primary' : 'btn-secondary'}`} onClick={() => setModeTab('new_book')}>
              <Plus size={14} /> New Workbook
            </button>
            <button className={`btn btn-sm ${modeTab === 'new_sheet' ? 'btn-primary' : 'btn-secondary'}`} onClick={() => setModeTab('new_sheet')}>
              <Layers size={14} /> New Worksheet
            </button>
          </div>

          {modeTab === 'connect' && (
            <form onSubmit={handleConnect} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div>
                <label className="field-label">Excel Workbook Path (.xlsx or .xlsm)</label>
                <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                  <input
                    className="input"
                    style={{ flex: 1, minWidth: 210 }}
                    value={connectPath}
                    onChange={(e) => setConnectPath(e.target.value)}
                    placeholder="C:\Users\...\Documents\Reports.xlsx"
                  />
                  <button type="button" className="btn btn-secondary" onClick={() => openWorkbookBrowser('connect')} disabled={busy}>
                    <FolderOpen size={14} /> Browse
                  </button>
                  <button type="button" className="btn btn-secondary" onClick={handleBrowseDialog} disabled={busy} title="Open Windows File Explorer">
                    OS Picker
                  </button>
                </div>
              </div>

              <div className="two-col" style={{ gap: 10 }}>
                <div>
                  <label className="field-label">Target Worksheet (Select Worksheet)</label>
                  <input
                    className="input"
                    value={connectSheet}
                    onChange={(e) => setConnectSheet(e.target.value)}
                    placeholder="First sheet if blank"
                  />
                </div>
                <div>
                  <label className="field-label">Duplicate Handling</label>
                  <select className="input" value={duplicateHandling} onChange={(e) => setDuplicateHandling(e.target.value)}>
                    <option value="update_existing">Update Matching Primary Key</option>
                    <option value="skip">Skip Duplicates</option>
                    <option value="append_all">Append All Rows</option>
                  </select>
                </div>
              </div>

              <div className="two-col" style={{ gap: 10 }}>
                <div>
                  <label className="field-label">Operating Mode</label>
                  <select className="input" value={operatingMode} onChange={(e) => setOperatingMode(e.target.value)}>
                    <option value="auto">Automatic (Extract & Update Excel)</option>
                    <option value="review">Review Before Updating</option>
                  </select>
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', justifyContent: 'flex-end', gap: 6, paddingBottom: 4 }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.84rem', cursor: 'pointer' }}>
                    <input type="checkbox" checked={separateTabPerDoc} onChange={(e) => setSeparateTabPerDoc(e.target.checked)} />
                    Separate worksheet per document
                  </label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.84rem', cursor: 'pointer' }}>
                    <input type="checkbox" checked={createMissingCols} onChange={(e) => setCreateMissingCols(e.target.checked)} />
                    Auto-create missing columns
                  </label>
                </div>
              </div>

              <button type="submit" className="btn btn-primary" disabled={busy}>
                Connect Excel & Inspect Structure
              </button>
            </form>
          )}

          {modeTab === 'new_book' && (
            <form onSubmit={handleCreateWorkbook} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div>
                <label className="field-label">New Workbook File Path (.xlsx)</label>
                <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                  <input
                    className="input"
                    style={{ flex: 1, minWidth: 210 }}
                    value={newBookPath}
                    onChange={(e) => setNewBookPath(e.target.value)}
                    placeholder="C:\Users\...\Outputs\ExcelFlow_Workbook.xlsx"
                  />
                  <button type="button" className="btn btn-secondary" onClick={() => openWorkbookBrowser('new_book_folder')} disabled={busy}>
                    <Folder size={14} /> Pick Folder
                  </button>
                </div>
              </div>
              <div>
                <label className="field-label">Initial Worksheet Name</label>
                <input className="input" value={newBookSheet} onChange={(e) => setNewBookSheet(e.target.value)} />
              </div>
              <div>
                <label className="field-label">Row 1 Column Headers (optional, comma-separated)</label>
                <input className="input" value={newBookHeaders} onChange={(e) => setNewBookHeaders(e.target.value)} placeholder="Date, Reference Number, Description, Debit, Credit, Balance" />
              </div>
              <button type="submit" className="btn btn-primary" disabled={busy}>
                <Plus size={15} /> Create & Connect New Workbook
              </button>
            </form>
          )}

          {modeTab === 'new_sheet' && (
            <form onSubmit={handleCreateWorksheet} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div>
                <label className="field-label">Target Workbook Path</label>
                <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                  <input
                    className="input"
                    style={{ flex: 1, minWidth: 210 }}
                    value={targetSheetBookPath}
                    onChange={(e) => setTargetSheetBookPath(e.target.value)}
                    placeholder="C:\Users\...\Outputs\ExcelFlow_Workbook.xlsx"
                  />
                  <button type="button" className="btn btn-secondary" onClick={() => openWorkbookBrowser('new_sheet_book')} disabled={busy}>
                    <FolderOpen size={14} /> Browse
                  </button>
                </div>
              </div>
              <div>
                <label className="field-label">New Worksheet Name</label>
                <input className="input" value={newSheetName} onChange={(e) => setNewSheetName(e.target.value)} placeholder="Monthly_Signals" />
              </div>
              <div>
                <label className="field-label">Column Headers (optional, comma-separated)</label>
                <input className="input" value={newSheetHeaders} onChange={(e) => setNewSheetHeaders(e.target.value)} placeholder="Signal Number, Type, Station, Details" />
              </div>
              <button type="submit" className="btn btn-primary" disabled={busy}>
                <Layers size={15} /> Create & Activate Worksheet
              </button>
            </form>
          )}
        </div>

        {/* Registered Workbooks */}
        <div className="card">
          <div className="card-title">Remembered Workbooks ({workbooks.length})</div>
          {workbooks.length === 0 ? (
            <div className="empty-state" style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 10 }}>
              <span>No workbook selected yet. Select an existing Excel file or create a ready-to-use workbook.</span>
              <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', justifyContent: 'center' }}>
                <button className="btn btn-secondary btn-sm" onClick={() => openWorkbookBrowser('connect')} disabled={busy}>
                  <FolderOpen size={14} /> Browse Workbooks
                </button>
                <button className="btn btn-primary btn-sm" onClick={() => handleQuickCreateDefault(null)} disabled={busy}>
                  <Plus size={14} /> Quick Create & Connect Workbook
                </button>
              </div>
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              {workbooks.map((wb) => (
                <div
                  key={wb.id}
                  style={{
                    padding: '12px 14px',
                    borderRadius: 8,
                    border: wb.is_active ? '1.5px solid var(--primary)' : '1px solid var(--glass-border)',
                    background: wb.is_active ? 'var(--primary-tint)' : 'var(--bg-subtle)',
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                      <strong style={{ fontSize: '0.92rem' }}>{wb.workbook_name}</strong>
                      {wb.is_active ? (
                        <span className="badge badge-success"><CheckCircle2 size={11} /> Connected</span>
                      ) : (
                        <button className="btn btn-secondary btn-sm" onClick={() => handleConnect(null, wb.file_path, wb.default_worksheet)}>
                          Connect Excel
                        </button>
                      )}
                    </div>
                    <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                      <button className="btn btn-secondary btn-sm" onClick={() => handleOpenDesktop(wb.file_path)}>
                        <ExternalLink size={13} /> Open Workbook
                      </button>
                      <button
                        type="button"
                        className="btn btn-secondary btn-sm"
                        onClick={() =>
                          downloadActiveExcel(wb.file_path, wb.workbook_name).catch((err) =>
                            setBanner({ type: 'danger', text: formatApiError(err) })
                          )
                        }
                      >
                        <Download size={13} /> Download
                      </button>
                      <button className="btn btn-danger btn-sm" onClick={() => handleDeleteWorkbook(wb.id)} title="Remove workbook">
                        <Trash2 size={13} />
                      </button>
                    </div>
                  </div>
                  <div style={{ fontSize: '0.76rem', color: 'var(--text-muted)', fontFamily: 'monospace', marginTop: 4 }}>
                    {wb.file_path}
                  </div>
                  <div style={{ marginTop: 8, display: 'flex', gap: '6px 18px', flexWrap: 'wrap', fontSize: '0.81rem', color: 'var(--text-secondary)' }}>
                    <span>Worksheet: <strong>{wb.default_worksheet}</strong></span>
                    <span>Rows Inserted: <strong>{wb.total_rows_inserted}</strong></span>
                    <span>Mode: <strong>{wb.operating_mode === 'auto' ? 'Automatic' : 'Review'}</strong></span>
                    <span>Last Saved: <strong>{wb.last_saved_at ? new Date(wb.last_saved_at).toLocaleString() : 'Never'}</strong></span>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      {/* Worksheet, Column Types & Formula Inspector */}
      {activeWb && inspectedSheets.length > 0 && (
        <div className="card" style={{ marginBottom: 18 }}>
          <div className="card-title">
            Select Worksheet & Inspect Column Structure — "{activeWb.workbook_name}" ({inspectedSheets.length})
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(270px, 1fr))', gap: 12 }}>
            {inspectedSheets.map((s) => {
              const isSelected = activeWb.default_worksheet === s.sheet_name;
              const ctypes = s.column_types || {};
              return (
                <div
                  key={s.sheet_name}
                  style={{
                    padding: 12,
                    borderRadius: 8,
                    border: isSelected ? '1.5px solid var(--primary)' : '1px solid var(--glass-border)',
                    background: isSelected ? 'var(--primary-tint)' : 'var(--bg-subtle)',
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6, gap: 6 }}>
                    <strong style={{ fontSize: '0.9rem' }}>{s.sheet_name}</strong>
                    <div style={{ display: 'flex', gap: 4 }}>
                      {s.has_formulas && <span className="badge badge-success">Formulas</span>}
                      <span className="badge badge-neutral">{s.row_count} rows</span>
                    </div>
                  </div>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: 5, marginBottom: 10 }}>
                    {s.headers && s.headers.length > 0 ? (
                      s.headers.map((h) => (
                        <span key={h} className="badge badge-neutral" style={{ fontFamily: 'monospace', fontSize: '0.73rem' }}>
                          {h}{ctypes[h] ? ` (${ctypes[h]})` : ''}
                        </span>
                      ))
                    ) : (
                      <span style={{ fontSize: '0.78rem', color: 'var(--text-muted)' }}>
                        Empty worksheet (headers created automatically on extraction)
                      </span>
                    )}
                  </div>
                  {!isSelected && (
                    <button className="btn btn-secondary btn-sm" disabled={busy} onClick={() => handleConnect(null, activeWb.file_path, s.sheet_name)}>
                      Select Worksheet
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Browser Local File Access API (Works on Cloud + Localhost Without Repeated Prompts) */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12, flexWrap: 'wrap', marginBottom: 8 }}>
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
            <FolderOpen size={17} color="var(--primary)" /> Browser Persistent Local Excel File
          </div>
          <span className={`badge ${browserHandle ? 'badge-success' : 'badge-neutral'}`}>
            {browserHandle
              ? `Authorized: ${browserHandle.name}`
              : isFileSystemAccessSupported()
              ? 'Persistent File Handle Supported'
              : 'Fallback: Download XLSX / Desktop COM'}
          </span>
        </div>
        <p style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', marginBottom: 12 }}>
          Select an `.xlsx` / `.xlsm` file directly in your browser once. Your authorization handle is remembered in IndexedDB across reloads so you are never asked repeatedly, preserving existing worksheets and formatting.
        </p>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          {isFileSystemAccessSupported() && (
            <>
              <button className="btn btn-primary btn-sm" onClick={handleAuthorizeBrowserFile} disabled={busy}>
                <FolderOpen size={14} /> {browserHandle ? 'Switch Authorized Workbook' : 'Select & Authorize Local Excel'}
              </button>
              {browserHandle && (
                <>
                  <button className="btn btn-secondary btn-sm" onClick={handleSyncToBrowserHandle} disabled={busy}>
                    <CheckCircle2 size={14} /> Write Extracted Data to "{browserHandle.name}"
                  </button>
                  <button className="btn btn-secondary btn-sm" onClick={handleSyncFromBrowserHandle} disabled={busy}>
                    <RefreshCw size={14} /> Pull Edits from "{browserHandle.name}"
                  </button>
                  <button
                    className="btn btn-secondary btn-sm"
                    onClick={async () => {
                      await clearSavedWorkbookHandle();
                      setBrowserHandle(null);
                      setBanner({ type: 'info', text: 'Cleared remembered browser file handle.' });
                    }}
                    disabled={busy}
                  >
                    Forget File
                  </button>
                </>
              )}
            </>
          )}
          {activeWb && (
            <button
              className="btn btn-secondary btn-sm"
              onClick={() => downloadActiveCsv(activeWb.file_path, activeWb.default_worksheet, `${activeWb.workbook_name}.csv`).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
            >
              <Download size={14} /> Download Sheet (.csv)
            </button>
          )}
        </div>
      </div>

      {/* How Excel Automation Works */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12, flexWrap: 'wrap', marginBottom: 10 }}>
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
            <BookOpen size={17} color="var(--primary)" /> How Excel Automation Works
          </div>
          <span className={`badge ${env?.excel_installed ? 'badge-success' : 'badge-neutral'}`}>
            {env?.excel_installed ? 'Microsoft Excel Desktop Ready (Live COM)' : 'Workbook File & Download Mode'}
          </span>
        </div>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(230px, 1fr))', gap: 12 }}>
          <div style={{ padding: '10px 12px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)', fontSize: '0.8rem' }}>
            <div style={{ fontWeight: 700, marginBottom: 4 }}>1. Connect or Auto-Connect</div>
            <div style={{ color: 'var(--text-secondary)' }}>
              Open any workbook in Microsoft Excel (auto-detected) or click <strong>Connect Excel</strong> above to attach <code>ExcelFlow_Auto_Output.xlsx</code> or select your own file.
            </div>
          </div>
          <div style={{ padding: '10px 12px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)', fontSize: '0.8rem' }}>
            <div style={{ fontWeight: 700, marginBottom: 4 }}>2. Upload PDFs or Images</div>
            <div style={{ color: 'var(--text-secondary)' }}>
              Upload PDFs (digital, scanned, or password-protected) or images on <strong>Upload &amp; Extract</strong>. Columns map automatically and rows are written and verified in Excel.
            </div>
          </div>
          <div style={{ padding: '10px 12px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)', fontSize: '0.8rem' }}>
            <div style={{ fontWeight: 700, marginBottom: 4 }}>3. Sync &amp; Download Anytime</div>
            <div style={{ color: 'var(--text-secondary)' }}>
              Click <strong>Download Excel</strong> to export your formatted <code>.xlsx</code> workbook anytime, or use <strong>Pull Changes from Excel</strong> below for two-way sync.
            </div>
          </div>
        </div>
      </div>

      {/* Bidirectional Excel <-> App Sync & Conflict Resolution */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12, flexWrap: 'wrap', marginBottom: 10 }}>
          <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
            <ArrowRightLeft size={17} color="var(--primary)" /> Bidirectional Sync & Edit Conflict Resolution
          </div>
          <button className="btn btn-secondary btn-sm" onClick={handleSyncFromWorkbook} disabled={busy}>
            <RefreshCw size={14} /> Pull Changes from Excel
          </button>
        </div>
        {conflicts.length === 0 ? (
          <div className="empty-state">
            App database and connected Excel sheet are in sync — no unresolved simultaneous edit conflicts.
          </div>
        ) : (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Worksheet / Row</th>
                  <th>Column</th>
                  <th>App Value</th>
                  <th>Excel Cell Value</th>
                  <th>Resolve</th>
                </tr>
              </thead>
              <tbody>
                {conflicts.map((c) => (
                  <tr key={c.id}>
                    <td>
                      <div style={{ fontWeight: 600 }}>{c.worksheet_name}</div>
                      <div style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>Row {c.row_number} · Key: {c.primary_key || '—'}</div>
                    </td>
                    <td><code>{c.column_name}</code></td>
                    <td style={{ fontSize: '0.82rem' }}>{c.app_value || '—'}</td>
                    <td style={{ fontSize: '0.82rem', fontWeight: 600 }}>{c.excel_value || '—'}</td>
                    <td style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                      <button className="btn btn-secondary btn-sm" onClick={() => handleResolveConflict(c.id, 'keep_excel')} disabled={busy}>
                        Keep Excel
                      </button>
                      <button className="btn btn-primary btn-sm" onClick={() => handleResolveConflict(c.id, 'keep_app')} disabled={busy}>
                        Keep App
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Recent Verification Audits */}
      <div className="card">
        <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <ShieldCheck size={17} color="var(--primary)" /> Real-Time Excel Write & Cell Verification Log
        </div>
        {audits.length === 0 ? (
          <div className="empty-state">No Excel synchronization audits recorded yet.</div>
        ) : (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Time</th>
                  <th>Workbook / Worksheet</th>
                  <th>Engine</th>
                  <th>Inserted</th>
                  <th>Updated</th>
                  <th>Skipped</th>
                  <th>Verified</th>
                  <th>Details</th>
                </tr>
              </thead>
              <tbody>
                {audits.map((a) => (
                  <tr key={a.id}>
                    <td style={{ whiteSpace: 'nowrap', fontSize: '0.78rem', color: 'var(--text-muted)' }}>
                      {new Date(a.created_at).toLocaleString()}
                    </td>
                    <td>
                      <div style={{ fontWeight: 600 }}>{a.workbook_name}</div>
                      <div style={{ fontSize: '0.78rem', color: 'var(--text-secondary)' }}>{a.worksheet_name}</div>
                    </td>
                    <td><span className="badge badge-neutral">{a.engine_used}</span></td>
                    <td>{a.rows_inserted}</td>
                    <td>{a.rows_updated}</td>
                    <td>{a.duplicates_skipped}</td>
                    <td>
                      {a.verified ? (
                        <span className="badge badge-success"><CheckCircle2 size={11} /> SAVED</span>
                      ) : (
                        <span className="badge badge-danger"><AlertCircle size={11} /> {a.status}</span>
                      )}
                    </td>
                    <td style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', maxWidth: 320 }}>
                      {a.error_message || a.verification_details || '—'}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Frosted-Glass Workbook & Folder Browser Modal */}
      {fsModalOpen && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            zIndex: 90,
            background: 'rgba(15, 23, 42, 0.48)',
            backdropFilter: 'blur(8px)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: 16,
          }}
          onClick={() => setFsModalOpen(false)}
        >
          <div
            className="card"
            style={{
              width: '100%',
              maxWidth: 720,
              maxHeight: '84vh',
              display: 'flex',
              flexDirection: 'column',
              gap: 12,
              overflow: 'hidden',
              boxShadow: '0 24px 60px rgba(0,0,0,0.28)',
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 10 }}>
              <div style={{ fontWeight: 700, fontSize: '1.02rem', display: 'flex', alignItems: 'center', gap: 8 }}>
                <FileSpreadsheet size={18} color="var(--primary)" />
                {fsPurpose === 'new_book_folder' ? 'Select Folder for New Excel Workbook' : 'Select Microsoft Excel Workbook (.xlsx / .xlsm)'}
              </div>
              <div style={{ display: 'flex', gap: 8 }}>
                {fsPurpose !== 'new_book_folder' && (
                  <button className="btn btn-secondary btn-sm" onClick={handleBrowseDialog} disabled={busy}>
                    OS File Explorer
                  </button>
                )}
                <button className="btn btn-secondary btn-sm" onClick={() => setFsModalOpen(false)}>
                  <X size={14} />
                </button>
              </div>
            </div>

            {fsData?.quick_places && (
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                {fsData.quick_places.map((qp) => (
                  <button
                    key={qp.path}
                    className={`btn btn-sm ${fsData.current_dir === qp.path ? 'btn-primary' : 'btn-secondary'}`}
                    onClick={() => openWorkbookBrowser(fsPurpose, qp.path)}
                    disabled={fsLoading}
                  >
                    {qp.label}
                  </button>
                ))}
              </div>
            )}

            <div style={{ display: 'flex', gap: 8, alignItems: 'center', background: 'var(--bg-subtle)', padding: '8px 10px', borderRadius: 8, border: '1px solid var(--glass-border)' }}>
              {fsData?.parent_dir && (
                <button className="btn btn-secondary btn-sm" onClick={() => openWorkbookBrowser(fsPurpose, fsData.parent_dir)} disabled={fsLoading}>
                  <ArrowUp size={13} /> Up
                </button>
              )}
              <div style={{ fontFamily: 'monospace', fontSize: '0.78rem', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', flex: 1 }}>
                {fsData?.current_dir || 'Loading...'}
              </div>
              {fsPurpose === 'new_book_folder' && fsData?.current_dir && (
                <button
                  className="btn btn-primary btn-sm"
                  onClick={() => {
                    const existingName = newBookPath.trim().split(/[\\/]/).pop() || 'ExcelFlow_Workbook.xlsx';
                    const fname = existingName.includes('.') ? existingName : `${existingName}.xlsx`;
                    const sep = fsData.current_dir.includes('\\') ? '\\' : '/';
                    setNewBookPath(`${fsData.current_dir.replace(/[\\/]+$/, '')}${sep}${fname}`);
                    setFsModalOpen(false);
                  }}
                >
                  Use This Folder
                </button>
              )}
            </div>

            <div style={{ overflowY: 'auto', flex: 1, display: 'flex', flexDirection: 'column', gap: 8, paddingRight: 4 }}>
              {fsLoading ? (
                <div className="empty-state">Scanning folder...</div>
              ) : (
                <>
                  {fsData?.directories?.length > 0 && (
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(190px, 1fr))', gap: 8 }}>
                      {fsData.directories.map((d) => (
                        <button
                          key={d.path}
                          className="btn btn-secondary btn-sm"
                          style={{ justifyContent: 'flex-start', textAlign: 'left', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}
                          onClick={() => openWorkbookBrowser(fsPurpose, d.path)}
                        >
                          <Folder size={14} color="var(--primary)" /> {d.name}
                        </button>
                      ))}
                    </div>
                  )}

                  {fsPurpose !== 'new_book_folder' && (
                    fsData?.workbooks?.length > 0 ? (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginTop: 4 }}>
                        {fsData.workbooks.map((wb) => (
                          <div
                            key={wb.file_path}
                            style={{
                              display: 'flex',
                              justifyContent: 'space-between',
                              alignItems: 'center',
                              gap: 10,
                              padding: '9px 12px',
                              borderRadius: 8,
                              border: '1px solid var(--glass-border)',
                              background: 'var(--bg-subtle)',
                            }}
                          >
                            <div style={{ minWidth: 0 }}>
                              <div style={{ fontWeight: 600, fontSize: '0.88rem', display: 'flex', alignItems: 'center', gap: 6 }}>
                                <FileSpreadsheet size={14} color="var(--primary)" /> {wb.name}
                              </div>
                              <div style={{ fontSize: '0.74rem', color: 'var(--text-muted)' }}>
                                {wb.size_kb} KB · Modified {new Date(wb.modified_at).toLocaleString()}
                              </div>
                            </div>
                            <button
                              className="btn btn-primary btn-sm"
                              disabled={busy}
                              onClick={async () => {
                                setFsModalOpen(false);
                                if (fsPurpose === 'new_sheet_book') {
                                  setTargetSheetBookPath(wb.file_path);
                                } else {
                                  await handleConnect(null, wb.file_path, null);
                                }
                              }}
                            >
                              {fsPurpose === 'new_sheet_book' ? 'Select' : 'Connect'}
                            </button>
                          </div>
                        ))}
                      </div>
                    ) : (
                      <div className="empty-state" style={{ padding: '18px 12px' }}>
                        No .xlsx or .xlsm workbooks found in this folder.
                      </div>
                    )
                  )}
                </>
              )}
            </div>

            {fsPurpose !== 'new_book_folder' && fsData?.current_dir && (
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, borderTop: '1px solid var(--border)', paddingTop: 10, flexWrap: 'wrap' }}>
                <span style={{ fontSize: '0.78rem', color: 'var(--text-secondary)' }}>
                  Need a fresh workbook right here?
                </span>
                <button className="btn btn-primary btn-sm" disabled={busy} onClick={() => handleQuickCreateDefault(fsData.current_dir)}>
                  <Plus size={14} /> Create ExcelFlow_Workbook.xlsx Here
                </button>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
