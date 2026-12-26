import React, { useState, useEffect, useCallback } from 'react';
import {
  Cloud, FileSpreadsheet, RefreshCw, Play, CheckCircle2, AlertCircle,
  Plus, ExternalLink, Unplug, RotateCcw, Copy, ShieldCheck, Table2, Activity
} from 'lucide-react';
import {
  getExcelOnlineStatus, getExcelOnlineDiagnostics, previewExcelOnlineWorkbook,
  getExcelOnlineAuthUrl, startExcelOnlineDeviceCode, pollExcelOnlineDeviceCode,
  exchangeExcelOnlineCallbackCode, disconnectExcelOnline,
  listOnlineWorkbooks, createOnlineWorkbook, selectOnlineWorkbook,
  listOnlineWorksheets, discoverOnlineWorksheetHeaders, createOnlineWorksheet,
  getUnifiedSyncStatus, triggerUnifiedSync, retryUnifiedSync, listDocuments,
  updateUserSettings, formatApiError
} from '../services/api';

function StatusBadge({ status }) {
  const s = String(status || 'PENDING').toUpperCase();
  let cls = 'badge-neutral';
  if (s === 'SYNCED' || s === 'CONNECTED' || s === 'CONFIGURED' || s === 'READY' || s === 'PASS' || s === 'VERIFIED') cls = 'badge-success';
  else if (s === 'FAILED' || s === 'FAIL' || s === 'AUTH_ERROR') cls = 'badge-danger';
  else if (
    s === 'RETRYING' || s === 'REVIEW_REQUIRED' || s === 'SYNCING' ||
    s === 'NOT_CONFIGURED' || s === 'WORKBOOK_NOT_SELECTED' || s === 'ACCOUNT_NOT_CONNECTED' || s === 'WARN'
  ) {
    cls = 'badge-warning';
  }
  return <span className={`badge ${cls}`}>{s.replace(/_/g, ' ')}</span>;
}

export default function ExcelOnlineSyncCard({ settings, onSettingsUpdated, onGlobalBanner, onOnlineStatusChange }) {
  const [onlineStatus, setOnlineStatus] = useState(null);
  const [diagnostics, setDiagnostics] = useState(null);
  const [livePreview, setLivePreview] = useState(null);
  const [workbooks, setWorkbooks] = useState([]);
  const [worksheets, setWorksheets] = useState([]);
  const [discoveredHeaders, setDiscoveredHeaders] = useState(null);
  const [syncStatuses, setSyncStatuses] = useState([]);
  const [documents, setDocuments] = useState([]);
  const [selectedDocId, setSelectedDocId] = useState('');
  const [newWbName, setNewWbName] = useState('ExcelFlow_Online_Output.xlsx');
  const [newSheetName, setNewSheetName] = useState('Extracted_Data');
  const [copiedUri, setCopiedUri] = useState(false);
  const [deviceFlow, setDeviceFlow] = useState(null);
  const [oauthPopupActive, setOauthPopupActive] = useState(false);
  const [showManualCallbackBox, setShowManualCallbackBox] = useState(false);
  const [manualCallbackInput, setManualCallbackInput] = useState('');
  const [busy, setBusy] = useState(false);
  const [probing, setProbing] = useState(false);
  const loadSeqRef = React.useRef(0);

  const loadOnlineAndSync = useCallback(async (probeLive = false) => {
    const seq = ++loadSeqRef.current;
    try {
      const [stRes, syncRes, docs] = await Promise.all([
        getExcelOnlineStatus().then((data) => ({ ok: true, data })).catch(() => ({ ok: false, data: null })),
        getUnifiedSyncStatus().catch(() => null),
        listDocuments().catch(() => null),
      ]);
      if (seq !== loadSeqRef.current) return;

      if (syncRes?.statuses) setSyncStatuses(syncRes.statuses);
      if (Array.isArray(docs)) {
        setDocuments(docs);
        setSelectedDocId((prev) => prev || (docs.length > 0 ? String(docs[0].id) : ''));
      }

      // Preserve prior connected state on transient network / Render cold-start blips instead of flashing Disconnected
      if (!stRes.ok || !stRes.data) {
        return;
      }
      const st = stRes.data;
      setOnlineStatus(st);
      if (typeof onOnlineStatusChange === 'function') onOnlineStatusChange(st);
      window.dispatchEvent(new CustomEvent('excelflow:online-status-changed', { detail: st }));

      const diag = await getExcelOnlineDiagnostics(Boolean(probeLive && st?.connected)).catch(() => null);
      if (seq !== loadSeqRef.current) return;
      if (diag) setDiagnostics(diag);

      if (st?.connected) {
        const wbs = await listOnlineWorkbooks().catch(() => null);
        if (seq !== loadSeqRef.current) return;
        if (wbs?.workbooks) setWorkbooks(wbs.workbooks);

        if (st.connection?.selected_item_id) {
          const wss = await listOnlineWorksheets(st.connection.selected_item_id).catch(() => null);
          if (seq !== loadSeqRef.current) return;
          if (wss?.worksheets) setWorksheets(wss.worksheets);

          const sheetName = st.connection.selected_worksheet_name || wss?.worksheets?.[0]?.name;
          if (sheetName) {
            const [hdrs, prev] = await Promise.all([
              discoverOnlineWorksheetHeaders(sheetName, st.connection.selected_item_id).catch(() => null),
              previewExcelOnlineWorkbook(sheetName, 25).catch(() => null),
            ]);
            if (seq !== loadSeqRef.current) return;
            if (hdrs) setDiscoveredHeaders(hdrs);
            if (prev) setLivePreview(prev);
          } else {
            setLivePreview(null);
          }
        } else {
          setWorksheets([]);
          setDiscoveredHeaders(null);
          setLivePreview(null);
        }
      } else {
        setWorkbooks([]);
        setWorksheets([]);
        setDiscoveredHeaders(null);
        setLivePreview(null);
      }
    } catch (err) {
      if (onGlobalBanner) onGlobalBanner({ type: 'danger', text: formatApiError(err) });
    }
  }, [onGlobalBanner]);

  useEffect(() => {
    loadOnlineAndSync(false);
    const params = new URLSearchParams(window.location.search);
    if (params.get('online_connected') === '1' && onGlobalBanner) {
      onGlobalBanner({ type: 'success', text: 'Microsoft Excel Online account connected securely.' });
    } else if (params.get('online_error') && onGlobalBanner) {
      onGlobalBanner({ type: 'danger', text: `Microsoft OAuth error: ${params.get('online_error')}` });
    }

    const processOAuthPayload = (payloadData) => {
      if (!payloadData || typeof payloadData !== 'object') return;
      if (payloadData.type === 'OAUTH_AUTH_SUCCESS') {
        setDeviceFlow(null);
        setOauthPopupActive(false);
        setShowManualCallbackBox(false);
        setManualCallbackInput('');
        onGlobalBanner?.({ type: 'success', text: 'Microsoft Excel Online account connected securely via OAuth 2.0 + PKCE.' });
        loadOnlineAndSync(true);
      } else if (payloadData.type === 'OAUTH_AUTH_ERROR') {
        setOauthPopupActive(false);
        const errText = payloadData.message || payloadData.error || 'Authorization declined.';
        const rem = payloadData.remediation ? ` — Remediation: ${payloadData.remediation}` : '';
        onGlobalBanner?.({ type: 'danger', text: `Microsoft OAuth failed: ${errText}${rem}` });
        loadOnlineAndSync(false);
      }
    };

    const handleOAuthMessage = (event) => {
      if (!event?.data || typeof event.data !== 'object') return;
      const configuredApiOrigin = (() => {
        const raw = import.meta.env.VITE_API_BASE_URL || import.meta.env.VITE_API_URL || '';
        if (!raw) return '';
        try { return new URL(raw).origin; } catch { return ''; }
      })();
      const allowedOrigins = new Set([window.location.origin, configuredApiOrigin].filter(Boolean));
      if (event.origin && !allowedOrigins.has(event.origin)) {
        return;
      }
      processOAuthPayload(event.data);
    };

    const handleStorageEvent = (event) => {
      if (event.key === 'excelflow_microsoft_oauth_event' && event.newValue) {
        try {
          processOAuthPayload(JSON.parse(event.newValue));
        } catch {}
      }
    };

    let bc = null;
    try {
      if (typeof BroadcastChannel !== 'undefined') {
        bc = new BroadcastChannel('excelflow_microsoft_oauth');
        bc.onmessage = (ev) => processOAuthPayload(ev?.data);
      }
    } catch {}

    window.addEventListener('message', handleOAuthMessage);
    window.addEventListener('storage', handleStorageEvent);
    return () => {
      window.removeEventListener('message', handleOAuthMessage);
      window.removeEventListener('storage', handleStorageEvent);
      try {
        if (bc) bc.close();
      } catch {}
    };
  }, [loadOnlineAndSync, onGlobalBanner]);

  useEffect(() => {
    if (!oauthPopupActive || onlineStatus?.connected) return undefined;
    let active = true;
    const pollTimer = setInterval(async () => {
      if (!active) return;
      try {
        const st = await getExcelOnlineStatus();
        if (active && st?.connected) {
          setOauthPopupActive(false);
          setDeviceFlow(null);
          setShowManualCallbackBox(false);
          onGlobalBanner?.({
            type: 'success',
            text: `Connected Microsoft Excel Online as ${st.connection?.microsoft_user_email || st.connection?.microsoft_user_name || 'Microsoft Account'}.`,
          });
          await loadOnlineAndSync(true);
        }
      } catch {}
    }, 2500);
    return () => {
      active = false;
      clearInterval(pollTimer);
    };
  }, [oauthPopupActive, onlineStatus?.connected, loadOnlineAndSync, onGlobalBanner]);

  useEffect(() => {
    if (!deviceFlow?.device_code) return undefined;
    let active = true;
    let inFlight = false;
    const intervalMs = Math.max(4000, Number(deviceFlow.interval || 5) * 1000);
    const timer = setInterval(async () => {
      if (!active || inFlight) return;
      inFlight = true;
      try {
        const res = await pollExcelOnlineDeviceCode(
          deviceFlow.device_code,
          deviceFlow.tenant_used || null,
          deviceFlow.org_device_code || null
        );
        if (!active) return;
        if (res?.status === 'completed') {
          setDeviceFlow(null);
          const acct = res.connection?.microsoft_user_email || res.connection?.microsoft_user_name || 'Microsoft Account';
          const wb = res.connection?.selected_workbook_name ? ` (Workbook: ${res.connection.selected_workbook_name})` : '';
          onGlobalBanner?.({
            type: 'success',
            text: `Connected Microsoft Excel Online as ${acct}${wb}. Real-time Microsoft Graph synchronization is active.`,
          });
          await loadOnlineAndSync(true);
        } else if (res?.status === 'reissued' && res?.device_flow?.user_code) {
          setDeviceFlow(res.device_flow);
        }
      } catch (err) {
        if (!active) return;
        const st = await getExcelOnlineStatus().catch(() => null);
        if (!active) return;
        if (st?.connected) {
          setDeviceFlow(null);
          const acct = st.connection?.microsoft_user_email || st.connection?.microsoft_user_name || 'Microsoft Account';
          onGlobalBanner?.({
            type: 'success',
            text: `Connected Microsoft Excel Online as ${acct}. Real-time Microsoft Graph synchronization is active.`,
          });
          await loadOnlineAndSync(true);
          return;
        }
        const msg = formatApiError(err);
        if (/already been used|AADSTS70000/i.test(msg)) {
          try {
            const fresh = await startExcelOnlineDeviceCode(deviceFlow.tenant_used || 'consumers');
            if (active && fresh?.user_code) {
              setDeviceFlow(fresh);
              return;
            }
          } catch {}
        }
        setDeviceFlow(null);
        onGlobalBanner?.({ type: 'danger', text: msg });
      } finally {
        inFlight = false;
      }
    }, intervalMs);
    return () => {
      active = false;
      clearInterval(timer);
    };
  }, [deviceFlow, loadOnlineAndSync, onGlobalBanner]);

  const handleCopyRedirectUri = async (customUri = null) => {
    const uri = (typeof customUri === 'string' && customUri) || diagnostics?.redirect_uri || onlineStatus?.redirect_uri;
    if (!uri) return;
    try {
      await navigator.clipboard.writeText(uri);
      setCopiedUri(uri);
      setTimeout(() => setCopiedUri(false), 2000);
    } catch {
      onGlobalBanner?.({ type: 'info', text: `Copied: ${uri}` });
    }
  };

  const handleProbeGraph = async () => {
    try {
      setProbing(true);
      await loadOnlineAndSync(true);
    } finally {
      setProbing(false);
    }
  };

  const handleStartDeviceCodeFlow = async (tenantPreference = null) => {
    try {
      setBusy(true);
      const dc = await startExcelOnlineDeviceCode(tenantPreference);
      setDeviceFlow(dc);
      if (dc?.user_code) {
        try {
          await navigator.clipboard.writeText(dc.user_code);
          setCopiedUri(dc.user_code);
        } catch {}
      }
    } catch (err) {
      onGlobalBanner?.({ type: 'warning', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleConnectOAuth = async () => {
    try {
      setBusy(true);
      if (onlineStatus?.auth_flow === 'authorization_code_pkce' && !onlineStatus?.using_public_client) {
        const res = await getExcelOnlineAuthUrl();
        if (res?.authorize_url) {
          setOauthPopupActive(true);
          setShowManualCallbackBox(true);
          const popup = window.open(res.authorize_url, 'ms_excel_oauth', 'width=620,height=740');
          if (!popup) {
            onGlobalBanner?.({ type: 'warning', text: 'Allow popups for this site to complete Microsoft OAuth sign-in.' });
          }
          return;
        }
      }
      await handleStartDeviceCodeFlow();
    } catch (err) {
      onGlobalBanner?.({ type: 'warning', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleExchangeManualCallback = async (e) => {
    e.preventDefault();
    if (!manualCallbackInput.trim()) return;
    try {
      setBusy(true);
      const res = await exchangeExcelOnlineCallbackCode({ callback_url: manualCallbackInput.trim() });
      if (res?.connected) {
        setOauthPopupActive(false);
        setDeviceFlow(null);
        setShowManualCallbackBox(false);
        setManualCallbackInput('');
        const acct = res.connection?.microsoft_user_email || res.connection?.microsoft_user_name || 'Microsoft Account';
        onGlobalBanner?.({
          type: 'success',
          text: `Connected Microsoft Excel Online as ${acct}. Token exchange completed.`,
        });
        await loadOnlineAndSync(true);
      }
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleDisconnectOAuth = async () => {
    try {
      setBusy(true);
      await disconnectExcelOnline();
      onGlobalBanner?.({ type: 'info', text: 'Disconnected Microsoft Excel Online account and wiped encrypted OAuth tokens.' });
      await loadOnlineAndSync(false);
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
      onGlobalBanner?.({ type: 'success', text: `Created real OneDrive workbook "${res.workbook?.name}" and enabled auto-sync.` });
      await loadOnlineAndSync(true);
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
        web_url: wb.web_url || '',
        worksheet_name: onlineStatus?.connection?.selected_worksheet_name || 'Extracted_Data',
      });
      onGlobalBanner?.({ type: 'success', text: `Selected OneDrive workbook "${wb.name}" for automatic Microsoft Graph sync.` });
      await loadOnlineAndSync(true);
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
        web_url: conn.selected_workbook_url || '',
        worksheet_name: sheetName,
      });
      await loadOnlineAndSync(false);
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
      onGlobalBanner?.({ type: 'success', text: `Created worksheet "${newSheetName.trim()}" inside Microsoft Excel Online.` });
      await loadOnlineAndSync(false);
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
        .map(([k, v]) => {
          const verifiedLabel = v.verified ? 'verified' : 'unverified';
          return `${k.toUpperCase()}: ${v.status} (${v.rows_synced ?? 0} ins, ${v.rows_updated ?? 0} upd, ${v.duplicates_skipped ?? 0} skip, ${verifiedLabel})${v.error ? ` — ${v.error}` : ''}`;
        })
        .join(' | ');
      const anyFailed = Object.values(res?.destinations || {}).some((v) => v.status === 'FAILED');
      onGlobalBanner?.({ type: anyFailed ? 'warning' : 'success', text: `Sync finished — ${summary}` });
      await loadOnlineAndSync(false);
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
      await loadOnlineAndSync(false);
    } catch (err) {
      onGlobalBanner?.({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const conn = onlineStatus?.connection;
  const redirectUri = diagnostics?.redirect_uri || onlineStatus?.redirect_uri || '';

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 18, marginBottom: 18 }}>
      {/* Microsoft Excel Online (Microsoft Graph OAuth 2.0 + PKCE) */}
      <div className="card" style={{ background: 'rgba(255, 255, 255, 0.85)', backdropFilter: 'blur(12px)' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10, marginBottom: 12 }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <Cloud size={19} color="var(--primary)" />
            <div>
              <div className="card-title" style={{ marginBottom: 2 }}>Microsoft Excel Online (Microsoft Graph API v1.0)</div>
              <div style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
                Real OneDrive / SharePoint OAuth 2.0 + PKCE S256 integration, persistent workbook sessions, formula preservation & cell-by-cell read-back verification.
              </div>
            </div>
          </div>
          <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
            <StatusBadge status={diagnostics?.overall_status || (onlineStatus?.connected ? 'CONNECTED' : (onlineStatus?.status || 'CONFIGURED'))} />
            <a
              href={onlineStatus?.connection?.selected_workbook_url || 'https://excel.cloud.microsoft/'}
              target="_blank"
              rel="noopener noreferrer"
              className="btn btn-secondary btn-sm"
              style={{ textDecoration: 'none' }}
              title={
                onlineStatus?.connection?.selected_workbook_url
                  ? 'Open the selected OneDrive workbook directly in Microsoft Excel Online'
                  : 'Open Microsoft Excel Online in your browser'
              }
            >
              <ExternalLink size={13} /> Open Excel Online
            </a>
            {onlineStatus?.connected ? (
              <>
                <button className="btn btn-secondary btn-sm" onClick={handleProbeGraph} disabled={busy || probing}>
                  <Activity size={13} /> {probing ? 'Probing...' : 'Test Live Graph API'}
                </button>
                <button className="btn btn-secondary btn-sm" onClick={handleDisconnectOAuth} disabled={busy}>
                  <Unplug size={13} /> Disconnect Account
                </button>
              </>
            ) : (
              <button
                className="btn btn-primary btn-sm"
                onClick={handleConnectOAuth}
                disabled={busy}
                title="Sign in with your Microsoft account to authorize OneDrive/SharePoint Excel"
              >
                <ExternalLink size={13} /> Connect Microsoft Account
              </button>
            )}
            <button className="btn btn-secondary btn-sm" onClick={() => loadOnlineAndSync(false)} disabled={busy} aria-label="Refresh Microsoft Excel Online status">
              <RefreshCw size={13} />
            </button>
          </div>
        </div>

        {/* Active Microsoft OAuth 2.0 Device Code Verification Prompt */}
        {deviceFlow && !onlineStatus?.connected && (
          <div
            style={{
              padding: '14px 16px',
              borderRadius: 10,
              background: '#EFF6FF',
              border: '1px solid #BFDBFE',
              marginBottom: 12,
              display: 'flex',
              flexDirection: 'column',
              gap: 10,
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
              <div style={{ fontWeight: 700, fontSize: '0.88rem', color: '#1E3A8A' }}>
                Authorize Your Microsoft Account ({deviceFlow.tenant_used === 'organizations' ? 'Work or School M365' : 'Personal Microsoft Account — @gmail.com, @outlook.com, @hotmail.com'})
              </div>
              <div style={{ display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
                <button
                  type="button"
                  className={`btn btn-sm ${deviceFlow.tenant_used !== 'organizations' ? 'btn-primary' : 'btn-secondary'}`}
                  onClick={() => handleStartDeviceCodeFlow('consumers')}
                  disabled={busy}
                >
                  Personal / @gmail.com Microsoft Account
                </button>
                <button
                  type="button"
                  className={`btn btn-sm ${deviceFlow.tenant_used === 'organizations' ? 'btn-primary' : 'btn-secondary'}`}
                  onClick={() => handleStartDeviceCodeFlow('organizations')}
                  disabled={busy}
                >
                  Work or School M365
                </button>
                <span className="badge badge-warning">Waiting for Microsoft sign-in...</span>
              </div>
            </div>
            <div style={{ fontSize: '0.82rem', color: '#1E40AF', lineHeight: 1.5 }}>
              1. Copy your one-time Microsoft verification code below.<br />
              2. Open <strong>{deviceFlow.verification_uri || 'https://www.microsoft.com/link'}</strong>, sign in with your Microsoft account (including <code>@gmail.com</code>, <code>@outlook.com</code>, or <code>@hotmail.com</code> Microsoft accounts), enter the code, and approve <code>User.Read</code> + <code>Files.ReadWrite</code>.<br />
              3. Keep this page open — your OneDrive workbook will connect automatically within 5 seconds of approval.
            </div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
              <code
                style={{
                  fontSize: '1.15rem',
                  fontWeight: 800,
                  letterSpacing: '0.12em',
                  padding: '6px 14px',
                  borderRadius: 8,
                  background: '#FFFFFF',
                  border: '1px solid #93C5FD',
                  color: '#0F172A',
                }}
              >
                {deviceFlow.user_code}
              </code>
              <button
                type="button"
                className="btn btn-secondary btn-sm"
                onClick={() => handleCopyRedirectUri(deviceFlow.user_code)}
              >
                <Copy size={13} /> {copiedUri === deviceFlow.user_code ? 'Code Copied' : 'Copy Code'}
              </button>
              <a
                href={deviceFlow.verification_uri || 'https://www.microsoft.com/link'}
                target="_blank"
                rel="noopener noreferrer"
                className="btn btn-primary btn-sm"
                style={{ textDecoration: 'none' }}
              >
                <ExternalLink size={13} /> Open {(deviceFlow.verification_uri || 'https://www.microsoft.com/link').replace(/^https?:\/\//i, '')}
              </a>
              <button
                type="button"
                className="btn btn-secondary btn-sm"
                onClick={() => setDeviceFlow(null)}
              >
                Cancel
              </button>
            </div>
          </div>
        )}

        {/* Localhost Redirect / Manual Callback URL Exchange Recovery */}
        {!onlineStatus?.connected && (showManualCallbackBox || oauthPopupActive) && (
          <form
            onSubmit={handleExchangeManualCallback}
            style={{
              padding: '12px 14px',
              borderRadius: 10,
              background: '#FFFBEB',
              border: '1px solid #FDE68A',
              marginBottom: 12,
              display: 'flex',
              flexDirection: 'column',
              gap: 8,
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
              <strong style={{ fontSize: '0.82rem', color: '#92400E' }}>
                Did your Microsoft popup redirect to localhost? Complete token exchange here:
              </strong>
              <button
                type="button"
                className="btn btn-secondary btn-sm"
                onClick={handleStartDeviceCodeFlow}
                disabled={busy}
              >
                Use Zero-Redirect Device Code Instead
              </button>
            </div>
            <div style={{ fontSize: '0.77rem', color: '#78350F' }}>
              If your Azure App Registration redirected your browser to <code>http://localhost.../api/excel/online/callback?code=...</code>, copy that full URL from the popup address bar and paste it below to exchange the authorization code immediately:
            </div>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <input
                className="input"
                style={{ flex: 1, minWidth: 240 }}
                value={manualCallbackInput}
                onChange={(e) => setManualCallbackInput(e.target.value)}
                placeholder="Paste http://localhost.../api/excel/online/callback?code=...&state=..."
              />
              <button type="submit" className="btn btn-primary btn-sm" disabled={busy || !manualCallbackInput.trim()}>
                Complete Token Exchange
              </button>
            </div>
          </form>
        )}

        {/* Diagnostics & Entra ID Readiness Checklist */}
        {diagnostics && (
          <div style={{ padding: '12px 14px', borderRadius: 10, background: 'var(--bg-subtle)', border: '1px solid var(--border)', marginBottom: 12 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 600, fontSize: '0.83rem' }}>
                <ShieldCheck size={15} color="var(--primary)" />
                Microsoft Graph Readiness Diagnostics
              </div>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                {!onlineStatus?.connected && !showManualCallbackBox && (
                  <button
                    type="button"
                    className="btn btn-secondary btn-sm"
                    onClick={() => setShowManualCallbackBox(true)}
                  >
                    Paste Callback URL / Code
                  </button>
                )}
                {redirectUri && (
                  <button type="button" className="btn btn-secondary btn-sm" onClick={() => handleCopyRedirectUri(redirectUri)}>
                    <Copy size={12} /> {copiedUri === redirectUri ? 'Copied Callback URL' : 'Copy Entra ID Callback URL'}
                  </button>
                )}
              </div>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: 8 }}>
              {(diagnostics.checks || []).map((chk) => (
                <div
                  key={chk.id}
                  style={{
                    padding: '8px 10px',
                    borderRadius: 8,
                    background: '#fff',
                    border: '1px solid var(--border)',
                    fontSize: '0.78rem',
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6, marginBottom: 3 }}>
                    <strong style={{ color: 'var(--text-primary)' }}>{chk.label}</strong>
                    <StatusBadge status={chk.status} />
                  </div>
                  <div style={{ color: 'var(--text-secondary)', overflowWrap: 'anywhere', wordBreak: 'break-word' }}>{chk.detail}</div>
                </div>
              ))}
            </div>

            {diagnostics.oauth_trace_logs && diagnostics.oauth_trace_logs.length > 0 && (
              <div style={{ marginTop: 10, padding: '8px 10px', borderRadius: 8, background: '#FFFFFF', border: '1px solid var(--border)' }}>
                <div style={{ fontSize: '0.76rem', fontWeight: 700, color: 'var(--text-primary)', marginBottom: 6 }}>
                  OAuth 2.0 Callback &amp; Token Exchange Trace Log ({diagnostics.oauth_trace_logs.length})
                </div>
                <div style={{ maxHeight: 130, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 4, fontFamily: 'monospace', fontSize: '0.72rem' }}>
                  {diagnostics.oauth_trace_logs.slice(0, 8).map((entry, idx) => (
                    <div key={`${entry.timestamp}-${idx}`} style={{ color: entry.status === 'error' ? '#B91C1C' : entry.status === 'success' ? '#047857' : '#334155' }}>
                      [{entry.timestamp.slice(11, 19)}] [{entry.stage}] {entry.detail}
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {onlineStatus?.connected && conn && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10, fontSize: '0.82rem', padding: '10px 12px', background: 'var(--bg-subtle)', borderRadius: 8, border: '1px solid var(--border)', alignItems: 'center' }}>
              <span><strong>Account:</strong> {conn.microsoft_user_name || 'Microsoft User'} ({conn.microsoft_user_email || '—'})</span>
              <span><strong>Drive:</strong> {conn.drive_type || 'onedrive'}</span>
              <span><strong>Workbook:</strong> {conn.selected_workbook_name || 'None selected'}</span>
              <span><strong>Worksheet:</strong> {conn.selected_worksheet_name || 'Extracted_Data'}</span>
              <span><strong>Last Verified Sync:</strong> {conn.last_synced_at ? new Date(conn.last_synced_at).toLocaleString() : 'Never'}</span>
              <a
                href={conn.selected_workbook_url || 'https://excel.cloud.microsoft/'}
                target="_blank"
                rel="noopener noreferrer"
                className="btn btn-secondary btn-sm"
                style={{ marginLeft: 'auto', textDecoration: 'none' }}
              >
                <ExternalLink size={12} /> Open in Excel Online
              </a>
            </div>

            {discoveredHeaders && (
              <div style={{ fontSize: '0.78rem', padding: '8px 12px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--border)', display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 6 }}>
                <strong>Live Worksheet Headers ({discoveredHeaders.row_count} existing rows):</strong>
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
                <label className="field-label">Select Existing OneDrive / SharePoint Workbook ({workbooks.length})</label>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6, maxHeight: 180, overflowY: 'auto' }}>
                  {workbooks.map((wb) => (
                    <button
                      key={`${wb.drive_id || 'me'}:${wb.item_id}`}
                      type="button"
                      className={`btn btn-sm ${conn.selected_item_id === wb.item_id ? 'btn-primary' : 'btn-secondary'}`}
                      style={{ justifyContent: 'space-between' }}
                      onClick={() => handleSelectOnlineWb(wb)}
                      disabled={busy}
                    >
                      <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
                        <FileSpreadsheet size={13} /> {wb.name}
                      </span>
                      <span style={{ fontSize: '0.72rem', opacity: 0.85 }}>
                        {conn.selected_item_id === wb.item_id ? 'Active' : (wb.source === 'sharepoint_shared' ? 'Shared · Select' : 'Select')}
                      </span>
                    </button>
                  ))}
                  {workbooks.length === 0 && (
                    <span style={{ fontSize: '0.78rem', color: 'var(--text-muted)' }}>
                      No .xlsx workbooks found in OneDrive yet. Create one on the right.
                    </span>
                  )}
                </div>
              </div>

              <div>
                <form onSubmit={handleCreateOnlineWb} style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                  <label className="field-label" htmlFor="online-new-wb-name">Create New OneDrive Workbook / Worksheet</label>
                  <div style={{ display: 'flex', gap: 6 }}>
                    <input id="online-new-wb-name" name="online_new_wb_name" className="input" value={newWbName} onChange={(e) => setNewWbName(e.target.value)} placeholder="ExcelFlow_Online_Output.xlsx" />
                    <button type="submit" className="btn btn-secondary btn-sm" disabled={busy}>
                      <Plus size={13} /> New Book
                    </button>
                  </div>
                  {conn.selected_item_id && (
                    <div style={{ display: 'flex', gap: 6 }}>
                      <select id="online-target-worksheet" name="online_target_worksheet" aria-label="Target Online Worksheet" className="input" value={conn.selected_worksheet_name || ''} onChange={(e) => handleSelectWorksheet(e.target.value)}>
                        {worksheets.map((ws) => (
                          <option key={ws.id || ws.name} value={ws.name}>{ws.name}</option>
                        ))}
                      </select>
                      <input id="online-new-sheet-name" name="online_new_sheet_name" aria-label="New Online Worksheet Name" className="input" value={newSheetName} onChange={(e) => setNewSheetName(e.target.value)} placeholder="New Sheet" />
                      <button type="button" className="btn btn-secondary btn-sm" onClick={handleCreateOnlineSheet} disabled={busy}>
                        <Plus size={13} /> Sheet
                      </button>
                    </div>
                  )}
                </form>
              </div>
            </div>

            {/* Live Microsoft Graph Read-Back Preview */}
            {livePreview && livePreview.headers?.length > 0 && (
              <div style={{ border: '1px solid var(--border)', borderRadius: 10, padding: 12, background: '#fff' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 600, fontSize: '0.84rem' }}>
                    <Table2 size={15} color="var(--primary)" />
                    Live Microsoft Graph Read-Back ({livePreview.workbook_name} · {livePreview.active_sheet})
                  </div>
                  <span className="badge badge-success">
                    <CheckCircle2 size={11} /> {livePreview.total_rows} live row(s) in OneDrive
                  </span>
                </div>
                <div className="table-wrap" style={{ maxHeight: 220, overflow: 'auto' }}>
                  <table className="data-table">
                    <thead>
                      <tr>
                        <th style={{ width: 42 }}>#</th>
                        {livePreview.headers.map((h, i) => (
                          <th key={`${h}-${i}`}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {(livePreview.rows || []).slice(0, 10).map((r, rIdx) => (
                        <tr key={rIdx}>
                          <td style={{ color: 'var(--text-muted)', fontSize: '0.75rem' }}>{rIdx + 1}</td>
                          {livePreview.headers.map((_, cIdx) => (
                            <td key={cIdx}>{r[cIdx] ?? ''}</td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Unified Synchronization History & Controls */}
      <div className="card" style={{ background: 'rgba(255, 255, 255, 0.85)', backdropFilter: 'blur(12px)' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10, marginBottom: 12 }}>
          <div>
            <div className="card-title" style={{ marginBottom: 2 }}>Real-Time Synchronization & Read-Back Audit History</div>
            <div style={{ fontSize: '0.78rem', color: 'var(--text-secondary)' }}>
              Automatic real-time transfer to Microsoft Excel Online on every upload, plus optional local .xlsx backup.
            </div>
          </div>
          <div style={{ display: 'flex', gap: 14, flexWrap: 'wrap', fontSize: '0.82rem' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={settings?.auto_sync_online !== false}
                onChange={(e) => handleToggleAutoSync('auto_sync_online', e.target.checked)}
              />
              Auto-Sync Microsoft Excel Online
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={settings?.auto_sync_desktop !== false}
                onChange={(e) => handleToggleAutoSync('auto_sync_desktop', e.target.checked)}
              />
              Keep Local Backup (.xlsx)
            </label>
          </div>
        </div>

        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBottom: 14, alignItems: 'center' }}>
          <select
            className="input"
            style={{ maxWidth: 340 }}
            value={selectedDocId}
            onChange={(e) => setSelectedDocId(e.target.value)}
            aria-label="Select document to sync"
          >
            {documents.length === 0 && <option value="">No uploaded documents yet</option>}
            {documents.map((d) => (
              <option key={d.id} value={d.id}>#{d.id} — {d.filename}</option>
            ))}
          </select>
          <button
            className="btn btn-primary btn-sm"
            disabled={busy || !selectedDocId || !onlineStatus?.connected || !conn?.selected_item_id}
            onClick={() => handleTriggerSync(['online'])}
          >
            <Cloud size={13} /> Sync to Microsoft Excel Online
          </button>
          <button className="btn btn-secondary btn-sm" disabled={busy || !selectedDocId} onClick={() => handleTriggerSync(['desktop'])}>
            <Play size={13} /> Sync Local Backup (.xlsx)
          </button>
          <button
            className="btn btn-secondary btn-sm"
            disabled={busy || !selectedDocId || !onlineStatus?.connected || !conn?.selected_item_id}
            onClick={() => handleTriggerSync(['online', 'desktop'])}
          >
            Sync Both
          </button>
        </div>

        {syncStatuses.length === 0 ? (
          <div style={{ fontSize: '0.8rem', color: 'var(--text-muted)', padding: '8px 0' }}>
            No synchronization runs recorded yet. Connect Microsoft Excel Online and upload a document to see verified cell-by-cell sync history here.
          </div>
        ) : (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Document</th>
                  <th>Target</th>
                  <th>Workbook / Range</th>
                  <th>Status</th>
                  <th>Read-Back</th>
                  <th>Rows</th>
                  <th>Last Synced / Error</th>
                  <th style={{ textAlign: 'right' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {syncStatuses.slice(0, 15).map((st) => (
                  <tr key={st.id}>
                    <td><strong>Doc #{st.document_id}</strong></td>
                    <td style={{ textTransform: 'uppercase', fontSize: '0.73rem', fontWeight: 600 }}>
                      {st.destination === 'online' ? 'Excel Online (Graph)' : 'Local Backup'}
                    </td>
                    <td style={{ fontSize: '0.79rem' }}>
                      <div>{st.target_workbook || '—'} · {st.target_worksheet || '—'}</div>
                      {st.target_range && (
                        <div style={{ fontFamily: 'monospace', fontSize: '0.72rem', color: 'var(--text-muted)' }}>
                          {st.target_range}{st.latency_ms ? ` · ${st.latency_ms}ms` : ''}
                        </div>
                      )}
                    </td>
                    <td><StatusBadge status={st.status} /></td>
                    <td>
                      {st.verified ? (
                        <span className="badge badge-success" title={st.verification_details || 'Verified via read-back'}>
                          <CheckCircle2 size={11} /> Verified
                        </span>
                      ) : (
                        <span className="badge badge-danger" title={st.verification_details || st.last_error || 'Not verified'}>
                          <AlertCircle size={11} /> Unverified
                        </span>
                      )}
                    </td>
                    <td style={{ fontSize: '0.79rem', whiteSpace: 'nowrap' }}>
                      +{st.rows_synced} ins / {st.rows_updated ?? 0} upd / {st.duplicates_skipped} skip
                    </td>
                    <td style={{ fontSize: '0.77rem', color: st.last_error ? 'var(--danger)' : 'var(--text-muted)', maxWidth: 260 }}>
                      {st.last_error || st.verification_details || (st.last_synced_at ? new Date(st.last_synced_at).toLocaleString() : '—')}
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
