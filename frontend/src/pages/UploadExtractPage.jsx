import React, { useState, useEffect, useRef } from 'react';
import { Link } from 'react-router-dom';
import {
  UploadCloud, FileText, Image, X, Play, CheckCircle2, AlertCircle,
  Clock, Trash2, RefreshCw, Download
} from 'lucide-react';
import {
  uploadFiles, listDocuments, deleteDocument, clearWorkspace, processDocument, autoConnectExcel,
  openWorkbookInDesktop, updateExcelWorkbook, getDashboardSummary,
  getProcessingStatus, getWebSocketProcessingUrl, createReconnectingWebSocket,
  downloadActiveExcel, downloadDocumentExcel, downloadDocumentCsv, triggerUnifiedSync, formatApiError
} from '../services/api';
import { syncRecordsToSavedHandleIfAuthorized } from '../services/browserExcelHandle';
import VisualQueueDisplay from '../components/VisualQueueDisplay';

export default function UploadExtractPage() {
  const [queuedFiles, setQueuedFiles] = useState([]);
  const [documents, setDocuments] = useState([]);
  const [dash, setDash] = useState(null);
  const [dragging, setDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [connecting, setConnecting] = useState(false);
  const [syncingDocId, setSyncingDocId] = useState(null);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [pdfPassword, setPdfPassword] = useState('');
  const [targetFields, setTargetFields] = useState('');
  const [showPwdPrompt, setShowPwdPrompt] = useState(false);
  const [activeDocId, setActiveDocId] = useState(null);
  const [liveStatus, setLiveStatus] = useState(null);
  const [queueRefreshKey, setQueueRefreshKey] = useState(0);
  const [confirmClearAll, setConfirmClearAll] = useState(false);
  const [clearingAll, setClearingAll] = useState(false);
  const [error, setError] = useState(null);
  const [successNote, setSuccessNote] = useState(null);
  const fileInputRef = useRef(null);
  const autoTriedRef = useRef(false);

  const pendingBrowserSyncDocsRef = useRef(new Set());
  const browserSyncChainRef = useRef(Promise.resolve());

  const queueBrowserHandleSyncForDoc = (docId, worksheetHint = null) => {
    const idNum = Number(docId);
    if (!idNum) return;
    pendingBrowserSyncDocsRef.current.delete(idNum);
    browserSyncChainRef.current = browserSyncChainRef.current
      .then(() =>
        syncRecordsToSavedHandleIfAuthorized(
          { documentId: idNum, worksheetName: worksheetHint || null },
          false
        )
      )
      .then((bh) => {
        if (bh?.synced) {
          const sheetLabel = bh.stats?.worksheet_name ? ` (worksheet "${bh.stats.worksheet_name}")` : '';
          setSuccessNote(
            `Auto-synced Doc #${idNum} into authorized Excel file "${bh.handleName}"${sheetLabel} (+${bh.stats?.rows_added ?? 0} rows).`
          );
        }
      })
      .catch(() => {});
  };

  const loadWorkspace = async () => {
    try {
      const [docs, d0] = await Promise.all([listDocuments(), getDashboardSummary()]);
      let d = d0;
      if (
        !d.workbook_connected &&
        !d.excel_disconnected &&
        !autoTriedRef.current
      ) {
        autoTriedRef.current = true;
        try {
          await autoConnectExcel(false);
          d = await getDashboardSummary();
        } catch {
          // Allow manual auto-connect fallback
        }
      }
      setDocuments(docs);
      setDash(d);
      // Auto-clear temporary unreachable / 502 banners as soon as live backend polling succeeds again
      setError((prev) => (
        prev && /unreachable|interrupted|timed out|retrying|502|503|network/i.test(prev) ? null : prev
      ));
      if (pendingBrowserSyncDocsRef.current.size > 0 && Array.isArray(docs)) {
        for (const docItem of docs) {
          if (
            pendingBrowserSyncDocsRef.current.has(Number(docItem.id)) &&
            docItem.status === 'completed' &&
            docItem.sync_status !== 'awaiting_review'
          ) {
            queueBrowserHandleSyncForDoc(docItem.id, docItem.destination_worksheet || null);
          } else if (pendingBrowserSyncDocsRef.current.has(Number(docItem.id)) && docItem.status === 'failed') {
            pendingBrowserSyncDocsRef.current.delete(Number(docItem.id));
          }
        }
      }
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  const handleAutoConnectAndLaunch = async () => {
    try {
      setConnecting(true);
      setError(null);
      const res = await autoConnectExcel(true);
      setSuccessNote(`Connected "${res.workbook_name}" (sheet "${res.active_worksheet}") and ready for automatic Excel sync.`);
      await loadWorkspace();
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setConnecting(false);
    }
  };

  const handleSyncDocNow = async (docId) => {
    try {
      setSyncingDocId(docId);
      setError(null);
      setSuccessNote(null);
      const targetDoc = documents.find((d) => Number(d.id) === Number(docId));

      if (dash?.excel_online?.connected && dash?.excel_online?.workbook_selected) {
        const unified = await triggerUnifiedSync({
          document_id: Number(docId),
          destinations: dash?.workbook_path ? ['online', 'desktop'] : ['online'],
          force: true,
        });
        const onlineRes = unified?.destinations?.online;
        if (onlineRes?.status === 'FAILED') {
          throw new Error(onlineRes.error || 'Microsoft Excel Online synchronization failed.');
        }
        const targetTab = onlineRes?.target_worksheet || onlineRes?.worksheet_name;
        const sheetNote = targetTab ? ` [${targetTab}]` : '';
        setSuccessNote(
          `Synced Doc #${docId} -> Microsoft Excel Online "${dash.excel_online.selected_workbook_name}"${sheetNote} (${onlineRes?.rows_synced ?? 0} added, ${onlineRes?.rows_updated ?? 0} updated, ${onlineRes?.verification_details || 'Microsoft Graph read-back verified'}).`
        );
        await loadWorkspace();
        return;
      }

      if (!dash?.workbook_connected) {
        try {
          await autoConnectExcel(false);
        } catch {
          // May still have browserHandle below
        }
      }
      let res = null;
      try {
        res = await updateExcelWorkbook({
          document_id: docId,
          worksheet_name: targetDoc?.destination_worksheet || null,
          include_unapproved: true,
        });
      } catch (srvErr) {
        const bhFallback = await syncRecordsToSavedHandleIfAuthorized(
          { documentId: docId, worksheetName: targetDoc?.destination_worksheet || null },
          true
        ).catch(() => null);
        if (bhFallback?.synced) {
          const bhSheet = bhFallback.stats?.worksheet_name ? ` [${bhFallback.stats.worksheet_name}]` : '';
          setSuccessNote(
            `Synced Doc #${docId} -> browser file "${bhFallback.handleName}"${bhSheet} (${bhFallback.stats?.rows_added ?? 0} added, ${bhFallback.stats?.rows_updated ?? 0} updated).`
          );
          await loadWorkspace();
          return;
        }
        throw srvErr;
      }
      const bh = await syncRecordsToSavedHandleIfAuthorized(
        { documentId: docId, worksheetName: res.worksheet_name || targetDoc?.destination_worksheet || null },
        true
      ).catch(() => null);
      const bhNote = bh?.synced ? ` Also updated authorized local file "${bh.handleName}" [${bh.stats?.worksheet_name || res.worksheet_name}].` : '';
      setSuccessNote(
        `Synced Doc #${docId} -> "${res.workbook_name}" [${res.worksheet_name}] (${res.rows_added ?? 0} added, ${res.rows_updated ?? 0} updated, ${res.verification_details || 'Verified'}).${bhNote}`
      );
      await loadWorkspace();
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setSyncingDocId(null);
    }
  };

  useEffect(() => {
    loadWorkspace();
    const timer = setInterval(loadWorkspace, 15000);
    return () => clearInterval(timer);
  }, []);

  useEffect(() => {
    if (!activeDocId) return undefined;
    getProcessingStatus(activeDocId).then(setLiveStatus).catch(() => {});

    const disposeWs = createReconnectingWebSocket(() => getWebSocketProcessingUrl(activeDocId), {
      onMessage: (evt) => {
        try {
          const msg = JSON.parse(evt.data);
          if (msg.type === 'initial_state') {
            setLiveStatus(msg.data);
          } else if (msg.stage) {
            setLiveStatus((prev) => ({
              ...(prev || {}),
              document_id: activeDocId,
              current_stage: msg.stage,
              overall_status: msg.status === 'failed' ? 'failed' : (msg.stage === 'completed' ? 'completed' : 'processing'),
              sync_status: msg.data?.sync_status || prev?.sync_status || 'processing',
              progress_percent: msg.data?.progress_percent ?? prev?.progress_percent ?? 0,
              skills_applied: msg.data?.skills_applied ?? prev?.skills_applied,
              stage_timings_ms: msg.data?.stage_timings_ms ?? prev?.stage_timings_ms,
              quality_report: msg.data?.quality_report ?? prev?.quality_report,
              image_quality: msg.data?.image_quality ?? prev?.image_quality,
              stages: [
                ...(prev?.stages || []),
                { stage: msg.stage, status: msg.status, message: msg.message, timestamp: msg.timestamp },
              ],
            }));
            if (msg.stage === 'completed' || msg.status === 'failed') {
              loadWorkspace();
              if (msg.stage === 'completed' && msg.data?.sync_status !== 'awaiting_review') {
                queueBrowserHandleSyncForDoc(activeDocId, msg.data?.destination_worksheet || null);
              } else if (msg.status === 'failed') {
                pendingBrowserSyncDocsRef.current.delete(Number(activeDocId));
              }
            }
          }
        } catch {
          // ignore invalid ws payload
        }
      },
    });
    return () => {
      disposeWs();
    };
  }, [activeDocId]);

  useEffect(() => {
    if (!activeDocId) return undefined;
    const pollTimer = setInterval(() => {
      getProcessingStatus(activeDocId)
        .then((st) => {
          if (!st) return;
          setLiveStatus(st);
          if (st.overall_status === 'completed' || st.overall_status === 'failed') {
            clearInterval(pollTimer);
            loadWorkspace();
          }
        })
        .catch(() => {});
    }, 3500);
    return () => clearInterval(pollTimer);
  }, [activeDocId]);

  const handleFilesSelected = (fileList) => {
    const allowed = ['.pdf', '.docx', '.doc', '.xlsx', '.xls', '.xlsm', '.csv', '.txt', '.jpg', '.jpeg', '.png', '.tiff', '.tif', '.bmp', '.webp'];
    const valid = [];
    const rejected = [];
    for (const f of fileList) {
      const ext = '.' + f.name.split('.').pop().toLowerCase();
      if (allowed.includes(ext)) {
        const isImg = ['.jpg', '.jpeg', '.png', '.tiff', '.tif', '.bmp', '.webp'].includes(ext);
        const preview = isImg ? URL.createObjectURL(f) : null;
        valid.push({ file: f, preview });
      } else {
        rejected.push(f.name);
      }
    }
    if (rejected.length > 0) {
      setError(`Unsupported file(s): ${rejected.join(', ')}. Supported: PDF, DOCX, DOC, XLSX, XLS, CSV, TXT, JPG, PNG, TIFF.`);
    } else {
      setError(null);
    }
    if (valid.length > 0) {
      setQueuedFiles((prev) => [...prev, ...valid]);
    }
  };

  useEffect(() => {
    const onPaste = (e) => {
      const target = e.target;
      const tag = target && target.tagName ? target.tagName.toLowerCase() : '';
      if (tag === 'input' || tag === 'textarea' || target?.isContentEditable) {
        return;
      }
      const items = e.clipboardData?.items;
      const filesFromClipboard = [];
      const toUniqueFile = (blob) => {
        const ext = (blob.type.split('/')[1] || 'png').replace('jpeg', 'jpg');
        if (blob.name && blob.name !== 'image.png' && blob.name !== 'image.jpg') return blob;
        return new File([blob], `pasted_image_${Date.now()}_${filesFromClipboard.length + 1}.${ext}`, {
          type: blob.type || 'image/png',
        });
      };
      if (e.clipboardData?.files && e.clipboardData.files.length > 0) {
        for (const f of e.clipboardData.files) {
          filesFromClipboard.push(toUniqueFile(f));
        }
      } else if (items) {
        for (const item of items) {
          if (item.kind === 'file') {
            const blob = item.getAsFile();
            if (blob) filesFromClipboard.push(toUniqueFile(blob));
          }
        }
      }
      if (filesFromClipboard.length > 0) {
        e.preventDefault();
        handleFilesSelected(filesFromClipboard);
      }
    };
    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, []);

  const handleExtractAndUpdateExcel = async () => {
    if (queuedFiles.length === 0) return;
    try {
      setUploading(true);
      setUploadProgress(0);
      setError(null);
      const rawFiles = queuedFiles.map((q) => q.file);
      const uploaded = await uploadFiles(
        rawFiles,
        (e) => {
          if (e.total) setUploadProgress(Math.round((e.loaded * 100) / e.total));
        },
        {
          autoProcess: true,
          operatingMode: dash?.operating_mode || 'auto',
          workbookPath: dash?.workbook_path || null,
          worksheetName: null,
          pdfPassword: pdfPassword.trim() || null,
          targetFields: targetFields.trim() || null,
        }
      );
      queuedFiles.forEach((q) => q.preview && URL.revokeObjectURL(q.preview));
      setQueuedFiles([]);
      setPdfPassword('');
      setShowPwdPrompt(false);
      if (uploaded.length > 0) {
        uploaded.forEach((u) => pendingBrowserSyncDocsRef.current.add(Number(u.id)));
        setActiveDocId(uploaded[0].id);
      }
      setQueueRefreshKey((k) => k + 1);
      await loadWorkspace();
    } catch (err) {
      const msg = formatApiError(err);
      if (String(msg).includes('PASSWORD_REQUIRED') || err?.response?.status === 422) {
        setShowPwdPrompt(true);
      }
      setError(msg);
    } finally {
      setUploading(false);
    }
  };

  const handleReprocess = async (docId) => {
    try {
      setError(null);
      await processDocument(docId, {
        operatingMode: dash?.operating_mode || 'auto',
        workbookPath: dash?.workbook_path || null,
        worksheetName: null,
      });
      setActiveDocId(docId);
      setQueueRefreshKey((k) => k + 1);
      await loadWorkspace();
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  const handleRemoveUploaded = async (docId) => {
    try {
      setError(null);
      await deleteDocument(docId);
      if (activeDocId === docId) {
        setActiveDocId(null);
        setLiveStatus(null);
      }
      setQueueRefreshKey((k) => k + 1);
      await loadWorkspace();
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  const handleClearAllWorkspace = async () => {
    try {
      setClearingAll(true);
      setError(null);
      setSuccessNote(null);
      const res = await clearWorkspace({ include_workbooks: true });
      queuedFiles.forEach((q) => q.preview && URL.revokeObjectURL(q.preview));
      setQueuedFiles([]);
      setActiveDocId(null);
      setLiveStatus(null);
      pendingBrowserSyncDocsRef.current.clear();
      setConfirmClearAll(false);
      setQueueRefreshKey((k) => k + 1);
      await loadWorkspace();
      setSuccessNote(
        `Cleared workspace cleanly (${res.documents ?? 0} document(s), ${res.records ?? 0} record(s), ${res.workbooks ?? 0} workbook(s)).`
      );
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setClearingAll(false);
    }
  };

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Upload Documents</h2>
          <p className="page-desc">Upload PDFs or images to run OCR, table & signal extraction, and update your Microsoft Excel workbook.</p>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          {(documents.length > 0 || queuedFiles.length > 0 || dash?.workbook_connected) && (
            confirmClearAll ? (
              <>
                <button
                  type="button"
                  className="btn btn-danger btn-sm"
                  onClick={handleClearAllWorkspace}
                  disabled={clearingAll}
                >
                  <Trash2 size={14} /> {clearingAll ? 'Clearing...' : 'Confirm Clear All'}
                </button>
                <button
                  type="button"
                  className="btn btn-secondary btn-sm"
                  onClick={() => setConfirmClearAll(false)}
                  disabled={clearingAll}
                >
                  Cancel
                </button>
              </>
            ) : (
              <button
                type="button"
                className="btn btn-secondary btn-sm"
                onClick={() => setConfirmClearAll(true)}
                title="Clear all uploaded documents, extractions, queue, and generated workbooks in this workspace"
              >
                <Trash2 size={14} /> Clear All
              </button>
            )
          )}
          <button className="btn btn-secondary" onClick={() => { setQueueRefreshKey((k) => k + 1); loadWorkspace(); }}>
            <RefreshCw size={15} /> Refresh
          </button>
        </div>
      </div>

      {/* Connected Excel Workbook Status Strip */}
      <div className={`alerts ${dash?.workbook_connected ? 'alert-success' : 'alert-info'}`}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
          {dash?.workbook_connected ? <CheckCircle2 size={17} /> : <AlertCircle size={17} />}
          {dash?.workbook_connected ? (
            <span>
              Destination Workbook: <strong>{dash.workbook_name}</strong> → Worksheet <strong>{dash.worksheet_name}</strong>
              {' '}({dash.operating_mode === 'auto' ? 'Automatic Update Mode' : 'Review Before Update'})
            </span>
          ) : (
            <span>Automatic Excel Mode ready — uploading a PDF or image will automatically extract data and save it into <strong>ExcelFlow_Auto_Output.xlsx</strong> (or you can choose your own workbook).</span>
          )}
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          {dash?.workbook_connected ? (
            <>
              <button
                className="btn btn-secondary btn-sm"
                onClick={() => openWorkbookInDesktop(dash.workbook_path).catch((e) => setError(formatApiError(e)))}
              >
                Open in Excel
              </button>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                onClick={() =>
                  downloadActiveExcel(dash.workbook_path, dash.workbook_name || 'ExcelFlow_Workbook.xlsx').catch((e) =>
                    setError(formatApiError(e))
                  )
                }
              >
                <Download size={14} /> Download Excel
              </button>
            </>
          ) : (
            <button
              className="btn btn-primary btn-sm"
              onClick={handleAutoConnectAndLaunch}
              disabled={connecting}
            >
              {connecting ? 'Connecting...' : 'Auto-Connect & Launch Excel'}
            </button>
          )}
          <Link to="/excel" className="btn btn-secondary btn-sm">
            {dash?.workbook_connected ? 'Change Workbook' : 'Select Workbook'}
          </Link>
        </div>
      </div>

      {successNote && <div className="alerts alert-success">{successNote}</div>}
      {error && <div className="alerts alert-danger">{error}</div>}

      {/* Compact How-To-Use Automation Guide */}
      <div className="card" style={{ marginBottom: 14, padding: '12px 16px' }}>
        <div style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', lineHeight: 1.55 }}>
          <strong style={{ color: 'var(--text-primary)' }}>How Automation Works:</strong>{' '}
          1. Connect Microsoft Excel Online or use the automatic <code>.xlsx</code> workbook above.{' '}
          2. Drop PDFs, cost sheets, or railway signal images and click <strong>EXTRACT AND UPDATE EXCEL</strong> — ExcelFlow runs OCR, multimodal AI vision, validation, and RAG indexing.{' '}
          3. Every successful upload automatically creates a dedicated formatted worksheet inside your connected workbook without overwriting earlier tabs.
        </div>
      </div>

      {/* Drag & Drop Upload Box */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div
          className={`upload-zone ${dragging ? 'active' : ''}`}
          onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}
          onDrop={(e) => { e.preventDefault(); setDragging(false); handleFilesSelected(e.dataTransfer.files); }}
          onClick={() => fileInputRef.current?.click()}
        >
          <input
            ref={fileInputRef}
            type="file"
            multiple
            accept=".pdf,.docx,.doc,.xlsx,.xls,.xlsm,.csv,.txt,.jpg,.jpeg,.png,.tiff,.tif,.bmp,.webp"
            style={{ display: 'none' }}
            onChange={(e) => handleFilesSelected(e.target.files)}
          />
          <UploadCloud size={36} color="var(--primary)" style={{ marginBottom: 10 }} />
          <div style={{ fontSize: '1rem', fontWeight: 600 }}>Drag &amp; drop, browse, or paste (Ctrl+V) documents or images here</div>
          <p style={{ fontSize: '0.84rem', color: 'var(--text-secondary)', marginTop: 4, marginBottom: 14 }}>
            Supports PDF (digital &amp; scanned), DOCX, DOC, XLSX, XLS, CSV, TXT, JPG, PNG, and TIFF
          </p>
          <button
            type="button"
            className="btn btn-secondary"
            onClick={(e) => { e.stopPropagation(); fileInputRef.current?.click(); }}
          >
            Browse Files
          </button>
        </div>

        {/* Queued Files Preview List */}
        {queuedFiles.length > 0 && (
          <div style={{ marginTop: 18 }}>
            <div style={{ fontWeight: 600, fontSize: '0.85rem', marginBottom: 8 }}>
              Queued Documents ({queuedFiles.length})
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              {queuedFiles.map((q, idx) => (
                <div
                  key={`${q.file.name}-${idx}`}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    padding: '10px 14px',
                    borderRadius: 8,
                    background: 'var(--bg-canvas)',
                    border: '1px solid var(--border)',
                  }}
                >
                  <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
                    {q.preview ? (
                      <img src={q.preview} alt={q.file.name} style={{ width: 34, height: 34, objectFit: 'cover', borderRadius: 4, border: '1px solid var(--border)' }} />
                    ) : q.file.name.toLowerCase().endsWith('.pdf') ? (
                      <FileText size={20} color="var(--danger)" />
                    ) : (
                      <Image size={20} color="var(--primary)" />
                    )}
                    <div>
                      <div style={{ fontWeight: 500 }}>{q.file.name}</div>
                      <div style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>{(q.file.size / 1024).toFixed(1)} KB</div>
                    </div>
                  </div>
                  <button
                    className="btn btn-secondary btn-sm"
                    onClick={() => {
                      if (q.preview) URL.revokeObjectURL(q.preview);
                      setQueuedFiles((prev) => prev.filter((_, i) => i !== idx));
                    }}
                    title="Remove file"
                  >
                    <X size={14} />
                  </button>
                </div>
              ))}
            </div>

            {uploading && (
              <div style={{ marginTop: 12 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.78rem', marginBottom: 4 }}>
                  <span>Uploading files...</span>
                  <span>{uploadProgress}%</span>
                </div>
                <div className="progress-track"><div className="progress-fill" style={{ width: `${uploadProgress}%` }} /></div>
              </div>
            )}

            <div style={{ marginTop: 14, display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', flex: 1 }}>
                <input
                  className="input"
                  style={{ minWidth: 240, maxWidth: 360 }}
                  value={targetFields}
                  onChange={(e) => setTargetFields(e.target.value)}
                  placeholder="Optional target fields (e.g. Invoice No, Date, Total)"
                />
                <button
                  type="button"
                  className="btn btn-secondary btn-sm"
                  onClick={() => setShowPwdPrompt((p) => !p)}
                >
                  {showPwdPrompt ? 'Hide PDF Password' : 'Password-Protected PDF?'}
                </button>
                {showPwdPrompt && (
                  <input
                    className="input"
                    type="password"
                    style={{ width: 200 }}
                    value={pdfPassword}
                    onChange={(e) => setPdfPassword(e.target.value)}
                    placeholder="Enter PDF password..."
                  />
                )}
              </div>
              <button className="btn btn-primary btn-lg" onClick={handleExtractAndUpdateExcel} disabled={uploading}>
                <Play size={16} />
                {uploading ? 'UPLOADING...' : 'EXTRACT AND UPDATE EXCEL'}
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Live Visual Queue of Uploaded Documents & Signal Tasks */}
      <VisualQueueDisplay
        selectedDocId={activeDocId ? String(activeDocId) : ''}
        onSelectDoc={(id) => setActiveDocId(Number(id))}
        compact
        title="Active Upload & Extraction Queue"
        refreshKey={queueRefreshKey}
      />

      {/* Live WebSocket Pipeline Progress */}
      {liveStatus && (
        <div className="card" style={{ marginBottom: 18 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10, flexWrap: 'wrap', gap: 8 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
              <h3 className="card-title" style={{ marginBottom: 0 }}>Real-Time Pipeline (Doc #{liveStatus.document_id})</h3>
              <span className={`badge badge-${liveStatus.sync_status || liveStatus.overall_status}`}>
                {(liveStatus.sync_status || liveStatus.overall_status).replace(/_/g, ' ')}
              </span>
            </div>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <Link to={`/extracted-data?id=${liveStatus.document_id}`} className="btn btn-secondary btn-sm">
                View Extracted Data
              </Link>
              <Link to="/excel-preview" className="btn btn-primary btn-sm">
                Inspect Excel Sheet
              </Link>
            </div>
          </div>

          <div style={{ marginBottom: 12 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.78rem', color: 'var(--text-secondary)', marginBottom: 4 }}>
              <span>
                Stage: <strong>{liveStatus.canonical_stage || (liveStatus.current_stage || 'UPLOADED').toUpperCase()}</strong> ({(liveStatus.current_stage || 'starting').replace(/_/g, ' ')})
                {liveStatus.processing_time_ms ? ` · ${liveStatus.processing_time_ms}ms` : ''}
              </span>
              <strong>{liveStatus.progress_percent ?? 0}%</strong>
            </div>
            <div className="progress-track"><div className="progress-fill" style={{ width: `${liveStatus.progress_percent ?? 0}%` }} /></div>
          </div>

          <div style={{ maxHeight: 280, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 6 }}>
            {(liveStatus.stages || []).slice(-18).map((s, idx) => (
              <div key={idx} style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.8rem', padding: '6px 10px', background: 'var(--bg-canvas)', borderRadius: 6, gap: 8 }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                  {s.status === 'completed' ? <CheckCircle2 size={14} color="var(--success)" /> : s.status === 'failed' ? <AlertCircle size={14} color="var(--danger)" /> : <Clock size={14} color="var(--primary)" />}
                  {s.canonical_stage && (
                    <span className="badge badge-info" style={{ fontSize: '0.68rem', fontWeight: 700 }}>{s.canonical_stage}</span>
                  )}
                  <span className="meta-tag">{s.stage}</span>
                  <span>{s.message}</span>
                </div>
                <span style={{ color: 'var(--text-muted)', fontSize: '0.74rem', whiteSpace: 'nowrap' }}>{s.timestamp ? new Date(s.timestamp).toLocaleTimeString() : ''}</span>
              </div>
            ))}
          </div>

          {(liveStatus.skills_applied?.length > 0 || liveStatus.stage_timings_ms || liveStatus.quality_report?.warnings?.length > 0 || liveStatus.image_quality?.warnings?.length > 0) && (
            <div style={{ marginTop: 12, padding: '9px 11px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--border)', display: 'flex', flexDirection: 'column', gap: 6, fontSize: '0.76rem' }}>
              {liveStatus.skills_applied?.length > 0 && (
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
                  <span style={{ color: 'var(--text-muted)', fontWeight: 600 }}>Skills Selected:</span>
                  {liveStatus.skills_applied.map((sk) => (
                    <span key={sk} className="meta-tag">{sk}</span>
                  ))}
                </div>
              )}
              {liveStatus.stage_timings_ms && (
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', fontFamily: 'JetBrains Mono, monospace', color: 'var(--text-secondary)' }}>
                  {[
                    ['preproc', liveStatus.stage_timings_ms.preprocessing_ms],
                    ['ocr', liveStatus.stage_timings_ms.ocr_ms],
                    ['vision', liveStatus.stage_timings_ms.vision_ms],
                    ['tables', liveStatus.stage_timings_ms.table_reconstruction_ms],
                    ['rag', liveStatus.stage_timings_ms.rag_retrieval_ms],
                    ['excel', liveStatus.stage_timings_ms.excel_writing_ms],
                    ['verify', liveStatus.stage_timings_ms.verification_ms],
                  ]
                    .filter(([, v]) => v !== undefined && v !== null)
                    .map(([k, v]) => (
                      <span key={k} className="meta-tag">{k}: {Math.round(v)}ms</span>
                    ))}
                </div>
              )}
              {((liveStatus.quality_report?.warnings || []).length > 0 || (liveStatus.image_quality?.warnings || []).length > 0) && (
                <div style={{ color: 'var(--warning-text)' }}>
                  <strong>QC Notice:</strong>{' '}
                  {[...(liveStatus.image_quality?.warnings || []), ...(liveStatus.quality_report?.warnings || [])].slice(0, 3).join(' · ')}
                </div>
              )}
            </div>
          )}
        </div>
      )}

      {/* Uploaded Documents List */}
      <div className="card">
        <h3 className="card-title">Uploaded Documents ({documents.length})</h3>
        {documents.length === 0 ? (
          <div className="empty-state">No documents uploaded yet.</div>
        ) : (
          <div className="table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Document</th>
                  <th>Size</th>
                  <th>Metrics</th>
                  <th>Extraction</th>
                  <th>Excel Sync</th>
                  <th style={{ textAlign: 'right' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {documents.map((d) => (
                  <tr key={d.id}>
                    <td>
                      <div style={{ fontWeight: 600 }}>{d.filename}</div>
                      {d.signals_detected > 0 && (
                        <span className="badge badge-warning" style={{ marginTop: 3, fontSize: '0.68rem' }}>
                          {d.signals_detected} Railway Signal(s) · Review Required
                        </span>
                      )}
                    </td>
                    <td>{(d.file_size / 1024).toFixed(1)} KB</td>
                    <td style={{ fontSize: '0.78rem', color: 'var(--text-secondary)', fontFamily: 'monospace' }}>
                      {d.page_count || 1}p · {d.records_extracted ?? 0} rec
                      {d.processing_time_ms ? ` · ${Math.round(d.processing_time_ms)}ms` : ''}
                    </td>
                    <td><span className={`badge badge-${d.status}`}>{d.status}</span></td>
                    <td>
                      <span className={`badge badge-${d.sync_status}`}>{d.sync_status.replace(/_/g, ' ')}</span>
                      {d.destination_worksheet && (
                        <div style={{ fontSize: '0.72rem', color: 'var(--text-muted)', marginTop: 3, fontFamily: 'monospace' }}>
                          Sheet: {d.destination_worksheet}
                        </div>
                      )}
                    </td>
                    <td>
                      <div style={{ display: 'flex', gap: 6, justifyContent: 'flex-end', flexWrap: 'wrap' }}>
                        <button
                          className="btn btn-primary btn-sm"
                          onClick={() => handleSyncDocNow(d.id)}
                          disabled={syncingDocId === d.id}
                          title="Sync extracted rows straight into Microsoft Excel"
                        >
                          {syncingDocId === d.id ? 'Syncing...' : 'Sync Excel'}
                        </button>
                        <button className="btn btn-secondary btn-sm" onClick={() => setActiveDocId(d.id)}>Track</button>
                        <Link to={`/extracted-data?id=${d.id}`} className="btn btn-secondary btn-sm">Data</Link>
                        {d.status === 'completed' && (
                          <>
                            <button
                              type="button"
                              className="btn btn-secondary btn-sm"
                              onClick={() => downloadDocumentExcel(d.id, d.filename).catch((e) => setError(formatApiError(e)))}
                              title="Download extracted Excel (.xlsx)"
                            >
                              <Download size={13} /> XLSX
                            </button>
                            <button
                              type="button"
                              className="btn btn-secondary btn-sm"
                              onClick={() => downloadDocumentCsv(d.id, d.filename).catch((e) => setError(formatApiError(e)))}
                              title="Download extracted CSV (.csv)"
                            >
                              <Download size={13} /> CSV
                            </button>
                          </>
                        )}
                        <button className="btn btn-secondary btn-sm" onClick={() => handleReprocess(d.id)} title="Re-run Extract & Update Excel">
                          <Play size={13} />
                        </button>
                        <button className="btn btn-danger btn-sm" onClick={() => handleRemoveUploaded(d.id)} title="Delete">
                          <Trash2 size={13} />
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
