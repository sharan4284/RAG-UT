import React, { useState, useEffect, useRef } from 'react';
import { Link, useSearchParams } from 'react-router-dom';
import {
  Activity, CheckCircle2, AlertCircle, Clock, XCircle, RefreshCw, Play, AlertTriangle
} from 'lucide-react';
import {
  listDocuments, listJobs, getProcessingStatus, getDocumentDetails, cancelJob,
  processDocument, getDetailedHealth, getWebSocketProcessingUrl, getWebSocketGlobalUrl, formatApiError
} from '../services/api';
import VisualQueueDisplay from '../components/VisualQueueDisplay';

const CANONICAL_STAGES = [
  { label: 'UPLOADED', substages: ['uploaded'] },
  { label: 'VALIDATING', substages: ['validating'] },
  { label: 'PROCESSING', substages: ['reading', 'preprocessing', 'ocr', 'vision_analysis', 'chunking', 'embeddings', 'vector_storage', 'retrieval', 'recovered_after_restart', 'retrying'] },
  { label: 'EXTRACTING', substages: ['table_extraction', 'structured_extraction'] },
  { label: 'VALIDATING DATA', substages: ['validation'] },
  { label: 'SYNCING TO EXCEL', substages: ['excel_mapping', 'excel_writing', 'workbook_saving'] },
  { label: 'VERIFYING EXCEL', substages: ['cell_verification'] },
  { label: 'COMPLETED', substages: ['completed'] },
];

const PIPELINE_STAGES = [
  'uploaded', 'validating', 'reading', 'preprocessing', 'ocr', 'table_extraction', 'vision_analysis',
  'chunking', 'embeddings', 'vector_storage', 'retrieval', 'structured_extraction',
  'validation', 'excel_mapping', 'excel_writing', 'workbook_saving', 'cell_verification', 'completed'
];

export default function LiveProcessingPage() {
  const [searchParams, setSearchParams] = useSearchParams();
  const initialDocParam = searchParams.get('doc') || '';
  const [documents, setDocuments] = useState([]);
  const [jobs, setJobs] = useState([]);
  const [selectedId, setSelectedId] = useState(initialDocParam);
  const [docDetail, setDocDetail] = useState(null);
  const [statusData, setStatusData] = useState(null);
  const [workerInfo, setWorkerInfo] = useState(null);
  const [liveFeed, setLiveFeed] = useState([]);
  const [wsConnected, setWsConnected] = useState(false);
  const [busy, setBusy] = useState(false);
  const [queueRefreshKey, setQueueRefreshKey] = useState(0);
  const [error, setError] = useState(null);
  const docWsRef = useRef(null);
  const globalWsRef = useRef(null);

  const selectDocument = (id) => {
    const nextId = id ? String(id) : '';
    setSelectedId(nextId);
    setSearchParams(nextId ? { doc: nextId } : {});
  };

  useEffect(() => {
    const docParam = searchParams.get('doc') || '';
    if (docParam && docParam !== selectedId) {
      setSelectedId(docParam);
    }
  }, [searchParams, selectedId]);

  const loadBase = async () => {
    try {
      setError(null);
      const [docs, jobList, healthDet] = await Promise.all([
        listDocuments(),
        listJobs(30),
        getDetailedHealth().catch(() => null),
      ]);
      setDocuments(docs);
      setJobs(jobList);
      if (healthDet?.worker_telemetry) setWorkerInfo(healthDet.worker_telemetry);
      if (!selectedId && !initialDocParam && docs.length > 0) {
        setSelectedId(String(docs[0].id));
      }
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  const loadDocStatus = async (docId) => {
    if (!docId) return;
    try {
      const [det, st] = await Promise.all([
        getDocumentDetails(docId),
        getProcessingStatus(docId),
      ]);
      setDocDetail(det);
      setStatusData(st);
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  useEffect(() => {
    loadBase();
    const gws = new WebSocket(getWebSocketGlobalUrl());
    globalWsRef.current = gws;
    gws.onopen = () => setWsConnected(true);
    gws.onclose = () => setWsConnected(false);
    gws.onmessage = (evt) => {
      try {
        const msg = JSON.parse(evt.data);
        if (msg.stage) {
          setLiveFeed((prev) => [msg, ...prev].slice(0, 30));
        }
      } catch {}
    };
    const ping = setInterval(() => {
      if (gws.readyState === WebSocket.OPEN) gws.send('ping');
    }, 15000);
    return () => {
      clearInterval(ping);
      gws.close();
    };
  }, []);

  useEffect(() => {
    if (!selectedId) return;
    loadDocStatus(selectedId);
    if (docWsRef.current) docWsRef.current.close();
    const ws = new WebSocket(getWebSocketProcessingUrl(selectedId));
    docWsRef.current = ws;
    ws.onmessage = (evt) => {
      try {
        const msg = JSON.parse(evt.data);
        if (msg.type === 'initial_state') {
          setStatusData(msg.data);
        } else if (msg.stage) {
          setStatusData((prev) => ({
            ...(prev || {}),
            document_id: Number(selectedId),
            job_id: msg.job_id || prev?.job_id,
            overall_status: msg.stage === 'completed' ? 'completed' : (msg.status === 'failed' ? 'failed' : 'processing'),
            current_stage: msg.stage,
            canonical_stage: msg.canonical_stage || msg.data?.canonical_stage || prev?.canonical_stage,
            progress_percent: msg.data?.progress_percent ?? prev?.progress_percent ?? 0,
            skills_applied: msg.data?.skills_applied ?? prev?.skills_applied,
            stage_timings_ms: msg.data?.stage_timings_ms ?? prev?.stage_timings_ms,
            quality_report: msg.data?.quality_report ?? prev?.quality_report,
            image_quality: msg.data?.image_quality ?? prev?.image_quality,
            stages: [...(prev?.stages || []), {
              stage: msg.stage,
              canonical_stage: msg.canonical_stage,
              status: msg.status,
              message: msg.message,
              job_id: msg.job_id,
              timestamp: msg.timestamp,
            }],
          }));
          if (msg.stage === 'completed' || msg.stage === 'error') {
            loadBase();
            loadDocStatus(selectedId);
          }
        }
      } catch {}
    };
    return () => ws.close();
  }, [selectedId]);

  const handleRerun = async () => {
    if (!selectedId) return;
    try {
      setBusy(true);
      await processDocument(selectedId);
      setQueueRefreshKey((k) => k + 1);
      await loadDocStatus(selectedId);
      await loadBase();
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setBusy(false);
    }
  };

  const handleCancel = async (jobId) => {
    try {
      setBusy(true);
      await cancelJob(jobId);
      setQueueRefreshKey((k) => k + 1);
      await loadBase();
      if (selectedId) await loadDocStatus(selectedId);
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setBusy(false);
    }
  };

  const stageMap = new Map();
  for (const s of statusData?.stages || []) {
    stageMap.set(s.stage, s);
  }
  const activeJob = jobs.find((j) => String(j.document_id) === String(selectedId) && j.status === 'processing');

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Live Processing Pipeline</h2>
          <p className="page-desc">
            Real-time WebSocket stage events across ingestion, OCR, RAG indexing, Excel writing, and cell verification.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          <span className={`badge ${wsConnected ? 'badge-success' : 'badge-neutral'}`}>
            <Activity size={12} /> {wsConnected ? 'Live Stream Active' : 'Stream Idle'}
          </span>
          {workerInfo && (
            <span className="meta-tag" title={`Memory: ${workerInfo.memory_mb || '?'} MB · Recovered jobs: ${workerInfo.recovered_jobs ?? 0}`}>
              Worker: {workerInfo.status} ({workerInfo.queue_backend}) · {workerInfo.memory_mb ?? '—'} MB
            </span>
          )}
          <select id="live-processing-doc-select" name="processing_document_id" aria-label="Select Document to Monitor" className="input" style={{ width: 250 }} value={selectedId} onChange={(e) => selectDocument(e.target.value)}>
            <option value="">-- Select Document --</option>
            {documents.map((d) => (
              <option key={d.id} value={d.id}>#{d.id} · {d.filename}</option>
            ))}
          </select>
          <button className="btn btn-secondary" onClick={() => { setQueueRefreshKey((k) => k + 1); loadBase(); if (selectedId) loadDocStatus(selectedId); }}>
            <RefreshCw size={14} /> Refresh
          </button>
          {selectedId && (
            <button className="btn btn-primary" onClick={handleRerun} disabled={busy}>
              <Play size={14} /> Reprocess
            </button>
          )}
        </div>
      </div>

      {error && <div className="alerts alert-danger">{error}</div>}

      <VisualQueueDisplay
        selectedDocId={selectedId}
        onSelectDoc={selectDocument}
        title="Background Processing Queue (Documents & Signals)"
        refreshKey={queueRefreshKey}
      />

      {docDetail?.failed_pages && docDetail.failed_pages.length > 0 && (
        <div className="alerts alert-warning">
          <span>
            <AlertTriangle size={15} style={{ verticalAlign: 'middle', marginRight: 6 }} />
            <strong>{docDetail.failed_pages.length} page(s) reported OCR/read warnings:</strong>{' '}
            {docDetail.failed_pages.map((fp) => `Page ${fp.page} (${fp.error})`).join('; ')}
          </span>
        </div>
      )}

      {/* Selected Document Progress & Canonical 8-Stage + 17-Substage Matrix */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12, flexWrap: 'wrap', gap: 10 }}>
          <div>
            <div style={{ fontWeight: 700, fontSize: '0.98rem' }}>
              {docDetail ? `Document #${docDetail.id} — ${docDetail.filename}` : 'No document selected'}
            </div>
            <div style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
              Stage: <strong>{statusData?.canonical_stage || (statusData?.current_stage || '—').toUpperCase()}</strong> ({statusData?.current_stage || '—'}) · Sync Status: <strong>{statusData?.sync_status || '—'}</strong>
            </div>
          </div>
          <div style={{ display: 'flex', gap: 8 }}>
            {activeJob && (
              <button className="btn btn-danger btn-sm" onClick={() => handleCancel(activeJob.id)} disabled={busy}>
                <XCircle size={13} /> Cancel Job
              </button>
            )}
            {selectedId && (
              <Link to={`/extracted-data?id=${selectedId}`} className="btn btn-secondary btn-sm">
                Inspect Extracted Data
              </Link>
            )}
          </div>
        </div>

        <div style={{ marginBottom: 14 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.78rem', marginBottom: 4 }}>
            <span>Pipeline Progress</span>
            <span>{statusData?.progress_percent ?? 0}%</span>
          </div>
          <div className="progress-track">
            <div className="progress-fill" style={{ width: `${statusData?.progress_percent ?? 0}%` }} />
          </div>
        </div>

        {/* Canonical 8-Stage Real-Time Pipeline Stepper */}
        <div style={{ marginBottom: 14 }}>
          <div style={{ fontSize: '0.76rem', fontWeight: 700, color: 'var(--text-secondary)', marginBottom: 6 }}>
            Real-Time Pipeline Stages
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: 8 }}>
            {CANONICAL_STAGES.map((cs, idx) => {
              const matchedEvents = cs.substages.map((sub) => stageMap.get(sub)).filter(Boolean);
              const anyFailed = matchedEvents.some((e) => e.status === 'failed');
              const anyRunning = matchedEvents.some((e) => e.status === 'running') || statusData?.canonical_stage === cs.label && statusData?.overall_status === 'processing';
              const allDone = matchedEvents.length > 0 && matchedEvents.every((e) => e.status === 'completed' || e.status === 'needs_review');
              const anyReview = matchedEvents.some((e) => e.status === 'needs_review');
              const latestMsg = matchedEvents[matchedEvents.length - 1]?.message || 'Pending';
              return (
                <div
                  key={cs.label}
                  data-testid={`canonical-stage-${cs.label.replace(/\s+/g, '-')}`}
                  style={{
                    padding: '8px 10px',
                    borderRadius: 8,
                    border: anyFailed
                      ? '1px solid var(--danger-border)'
                      : allDone
                        ? '1px solid var(--success-border)'
                        : anyRunning
                          ? '1px solid var(--primary-border)'
                          : anyReview
                            ? '1px solid var(--warning-border)'
                            : '1px solid var(--glass-border)',
                    background: anyFailed
                      ? 'var(--danger-bg)'
                      : allDone
                        ? 'var(--success-bg)'
                        : anyRunning
                          ? 'var(--primary-tint)'
                          : anyReview
                            ? 'var(--warning-bg)'
                            : 'var(--bg-subtle)',
                    fontSize: '0.77rem',
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontWeight: 700 }}>
                    <span>{idx + 1}. {cs.label}</span>
                    {anyFailed ? (
                      <XCircle size={13} color="var(--danger)" />
                    ) : allDone ? (
                      <CheckCircle2 size={13} color="var(--success)" />
                    ) : anyReview ? (
                      <AlertCircle size={13} color="var(--warning)" />
                    ) : (
                      <Clock size={13} color="var(--text-muted)" />
                    )}
                  </div>
                  <div style={{ fontSize: '0.7rem', color: 'var(--text-secondary)', marginTop: 3 }}>
                    {latestMsg}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        <div style={{ fontSize: '0.76rem', fontWeight: 700, color: 'var(--text-secondary)', marginBottom: 6 }}>
          Detailed Sub-Stage Telemetry ({PIPELINE_STAGES.length} Checkpoints)
        </div>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))', gap: 8 }}>
          {PIPELINE_STAGES.map((st, idx) => {
            const info = stageMap.get(st);
            const done = info?.status === 'completed';
            const running = info?.status === 'running';
            const warn = info?.status === 'needs_review' || info?.status === 'failed';
            return (
              <div
                key={st}
                style={{
                  padding: '9px 11px',
                  borderRadius: 8,
                  border: done ? '1px solid var(--success-border)' : running ? '1px solid var(--primary-border)' : warn ? '1px solid var(--warning-border)' : '1px solid var(--glass-border)',
                  background: done ? 'var(--success-bg)' : running ? 'var(--primary-tint)' : warn ? 'var(--warning-bg)' : 'var(--bg-subtle)',
                  fontSize: '0.8rem',
                }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontWeight: 600 }}>
                  <span>{idx + 1}. {st.replace(/_/g, ' ')}</span>
                  {done ? <CheckCircle2 size={13} color="var(--success)" /> : warn ? <AlertCircle size={13} color="var(--warning)" /> : <Clock size={13} color="var(--text-muted)" />}
                </div>
                <div style={{ fontSize: '0.72rem', color: 'var(--text-secondary)', marginTop: 3 }}>
                  {info?.message || 'Pending'}
                </div>
              </div>
            );
          })}
        </div>

        {(statusData?.skills_applied?.length > 0 || statusData?.stage_timings_ms || statusData?.quality_report || statusData?.image_quality) && (
          <div style={{ marginTop: 14, padding: '10px 12px', borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--glass-border)', display: 'flex', flexDirection: 'column', gap: 8 }}>
            <div style={{ fontSize: '0.76rem', fontWeight: 700, color: 'var(--text-secondary)' }}>
              Selected Skills, Stage Timings &amp; Quality Control
            </div>
            {statusData?.skills_applied?.length > 0 && (
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
                <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)', fontWeight: 600 }}>Skills Applied:</span>
                {statusData.skills_applied.map((sk) => (
                  <span key={sk} className="meta-tag">{sk}</span>
                ))}
              </div>
            )}
            {statusData?.stage_timings_ms && (
              <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', fontSize: '0.74rem', fontFamily: 'JetBrains Mono, monospace', color: 'var(--text-secondary)' }}>
                {[
                  ['preproc', statusData.stage_timings_ms.preprocessing_ms],
                  ['ocr', statusData.stage_timings_ms.ocr_ms],
                  ['vision', statusData.stage_timings_ms.vision_ms],
                  ['tables', statusData.stage_timings_ms.table_reconstruction_ms],
                  ['rag', statusData.stage_timings_ms.rag_retrieval_ms],
                  ['excel', statusData.stage_timings_ms.excel_writing_ms],
                  ['verify', statusData.stage_timings_ms.verification_ms],
                  ['total', statusData.stage_timings_ms.total_ms],
                ]
                  .filter(([, val]) => val !== undefined && val !== null)
                  .map(([lbl, val]) => (
                    <span key={lbl} className="meta-tag">
                      {lbl}: {Math.round(val)}ms
                    </span>
                  ))}
              </div>
            )}
            {statusData?.image_quality && (
              <div style={{ fontSize: '0.75rem', color: 'var(--text-secondary)' }}>
                <strong>Image Scan Quality:</strong> {statusData.image_quality.original_width}×{statusData.image_quality.original_height}px · sharpness={statusData.image_quality.sharpness_score}
                {(statusData.image_quality.warnings || []).length > 0 && (
                  <span style={{ color: 'var(--warning-text)', marginLeft: 6 }}>
                    ({statusData.image_quality.warnings.join('; ')})
                  </span>
                )}
              </div>
            )}
            {statusData?.quality_report && (
              <div style={{ fontSize: '0.75rem', color: statusData.quality_report.warnings?.length > 0 ? 'var(--warning-text)' : 'var(--text-secondary)' }}>
                <strong>Quality Control:</strong> {Math.round((statusData.quality_report.overall_confidence || 0) * 100)}% avg confidence ·{' '}
                {statusData.quality_report.flagged_count || 0} flagged cell(s)
                {statusData.quality_report.total_reconciliation_note ? ` · ${statusData.quality_report.total_reconciliation_note}` : ''}
                {(statusData.quality_report.warnings || []).length > 0 && (
                  <div style={{ marginTop: 4 }}>
                    {statusData.quality_report.warnings.slice(0, 4).map((w, wi) => (
                      <div key={wi}>• {w}</div>
                    ))}
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </div>

      <div className="card">
        <div className="card-title">Global Live WebSocket Event Stream</div>
        {liveFeed.length === 0 ? (
          <div className="empty-state">Upload or reprocess a document to watch live WebSocket events appear here.</div>
        ) : (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 6, maxHeight: 340, overflowY: 'auto' }}>
            {liveFeed.map((ev, i) => (
              <div key={i} style={{ padding: '7px 10px', borderRadius: 6, background: 'var(--bg-subtle)', fontSize: '0.78rem', border: '1px solid var(--glass-border)' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', fontWeight: 600 }}>
                  <span>Doc #{ev.document_id} · {ev.stage} ({ev.status})</span>
                  <span style={{ color: 'var(--text-muted)' }}>{ev.timestamp ? new Date(ev.timestamp).toLocaleTimeString() : ''}</span>
                </div>
                <div style={{ color: 'var(--text-secondary)' }}>{ev.message}</div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}
