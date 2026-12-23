import React, { useState, useEffect, useCallback, useRef } from 'react';
import { Link } from 'react-router-dom';
import {
  Clock, CheckCircle2, XCircle, AlertCircle, RefreshCw, Play,
  FileText, Image, Radio, Search, ArrowRight
} from 'lucide-react';
import {
  listJobs, listDocuments, cancelJob, processDocument,
  getWebSocketGlobalUrl, createReconnectingWebSocket, formatApiError
} from '../services/api';

const IMAGE_EXTS = new Set(['jpg', 'jpeg', 'png', 'tiff', 'tif', 'bmp', 'webp']);

function getTaskStatusMeta(task) {
  const jobStatus = String(task.status || '').toLowerCase();
  const stage = String(task.current_stage || '').toLowerCase();
  const canonical = String(task.canonical_stage || '').toUpperCase();

  if (jobStatus === 'failed' || stage === 'error') {
    return {
      key: 'failed',
      label: 'Failed',
      badgeClass: 'badge-danger',
      progressClass: 'progress-fill-danger',
      icon: XCircle,
    };
  }
  if (jobStatus === 'cancelled' || stage === 'cancelled') {
    return {
      key: 'cancelled',
      label: 'Cancelled',
      badgeClass: 'badge-neutral',
      progressClass: 'progress-fill-muted',
      icon: XCircle,
    };
  }
  if (jobStatus === 'completed' || stage === 'completed') {
    return {
      key: 'completed',
      label: 'Completed',
      badgeClass: 'badge-success',
      progressClass: 'progress-fill-success',
      icon: CheckCircle2,
    };
  }
  if (jobStatus === 'queued' || stage === 'uploaded') {
    return {
      key: 'queued',
      label: 'Queued',
      badgeClass: 'badge-warning',
      progressClass: 'progress-fill-warning',
      icon: Clock,
    };
  }
  if (jobStatus === 'uploaded') {
    return {
      key: 'queued',
      label: 'Pending Start',
      badgeClass: 'badge-neutral',
      progressClass: 'progress-fill-muted',
      icon: Clock,
    };
  }

  // Active processing states
  if (stage === 'table_extraction' || stage === 'structured_extraction' || canonical === 'EXTRACTING') {
    return {
      key: 'processing',
      label: 'Extracting',
      badgeClass: 'badge-info',
      progressClass: '',
      icon: RefreshCw,
    };
  }
  if (stage === 'vision_analysis') {
    return {
      key: 'processing',
      label: 'Analyzing Signals',
      badgeClass: 'badge-info',
      progressClass: '',
      icon: Radio,
    };
  }
  if (stage === 'validating' || stage === 'validation' || canonical === 'VALIDATING' || canonical === 'VALIDATING DATA') {
    return {
      key: 'processing',
      label: 'Validating',
      badgeClass: 'badge-info',
      progressClass: '',
      icon: AlertCircle,
    };
  }
  if (
    stage === 'excel_mapping' ||
    stage === 'excel_writing' ||
    stage === 'workbook_saving' ||
    stage === 'cell_verification' ||
    canonical === 'SYNCING TO EXCEL' ||
    canonical === 'VERIFYING EXCEL'
  ) {
    return {
      key: 'processing',
      label: 'Syncing Excel',
      badgeClass: 'badge-info',
      progressClass: '',
      icon: RefreshCw,
    };
  }
  if (stage === 'retrying') {
    return {
      key: 'processing',
      label: 'Retrying',
      badgeClass: 'badge-warning',
      progressClass: 'progress-fill-warning',
      icon: RefreshCw,
    };
  }
  return {
    key: 'processing',
    label: 'Processing',
    badgeClass: 'badge-info',
    progressClass: '',
    icon: RefreshCw,
  };
}

function getLatestStageMessage(task) {
  if (task.error_message) return task.error_message;
  const stages = Array.isArray(task.stages) ? task.stages : [];
  if (stages.length > 0) {
    return stages[stages.length - 1]?.message || '';
  }
  if (task.status === 'queued') return 'Waiting in background worker queue...';
  if (task.status === 'uploaded') return 'Uploaded and awaiting processing.';
  return 'Ready';
}

function formatDurationMs(ms, createdAt, completedAt) {
  if (ms && ms > 0) {
    return ms >= 1000 ? `${(ms / 1000).toFixed(1)}s` : `${Math.round(ms)}ms`;
  }
  if (createdAt && completedAt) {
    const diff = new Date(completedAt).getTime() - new Date(createdAt).getTime();
    if (diff > 0) return diff >= 1000 ? `${(diff / 1000).toFixed(1)}s` : `${diff}ms`;
  }
  return null;
}

export default function VisualQueueDisplay({
  selectedDocId = '',
  onSelectDoc = null,
  compact = false,
  title = 'Document & Signal Queue',
  refreshKey = 0,
}) {
  const [tasks, setTasks] = useState([]);
  const [loading, setLoading] = useState(true);
  const [filter, setFilter] = useState('all'); // all | queued | processing | signals | completed | failed
  const [search, setSearch] = useState('');
  const [busyId, setBusyId] = useState(null);
  const [error, setError] = useState(null);
  const inFlightRef = useRef(false);
  const lastWsFetchRef = useRef(0);

  const fetchQueue = useCallback(async (silent = false) => {
    if (inFlightRef.current) return;
    inFlightRef.current = true;
    try {
      if (!silent) setLoading(true);
      const [jobList, docList] = await Promise.all([
        listJobs(compact ? 15 : 50),
        listDocuments().catch(() => []),
      ]);

      const jobsArr = Array.isArray(jobList) ? jobList : [];
      const docsArr = Array.isArray(docList) ? docList : [];
      const docsWithJobs = new Set(jobsArr.map((j) => Number(j.document_id)));

      // Include any uploaded documents that haven't created a job yet
      const orphanDocs = docsArr
        .filter((d) => !docsWithJobs.has(Number(d.id)))
        .map((d) => ({
          id: `doc_${d.id}`,
          document_id: d.id,
          filename: d.filename,
          file_type: d.file_type,
          file_size: d.file_size,
          page_count: d.page_count,
          domain: d.domain,
          status: d.status || 'uploaded',
          current_stage: d.status || 'uploaded',
          canonical_stage: (d.status || 'UPLOADED').toUpperCase(),
          sync_status: d.sync_status || 'pending',
          progress_percent: d.status === 'completed' ? 100 : 0,
          records_extracted: d.records_extracted || 0,
          tables_detected: d.tables_detected || 0,
          signals_detected: d.signals_detected || 0,
          processing_time_ms: d.processing_time_ms || 0,
          destination_workbook: d.destination_workbook || '',
          destination_worksheet: d.destination_worksheet || '',
          signals: [],
          stages: [],
          error_message: d.error_message || '',
          created_at: d.upload_time,
          completed_at: d.completed_at,
          is_orphan_doc: true,
        }));

      setTasks([...jobsArr, ...orphanDocs]);
      setError(null);
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      inFlightRef.current = false;
      if (!silent) setLoading(false);
    }
  }, [compact]);

  useEffect(() => {
    fetchQueue(false);
  }, [fetchQueue, refreshKey]);

  // Live WebSocket updates for every queued/processing document & signal task
  useEffect(() => {
    let closed = false;
    const disposeWs = createReconnectingWebSocket(getWebSocketGlobalUrl, {
      onMessage: (evt) => {
        if (closed) return;
        try {
          const msg = JSON.parse(evt.data);
          if (!msg || !msg.document_id) return;

          const throttledFetch = () => {
            const now = Date.now();
            if (now - lastWsFetchRef.current >= 2500) {
              lastWsFetchRef.current = now;
              fetchQueue(true);
            }
          };

          if (msg.stage === 'uploaded' || msg.stage === 'completed' || msg.stage === 'error' || msg.stage === 'cancelled') {
            throttledFetch();
            return;
          }

          setTasks((prev) => {
            const idx = prev.findIndex((t) => String(t.document_id) === String(msg.document_id));
            if (idx === -1) {
              throttledFetch();
              return prev;
            }
            const updated = [...prev];
            const cur = updated[idx];
            const nextStatus =
              msg.status === 'failed'
                ? 'failed'
                : msg.stage === 'completed'
                  ? 'completed'
                  : msg.data?.job_status || 'processing';
            updated[idx] = {
              ...cur,
              status: nextStatus,
              current_stage: msg.stage,
              canonical_stage: msg.canonical_stage || msg.data?.canonical_stage || cur.canonical_stage,
              sync_status: msg.data?.sync_status || cur.sync_status,
              progress_percent: msg.data?.progress_percent ?? cur.progress_percent ?? 0,
              stages: [
                ...(cur.stages || []),
                {
                  stage: msg.stage,
                  canonical_stage: msg.canonical_stage,
                  status: msg.status,
                  message: msg.message,
                  timestamp: msg.timestamp,
                },
              ],
            };
            return updated;
          });
        } catch {
          // ignore ping/pong or non-JSON frames
        }
      },
    });

    return () => {
      closed = true;
      disposeWs();
    };
  }, [fetchQueue]);

  const hasActiveTasks = tasks.some((t) => t.status === 'queued' || t.status === 'processing');

  useEffect(() => {
    const timer = setInterval(() => {
      fetchQueue(true);
    }, hasActiveTasks ? 5500 : 25000);
    return () => clearInterval(timer);
  }, [fetchQueue, hasActiveTasks]);

  const handleCancel = async (e, jobId) => {
    e.stopPropagation();
    try {
      setBusyId(jobId);
      await cancelJob(jobId);
      await fetchQueue(true);
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setBusyId(null);
    }
  };

  const handleReprocess = async (e, docId) => {
    e.stopPropagation();
    try {
      setBusyId(`re_${docId}`);
      await processDocument(docId);
      await fetchQueue(true);
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setBusyId(null);
    }
  };

  const counts = {
    all: tasks.length,
    queued: tasks.filter((t) => getTaskStatusMeta(t).key === 'queued').length,
    processing: tasks.filter((t) => getTaskStatusMeta(t).key === 'processing').length,
    signals: tasks.filter(
      (t) =>
        (t.signals_detected || 0) > 0 ||
        (t.signals || []).length > 0 ||
        t.domain === 'railway_signaling' ||
        IMAGE_EXTS.has(String(t.file_type || '').toLowerCase())
    ).length,
    completed: tasks.filter((t) => getTaskStatusMeta(t).key === 'completed').length,
    failed: tasks.filter((t) => {
      const k = getTaskStatusMeta(t).key;
      return k === 'failed' || k === 'cancelled';
    }).length,
  };

  const filteredTasks = tasks.filter((t) => {
    const meta = getTaskStatusMeta(t);
    const isSignalTask =
      (t.signals_detected || 0) > 0 ||
      (t.signals || []).length > 0 ||
      t.domain === 'railway_signaling' ||
      IMAGE_EXTS.has(String(t.file_type || '').toLowerCase());

    if (filter === 'queued' && meta.key !== 'queued') return false;
    if (filter === 'processing' && meta.key !== 'processing') return false;
    if (filter === 'signals' && !isSignalTask) return false;
    if (filter === 'completed' && meta.key !== 'completed') return false;
    if (filter === 'failed' && meta.key !== 'failed' && meta.key !== 'cancelled') return false;

    if (search.trim()) {
      const q = search.trim().toLowerCase();
      const hay = [
        t.filename,
        t.current_stage,
        t.canonical_stage,
        meta.label,
        ...(t.signals || []).map((s) => `${s.signal_id} ${s.visible_light_color} ${s.verification_status}`),
      ]
        .join(' ')
        .toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  const visibleTasks = compact ? filteredTasks.slice(0, 6) : filteredTasks;

  return (
    <div className="card" style={{ marginBottom: 18 }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12, marginBottom: 14 }}>
        <div>
          <h3 className="card-title" style={{ marginBottom: 2 }}>{title}</h3>
          <div className="queue-meta-inline">
            <span>{counts.all} total</span>
            <span aria-hidden="true">·</span>
            <span>{counts.queued} queued</span>
            <span aria-hidden="true">·</span>
            <span>{counts.processing} active</span>
            <span aria-hidden="true">·</span>
            <span>{counts.signals} signal / image</span>
            <span aria-hidden="true">·</span>
            <span>{counts.completed} completed</span>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          {!compact && (
            <div style={{ position: 'relative', width: 210 }}>
              <Search size={13} color="var(--text-muted)" style={{ position: 'absolute', left: 10, top: '50%', transform: 'translateY(-50%)' }} />
              <input
                type="search"
                className="input"
                aria-label="Filter queue tasks"
                placeholder="Filter file, stage, signal..."
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                style={{ paddingLeft: 29, paddingTop: 6, paddingBottom: 6, fontSize: '0.8rem' }}
              />
            </div>
          )}
          <button
            type="button"
            className="btn btn-secondary btn-sm"
            onClick={() => fetchQueue(false)}
            disabled={loading}
          >
            <RefreshCw size={13} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
          {compact && (
            <Link to="/processing" className="btn btn-secondary btn-sm">
              Full Queue <ArrowRight size={13} />
            </Link>
          )}
        </div>
      </div>

      {/* Segmented Status Filter Bar */}
      <div style={{ marginBottom: 14 }}>
        <div className="segmented-bar" role="tablist" aria-label="Queue status filter">
          {[
            { id: 'all', label: `All (${counts.all})` },
            { id: 'queued', label: `Queued (${counts.queued})` },
            { id: 'processing', label: `In Progress (${counts.processing})` },
            { id: 'signals', label: `Signals (${counts.signals})` },
            { id: 'completed', label: `Completed (${counts.completed})` },
            { id: 'failed', label: `Failed (${counts.failed})` },
          ].map((tab) => (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={filter === tab.id}
              className={`segmented-btn ${filter === tab.id ? 'active' : ''}`}
              onClick={() => setFilter(tab.id)}
            >
              {tab.label}
            </button>
          ))}
        </div>
      </div>

      {error && <div className="alerts alert-danger" style={{ marginBottom: 12 }}>{error}</div>}

      {loading && tasks.length === 0 ? (
        <div className="empty-state" style={{ padding: '26px 16px' }}>Loading background task queue...</div>
      ) : visibleTasks.length === 0 ? (
        <div className="empty-state" style={{ padding: '28px 16px' }}>
          <p style={{ marginBottom: 10 }}>
            {tasks.length === 0
              ? 'No documents or signal tasks in the queue yet.'
              : 'No tasks match the current filter.'}
          </p>
          {tasks.length === 0 ? (
            <Link to="/upload" className="btn btn-primary btn-sm">Upload Documents or Signals</Link>
          ) : (
            <button type="button" className="btn btn-secondary btn-sm" onClick={() => { setFilter('all'); setSearch(''); }}>
              Clear Filter
            </button>
          )}
        </div>
      ) : (
        <div className="queue-list">
          {visibleTasks.map((task) => {
            const meta = getTaskStatusMeta(task);
            const StatusIcon = meta.icon;
            const ext = String(task.file_type || '').toLowerCase();
            const isImage = IMAGE_EXTS.has(ext);
            const signals = Array.isArray(task.signals) ? task.signals : [];
            const hasSignals = (task.signals_detected || 0) > 0 || signals.length > 0;
            const reviewNeededSignals = signals.filter((s) => s.verification_status === 'REVIEW_REQUIRED').length;
            const pct = Math.max(0, Math.min(100, Number(task.progress_percent ?? (meta.key === 'completed' ? 100 : 0))));
            const isSelected = selectedDocId && String(selectedDocId) === String(task.document_id);
            const duration = formatDurationMs(task.processing_time_ms, task.created_at, task.completed_at);
            const latestMsg = getLatestStageMessage(task);
            const syncLabel = String(task.sync_status || 'pending').replace(/_/g, ' ');

            return (
              <div
                key={task.id}
                className={`queue-row ${isSelected ? 'selected' : ''}`}
                onClick={() => onSelectDoc?.(String(task.document_id))}
                style={{ cursor: onSelectDoc ? 'pointer' : 'default' }}
              >
                {/* Row Header: File/Signal Title + Status Badges + Actions */}
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 12, flexWrap: 'wrap' }}>
                  <div style={{ display: 'flex', alignItems: 'flex-start', gap: 10, minWidth: 0, flex: '1 1 280px' }}>
                    <div
                      style={{
                        width: 32,
                        height: 32,
                        borderRadius: 7,
                        background: hasSignals ? 'var(--warning-bg)' : 'var(--bg-subtle)',
                        border: `1px solid ${hasSignals ? 'var(--warning-border)' : 'var(--glass-border)'}`,
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'center',
                        flexShrink: 0,
                        marginTop: 1,
                      }}
                    >
                      {hasSignals ? (
                        <Radio size={15} color="var(--warning-text)" />
                      ) : isImage ? (
                        <Image size={15} color="var(--primary)" />
                      ) : (
                        <FileText size={15} color="var(--primary)" />
                      )}
                    </div>

                    <div style={{ minWidth: 0 }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                        <span style={{ fontWeight: 600, fontSize: '0.88rem', color: 'var(--text-primary)' }}>
                          {task.filename || `Document #${task.document_id}`}
                        </span>
                        <span className={`badge ${meta.badgeClass}`}>
                          <StatusIcon size={12} /> {meta.label}
                        </span>
                        {hasSignals && (
                          <span className={`badge ${reviewNeededSignals > 0 ? 'badge-warning' : 'badge-success'}`}>
                            <Radio size={11} />
                            {signals.length || task.signals_detected} Signal{(signals.length || task.signals_detected) === 1 ? '' : 's'}
                            {reviewNeededSignals > 0 ? ' · Review Required' : ' · Verified'}
                          </span>
                        )}
                      </div>

                      <div className="queue-meta-inline" style={{ marginTop: 3 }}>
                        <span>Doc #{task.document_id}</span>
                        {task.file_size > 0 && (
                          <>
                            <span aria-hidden="true">·</span>
                            <span>{(task.file_size / 1024).toFixed(1)} KB</span>
                          </>
                        )}
                        <span aria-hidden="true">·</span>
                        <span>{task.page_count || 1}p</span>
                        <span aria-hidden="true">·</span>
                        <span>{task.records_extracted ?? 0} records</span>
                        <span aria-hidden="true">·</span>
                        <span>Excel: {syncLabel}</span>
                        {duration && (
                          <>
                            <span aria-hidden="true">·</span>
                            <span>{duration}</span>
                          </>
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Row Actions */}
                  <div style={{ display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
                    {onSelectDoc ? (
                      <button
                        type="button"
                        className="btn btn-secondary btn-sm"
                        onClick={(e) => { e.stopPropagation(); onSelectDoc(String(task.document_id)); }}
                      >
                        {isSelected ? 'Tracking' : 'Track'}
                      </button>
                    ) : (
                      <Link
                        to={`/processing?doc=${task.document_id}`}
                        className="btn btn-secondary btn-sm"
                        onClick={(e) => e.stopPropagation()}
                      >
                        Track
                      </Link>
                    )}
                    <Link
                      to={`/extracted-data?id=${task.document_id}`}
                      className="btn btn-secondary btn-sm"
                      onClick={(e) => e.stopPropagation()}
                    >
                      Inspect
                    </Link>
                    {(task.status === 'queued' || task.status === 'processing') && !task.is_orphan_doc ? (
                      <button
                        type="button"
                        className="btn btn-danger btn-sm"
                        disabled={busyId === task.id}
                        onClick={(e) => handleCancel(e, task.id)}
                      >
                        <XCircle size={12} /> Cancel
                      </button>
                    ) : (
                      <button
                        type="button"
                        className="btn btn-secondary btn-sm"
                        disabled={busyId === `re_${task.document_id}`}
                        onClick={(e) => handleReprocess(e, task.document_id)}
                        title="Reprocess task"
                      >
                        <Play size={12} /> Retry
                      </button>
                    )}
                  </div>
                </div>

                {/* Progress Bar & Live Stage Description */}
                <div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 10, fontSize: '0.76rem', color: 'var(--text-secondary)', marginBottom: 4 }}>
                    <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      <strong style={{ color: 'var(--text-primary)' }}>
                        {task.canonical_stage || (task.current_stage || 'UPLOADED').toUpperCase()}
                      </strong>
                      {latestMsg ? ` — ${latestMsg}` : ''}
                    </span>
                    <span style={{ fontWeight: 700, color: 'var(--text-primary)', fontVariantNumeric: 'tabular-nums', flexShrink: 0 }}>
                      {pct}%
                    </span>
                  </div>
                  <div className="progress-track" role="progressbar" aria-valuenow={pct} aria-valuemin={0} aria-valuemax={100}>
                    <div className={`progress-fill ${meta.progressClass}`} style={{ width: `${pct}%` }} />
                  </div>
                </div>

                {/* Detected Signals Detail Line (when railway signals exist) */}
                {signals.length > 0 && (
                  <div className="queue-meta-inline" style={{ paddingTop: 2 }}>
                    <strong style={{ color: 'var(--text-primary)' }}>Signals:</strong>
                    {signals.slice(0, 4).map((sig, sIdx) => (
                      <React.Fragment key={sig.id}>
                        {sIdx > 0 && <span aria-hidden="true">·</span>}
                        <span>
                          {sig.signal_id && sig.signal_id !== 'UNREAD' ? sig.signal_id : `Head ${sIdx + 1}`}:{' '}
                          <strong>{sig.visible_light_color}</strong> ({sig.illumination_status}, {Math.round((sig.confidence_score || 0) * 100)}%)
                        </span>
                      </React.Fragment>
                    ))}
                    {signals.length > 4 && <span>+{signals.length - 4} more</span>}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}
