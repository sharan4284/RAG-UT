import React, { useState, useEffect, useRef } from 'react';
import { useSearchParams, Link } from 'react-router-dom';
import {
  Cpu, CheckCircle2, Clock, AlertCircle, Play,
  RefreshCw, ArrowRight, Table2, Database, Download,
  Radio, FileText, FileSpreadsheet
} from 'lucide-react';
import {
  listDocuments, getProcessingStatus, processDocument,
  getExcelDownloadUrl, getWebSocketProcessingUrl
} from '../services/api';

const PIPELINE_STAGES = [
  { key: 'document_identification', label: '1. Document Identification & Domain Strategy', desc: 'Detect format, classification (Banking, Railway Signalling, Spec)' },
  { key: 'text_extraction', label: '2. Text & OCR Extraction', desc: 'Extract paragraphs, headings, values, and scanned OCR passes' },
  { key: 'table_extraction', label: '3. Table & Matrix Extraction', desc: 'Detect tabular grids, row relationships, and numerical cells' },
  { key: 'diagram_analysis', label: '4. Diagram & Image Analysis (Vision AI)', desc: 'Analyze schematics, flowcharts, circuit nodes, and signal pathways' },
  { key: 'rag_chunking_embeddings', label: '5. RAG Chunking & Vector Embeddings', desc: 'Generate dense semantic vectors and index in vector store' },
  { key: 'structured_extraction', label: '6. Structured Domain Information Extraction', desc: 'Classify transactions, signal gears, components, and measurements' },
  { key: 'excel_generation', label: '7. Excel Mapping & Automated Workbook Generation', desc: 'Construct multi-worksheet spreadsheet with audit verification' },
  { key: 'local_excel_update', label: '8. Real-Time Local Excel Synchronization', desc: 'Insert verified rows directly into physical Excel workbook on disk' },
];

export default function Processing() {
  const [searchParams, setSearchParams] = useSearchParams();
  const selectedDocId = searchParams.get('id');

  const [documents, setDocuments] = useState([]);
  const [statusData, setStatusData] = useState(null);
  const [liveLogs, setLiveLogs] = useState([]);
  const [wsConnected, setWsConnected] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [localExcelPath, setLocalExcelPath] = useState('demo_data/Enterprise_Ledger.xlsx');
  const wsRef = useRef(null);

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
      console.error('Failed to load documents:', err);
    }
  };

  const fetchStatusFallback = async (id) => {
    if (!id) return;
    try {
      const data = await getProcessingStatus(id);
      setStatusData(data);
    } catch (err) {
      console.error('Error fetching status:', err);
    }
  };

  // ── WEBSOCKET REAL-TIME CONNECTION ──────────────────────────────────────
  useEffect(() => {
    if (!selectedDocId) return;

    fetchStatusFallback(selectedDocId);

    // Setup WebSocket
    const wsUrl = getWebSocketProcessingUrl(selectedDocId);
    let socket;
    try {
      socket = new WebSocket(wsUrl);
      wsRef.current = socket;

      socket.onopen = () => {
        setWsConnected(true);
      };

      socket.onmessage = (event) => {
        try {
          const payload = JSON.parse(event.data);
          if (payload.type === 'initial_state') {
            setStatusData(payload.data);
          } else {
            // Live broadcast event
            setStatusData(prev => {
              const currentStages = prev?.stages ? [...prev.stages] : [];
              const existingIdx = currentStages.findIndex(s => s.stage === payload.stage);
              const updatedStage = {
                stage: payload.stage,
                status: payload.status,
                message: payload.message,
                timestamp: new Date().toISOString()
              };

              if (existingIdx >= 0) {
                currentStages[existingIdx] = updatedStage;
              } else {
                currentStages.push(updatedStage);
              }

              return {
                document_id: payload.document_id,
                overall_status: payload.stage === 'pipeline_completed' ? 'completed' : (payload.status === 'failed' ? 'failed' : 'processing'),
                stages: currentStages
              };
            });

            if (payload.message) {
              setLiveLogs(prev => [
                {
                  stage: payload.stage,
                  status: payload.status,
                  message: payload.message,
                  time: new Date().toLocaleTimeString()
                },
                ...prev.slice(0, 19)
              ]);
            }
          }
        } catch (err) {
          console.debug('WS parse error:', err);
        }
      };

      socket.onclose = () => {
        setWsConnected(false);
      };

      socket.onerror = () => {
        setWsConnected(false);
      };
    } catch (err) {
      console.debug('WS init error, using HTTP polling fallback:', err);
    }

    return () => {
      if (socket) socket.close();
    };
  }, [selectedDocId]);

  const handleStartProcessing = async () => {
    if (!selectedDocId) return;
    try {
      setProcessing(true);
      await processDocument(selectedDocId, localExcelPath);
      await fetchStatusFallback(selectedDocId);
    } catch (err) {
      alert('Error triggering pipeline: ' + err.message);
    } finally {
      setProcessing(false);
    }
  };

  const getStageState = (stageKey) => {
    if (!statusData || !statusData.stages) return 'pending';
    const match = statusData.stages.find(s => s.stage === stageKey);
    if (!match) return 'pending';
    if (match.status === 'completed') return 'completed';
    if (match.status === 'started' || match.status === 'running') return 'running';
    if (match.status === 'failed') return 'failed';
    return 'pending';
  };

  const currentDoc = documents.find(d => String(d.id) === String(selectedDocId));

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Real-Time Extraction Pipeline</h1>
          <p className="page-subheading">
            Live execution status streamed across computer vision, table extraction, and local Excel automation
          </p>
        </div>
        <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
          <span className={`badge ${wsConnected ? 'badge-success' : 'badge-secondary'}`}>
            <Radio size={12} /> {wsConnected ? 'WebSocket Live' : 'HTTP Polling'}
          </span>
          {selectedDocId && (
            <button
              className="btn btn-primary"
              onClick={handleStartProcessing}
              disabled={processing || statusData?.overall_status === 'processing'}
            >
              <Play size={16} /> Run Pipeline
            </button>
          )}
        </div>
      </div>

      {/* Control Configuration Bar */}
      <div className="card" style={{ marginBottom: '20px', padding: '16px' }}>
        <div style={{ display: 'flex', gap: '16px', alignItems: 'center', flexWrap: 'wrap' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <label style={{ fontWeight: 600, fontSize: '0.85rem' }}>Target Document:</label>
            <select
              className="chat-input"
              style={{ minWidth: '320px' }}
              value={selectedDocId || ''}
              onChange={(e) => setSearchParams({ id: e.target.value })}
            >
              {documents.map((d) => (
                <option key={d.id} value={d.id}>
                  #{d.id} - {d.filename} ({d.status.toUpperCase()})
                </option>
              ))}
            </select>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flex: 1, minWidth: '320px' }}>
            <label style={{ fontWeight: 600, fontSize: '0.85rem', whiteSpace: 'nowrap' }}>
              Auto-Sync Local Excel:
            </label>
            <input
              type="text"
              className="chat-input"
              style={{ flex: 1 }}
              value={localExcelPath}
              onChange={(e) => setLocalExcelPath(e.target.value)}
              placeholder="e.g. demo_data/Enterprise_Ledger.xlsx"
            />
          </div>

          {statusData && (
            <span className={`badge badge-${statusData.overall_status}`}>
              Status: {statusData.overall_status}
            </span>
          )}
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 0.8fr', gap: '24px' }}>
        {/* Left: Stepper Pipeline */}
        <div className="card">
          <h2 style={{ fontSize: '1.05rem', fontWeight: 600, marginBottom: '20px' }}>
            Pipeline Execution Stages
          </h2>

          <div className="stepper">
            {PIPELINE_STAGES.map((stg, idx) => {
              const state = getStageState(stg.key);
              const stageLog = statusData?.stages?.find(s => s.stage === stg.key);

              return (
                <div key={stg.key} className={`step-item ${state}`}>
                  <div className="step-icon-wrap">
                    {state === 'completed' ? (
                      <CheckCircle2 size={18} />
                    ) : state === 'running' ? (
                      <RefreshCw size={18} className="animate-spin" />
                    ) : state === 'failed' ? (
                      <AlertCircle size={18} />
                    ) : (
                      <span>{idx + 1}</span>
                    )}
                  </div>
                  <div className="step-content">
                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                      <div className="step-title">{stg.label}</div>
                      <span className={`badge badge-${state}`}>{state}</span>
                    </div>
                    <div className="step-desc">{stg.desc}</div>
                    {stageLog?.message && (
                      <div style={{
                        marginTop: '6px',
                        fontSize: '0.8rem',
                        fontFamily: 'monospace',
                        color: 'var(--text-muted)',
                        backgroundColor: 'var(--bg-tertiary)',
                        padding: '4px 8px',
                        borderRadius: 'var(--radius-sm)',
                        display: 'inline-block'
                      }}>
                        Log: {stageLog.message}
                      </div>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Right: Live Telemetry & Quick Links */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
          <div className="card">
            <h3 style={{ fontSize: '1rem', fontWeight: 600, marginBottom: '14px', display: 'flex', alignItems: 'center', gap: '8px' }}>
              <Clock size={16} color="var(--primary)" />
              Live Telemetry Stream
            </h3>

            {liveLogs.length === 0 ? (
              <p style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>
                Waiting for pipeline events... Start processing to stream telemetry.
              </p>
            ) : (
              <div style={{ maxHeight: '360px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                {liveLogs.map((log, i) => (
                  <div
                    key={i}
                    style={{
                      padding: '8px 12px',
                      backgroundColor: 'var(--bg-tertiary)',
                      borderRadius: 'var(--radius-sm)',
                      fontSize: '0.8rem',
                      fontFamily: 'monospace',
                      borderLeft: log.status === 'completed' ? '3px solid var(--success)' : (log.status === 'failed' ? '3px solid var(--danger)' : '3px solid var(--primary)')
                    }}
                  >
                    <div style={{ display: 'flex', justifyContent: 'space-between', color: 'var(--text-muted)', marginBottom: '2px' }}>
                      <span>[{log.stage}]</span>
                      <span>{log.time}</span>
                    </div>
                    <div>{log.message}</div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Quick Actions Card */}
          {statusData?.overall_status === 'completed' && (
            <div className="card" style={{ backgroundColor: 'var(--primary-light)', borderColor: 'var(--primary)' }}>
              <h3 style={{ fontSize: '1rem', fontWeight: 600, color: 'var(--primary)', marginBottom: '12px' }}>
                Processing Complete
              </h3>
              <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
                <Link to={`/extracted-data?id=${selectedDocId}`} className="btn btn-secondary">
                  <Database size={14} /> Review Extracted Records
                </Link>
                <Link to={`/excel-automation?id=${selectedDocId}`} className="btn btn-primary">
                  <FileSpreadsheet size={14} /> Local Excel Automation Studio
                </Link>
                <a href={getExcelDownloadUrl(selectedDocId)} className="btn btn-secondary" download>
                  <Download size={14} /> Download Standalone Excel (.xlsx)
                </a>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
