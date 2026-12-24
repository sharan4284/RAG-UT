import React, { useState, useEffect } from 'react';
import { Link } from 'react-router-dom';
import {
  Cpu, Search, RefreshCw, Database, CheckCircle2, Clock, AlertCircle, Layers
} from 'lucide-react';
import {
  getDetailedHealth, listDocuments, getProcessingStatus,
  getDocumentRagContext, queryDocumentRag, formatApiError
} from '../services/api';

const CANONICAL_STAGES = [
  'uploaded', 'validating', 'reading', 'ocr', 'table_extraction', 'vision_analysis',
  'chunking', 'embeddings', 'vector_storage', 'retrieval', 'structured_extraction',
  'validation', 'excel_mapping', 'excel_writing', 'workbook_saving', 'cell_verification', 'completed'
];

export default function RagProcessingPage() {
  const [health, setHealth] = useState(null);
  const [documents, setDocuments] = useState([]);
  const [selectedId, setSelectedId] = useState('');
  const [statusInfo, setStatusInfo] = useState(null);
  const [ragContext, setRagContext] = useState(null);
  const [queryText, setQueryText] = useState('');
  const [crossDoc, setCrossDoc] = useState(false);
  const [chunkTypeFilter, setChunkTypeFilter] = useState('all');
  const [pageFilter, setPageFilter] = useState('');
  const [queryResult, setQueryResult] = useState(null);
  const [searching, setSearching] = useState(false);
  const [error, setError] = useState(null);

  const loadBase = async () => {
    try {
      setError(null);
      const [h, docs] = await Promise.all([getDetailedHealth(), listDocuments()]);
      setHealth(h);
      setDocuments(docs);
      if (!selectedId && docs.length > 0) {
        setSelectedId(String(docs[0].id));
      }
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  const loadDocRag = async (docId) => {
    if (!docId) return;
    try {
      const [st, ctx] = await Promise.all([
        getProcessingStatus(docId),
        getDocumentRagContext(docId).catch(() => null),
      ]);
      setStatusInfo(st);
      setRagContext(ctx);
      setQueryResult(null);
    } catch (err) {
      setError(formatApiError(err));
    }
  };

  useEffect(() => {
    loadBase();
  }, []);

  useEffect(() => {
    if (selectedId) loadDocRag(selectedId);
  }, [selectedId]);

  const handleQuery = async (e) => {
    e.preventDefault();
    if (!selectedId || !queryText.trim()) return;
    try {
      setSearching(true);
      setError(null);
      const parsedPage = Number.parseInt(String(pageFilter || '').trim(), 10);
      const res = await queryDocumentRag(selectedId, {
        query: queryText.trim(),
        top_k: 6,
        cross_document: crossDoc,
        ...(chunkTypeFilter && chunkTypeFilter !== 'all' ? { chunk_type: chunkTypeFilter } : {}),
        ...(Number.isFinite(parsedPage) && parsedPage > 0 ? { page_number: parsedPage } : {}),
      });
      setQueryResult(res);
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setSearching(false);
    }
  };

  const completedStages = new Map();
  for (const s of statusInfo?.stages || []) {
    completedStages.set(s.stage, s);
  }

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">RAG Processing & Vector Intelligence</h2>
          <p className="page-desc">
            Inspect structure-aware chunks, dense semantic embeddings, persistent ChromaDB vectors, and hybrid BM25 + vector retrieval.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
          <select id="rag-doc-select" name="rag_document_id" aria-label="Select Document for RAG Inspection" className="input" value={selectedId} onChange={(e) => setSelectedId(e.target.value)} style={{ width: 260 }}>
            <option value="">-- Select Document --</option>
            {documents.map((d) => (
              <option key={d.id} value={d.id}>#{d.id} · {d.filename}</option>
            ))}
          </select>
          <button className="btn btn-secondary" onClick={() => { loadBase(); if (selectedId) loadDocRag(selectedId); }}>
            <RefreshCw size={15} /> Refresh
          </button>
        </div>
      </div>

      {error && <div className="alerts alert-danger">{error}</div>}

      {/* RAG Infrastructure KPIs */}
      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-label">Vector Database</div>
          <div className="kpi-value" style={{ fontSize: '1.15rem' }}>{health?.rag_engine?.vector_db || 'ChromaDB'}</div>
          <div className="kpi-sub">Status: {health?.rag_engine?.status || '—'} · Collection: {health?.rag_engine?.collection || 'excelflow_document_chunks'}</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Embedding Model</div>
          <div className="kpi-value" style={{ fontSize: '1.15rem' }}>{health?.rag_engine?.embedding_model || 'all-MiniLM-L6-v2'}</div>
          <div className="kpi-sub">{health?.rag_engine?.dimension || 384}-d dense vectors + BM25 hybrid</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Total Stored Vectors</div>
          <div className="kpi-value">
            {health?.rag_engine?.indexed_vectors >= 0
              ? health.rag_engine.indexed_vectors
              : (health?.rag_engine?.status === 'READY' ? 'Ready' : '—')}
          </div>
          <div className="kpi-sub">Persistent across server restarts</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Document Chunks</div>
          <div className="kpi-value">{ragContext?.chunks_count ?? 0}</div>
          <div className="kpi-sub">{ragContext?.retrieval_logs?.length ?? 0} contextual retrievals logged</div>
        </div>
      </div>

      {/* Live / Persisted 17-Stage RAG Pipeline Stepper */}
      {selectedId && (
        <div className="card" style={{ marginBottom: 18 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12, flexWrap: 'wrap', gap: 8 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <Cpu size={17} color="var(--primary)" />
              <span className="card-title" style={{ marginBottom: 0 }}>Real-Time RAG Pipeline Stages (Doc #{selectedId})</span>
            </div>
            <Link to={`/extracted-data?id=${selectedId}`} className="btn btn-secondary btn-sm">
              Open in Extracted Data
            </Link>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(225px, 1fr))', gap: 10 }}>
            {CANONICAL_STAGES.map((st) => {
              const info = completedStages.get(st);
              const badgeCls = !info
                ? 'badge-neutral'
                : info.status === 'completed'
                ? 'badge-success'
                : info.status === 'failed'
                ? 'badge-danger'
                : 'badge-warning';
              return (
                <div key={st} style={{ padding: '10px 12px', borderRadius: 8, border: '1px solid var(--glass-border)', background: 'var(--bg-subtle)', fontSize: '0.78rem', overflow: 'hidden', minWidth: 0 }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                    <strong style={{ fontFamily: 'monospace', fontSize: '0.71rem', wordBreak: 'break-word' }}>{st.toUpperCase()}</strong>
                    <span className={`badge ${badgeCls}`} style={{ flexShrink: 0 }}>
                      {info?.status === 'completed' ? <CheckCircle2 size={10} /> : info?.status === 'failed' ? <AlertCircle size={10} /> : <Clock size={10} />}
                      {info?.status || 'pending'}
                    </span>
                  </div>
                  {info?.message && (
                    <div style={{ color: 'var(--text-muted)', marginTop: 4, fontSize: '0.72rem', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={info.message}>
                      {info.message}
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Hybrid Semantic Retrieval Tester */}
      <div className="card" style={{ marginBottom: 18 }}>
        <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <Search size={16} color="var(--primary)" /> Semantic & Hybrid Retrieval Workbench
        </div>
        {!selectedId ? (
          <div className="empty-state">Upload a document first to query its vector index.</div>
        ) : (
          <>
            <form onSubmit={handleQuery} style={{ display: 'flex', gap: 10, flexWrap: 'wrap', alignItems: 'center' }}>
              <input
                id="rag-query-input"
                name="rag_query"
                aria-label="Semantic and hybrid retrieval query"
                className="input"
                style={{ flex: 1, minWidth: 240 }}
                value={queryText}
                onChange={(e) => setQueryText(e.target.value)}
                placeholder="Ask or search extracted evidence (e.g. 'signal ratings', 'debit total balance', 'unit price')..."
              />
              <select
                aria-label="Filter by chunk type"
                className="input"
                style={{ width: 'auto', minWidth: 140 }}
                value={chunkTypeFilter}
                onChange={(e) => setChunkTypeFilter(e.target.value)}
              >
                <option value="all">All Chunk Types</option>
                <option value="section">Sections</option>
                <option value="table">Tables</option>
                <option value="signal">Signals</option>
              </select>
              <input
                type="number"
                min={1}
                aria-label="Filter by page number"
                className="input"
                style={{ width: 105 }}
                value={pageFilter}
                onChange={(e) => setPageFilter(e.target.value)}
                placeholder="Page #"
              />
              <label htmlFor="rag-cross-doc" style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: '0.82rem', color: 'var(--text-secondary)', cursor: 'pointer' }}>
                <input id="rag-cross-doc" name="cross_doc" type="checkbox" checked={crossDoc} onChange={(e) => setCrossDoc(e.target.checked)} />
                All docs
              </label>
              <button type="submit" className="btn btn-primary" disabled={searching || !queryText.trim()}>
                {searching ? 'Retrieving...' : 'Run Hybrid Retrieval'}
              </button>
            </form>

            {queryResult && (
              <div style={{ marginTop: 14, padding: 14, borderRadius: 10, border: '1px solid var(--primary-border)', background: 'var(--primary-tint)' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 8, flexWrap: 'wrap', gap: 8 }}>
                  <strong>{queryResult.retrieval_strategy} · Provider: {queryResult.analysis_provider}</strong>
                  <span className="badge badge-success">{queryResult.retrieved_count} ranked chunk(s)</span>
                </div>
                <pre style={{ whiteSpace: 'pre-wrap', fontSize: '0.8rem', marginBottom: 10, color: 'var(--text-primary)' }}>
                  {queryResult.grounded_answer}
                </pre>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                  {(queryResult.results || []).map((hit) => (
                    <div key={hit.vector_id} style={{ background: '#FFFFFF', borderRadius: 8, padding: 10, border: '1px solid var(--glass-border)', fontSize: '0.8rem' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', flexWrap: 'wrap', gap: 6, marginBottom: 4 }}>
                        <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
                          <span className="meta-tag">{hit.chunk_type}</span>
                          <strong>{hit.source_ref || `Page ${hit.page_number}`}</strong>
                        </div>
                        <span style={{ fontFamily: 'monospace', color: 'var(--text-muted)', fontSize: '0.75rem' }}>
                          cos={hit.cosine_score} · bm25={hit.bm25_score} · rrf={hit.rrf_score}
                        </span>
                      </div>
                      <pre style={{ whiteSpace: 'pre-wrap', fontFamily: 'inherit', color: 'var(--text-secondary)', margin: 0 }}>
                        {hit.content}
                      </pre>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </>
        )}
      </div>

      {/* Structure-Aware Chunks & Retrieval Audit */}
      {ragContext && (
        <div className="two-col">
          <div className="card">
            <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <Layers size={16} color="var(--primary)" /> Structure-Aware Chunks ({ragContext.chunks_count})
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8, maxHeight: 420, overflowY: 'auto' }}>
              {(ragContext.chunks || []).map((chk) => (
                <div key={chk.vector_id} style={{ padding: 10, borderRadius: 8, border: '1px solid var(--glass-border)', background: 'var(--bg-subtle)', fontSize: '0.78rem' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 4, flexWrap: 'wrap', gap: 6 }}>
                    <div style={{ display: 'flex', gap: 6 }}>
                      <span className="meta-tag">{chk.chunk_type}</span>
                      <strong>Page {chk.page_number} · {chk.table_title || chk.section_heading}</strong>
                    </div>
                    <span style={{ fontFamily: 'monospace', color: 'var(--text-muted)' }}>
                      {chk.vector_id} · {chk.embedding_dim}d
                    </span>
                  </div>
                  <pre style={{ whiteSpace: 'pre-wrap', fontFamily: 'inherit', color: 'var(--text-secondary)', margin: 0 }}>
                    {chk.content.slice(0, 340)}
                  </pre>
                </div>
              ))}
            </div>
          </div>

          <div className="card">
            <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <Database size={16} color="var(--primary)" /> Retrieval & Grounding Logs ({ragContext.retrieval_logs?.length || 0})
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8, maxHeight: 420, overflowY: 'auto' }}>
              {(ragContext.retrieval_logs || []).map((lg) => (
                <div key={lg.id} style={{ padding: 10, borderRadius: 8, border: '1px solid var(--glass-border)', background: 'var(--bg-subtle)', fontSize: '0.78rem' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 4 }}>
                    <strong>{lg.query_text}</strong>
                    <span className="badge badge-success">{lg.retrieved_count} hits</span>
                  </div>
                  <div style={{ color: 'var(--text-secondary)' }}>{lg.context_summary}</div>
                  <div style={{ fontSize: '0.72rem', color: 'var(--text-muted)', marginTop: 4 }}>
                    Strategy: {lg.retrieval_strategy} · Provider: {lg.analysis_provider}
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
