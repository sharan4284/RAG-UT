import React, { useState, useEffect } from 'react';
import {
  Layers, Search, Cpu, Database, CheckCircle2,
  Sparkles, ArrowRight, CornerDownRight, FileText
} from 'lucide-react';
import { listDocuments, sendChatMessage } from '../services/api';

const RAG_STAGES = [
  { step: '01', name: 'Document Ingestion', desc: 'Accepts PDF, DOCX, PPTX, XLSX, Images and Scans' },
  { step: '02', name: 'Parsing & OCR', desc: 'Decomposes layout, digital text streams, and optical character matrices' },
  { step: '03', name: 'Table & Vision Extraction', desc: 'Maps table cells and computer vision diagram nodes/connections' },
  { step: '04', name: 'Intelligent Chunking', desc: '500-character semantic chunks with 60-character sliding boundary overlap' },
  { step: '05', name: 'Vector Embeddings', desc: 'Dense normalized feature vectors indexed in ChromaDB / Persistent Vector Store' },
  { step: '06', name: 'Hybrid Semantic Retrieval', desc: 'Cosine similarity vector query with metadata filtering & domain scoping' },
  { step: '07', name: 'Grounded Context Synthesis', desc: 'Extracts exact source document citations and page numbers' },
  { step: '08', name: 'Structured Excel Mapping', desc: 'Transforms verified extractions into multi-tab workbooks' }
];

export default function RagPipeline() {
  const [documents, setDocuments] = useState([]);
  const [selectedDocId, setSelectedDocId] = useState('');
  const [testQuery, setTestQuery] = useState('Operating voltage and maximum current');
  const [queryResult, setQueryResult] = useState(null);
  const [querying, setQuerying] = useState(false);

  useEffect(() => {
    loadDocs();
  }, []);

  const loadDocs = async () => {
    try {
      const docs = await listDocuments();
      setDocuments(docs);
      if (docs.length > 0) setSelectedDocId(docs[0].id);
    } catch (err) {
      console.error('Error fetching documents:', err);
    }
  };

  const runSemanticProbe = async () => {
    if (!testQuery.trim() || querying) return;
    try {
      setQuerying(true);
      const res = await sendChatMessage(
        testQuery,
        selectedDocId ? [Number(selectedDocId)] : null
      );
      setQueryResult(res);
    } catch (err) {
      alert('Retrieval failed: ' + err.message);
    } finally {
      setQuerying(false);
    }
  };

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">RAG Architecture & Semantic Retrieval Engine</h1>
          <p className="page-subheading">
            Dense vector indexation, chunk decomposition, and hybrid similarity search
          </p>
        </div>
      </div>

      {/* RAG Pipeline Architectural Stages */}
      <div className="card" style={{ marginBottom: '24px' }}>
        <h3 style={{ fontSize: '1.05rem', fontWeight: 600, marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
          <Layers size={18} color="var(--primary)" />
          End-to-End Retrieval Pipeline Blueprint
        </h3>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '16px' }}>
          {RAG_STAGES.map((s) => (
            <div
              key={s.step}
              style={{
                backgroundColor: 'var(--bg-tertiary)',
                padding: '16px',
                borderRadius: 'var(--radius-md)',
                borderLeft: '3px solid var(--primary)'
              }}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '6px' }}>
                <span style={{ fontSize: '0.75rem', fontWeight: 700, color: 'var(--primary)' }}>
                  STAGE {s.step}
                </span>
                <CheckCircle2 size={14} color="var(--success)" />
              </div>
              <div style={{ fontWeight: 600, fontSize: '0.9rem', marginBottom: '4px' }}>{s.name}</div>
              <div style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', lineHeight: '1.4' }}>{s.desc}</div>
            </div>
          ))}
        </div>
      </div>

      {/* Live Semantic Retrieval Probe */}
      <div className="card">
        <h3 style={{ fontSize: '1.05rem', fontWeight: 600, marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
          <Search size={18} color="var(--primary)" />
          Semantic Vector Probe & Retrieval Inspector
        </h3>

        <div style={{ display: 'flex', gap: '16px', flexWrap: 'wrap', marginBottom: '20px' }}>
          <div style={{ minWidth: '260px' }}>
            <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 600, marginBottom: '6px' }}>
              Vector Collection Scope:
            </label>
            <select
              className="chat-input"
              style={{ width: '100%' }}
              value={selectedDocId}
              onChange={(e) => setSelectedDocId(e.target.value)}
            >
              <option value="">All Documents (Global Vector DB)</option>
              {documents.map((d) => (
                <option key={d.id} value={d.id}>
                  #{d.id} - {d.filename}
                </option>
              ))}
            </select>
          </div>

          <div style={{ flex: 1, minWidth: '320px' }}>
            <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 600, marginBottom: '6px' }}>
              Semantic Search Query / Parameter:
            </label>
            <div style={{ display: 'flex', gap: '8px' }}>
              <input
                type="text"
                className="chat-input"
                style={{ flex: 1 }}
                value={testQuery}
                onChange={(e) => setTestQuery(e.target.value)}
                placeholder="Enter query to probe vector database..."
              />
              <button
                className="btn btn-primary"
                onClick={runSemanticProbe}
                disabled={querying || !testQuery.trim()}
              >
                {querying ? 'Searching...' : 'Search Vectors'}
              </button>
            </div>
          </div>
        </div>

        {/* Probe Results */}
        {queryResult && (
          <div style={{
            backgroundColor: 'var(--bg-tertiary)',
            padding: '20px',
            borderRadius: 'var(--radius-lg)',
            border: '1px solid var(--border-color)'
          }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <Sparkles size={16} color="var(--primary)" />
                <strong style={{ fontSize: '0.95rem' }}>Grounded Semantic Answer:</strong>
              </div>
              <span className="badge badge-success">
                Relevance: {(queryResult.confidence * 100).toFixed(0)}%
              </span>
            </div>

            <div style={{ whiteSpace: 'pre-line', fontSize: '0.925rem', lineHeight: '1.6', marginBottom: '16px' }}>
              {queryResult.answer}
            </div>

            {queryResult.sources && queryResult.sources.length > 0 && (
              <div style={{ borderTop: '1px solid var(--border-color)', paddingTop: '12px' }}>
                <strong style={{ fontSize: '0.85rem', color: 'var(--text-secondary)' }}>
                  Grounded Citation References:
                </strong>
                <ul style={{ paddingLeft: '20px', marginTop: '6px', fontSize: '0.85rem' }}>
                  {queryResult.sources.map((src, i) => (
                    <li key={i}>{src}</li>
                  ))}
                </ul>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
