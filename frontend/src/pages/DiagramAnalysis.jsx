import React, { useState, useEffect } from 'react';
import { useSearchParams } from 'react-router-dom';
import {
  GitBranch, Image, Cpu, CheckCircle2, AlertCircle,
  RefreshCw, Layers, ArrowRight, Zap, Target
} from 'lucide-react';
import { listDocuments, getDocumentDiagrams } from '../services/api';

export default function DiagramAnalysis() {
  const [searchParams, setSearchParams] = useSearchParams();
  const selectedDocId = searchParams.get('id');

  const [documents, setDocuments] = useState([]);
  const [diagrams, setDiagrams] = useState([]);
  const [loading, setLoading] = useState(false);
  const [selectedDiagram, setSelectedDiagram] = useState(null);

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
      console.error('Error loading documents:', err);
    }
  };

  const loadDiagrams = async (docId) => {
    if (!docId) return;
    try {
      setLoading(true);
      const data = await getDocumentDiagrams(docId);
      setDiagrams(data);
      if (data.length > 0) {
        setSelectedDiagram(data[0]);
      } else {
        setSelectedDiagram(null);
      }
    } catch (err) {
      console.error('Error fetching diagrams:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (selectedDocId) {
      loadDiagrams(selectedDocId);
    }
  }, [selectedDocId]);

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Diagram & Visual Content Analysis</h1>
          <p className="page-subheading">
            Computer vision understanding of technical schematics, circuit nodes, flowcharts, and engineering symbols
          </p>
        </div>
      </div>

      {/* Document Selector */}
      <div className="card" style={{ marginBottom: '24px', padding: '16px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '16px' }}>
          <label style={{ fontWeight: 600, fontSize: '0.9rem' }}>Select Document:</label>
          <select
            className="chat-input"
            style={{ maxWidth: '400px' }}
            value={selectedDocId || ''}
            onChange={(e) => setSearchParams({ id: e.target.value })}
          >
            {documents.map((d) => (
              <option key={d.id} value={d.id}>
                #{d.id} - {d.filename}
              </option>
            ))}
          </select>
          <button className="btn btn-secondary btn-sm" onClick={() => loadDiagrams(selectedDocId)} disabled={loading}>
            <RefreshCw size={14} className={loading ? 'animate-spin' : ''} /> Reload
          </button>
        </div>
      </div>

      {loading ? (
        <div style={{ textAlign: 'center', padding: '60px 0', color: 'var(--text-muted)' }}>
          <RefreshCw size={32} className="animate-spin" style={{ margin: '0 auto 12px' }} />
          <p>Analyzing visual features with computer vision...</p>
        </div>
      ) : diagrams.length === 0 ? (
        <div className="card" style={{ textAlign: 'center', padding: '48px 0' }}>
          <GitBranch size={48} style={{ opacity: 0.3, margin: '0 auto 12px', color: 'var(--text-muted)' }} />
          <h3 style={{ fontSize: '1.1rem', fontWeight: 600 }}>No Diagrams or Visual Artifacts Detected</h3>
          <p style={{ color: 'var(--text-secondary)', maxWidth: '480px', margin: '8px auto 0' }}>
            Upload a technical PDF or schematic image containing circuit diagrams, flowcharts, or engineering drawings to see visual analysis.
          </p>
        </div>
      ) : (
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '24px' }}>
          {/* Left Column: Visual Gallery & Previews */}
          <div>
            <h3 style={{ fontSize: '1rem', fontWeight: 600, marginBottom: '16px' }}>
              Extracted Visual Artifacts ({diagrams.length})
            </h3>
            <div className="diagram-grid" style={{ gridTemplateColumns: 'repeat(auto-fill, minmax(240px, 1fr))' }}>
              {diagrams.map((diag, idx) => (
                <div
                  key={idx}
                  className="diagram-card"
                  style={{
                    cursor: 'pointer',
                    borderColor: selectedDiagram?.filename === diag.filename ? 'var(--primary)' : 'var(--border-color)',
                    boxShadow: selectedDiagram?.filename === diag.filename ? 'var(--shadow-md)' : 'none'
                  }}
                  onClick={() => setSelectedDiagram(diag)}
                >
                  <img src={diag.url} alt={diag.filename} className="diagram-img" />
                  <div className="diagram-body">
                    <div style={{ fontWeight: 600, fontSize: '0.85rem' }}>{diag.filename}</div>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: '6px' }}>
                      <span className="badge badge-secondary">{diag.analysis.diagram_type.replace(/_/g, ' ')}</span>
                      <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>
                        Conf: {(diag.analysis.confidence * 100).toFixed(0)}%
                      </span>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* Right Column: Deep Architectural Breakdown */}
          {selectedDiagram && (
            <div className="card">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ fontSize: '1.1rem', fontWeight: 600 }}>
                  Computer Vision Decomposition
                </h3>
                <span className="badge badge-success">
                  {selectedDiagram.analysis.diagram_type.toUpperCase()}
                </span>
              </div>

              {/* Summary Description */}
              <div style={{
                backgroundColor: 'var(--bg-tertiary)',
                padding: '12px 16px',
                borderRadius: 'var(--radius-md)',
                fontSize: '0.9rem',
                lineHeight: '1.6',
                marginBottom: '20px',
                borderLeft: '4px solid var(--primary)'
              }}>
                <strong>Semantic Synthesis:</strong> {selectedDiagram.analysis.description}
              </div>

              {/* Components List */}
              <div style={{ marginBottom: '20px' }}>
                <h4 style={{ fontSize: '0.95rem', fontWeight: 600, display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '10px' }}>
                  <Layers size={16} color="var(--primary)" />
                  Detected Nodes & Shapes ({selectedDiagram.analysis.components.length})
                </h4>
                <div style={{ maxHeight: '160px', overflowY: 'auto' }}>
                  <table className="custom-table">
                    <thead>
                      <tr>
                        <th>ID</th>
                        <th>Shape</th>
                        <th>Annotated Label</th>
                      </tr>
                    </thead>
                    <tbody>
                      {selectedDiagram.analysis.components.map((c) => (
                        <tr key={c.id}>
                          <td><strong>{c.id}</strong></td>
                          <td><span className="badge badge-secondary">{c.shape}</span></td>
                          <td>{c.label}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Connections List */}
              <div style={{ marginBottom: '20px' }}>
                <h4 style={{ fontSize: '0.95rem', fontWeight: 600, display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '10px' }}>
                  <Zap size={16} color="#D97706" />
                  Connections & Pathways ({selectedDiagram.analysis.connections.length})
                </h4>
                {selectedDiagram.analysis.connections.length === 0 ? (
                  <p style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>No explicit connection lines mapped.</p>
                ) : (
                  <div style={{ maxHeight: '140px', overflowY: 'auto' }}>
                    <table className="custom-table">
                      <thead>
                        <tr>
                          <th>Path ID</th>
                          <th>Flow</th>
                          <th>Type</th>
                        </tr>
                      </thead>
                      <tbody>
                        {selectedDiagram.analysis.connections.map((conn) => (
                          <tr key={conn.id}>
                            <td>{conn.id}</td>
                            <td><strong>{conn.from}</strong> → <strong>{conn.to}</strong></td>
                            <td><span className="badge badge-secondary">{conn.type}</span></td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>

              {/* Identified Symbols */}
              {selectedDiagram.analysis.symbols.length > 0 && (
                <div>
                  <h4 style={{ fontSize: '0.95rem', fontWeight: 600, display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '10px' }}>
                    <Target size={16} color="#059669" />
                    Technical Symbols ({selectedDiagram.analysis.symbols.length})
                  </h4>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                    {selectedDiagram.analysis.symbols.map((sym, idx) => (
                      <span key={idx} className="badge badge-success">
                        {sym.symbol_name} ({sym.designator})
                      </span>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
