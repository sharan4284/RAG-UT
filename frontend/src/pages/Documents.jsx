import React, { useState, useEffect } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import {
  FileText, Image, Search, Play, Trash2, Download,
  ExternalLink, Eye, RefreshCw, Database, GitBranch
} from 'lucide-react';
import { listDocuments, deleteDocument, processDocument, getExcelDownloadUrl } from '../services/api';

export default function Documents() {
  const [documents, setDocuments] = useState([]);
  const [search, setSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState('all');
  const [loading, setLoading] = useState(true);
  const [actionLoading, setActionLoading] = useState(null);
  const navigate = useNavigate();

  const loadDocuments = async () => {
    try {
      setLoading(true);
      const data = await listDocuments();
      setDocuments(data);
    } catch (err) {
      console.error('Failed to load documents:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadDocuments();
  }, []);

  const handleDelete = async (id, filename) => {
    if (!window.confirm(`Are you sure you want to delete ${filename}? This removes all extracted records and vector indices.`)) {
      return;
    }
    try {
      setActionLoading(id);
      await deleteDocument(id);
      setDocuments(prev => prev.filter(d => d.id !== id));
    } catch (err) {
      alert('Delete failed: ' + err.message);
    } finally {
      setActionLoading(null);
    }
  };

  const handleProcess = async (id) => {
    try {
      setActionLoading(id);
      await processDocument(id);
      navigate(`/processing?id=${id}`);
    } catch (err) {
      alert('Failed to trigger process: ' + err.message);
    } finally {
      setActionLoading(null);
    }
  };

  const filteredDocs = documents.filter(doc => {
    const matchSearch = doc.filename.toLowerCase().includes(search.toLowerCase());
    const matchStatus = statusFilter === 'all' || doc.status === statusFilter;
    return matchSearch && matchStatus;
  });

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Document Library</h1>
          <p className="page-subheading">Manage uploaded PDFs, images, technical drawings and review processing states</p>
        </div>
        <button className="btn btn-secondary btn-sm" onClick={loadDocuments} disabled={loading}>
          <RefreshCw size={14} className={loading ? 'animate-spin' : ''} /> Refresh
        </button>
      </div>

      {/* Filter and Search Bar */}
      <div className="card" style={{ marginBottom: '20px', padding: '16px' }}>
        <div style={{ display: 'flex', gap: '16px', flexWrap: 'wrap' }}>
          <div style={{ flex: 1, minWidth: '240px', position: 'relative' }}>
            <Search size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
            <input
              type="text"
              className="chat-input"
              style={{ width: '100%', paddingLeft: '36px' }}
              placeholder="Search documents by name..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
            />
          </div>
          <select
            className="chat-input"
            style={{ width: '180px' }}
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
          >
            <option value="all">All Statuses</option>
            <option value="completed">Completed</option>
            <option value="processing">Processing</option>
            <option value="uploaded">Uploaded / Queued</option>
            <option value="failed">Failed</option>
          </select>
        </div>
      </div>

      {/* Documents Table */}
      <div className="table-container">
        <table className="custom-table">
          <thead>
            <tr>
              <th>Document</th>
              <th>Format</th>
              <th>Pages</th>
              <th>Status</th>
              <th>Uploaded At</th>
              <th style={{ textAlign: 'right' }}>Actions</th>
            </tr>
          </thead>
          <tbody>
            {filteredDocs.length === 0 ? (
              <tr>
                <td colSpan="6" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                  No documents found matching criteria.
                </td>
              </tr>
            ) : (
              filteredDocs.map((doc) => (
                <tr key={doc.id}>
                  <td>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                      {doc.file_type === 'pdf' ? (
                        <FileText size={20} color="#EF4444" />
                      ) : (
                        <Image size={20} color="#3B82F6" />
                      )}
                      <div>
                        <div style={{ fontWeight: 600 }}>{doc.filename}</div>
                        <div style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>
                          {(doc.file_size / 1024).toFixed(1)} KB
                        </div>
                      </div>
                    </div>
                  </td>
                  <td>
                    <span className="badge badge-secondary">{doc.file_type.toUpperCase()}</span>
                  </td>
                  <td>{doc.page_count || 1}</td>
                  <td>
                    <span className={`badge badge-${doc.status}`}>{doc.status}</span>
                  </td>
                  <td style={{ color: 'var(--text-muted)', fontSize: '0.825rem' }}>
                    {new Date(doc.upload_time).toLocaleString()}
                  </td>
                  <td>
                    <div style={{ display: 'flex', gap: '6px', justifyContent: 'flex-end' }}>
                      {doc.status !== 'completed' && doc.status !== 'processing' && (
                        <button
                          className="btn btn-primary btn-sm"
                          onClick={() => handleProcess(doc.id)}
                          disabled={actionLoading === doc.id}
                          title="Run Processing Pipeline"
                        >
                          <Play size={12} /> Process
                        </button>
                      )}
                      <Link to={`/processing?id=${doc.id}`} className="btn btn-secondary btn-sm" title="View Stages">
                        <Eye size={12} />
                      </Link>
                      {doc.status === 'completed' && (
                        <>
                          <Link to={`/extracted-data?id=${doc.id}`} className="btn btn-secondary btn-sm" title="View Data">
                            <Database size={12} />
                          </Link>
                          <Link to={`/diagrams?id=${doc.id}`} className="btn btn-secondary btn-sm" title="Diagrams">
                            <GitBranch size={12} />
                          </Link>
                          <a
                            href={getExcelDownloadUrl(doc.id)}
                            className="btn btn-secondary btn-sm"
                            title="Download Excel"
                            download
                          >
                            <Download size={12} />
                          </a>
                        </>
                      )}
                      <button
                        className="btn btn-danger btn-sm"
                        onClick={() => handleDelete(doc.id, doc.filename)}
                        disabled={actionLoading === doc.id}
                        title="Delete"
                      >
                        <Trash2 size={12} />
                      </button>
                    </div>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}
