import React, { useState, useEffect } from 'react';
import { Link } from 'react-router-dom';
import {
  FileText, CheckCircle2, Database, GitBranch, Table2,
  Clock, ArrowRight, Upload, Play, AlertCircle, RefreshCw
} from 'lucide-react';
import { getDashboardStats, listDocuments, processDocument } from '../services/api';

export default function Dashboard() {
  const [stats, setStats] = useState({
    total_documents: 0,
    processed_documents: 0,
    total_records: 0,
    total_diagrams: 0,
    total_tables: 0
  });
  const [recentDocs, setRecentDocs] = useState([]);
  const [loading, setLoading] = useState(true);
  const [processingId, setProcessingId] = useState(null);

  const fetchDashboardData = async () => {
    try {
      setLoading(true);
      const [statsData, docsData] = await Promise.all([
        getDashboardStats(),
        listDocuments()
      ]);
      setStats(statsData);
      setRecentDocs(docsData.slice(0, 6));
    } catch (err) {
      console.error('Failed to load dashboard data:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchDashboardData();
    const interval = setInterval(fetchDashboardData, 8000);
    return () => clearInterval(interval);
  }, []);

  const handleProcess = async (id) => {
    try {
      setProcessingId(id);
      await processDocument(id);
      fetchDashboardData();
    } catch (err) {
      alert('Error triggering process: ' + err.message);
    } finally {
      setProcessingId(null);
    }
  };

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Operational Dashboard</h1>
          <p className="page-subheading">Real-time multimodal ingestion, diagram recognition & automated Excel analytics</p>
        </div>
        <div style={{ display: 'flex', gap: '10px' }}>
          <button className="btn btn-secondary btn-sm" onClick={fetchDashboardData} disabled={loading}>
            <RefreshCw size={14} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
          <Link to="/upload" className="btn btn-primary">
            <Upload size={16} /> Upload Documents
          </Link>
        </div>
      </div>

      {/* KPI Stats */}
      <div className="grid-stats">
        <div className="card stat-card">
          <div className="stat-icon" style={{ backgroundColor: '#EFF6FF', color: '#2563EB' }}>
            <FileText size={24} />
          </div>
          <div>
            <div className="stat-value">{stats.total_documents}</div>
            <div className="stat-label">Total Documents</div>
          </div>
        </div>

        <div className="card stat-card">
          <div className="stat-icon" style={{ backgroundColor: '#ECFDF5', color: '#10B981' }}>
            <CheckCircle2 size={24} />
          </div>
          <div>
            <div className="stat-value">{stats.processed_documents}</div>
            <div className="stat-label">Processed Complete</div>
          </div>
        </div>

        <div className="card stat-card">
          <div className="stat-icon" style={{ backgroundColor: '#F5F3FF', color: '#7C3AED' }}>
            <Database size={24} />
          </div>
          <div>
            <div className="stat-value">{stats.total_records}</div>
            <div className="stat-label">Extracted Records</div>
          </div>
        </div>

        <div className="card stat-card">
          <div className="stat-icon" style={{ backgroundColor: '#FEF3C7', color: '#D97706' }}>
            <GitBranch size={24} />
          </div>
          <div>
            <div className="stat-value">{stats.total_diagrams}</div>
            <div className="stat-label">Diagrams & Symbols</div>
          </div>
        </div>

        <div className="card stat-card">
          <div className="stat-icon" style={{ backgroundColor: '#F0FDF4', color: '#15803D' }}>
            <Table2 size={24} />
          </div>
          <div>
            <div className="stat-value">{stats.total_tables}</div>
            <div className="stat-label">Tabular Datasets</div>
          </div>
        </div>
      </div>

      {/* Recent Documents Section */}
      <div className="card" style={{ marginBottom: '24px' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
          <h2 style={{ fontSize: '1.1rem', fontWeight: 600 }}>Recent Documents</h2>
          <Link to="/documents" style={{ display: 'flex', alignItems: 'center', gap: '4px', fontSize: '0.875rem', color: 'var(--primary)', textDecoration: 'none' }}>
            View All <ArrowRight size={14} />
          </Link>
        </div>

        {recentDocs.length === 0 ? (
          <div style={{ textAlign: 'center', padding: '32px 0', color: 'var(--text-muted)' }}>
            <FileText size={40} style={{ opacity: 0.3, marginBottom: '8px' }} />
            <p>No documents uploaded yet. Upload your first PDF or diagram image to begin.</p>
          </div>
        ) : (
          <div className="table-container">
            <table className="custom-table">
              <thead>
                <tr>
                  <th>Filename</th>
                  <th>Type</th>
                  <th>Pages</th>
                  <th>Status</th>
                  <th>Uploaded</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {recentDocs.map((doc) => (
                  <tr key={doc.id}>
                    <td style={{ fontWeight: 500 }}>{doc.filename}</td>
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
                      <div style={{ display: 'flex', gap: '8px' }}>
                        {doc.status !== 'completed' && doc.status !== 'processing' && (
                          <button
                            className="btn btn-secondary btn-sm"
                            onClick={() => handleProcess(doc.id)}
                            disabled={processingId === doc.id}
                          >
                            <Play size={12} /> {processingId === doc.id ? 'Starting...' : 'Process'}
                          </button>
                        )}
                        <Link to={`/processing?id=${doc.id}`} className="btn btn-secondary btn-sm">
                          Details
                        </Link>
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
