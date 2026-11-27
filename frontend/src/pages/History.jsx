import React, { useState, useEffect } from 'react';
import { Clock, RefreshCw, CheckCircle2, AlertCircle, Play, Filter } from 'lucide-react';
import { getProcessingHistory } from '../services/api';

export default function History() {
  const [history, setHistory] = useState([]);
  const [loading, setLoading] = useState(true);
  const [filterStatus, setFilterStatus] = useState('all');

  const loadHistory = async () => {
    try {
      setLoading(true);
      const data = await getProcessingHistory(100);
      setHistory(data);
    } catch (err) {
      console.error('Error fetching processing history:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadHistory();
  }, []);

  const filtered = history.filter(h => filterStatus === 'all' || h.status === filterStatus);

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Audit Log & Processing History</h1>
          <p className="page-subheading">
            Chronological audit trail of multimodal ingestion, OCR tasks, vector indexing, and report generations
          </p>
        </div>
        <button className="btn btn-secondary btn-sm" onClick={loadHistory} disabled={loading}>
          <RefreshCw size={14} className={loading ? 'animate-spin' : ''} /> Refresh
        </button>
      </div>

      <div className="card" style={{ marginBottom: '20px', padding: '14px 18px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
          <Filter size={16} color="var(--text-secondary)" />
          <span style={{ fontSize: '0.875rem', fontWeight: 600 }}>Filter by Event Status:</span>
          <select
            className="chat-input"
            style={{ width: '160px' }}
            value={filterStatus}
            onChange={(e) => setFilterStatus(e.target.value)}
          >
            <option value="all">All Events</option>
            <option value="completed">Completed</option>
            <option value="started">Started</option>
            <option value="failed">Failed</option>
          </select>
        </div>
      </div>

      <div className="table-container">
        <table className="custom-table">
          <thead>
            <tr>
              <th style={{ width: '80px' }}>Log ID</th>
              <th>Doc ID</th>
              <th>Pipeline Stage</th>
              <th>Status</th>
              <th>Message / Telemetry</th>
              <th>Timestamp</th>
            </tr>
          </thead>
          <tbody>
            {loading ? (
              <tr>
                <td colSpan="6" style={{ textAlign: 'center', padding: '36px', color: 'var(--text-muted)' }}>
                  Loading event logs...
                </td>
              </tr>
            ) : filtered.length === 0 ? (
              <tr>
                <td colSpan="6" style={{ textAlign: 'center', padding: '36px', color: 'var(--text-muted)' }}>
                  No historical logs found.
                </td>
              </tr>
            ) : (
              filtered.map((item) => (
                <tr key={item.id}>
                  <td style={{ color: 'var(--text-muted)', fontSize: '0.8rem' }}>#{item.id}</td>
                  <td><strong>Doc #{item.document_id}</strong></td>
                  <td>
                    <span className="badge badge-secondary">{item.stage.replace(/_/g, ' ')}</span>
                  </td>
                  <td>
                    <span className={`badge badge-${item.status}`}>{item.status}</span>
                  </td>
                  <td style={{ fontSize: '0.85rem' }}>{item.message || '-'}</td>
                  <td style={{ color: 'var(--text-muted)', fontSize: '0.8rem' }}>
                    {new Date(item.timestamp).toLocaleString()}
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
