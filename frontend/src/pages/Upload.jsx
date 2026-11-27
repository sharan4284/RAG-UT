import React, { useState, useRef } from 'react';
import { useNavigate } from 'react-router-dom';
import {
  UploadCloud, FileText, Image, CheckCircle2, AlertCircle,
  X, Play, ArrowRight, Loader2, FileSpreadsheet, Layers
} from 'lucide-react';
import { uploadFiles } from '../services/api';

export default function UploadPage() {
  const [selectedFiles, setSelectedFiles] = useState([]);
  const [isDragging, setIsDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [localExcelPath, setLocalExcelPath] = useState('demo_data/Enterprise_Ledger.xlsx');
  const [uploadedDocs, setUploadedDocs] = useState([]);
  const [error, setError] = useState(null);
  const fileInputRef = useRef(null);
  const navigate = useNavigate();

  const handleDragOver = (e) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = (e) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      appendFiles(Array.from(e.dataTransfer.files));
    }
  };

  const handleFileInput = (e) => {
    if (e.target.files && e.target.files.length > 0) {
      appendFiles(Array.from(e.target.files));
    }
  };

  const appendFiles = (newFiles) => {
    const valid = newFiles.filter(f => {
      const ext = f.name.toLowerCase().split('.').pop();
      return ['pdf', 'docx', 'doc', 'pptx', 'xlsx', 'xls', 'csv', 'jpg', 'jpeg', 'png', 'bmp', 'tiff', 'webp'].includes(ext);
    });

    if (valid.length < newFiles.length) {
      setError('Some files were ignored. Supported: PDF, DOCX, PPTX, XLSX, CSV, PNG, JPG, WEBP.');
    } else {
      setError(null);
    }

    setSelectedFiles(prev => [...prev, ...valid]);
  };

  const removeFile = (index) => {
    setSelectedFiles(prev => prev.filter((_, i) => i !== index));
  };

  const handleUploadAndProcess = async () => {
    if (selectedFiles.length === 0) return;
    setUploading(true);
    setError(null);
    setUploadProgress(0);

    try {
      const result = await uploadFiles(
        selectedFiles,
        (evt) => {
          if (evt.total) {
            setUploadProgress(Math.round((evt.loaded * 100) / evt.total));
          }
        },
        localExcelPath.trim() ? localExcelPath.trim() : null
      );
      setUploadedDocs(result);
      setSelectedFiles([]);
      if (result.length === 1) {
        navigate(`/processing?id=${result[0].id}`);
      }
    } catch (err) {
      setError(err.response?.data?.detail || err.message || 'Upload failed.');
    } finally {
      setUploading(false);
    }
  };

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Enterprise Document Ingestion</h1>
          <p className="page-subheading">
            Upload banking statements, railway signalling schematics, engineering specs, DOCX, PPTX, and tables
          </p>
        </div>
      </div>

      {error && (
        <div style={{
          backgroundColor: 'var(--danger-bg)',
          color: 'var(--danger-text)',
          border: '1px solid var(--danger-border)',
          borderRadius: 'var(--radius-md)',
          padding: '12px 16px',
          marginBottom: '20px',
          display: 'flex',
          alignItems: 'center',
          gap: '8px'
        }}>
          <AlertCircle size={18} />
          <span>{error}</span>
        </div>
      )}

      {/* Target Local Excel Path Bar */}
      <div className="card" style={{ marginBottom: '20px', padding: '16px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap' }}>
          <FileSpreadsheet size={20} color="#059669" />
          <label style={{ fontWeight: 600, fontSize: '0.9rem' }}>
            Auto-Sync Target Local Excel File:
          </label>
          <input
            type="text"
            className="chat-input"
            style={{ flex: 1, minWidth: '320px' }}
            value={localExcelPath}
            onChange={(e) => setLocalExcelPath(e.target.value)}
            placeholder="e.g. demo_data/Enterprise_Ledger.xlsx (updates in real-time)"
          />
        </div>
      </div>

      {/* Drag & Drop Area */}
      <div
        className={`dropzone ${isDragging ? 'active' : ''}`}
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        onDrop={handleDrop}
        onClick={() => fileInputRef.current?.click()}
      >
        <input
          type="file"
          ref={fileInputRef}
          style={{ display: 'none' }}
          multiple
          accept=".pdf,.docx,.doc,.pptx,.xlsx,.xls,.csv,.jpg,.jpeg,.png,.webp"
          onChange={handleFileInput}
        />
        <div className="dropzone-icon">
          <UploadCloud size={48} />
        </div>
        <h3 className="dropzone-title">Click to browse or drag and drop documents here</h3>
        <p className="dropzone-desc">
          Supports PDF, Scanned PDF, DOCX, PPTX, XLSX/CSV, PNG, JPG, and Technical Schematics
        </p>
      </div>

      {/* Selected Files Queue */}
      {selectedFiles.length > 0 && (
        <div style={{ marginTop: '24px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px' }}>
            <h3 style={{ fontSize: '1rem', fontWeight: 600 }}>Ready for Ingestion ({selectedFiles.length})</h3>
            <button
              className="btn btn-primary"
              onClick={handleUploadAndProcess}
              disabled={uploading}
            >
              {uploading ? (
                <>
                  <Loader2 size={16} className="animate-spin" /> Ingesting ({uploadProgress}%)...
                </>
              ) : (
                <>
                  <Play size={16} /> Upload & Start Processing
                </>
              )}
            </button>
          </div>

          <div className="upload-queue">
            {selectedFiles.map((file, idx) => (
              <div key={idx} className="upload-file-item">
                <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                  {file.name.endsWith('.pdf') ? (
                    <FileText size={24} color="#EF4444" />
                  ) : file.name.endsWith('.xlsx') || file.name.endsWith('.csv') ? (
                    <FileSpreadsheet size={24} color="#059669" />
                  ) : (
                    <Image size={24} color="#3B82F6" />
                  )}
                  <div>
                    <div style={{ fontWeight: 500, fontSize: '0.9rem' }}>{file.name}</div>
                    <div style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>
                      {(file.size / 1024).toFixed(1)} KB
                    </div>
                  </div>
                </div>
                {!uploading && (
                  <button
                    className="btn btn-secondary btn-sm"
                    onClick={(e) => { e.stopPropagation(); removeFile(idx); }}
                    title="Remove"
                  >
                    <X size={14} />
                  </button>
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Uploaded Confirmation */}
      {uploadedDocs.length > 0 && (
        <div className="card" style={{ marginTop: '24px', backgroundColor: 'var(--success-bg)', borderColor: 'var(--success-border)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px', color: 'var(--success-text)', marginBottom: '12px' }}>
            <CheckCircle2 size={24} />
            <h3 style={{ fontWeight: 600 }}>{uploadedDocs.length} Document(s) Uploaded & Processing Queued</h3>
          </div>
          <div style={{ display: 'flex', gap: '10px' }}>
            <button className="btn btn-primary" onClick={() => navigate('/documents')}>
              View Document Library <ArrowRight size={14} />
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
