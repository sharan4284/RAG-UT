import React, { useState } from 'react';
import { Settings as SettingsIcon, Shield, Server, Cpu, Database, Save, Check } from 'lucide-react';

export default function SettingsPage() {
  const [apiKey, setApiKey] = useState(() => localStorage.getItem('openai_key') || '');
  const [embeddingModel, setEmbeddingModel] = useState('all-MiniLM-L6-v2');
  const [ocrEngine, setOcrEngine] = useState('pytesseract_opencv');
  const [excelTheme, setExcelTheme] = useState('navy_corporate');
  const [saved, setSaved] = useState(false);

  const handleSave = () => {
    localStorage.setItem('openai_key', apiKey);
    setSaved(true);
    setTimeout(() => setSaved(false), 3000);
  };

  return (
    <div className="page-container" style={{ maxWidth: '900px' }}>
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Platform Configuration</h1>
          <p className="page-subheading">
            Multimodal AI parameters, vector database preferences, and automated spreadsheet styling
          </p>
        </div>
        <button className="btn btn-primary" onClick={handleSave}>
          {saved ? <Check size={16} /> : <Save size={16} />}
          {saved ? 'Saved!' : 'Save Settings'}
        </button>
      </div>

      <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
        {/* Multimodal AI Settings */}
        <div className="card">
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginBottom: '16px' }}>
            <Cpu size={20} color="var(--primary)" />
            <h2 style={{ fontSize: '1.05rem', fontWeight: 600 }}>Multimodal AI & LLM Engine</h2>
          </div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
            <div>
              <label style={{ display: 'block', fontSize: '0.875rem', fontWeight: 600, marginBottom: '6px' }}>
                OpenAI API Key (Optional)
              </label>
              <input
                type="password"
                className="chat-input"
                style={{ width: '100%' }}
                placeholder="sk-..."
                value={apiKey}
                onChange={(e) => setApiKey(e.target.value)}
              />
              <p style={{ fontSize: '0.75rem', color: 'var(--text-muted)', marginTop: '4px' }}>
                If left empty, the built-in deterministic multimodal extraction engine and semantic RAG synthesizer operate completely autonomously offline.
              </p>
            </div>

            <div>
              <label style={{ display: 'block', fontSize: '0.875rem', fontWeight: 600, marginBottom: '6px' }}>
                Dense Semantic Embedding Model
              </label>
              <select
                className="chat-input"
                style={{ width: '100%' }}
                value={embeddingModel}
                onChange={(e) => setEmbeddingModel(e.target.value)}
              >
                <option value="all-MiniLM-L6-v2">all-MiniLM-L6-v2 (Default - Fast & High Accuracy)</option>
                <option value="paraphrase-multilingual">paraphrase-multilingual-MiniLM-L12-v2</option>
                <option value="dense-hash-offline">Built-in Dense Semantic Feature Hasher</option>
              </select>
            </div>
          </div>
        </div>

        {/* Computer Vision & OCR */}
        <div className="card">
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginBottom: '16px' }}>
            <Server size={20} color="#10B981" />
            <h2 style={{ fontSize: '1.05rem', fontWeight: 600 }}>Computer Vision & OCR Engine</h2>
          </div>
          <div>
            <label style={{ display: 'block', fontSize: '0.875rem', fontWeight: 600, marginBottom: '6px' }}>
              Vision Processing Pipeline
            </label>
            <select
              className="chat-input"
              style={{ width: '100%' }}
              value={ocrEngine}
              onChange={(e) => setOcrEngine(e.target.value)}
            >
              <option value="pytesseract_opencv">OpenCV + PyMuPDF + Tesseract (Hybrid)</option>
              <option value="opencv_morphological">OpenCV Contour & Hough Line Feature Decomposition</option>
            </select>
            <p style={{ fontSize: '0.75rem', color: 'var(--text-muted)', marginTop: '4px' }}>
              Utilizes adaptive thresholding, Canny edge detection, Hough transforms, and contour polygon approximation.
            </p>
          </div>
        </div>

        {/* Excel Generator */}
        <div className="card">
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginBottom: '16px' }}>
            <Database size={20} color="#F59E0B" />
            <h2 style={{ fontSize: '1.05rem', fontWeight: 600 }}>Automated Excel Generation Preferences</h2>
          </div>
          <div>
            <label style={{ display: 'block', fontSize: '0.875rem', fontWeight: 600, marginBottom: '6px' }}>
              Corporate Styling Palette
            </label>
            <select
              className="chat-input"
              style={{ width: '100%' }}
              value={excelTheme}
              onChange={(e) => setExcelTheme(e.target.value)}
            >
              <option value="navy_corporate">Executive Navy (#1E3A8A) with Emerald Confidence Fills</option>
              <option value="slate_modern">Slate Gray & Emerald</option>
            </select>
          </div>
        </div>
      </div>
    </div>
  );
}
