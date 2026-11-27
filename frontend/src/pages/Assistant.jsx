import React, { useState, useEffect, useRef } from 'react';
import {
  MessageSquare, Send, Bot, User, Sparkles,
  FileText, CornerDownRight, Loader2, ArrowRight
} from 'lucide-react';
import { listDocuments, sendChatMessage } from '../services/api';

const SUGGESTED_QUERIES = [
  'Extract all measurements and dimensions',
  'Identify all symbols in this document',
  'What are the connections between these components?',
  'Explain this diagram and its architecture',
  'Extract all tables and bill of materials',
  'List all components and part numbers'
];

export default function Assistant() {
  const [documents, setDocuments] = useState([]);
  const [selectedDocIds, setSelectedDocIds] = useState([]);
  const [input, setInput] = useState('');
  const [messages, setMessages] = useState([
    {
      sender: 'assistant',
      text: "Hello! I am your Multimodal RAG Assistant. I have indexed your uploaded technical PDFs, circuit schematics, engineering drawings, and tables. Ask me to extract measurements, explain diagrams, list components, or trace connection pathways.",
      sources: []
    }
  ]);
  const [loading, setLoading] = useState(false);
  const messagesEndRef = useRef(null);

  useEffect(() => {
    loadDocs();
  }, []);

  const loadDocs = async () => {
    try {
      const data = await listDocuments();
      setDocuments(data);
      if (data.length > 0) {
        setSelectedDocIds([data[0].id]);
      }
    } catch (err) {
      console.error('Failed to load documents for chat:', err);
    }
  };

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages]);

  const handleSend = async (queryText = null) => {
    const q = queryText || input;
    if (!q.trim() || loading) return;

    const userMsg = { sender: 'user', text: q };
    setMessages(prev => [...prev, userMsg]);
    if (!queryText) setInput('');
    setLoading(true);

    try {
      const res = await sendChatMessage(q, selectedDocIds);
      const botMsg = {
        sender: 'assistant',
        text: res.answer,
        sources: res.sources || [],
        confidence: res.confidence
      };
      setMessages(prev => [...prev, botMsg]);
    } catch (err) {
      setMessages(prev => [
        ...prev,
        {
          sender: 'assistant',
          text: 'Error processing inquiry: ' + (err.response?.data?.detail || err.message),
          sources: []
        }
      ]);
    } finally {
      setLoading(false);
    }
  };

  const toggleDocSelection = (id) => {
    setSelectedDocIds(prev =>
      prev.includes(id) ? prev.filter(x => x !== id) : [...prev, id]
    );
  };

  return (
    <div className="page-container">
      <div className="page-header-row">
        <div>
          <h1 className="page-title">Multimodal RAG Assistant</h1>
          <p className="page-subheading">
            Grounded technical Q&A across documents, diagrams, OCR text, and relational schemas
          </p>
        </div>
      </div>

      {/* Target Documents Multi-Select Bar */}
      <div className="card" style={{ marginBottom: '16px', padding: '14px 18px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap' }}>
          <span style={{ fontSize: '0.875rem', fontWeight: 600, color: 'var(--text-secondary)' }}>
            Knowledge Scope:
          </span>
          {documents.map((d) => {
            const isSelected = selectedDocIds.includes(d.id);
            return (
              <button
                key={d.id}
                className={`btn btn-sm ${isSelected ? 'btn-primary' : 'btn-secondary'}`}
                onClick={() => toggleDocSelection(d.id)}
                style={{ borderRadius: 'var(--radius-full)' }}
              >
                <FileText size={12} /> {d.filename}
              </button>
            );
          })}
          {selectedDocIds.length === 0 && (
            <span style={{ fontSize: '0.8rem', color: 'var(--text-muted)' }}>
              (Querying all documents across database)
            </span>
          )}
        </div>
      </div>

      {/* Chat Container */}
      <div className="chat-container">
        {/* Messages List */}
        <div className="chat-messages">
          {messages.map((m, idx) => (
            <div key={idx} className={`chat-bubble ${m.sender}`}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '6px' }}>
                {m.sender === 'assistant' ? (
                  <>
                    <Bot size={16} color="var(--primary)" />
                    <span style={{ fontWeight: 600, fontSize: '0.8rem', color: 'var(--primary)' }}>
                      RAG Engine
                    </span>
                    {m.confidence && (
                      <span className="badge badge-secondary" style={{ fontSize: '0.7rem' }}>
                        Conf: {(m.confidence * 100).toFixed(0)}%
                      </span>
                    )}
                  </>
                ) : (
                  <>
                    <User size={16} />
                    <span style={{ fontWeight: 600, fontSize: '0.8rem' }}>You</span>
                  </>
                )}
              </div>

              {/* Message text with basic Markdown formatting */}
              <div style={{ whiteSpace: 'pre-line' }}>{m.text}</div>

              {/* Source References */}
              {m.sources && m.sources.length > 0 && (
                <div className="chat-sources">
                  <strong>Source Citations:</strong>
                  <ul style={{ paddingLeft: '16px', marginTop: '4px' }}>
                    {m.sources.map((s, sIdx) => (
                      <li key={sIdx}>{s}</li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          ))}

          {loading && (
            <div className="chat-bubble assistant">
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', color: 'var(--text-muted)' }}>
                <Loader2 size={16} className="animate-spin" />
                <span>Searching vector store & analyzing context...</span>
              </div>
            </div>
          )}
          <div ref={messagesEndRef} />
        </div>

        {/* Suggested Queries Chips */}
        <div style={{
          padding: '8px 16px',
          backgroundColor: 'var(--bg-tertiary)',
          borderTop: '1px solid var(--border-color)',
          display: 'flex',
          gap: '8px',
          overflowX: 'auto'
        }}>
          {SUGGESTED_QUERIES.map((sq, sIdx) => (
            <button
              key={sIdx}
              className="btn btn-secondary btn-sm"
              onClick={() => handleSend(sq)}
              style={{ whiteSpace: 'nowrap', borderRadius: 'var(--radius-full)', fontSize: '0.75rem' }}
            >
              <Sparkles size={12} color="var(--primary)" /> {sq}
            </button>
          ))}
        </div>

        {/* Input Bar */}
        <div className="chat-input-bar">
          <input
            type="text"
            className="chat-input"
            placeholder="Ask questions about components, measurements, symbols, or diagrams..."
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') handleSend();
            }}
          />
          <button className="btn btn-primary" onClick={() => handleSend()} disabled={loading || !input.trim()}>
            <Send size={16} /> Send
          </button>
        </div>
      </div>
    </div>
  );
}
