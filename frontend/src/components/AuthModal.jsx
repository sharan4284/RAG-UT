import React, { useState } from 'react';
import { ShieldCheck, X, UserCheck } from 'lucide-react';
import { loginUser, registerUser, formatApiError } from '../services/api';

export default function AuthModal({ open, onClose, onSuccess }) {
  const [mode, setMode] = useState('login'); // login | register
  const [username, setUsername] = useState('');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState(null);

  if (!open) return null;

  const handleSubmit = async (e) => {
    e.preventDefault();
    try {
      setBusy(true);
      setError(null);
      let res;
      if (mode === 'register') {
        res = await registerUser({
          username: username.trim(),
          email: email.trim(),
          password,
        });
      } else {
        res = await loginUser({
          username_or_email: username.trim(),
          username: username.trim(),
          password,
        });
      }
      if (onSuccess) onSuccess(res);
      onClose();
    } catch (err) {
      setError(formatApiError(err));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      style={{
        position: 'fixed',
        inset: 0,
        zIndex: 95,
        background: 'rgba(15, 23, 42, 0.45)',
        backdropFilter: 'blur(8px)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        padding: 16,
      }}
      onClick={onClose}
    >
      <div
        className="card"
        role="dialog"
        aria-modal="true"
        aria-label={mode === 'login' ? 'Sign In to ExcelFlow' : 'Create Isolated User Account'}
        style={{ width: '100%', maxWidth: 420, boxShadow: '0 24px 60px rgba(15, 23, 42, 0.22)' }}
        onClick={(e) => e.stopPropagation()}
      >
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12 }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontWeight: 700, fontSize: '1.05rem' }}>
            <ShieldCheck size={18} color="var(--primary)" />
            {mode === 'login' ? 'Sign In to ExcelFlow' : 'Create Isolated User Account'}
          </div>
          <button className="btn btn-secondary btn-sm" aria-label="Close Auth Modal" onClick={onClose}><X size={14} /></button>
        </div>

        <p style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', marginBottom: 14 }}>
          Each signed-in user gets completely isolated documents, RAG vector namespaces, Excel workbooks, and sync history.
        </p>

        <div className="tabs" style={{ marginBottom: 14 }}>
          <button className={`tab ${mode === 'login' ? 'active' : ''}`} type="button" onClick={() => { setMode('login'); setError(null); }}>
            Sign In
          </button>
          <button className={`tab ${mode === 'register' ? 'active' : ''}`} type="button" onClick={() => { setMode('register'); setError(null); }}>
            Create Account
          </button>
        </div>

        {error && <div className="alerts alert-danger" style={{ marginBottom: 12 }}>{error}</div>}

        <form onSubmit={handleSubmit} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
          <div>
            <label htmlFor="auth-username-input" className="field-label">{mode === 'login' ? 'Username or Email' : 'Username'}</label>
            <input
              id="auth-username-input"
              aria-label={mode === 'login' ? 'Username or Email' : 'Username'}
              className="input"
              required
              value={username}
              onChange={(e) => setUsername(e.target.value)}
              placeholder={mode === 'login' ? 'alice@example.com or alice' : 'alice'}
            />
          </div>

          {mode === 'register' && (
            <div>
              <label htmlFor="auth-email-input" className="field-label">Email Address</label>
              <input
                id="auth-email-input"
                aria-label="Email Address"
                className="input"
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="alice@company.com"
              />
            </div>
          )}

          <div>
            <label htmlFor="auth-password-input" className="field-label">Password</label>
            <input
              id="auth-password-input"
              aria-label="Password"
              className="input"
              type="password"
              required
              minLength={6}
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              placeholder="Minimum 6 characters"
            />
          </div>

          <button className="btn btn-primary" type="submit" disabled={busy}>
            <UserCheck size={15} />
            {busy ? 'Authenticating...' : (mode === 'login' ? 'Sign In' : 'Create Account & Sign In')}
          </button>
        </form>
      </div>
    </div>
  );
}
