import React, { useState, useEffect } from 'react';
import { Save, FolderOpen, RefreshCw, Trash2 } from 'lucide-react';
import {
  getUserSettings, updateUserSettings, browseExcelDialog, clearWorkspace,
  getEffectiveApiOrigin, setRuntimeApiUrl, formatApiError
} from '../services/api';

export default function SettingsPage() {
  const [form, setForm] = useState({
    operating_mode: 'auto',
    default_workbook_path: '',
    default_worksheet_name: 'Extracted_Data',
    separate_worksheet_per_doc: true,
    duplicate_handling: 'update_existing',
    create_missing_columns: true,
    auto_sync_desktop: true,
    auto_sync_online: true,
  });
  const [workbookName, setWorkbookName] = useState('');
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [banner, setBanner] = useState(null);
  const [confirmReset, setConfirmReset] = useState(false);
  const [includeDatasetsReset, setIncludeDatasetsReset] = useState(false);
  const [resetting, setResetting] = useState(false);
  const [apiOriginInput, setApiOriginInput] = useState(() => getEffectiveApiOrigin());

  const loadSettings = async () => {
    try {
      setLoading(true);
      const data = await getUserSettings();
      setForm({
        operating_mode: data.operating_mode || 'auto',
        default_workbook_path: data.default_workbook_path || '',
        default_worksheet_name: data.default_worksheet_name || 'Extracted_Data',
        separate_worksheet_per_doc: Boolean(data.separate_worksheet_per_doc),
        duplicate_handling: data.duplicate_handling || 'update_existing',
        create_missing_columns: data.create_missing_columns !== false,
        auto_sync_desktop: data.auto_sync_desktop !== false,
        auto_sync_online: Boolean(data.auto_sync_online),
      });
      setWorkbookName(data.default_workbook_name || '');
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadSettings();
  }, []);

  const handleBrowseDefault = async () => {
    try {
      setSaving(true);
      const res = await browseExcelDialog();
      if (!res.cancelled) {
        setForm((prev) => ({
          ...prev,
          default_workbook_path: res.file_path,
          default_worksheet_name: res.active_worksheet || prev.default_worksheet_name,
        }));
        setWorkbookName(res.workbook_name);
        setBanner({ type: 'info', text: `Selected "${res.workbook_name}" as default target workbook.` });
      } else {
        setBanner({
          type: 'info',
          text: res.message || 'OS native file dialog is unavailable in cloud containers. Use Browse Workbooks on the Excel Connection page or paste a workspace path.',
        });
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSaving(false);
    }
  };

  const handleSave = async (e) => {
    e.preventDefault();
    try {
      setSaving(true);
      setBanner(null);
      const updated = await updateUserSettings({
        operating_mode: form.operating_mode,
        default_workbook_path: form.default_workbook_path || null,
        default_worksheet_name: form.default_worksheet_name || 'Extracted_Data',
        separate_worksheet_per_doc: form.separate_worksheet_per_doc,
        duplicate_handling: form.duplicate_handling,
        create_missing_columns: form.create_missing_columns,
        auto_sync_desktop: form.auto_sync_desktop,
        auto_sync_online: form.auto_sync_online,
      });
      setWorkbookName(updated.default_workbook_name || '');
      setBanner({ type: 'success', text: 'Automation preferences saved successfully.' });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSaving(false);
    }
  };

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Automation Settings</h2>
          <p className="page-desc">
            Configure operating mode, default Microsoft Excel target, worksheet routing, duplicate detection, and schema rules.
          </p>
        </div>
        <button className="btn btn-secondary" onClick={loadSettings} disabled={loading}>
          <RefreshCw size={15} /> Reload
        </button>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      <form onSubmit={handleSave} className="card" style={{ maxWidth: 820, display: 'flex', flexDirection: 'column', gap: 20 }}>
        <div>
          <label className="field-label" style={{ marginBottom: 8 }}>Operating Mode</label>
          <div className="two-col" style={{ gap: 12 }}>
            <label
              style={{
                padding: 14,
                borderRadius: 8,
                border: form.operating_mode === 'auto' ? '1.5px solid var(--primary)' : '1px solid var(--border)',
                background: form.operating_mode === 'auto' ? '#F8FAFF' : 'var(--bg-surface)',
                cursor: 'pointer',
              }}
            >
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontWeight: 600 }}>
                <input
                  type="radio"
                  name="operating_mode"
                  checked={form.operating_mode === 'auto'}
                  onChange={() => setForm({ ...form, operating_mode: 'auto' })}
                />
                Automatic Mode (Recommended)
              </div>
              <div style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', marginTop: 6 }}>
                Automatically extracts tables, signals, and fields and updates your connected Microsoft Excel workbook right after upload.
              </div>
            </label>

            <label
              style={{
                padding: 14,
                borderRadius: 8,
                border: form.operating_mode === 'review' ? '1.5px solid var(--primary)' : '1px solid var(--border)',
                background: form.operating_mode === 'review' ? '#F8FAFF' : 'var(--bg-surface)',
                cursor: 'pointer',
              }}
            >
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontWeight: 600 }}>
                <input
                  type="radio"
                  name="operating_mode"
                  checked={form.operating_mode === 'review'}
                  onChange={() => setForm({ ...form, operating_mode: 'review' })}
                />
                Review Mode
              </div>
              <div style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', marginTop: 6 }}>
                Extracts structured data for inspection & editing on the Extracted Data screen; waits until you click Update Excel.
              </div>
            </label>
          </div>
        </div>

        <div className="two-col" style={{ gap: 14 }}>
          <div>
            <label className="field-label">Default Microsoft Excel Workbook</label>
            <div style={{ display: 'flex', gap: 8 }}>
              <input
                className="input"
                value={form.default_workbook_path}
                onChange={(e) => setForm({ ...form, default_workbook_path: e.target.value })}
                placeholder="No default workbook connected"
              />
              <button type="button" className="btn btn-secondary" onClick={handleBrowseDefault} disabled={saving}>
                <FolderOpen size={14} /> Browse
              </button>
            </div>
            {workbookName && (
              <div style={{ fontSize: '0.78rem', color: 'var(--text-muted)', marginTop: 4 }}>
                Workbook: {workbookName}
              </div>
            )}
          </div>

          <div>
            <label className="field-label">Default Worksheet Tab</label>
            <input
              className="input"
              value={form.default_worksheet_name}
              onChange={(e) => setForm({ ...form, default_worksheet_name: e.target.value })}
              placeholder="Extracted_Data"
            />
          </div>
        </div>

        <div className="two-col" style={{ gap: 14 }}>
          <div>
            <label className="field-label">Duplicate Row Behavior</label>
            <select
              className="input"
              value={form.duplicate_handling}
              onChange={(e) => setForm({ ...form, duplicate_handling: e.target.value })}
            >
              <option value="update_existing">Update existing row when Primary Key matches</option>
              <option value="skip">Skip exact duplicates</option>
              <option value="append_all">Append all extracted rows unconditionally</option>
            </select>
          </div>

          <div style={{ display: 'flex', flexDirection: 'column', justifyContent: 'center', gap: 10, paddingTop: 12 }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.86rem', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={form.separate_worksheet_per_doc}
                onChange={(e) => setForm({ ...form, separate_worksheet_per_doc: e.target.checked })}
              />
              Create separate worksheet per uploaded document (Mode 2)
            </label>

            <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.86rem', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={form.create_missing_columns}
                onChange={(e) => setForm({ ...form, create_missing_columns: e.target.checked })}
              />
              Automatically add missing extracted columns to worksheet header
            </label>

            <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.86rem', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={form.auto_sync_desktop}
                onChange={(e) => setForm({ ...form, auto_sync_desktop: e.target.checked })}
              />
              Auto-sync completed extractions to Desktop Excel / Local Workbook
            </label>

            <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.86rem', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={form.auto_sync_online}
                onChange={(e) => setForm({ ...form, auto_sync_online: e.target.checked })}
              />
              Auto-sync completed extractions to Microsoft Excel Online (when connected)
            </label>
          </div>
        </div>

        <div style={{ display: 'flex', justifyContent: 'flex-end', borderTop: '1px solid var(--border)', paddingTop: 14 }}>
          <button type="submit" className="btn btn-primary btn-lg" disabled={saving}>
            <Save size={15} /> {saving ? 'Saving...' : 'Save Settings'}
          </button>
        </div>
      </form>

      <div className="card" style={{ maxWidth: 820, marginTop: 18 }}>
        <h3 className="card-title" style={{ marginBottom: 6 }}>Cloud Backend Endpoint (Hosted UI)</h3>
        <p style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', marginBottom: 12 }}>
          Leave blank when running locally (Vite proxies <code>/api</code> automatically). On a hosted Vercel URL, paste your deployed Node.js backend URL (e.g. from Render) to connect immediately.
        </p>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          <input
            className="input"
            style={{ flex: 1, minWidth: 240 }}
            value={apiOriginInput}
            onChange={(e) => setApiOriginInput(e.target.value)}
            placeholder="https://excelflow-backend.onrender.com"
          />
          <button
            type="button"
            className="btn btn-primary btn-sm"
            onClick={() => {
              setRuntimeApiUrl(apiOriginInput);
              window.location.reload();
            }}
          >
            Apply Backend URL
          </button>
          <button
            type="button"
            className="btn btn-secondary btn-sm"
            onClick={() => {
              setRuntimeApiUrl('');
              setApiOriginInput('');
              window.location.reload();
            }}
          >
            Reset to Default
          </button>
        </div>
      </div>
      <div className="card" style={{ maxWidth: 820, marginTop: 18 }}>
        <h3 className="card-title" style={{ marginBottom: 6 }}>Clear Workspace Data</h3>
        <p style={{ fontSize: '0.82rem', color: 'var(--text-secondary)', marginBottom: 12 }}>
          Remove uploaded documents, extracted tables, RAG index chunks, processing jobs, sync history, and generated local workbooks for your current workspace session.
        </p>
        <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: '0.84rem', cursor: 'pointer', marginBottom: 12 }}>
          <input
            type="checkbox"
            checked={includeDatasetsReset}
            onChange={(e) => setIncludeDatasetsReset(e.target.checked)}
          />
          Also clear uploaded reference datasets &amp; custom learned Excel skills
        </label>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
          {confirmReset ? (
            <>
              <button
                type="button"
                className="btn btn-danger btn-sm"
                disabled={resetting}
                onClick={async () => {
                  try {
                    setResetting(true);
                    setBanner(null);
                    const res = await clearWorkspace({
                      include_workbooks: true,
                      include_datasets_skills: includeDatasetsReset,
                    });
                    setConfirmReset(false);
                    await loadSettings();
                    setBanner({
                      type: 'success',
                      text: `Workspace cleared (${res.documents ?? 0} document(s), ${res.records ?? 0} record(s), ${res.workbooks ?? 0} workbook(s) removed).`,
                    });
                  } catch (err) {
                    setBanner({ type: 'danger', text: formatApiError(err) });
                  } finally {
                    setResetting(false);
                  }
                }}
              >
                <Trash2 size={14} /> {resetting ? 'Clearing...' : 'Confirm Clear All Workspace Data'}
              </button>
              <button
                type="button"
                className="btn btn-secondary btn-sm"
                disabled={resetting}
                onClick={() => setConfirmReset(false)}
              >
                Cancel
              </button>
            </>
          ) : (
            <button
              type="button"
              className="btn btn-danger btn-sm"
              onClick={() => setConfirmReset(true)}
            >
              <Trash2 size={14} /> Clear All Workspace Data
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
