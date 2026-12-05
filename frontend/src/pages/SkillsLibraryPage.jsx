import React, { useState, useEffect, useCallback } from 'react';
import {
  BookOpen,
  UploadCloud,
  CheckCircle2,
  XCircle,
  Edit3,
  Save,
  Trash2,
  RefreshCw,
} from 'lucide-react';
import {
  listExcelSkills,
  learnSkillFromWorkbook,
  approveExcelSkill,
  rejectExcelSkill,
  updateExcelSkill,
  deleteExcelSkill,
  formatApiError,
} from '../services/api';

const SKILL_CATEGORIES = [
  { value: 'all', label: 'All Excel Skills' },
  { value: 'railway_excel', label: 'Railway Excel Skills' },
  { value: 'cost_excel', label: 'Cost Excel Skills' },
  { value: 'professional_excel', label: 'Professional Excel Skills' },
];

const SKILL_CATEGORY_LABELS = {
  railway_excel: 'Railway Excel Skill',
  cost_excel: 'Cost Excel Skill',
  professional_excel: 'Professional Excel Skill',
};

const APPROVAL_COLORS = {
  approved: 'var(--success-text)',
  pending_review: 'var(--warning-text)',
  rejected: 'var(--danger-text)',
};

export default function SkillsLibraryPage() {
  const [skills, setSkills] = useState([]);
  const [summary, setSummary] = useState({ total: 0, approved: 0, pending_review: 0, rejected: 0 });
  const [categoryFilter, setCategoryFilter] = useState('all');
  const [loading, setLoading] = useState(true);
  const [banner, setBanner] = useState(null);

  const [workbookFile, setWorkbookFile] = useState(null);
  const [learnCategory, setLearnCategory] = useState('');
  const [autoApprove, setAutoApprove] = useState(true);
  const [learning, setLearning] = useState(false);

  const [editingSkill, setEditingSkill] = useState(null);
  const [editForm, setEditForm] = useState({ name: '', worksheet_prefix: '', naming_convention: '', validation_rules_text: '' });
  const [busyId, setBusyId] = useState(null);

  const refresh = useCallback(async () => {
    try {
      setLoading(true);
      const res = await listExcelSkills(categoryFilter);
      setSkills(res.skills || []);
      setSummary(res.summary || { total: 0, approved: 0, pending_review: 0, rejected: 0 });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setLoading(false);
    }
  }, [categoryFilter]);

  useEffect(() => {
    refresh();
  }, [refresh]);

  const handleLearnWorkbook = async (e) => {
    e.preventDefault();
    if (!workbookFile) {
      setBanner({ type: 'warning', text: 'Select a completed .xlsx or .xlsm workbook to extract structure conventions.' });
      return;
    }
    try {
      setLearning(true);
      setBanner(null);
      const res = await learnSkillFromWorkbook(workbookFile, {
        category: learnCategory,
        autoApprove,
      });
      setWorkbookFile(null);
      const inp = document.getElementById('skill-workbook-input');
      if (inp) inp.value = '';
      setBanner({
        type: 'success',
        text: `Learned ${res.learned_count} Excel skill convention set(s) (headers, number formats, formula templates, styling). Zero business rows copied.`,
      });
      await refresh();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setLearning(false);
    }
  };

  const handleAction = async (skillId, fn, msg) => {
    try {
      setBusyId(skillId);
      setBanner(null);
      await fn(skillId);
      setBanner({ type: 'success', text: msg });
      await refresh();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusyId(null);
    }
  };

  const startEdit = (sk) => {
    setEditingSkill(sk);
    setEditForm({
      name: sk.name,
      worksheet_prefix: sk.worksheet_prefix,
      naming_convention: sk.naming_convention,
      validation_rules_text: (sk.validation_rules || []).join('\n'),
    });
  };

  const saveEdit = async (e) => {
    e.preventDefault();
    if (!editingSkill) return;
    try {
      setBusyId(editingSkill.id);
      await updateExcelSkill(editingSkill.id, {
        name: editForm.name,
        worksheet_prefix: editForm.worksheet_prefix,
        naming_convention: editForm.naming_convention,
        validation_rules: editForm.validation_rules_text
          .split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean),
        note: 'Manual rule customization in Excel Skills Library.',
      });
      setEditingSkill(null);
      setBanner({ type: 'success', text: 'Updated skill conventions and recorded new version.' });
      await refresh();
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusyId(null);
    }
  };

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Excel Skills Library</h2>
          <p className="page-desc">
            Learn column hierarchy, formats, formula patterns, and naming rules from completed workbooks — without copying old business rows.
          </p>
        </div>
        <button className="btn btn-secondary" onClick={refresh} disabled={loading}>
          <RefreshCw size={15} className={loading ? 'animate-spin' : ''} /> Refresh
        </button>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-label">Learned Skill Templates</div>
          <div className="kpi-value">{summary.total}</div>
          <div className="kpi-sub">Structural conventions only</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Approved Active Skills</div>
          <div className="kpi-value" style={{ color: 'var(--success-text)' }}>{summary.approved}</div>
          <div className="kpi-sub">Applied during new uploads</div>
        </div>
        <div className="kpi-card">
          <div className="kpi-label">Pending Sign-off</div>
          <div className="kpi-value" style={{ color: 'var(--warning-text)' }}>{summary.pending_review}</div>
          <div className="kpi-sub">Requires operator review</div>
        </div>
      </div>

      {/* Learn Conventions from Reference Workbook */}
      <div className="card" style={{ marginBottom: 18 }}>
        <h3 className="card-title">Learn Conventions from Reference Workbook (.xlsx / .xlsm)</h3>
        <form onSubmit={handleLearnWorkbook} style={{ display: 'grid', gridTemplateColumns: 'minmax(240px, 1.4fr) minmax(180px, 1fr) auto', gap: 10, alignItems: 'end' }}>
          <div>
            <label className="field-label" htmlFor="skill-workbook-input">Completed Excel Workbook</label>
            <input
              id="skill-workbook-input"
              type="file"
              className="input"
              accept=".xlsx,.xlsm"
              onChange={(e) => setWorkbookFile(e.target.files?.[0] || null)}
            />
          </div>

          <div>
            <label className="field-label" htmlFor="skill-category">Skill Domain</label>
            <select
              id="skill-category"
              className="input"
              value={learnCategory}
              onChange={(e) => setLearnCategory(e.target.value)}
            >
              <option value="">Auto-detect from sheet headers</option>
              <option value="railway_excel">Railway Excel Skills</option>
              <option value="cost_excel">Cost Excel Skills</option>
              <option value="professional_excel">Professional Excel Skills</option>
            </select>
          </div>

          <button type="submit" className="btn btn-primary" disabled={learning}>
            <UploadCloud size={15} /> {learning ? 'Analyzing Workbook...' : 'Extract Conventions'}
          </button>
        </form>
        <label style={{ display: 'inline-flex', alignItems: 'center', gap: 8, marginTop: 10, fontSize: '0.82rem', color: 'var(--text-secondary)', cursor: 'pointer' }}>
          <input
            type="checkbox"
            checked={autoApprove}
            onChange={(e) => setAutoApprove(e.target.checked)}
          />
          Auto-approve learned conventions for immediate column mapping
        </label>
      </div>

      <div className="tabs">
        {SKILL_CATEGORIES.map((c) => (
          <button
            key={c.value}
            className={`tab ${categoryFilter === c.value ? 'active' : ''}`}
            onClick={() => setCategoryFilter(c.value)}
          >
            {c.label}
          </button>
        ))}
      </div>

      {editingSkill && (
        <div className="card" style={{ marginBottom: 18, borderColor: 'var(--primary-border)' }}>
          <h3 className="card-title">Edit Skill Rules: {editingSkill.name}</h3>
          <form onSubmit={saveEdit} style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: 10 }}>
              <div>
                <label className="field-label">Skill Name</label>
                <input
                  className="input"
                  value={editForm.name}
                  onChange={(e) => setEditForm((f) => ({ ...f, name: e.target.value }))}
                />
              </div>
              <div>
                <label className="field-label">Worksheet Prefix</label>
                <input
                  className="input"
                  value={editForm.worksheet_prefix}
                  onChange={(e) => setEditForm((f) => ({ ...f, worksheet_prefix: e.target.value }))}
                />
              </div>
              <div>
                <label className="field-label">Naming Convention</label>
                <input
                  className="input"
                  value={editForm.naming_convention}
                  onChange={(e) => setEditForm((f) => ({ ...f, naming_convention: e.target.value }))}
                />
              </div>
            </div>
            <div>
              <label className="field-label">Validation Rules (one per line)</label>
              <textarea
                className="input"
                rows={4}
                value={editForm.validation_rules_text}
                onChange={(e) => setEditForm((f) => ({ ...f, validation_rules_text: e.target.value }))}
              />
            </div>
            <div style={{ display: 'flex', gap: 8 }}>
              <button type="submit" className="btn btn-primary btn-sm" disabled={busyId === editingSkill.id}>
                <Save size={13} /> Save New Version
              </button>
              <button type="button" className="btn btn-secondary btn-sm" onClick={() => setEditingSkill(null)}>
                Cancel
              </button>
            </div>
          </form>
        </div>
      )}

      {skills.length === 0 ? (
        <div className="card empty-state">
          No Excel skills learned yet. Upload a formatted reference `.xlsx` workbook above to teach the agent your team&apos;s layout.
        </div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
          {skills.map((sk) => (
            <div key={sk.id} className="card">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', flexWrap: 'wrap', gap: 12, marginBottom: 12 }}>
                <div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                    <BookOpen size={16} color="var(--primary)" />
                    <strong style={{ fontSize: '0.98rem' }}>{sk.name}</strong>
                    <span style={{ fontSize: '0.78rem', fontWeight: 600, color: APPROVAL_COLORS[sk.approval_status] || 'var(--text-secondary)' }}>
                      {sk.approval_status.replace(/_/g, ' ').toUpperCase()}
                    </span>
                  </div>
                  <div style={{ fontSize: '0.78rem', color: 'var(--text-muted)', marginTop: 3 }}>
                    {SKILL_CATEGORY_LABELS[sk.category] || sk.category} · Prefix <code>{sk.worksheet_prefix}</code> · Version <code>v{sk.version}</code> · {sk.learned_from_corrections_count} operator correction(s) learned
                  </div>
                </div>

                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                  {sk.approval_status !== 'approved' && (
                    <button
                      type="button"
                      className="btn btn-primary btn-sm"
                      disabled={busyId === sk.id}
                      onClick={() => handleAction(sk.id, approveExcelSkill, `Approved skill "${sk.name}".`)}
                    >
                      <CheckCircle2 size={12} /> Approve
                    </button>
                  )}
                  {sk.approval_status !== 'rejected' && (
                    <button
                      type="button"
                      className="btn btn-secondary btn-sm"
                      disabled={busyId === sk.id}
                      onClick={() => handleAction(sk.id, rejectExcelSkill, `Rejected skill "${sk.name}".`)}
                    >
                      <XCircle size={12} /> Reject
                    </button>
                  )}
                  <button type="button" className="btn btn-secondary btn-sm" onClick={() => startEdit(sk)}>
                    <Edit3 size={12} /> Edit Rule
                  </button>
                  <button
                    type="button"
                    className="btn btn-danger btn-sm"
                    disabled={busyId === sk.id}
                    onClick={() => handleAction(sk.id, deleteExcelSkill, `Deleted skill "${sk.name}".`)}
                  >
                    <Trash2 size={12} />
                  </button>
                </div>
              </div>

              <div className="table-wrap" style={{ marginBottom: 12 }}>
                <table className="data-table">
                  <thead>
                    <tr>
                      <th>Column Header</th>
                      <th>Data Type</th>
                      <th>Excel Number Format</th>
                      <th>Formula Template</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(sk.columns || []).map((col, idx) => (
                      <tr key={idx}>
                        <td><strong>{col.header}</strong></td>
                        <td>{col.data_type}</td>
                        <td><code>{col.num_fmt}</code></td>
                        <td><code>{col.formula_hint ? `=${col.formula_hint}` : '—'}</code></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 16, fontSize: '0.78rem', color: 'var(--text-secondary)' }}>
                <div>
                  <strong>Formatting:</strong> Freeze row {sk.formatting_rules?.freeze_row ?? 1} · AutoFilter {sk.formatting_rules?.auto_filter ? 'On' : 'Off'} · Header fill <code>{sk.formatting_rules?.header_fill || '#1E3A8A'}</code>
                </div>
                {sk.formula_patterns?.length > 0 && (
                  <div>
                    <strong>Formulas:</strong> <code>{sk.formula_patterns.join(', ')}</code>
                  </div>
                )}
              </div>
              {sk.validation_rules?.length > 0 && (
                <div style={{ marginTop: 8, fontSize: '0.78rem', color: 'var(--text-muted)' }}>
                  <strong>Validation Rules:</strong> {sk.validation_rules.join(' · ')}
                </div>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
