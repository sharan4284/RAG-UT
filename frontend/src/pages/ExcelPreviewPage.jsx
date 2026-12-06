import React, { useState, useEffect, useMemo } from 'react';
import { Link } from 'react-router-dom';
import {
  Table2, RefreshCw, Download, Search, ArrowUpDown, AlertTriangle, ExternalLink, RotateCw, Cloud, HardDrive, Copy, Check, Sparkles, ShieldCheck
} from 'lucide-react';
import {
  previewExcelWorkbook, previewExcelOnlineWorkbook, getDashboardSummary, listConnectedWorkbooks,
  downloadActiveExcel, downloadActiveCsv, openWorkbookInDesktop,
  autoConnectExcel, listDocuments, updateExcelWorkbook, triggerUnifiedSync,
  getExcelFormulaAudit, applyExcelEngineeringPack, formatApiError
} from '../services/api';

export default function ExcelPreviewPage() {
  const [dash, setDash] = useState(null);
  const [sourceMode, setSourceMode] = useState('auto'); // 'auto' | 'online' | 'local'
  const [workbooks, setWorkbooks] = useState([]);
  const [documents, setDocuments] = useState([]);
  const [grid, setGrid] = useState(null);
  const [selectedPath, setSelectedPath] = useState('');
  const [selectedSheet, setSelectedSheet] = useState('');
  const [search, setSearch] = useState('');
  const [filterCol, setFilterCol] = useState('all');
  const [filterVal, setFilterVal] = useState('');
  const [sortCol, setSortCol] = useState(-1);
  const [sortDir, setSortDir] = useState('asc');
  const [loading, setLoading] = useState(true);
  const [busy, setBusy] = useState(false);
  const [copiedTsv, setCopiedTsv] = useState(false);
  const [copiedFormulaIdx, setCopiedFormulaIdx] = useState(-1);
  const [audit, setAudit] = useState(null);
  const [auditLoading, setAuditLoading] = useState(false);
  const [applyingPack, setApplyingPack] = useState(false);
  const [showEngineerPanel, setShowEngineerPanel] = useState(true);
  const [banner, setBanner] = useState(null);

  const loadPreview = async (overridePath = null, overrideSheet = null, overrideMode = null) => {
    try {
      setLoading(true);
      setBanner(null);
      const [d0, wbs0, docs] = await Promise.all([
        getDashboardSummary(),
        listConnectedWorkbooks(),
        listDocuments(),
      ]);
      let d = d0;
      let wbs = wbs0;
      if (!d.workbook_connected && !d.excel_disconnected && (d.excel_installed || d.detected_open_workbook || d.agent_online)) {
        try {
          await autoConnectExcel(false);
          d = await getDashboardSummary();
          wbs = await listConnectedWorkbooks();
        } catch {}
      }
      setDash(d);
      setWorkbooks(wbs);
      setDocuments(docs);

      const onlineReady = Boolean(d?.excel_online?.connected && d?.excel_online?.workbook_selected);
      const effectiveMode =
        overrideMode ||
        (sourceMode === 'auto' ? (onlineReady ? 'online' : 'local') : sourceMode);
      if (sourceMode === 'auto') setSourceMode(effectiveMode);

      if (effectiveMode === 'online' && onlineReady) {
        const sheetToRead = overrideSheet ?? (selectedSheet || d.excel_online.worksheet_name || '');
        const g = await previewExcelOnlineWorkbook(sheetToRead || null, 1000);
        setGrid(g);
        setSelectedSheet(g.active_sheet || sheetToRead);
        setAudit(null);
      } else {
        const pathToRead = overridePath ?? (selectedPath || d.workbook_path || '');
        const preferredDocSheet =
          overrideSheet !== null
            ? overrideSheet
            : selectedSheet ||
              docs.find((doc) => doc.status === 'completed' && doc.destination_worksheet && doc.destination_worksheet !== 'Extracted_Data')?.destination_worksheet ||
              d.worksheet_name ||
              '';
        if (pathToRead) {
          setSelectedPath(pathToRead);
          let [g, aud] = await Promise.all([
            previewExcelWorkbook(pathToRead, preferredDocSheet || null, 1000),
            getExcelFormulaAudit(pathToRead, preferredDocSheet || null).catch(() => null),
          ]);
          if ((!g.headers || g.headers.length === 0) && overrideSheet === null && !selectedSheet) {
            const altSheet = (g.sheet_names || []).find((n) => n !== g.active_sheet && n !== 'Extracted_Data' && n !== 'Sheet1');
            if (altSheet) {
              [g, aud] = await Promise.all([
                previewExcelWorkbook(pathToRead, altSheet, 1000),
                getExcelFormulaAudit(pathToRead, altSheet).catch(() => null),
              ]);
            }
          }
          setGrid(g);
          setSelectedSheet(g.active_sheet || preferredDocSheet);
          setAudit(aud);
        } else {
          setGrid(null);
          setAudit(null);
        }
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadPreview();
  }, []);

  const handleSwitchMode = (nextMode) => {
    setSourceMode(nextMode);
    setSelectedSheet('');
    loadPreview(null, '', nextMode);
  };

  const handleSort = (colIdx) => {
    if (sortCol === colIdx) {
      setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortCol(colIdx);
      setSortDir('asc');
    }
  };

  const handleRegenerateLatest = async () => {
    const latestDoc = documents.find((d) => d.status === 'completed');
    if (!latestDoc) {
      setBanner({ type: 'warning', text: 'Upload and process at least one document first.' });
      return;
    }
    try {
      setBusy(true);
      if (sourceMode === 'online' && dash?.excel_online?.connected && dash?.excel_online?.workbook_selected) {
        const res = await triggerUnifiedSync({
          document_id: latestDoc.id,
          destinations: ['online'],
          target_worksheet: selectedSheet || dash.excel_online.worksheet_name || null,
          force: true,
        });
        const o = res?.destinations?.online;
        setBanner({
          type: o?.status === 'SYNCED' ? 'success' : 'danger',
          text: o?.verification_details || o?.error || `Microsoft Excel Online sync: ${o?.status}`,
        });
        await loadPreview(null, o?.worksheet_name || selectedSheet, 'online');
      } else {
        const res = await updateExcelWorkbook({
          document_id: latestDoc.id,
          file_path: selectedPath || dash?.workbook_path || null,
          worksheet_name: selectedSheet || dash?.worksheet_name || null,
          include_unapproved: true,
          force_incompatible_columns: true,
        });
        setBanner({
          type: 'success',
          text: `Updated local backup "${res.workbook_name}" (${res.rows_added ?? 0} added, ${res.rows_updated ?? 0} updated).`,
        });
        await loadPreview(res.file_path, res.worksheet_name, 'local');
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
    }
  };

  const handleRefreshAudit = async () => {
    if (!grid?.file_path || grid?.source === 'microsoft_graph_live') return;
    try {
      setAuditLoading(true);
      const aud = await getExcelFormulaAudit(grid.file_path, grid.active_sheet);
      setAudit(aud);
      setShowEngineerPanel(true);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setAuditLoading(false);
    }
  };

  const handleApplyEngineeringPack = async () => {
    if (!grid?.file_path || grid?.source === 'microsoft_graph_live') return;
    try {
      setApplyingPack(true);
      const res = await applyExcelEngineeringPack(grid.file_path, grid.active_sheet);
      setAudit(res.audit);
      setShowEngineerPanel(true);
      setBanner({
        type: 'success',
        text: `Generated ${res.sheets_generated.join(' & ')} with live SUM, SUBTOTAL(109), IFERROR & COUNTIF formulas (Health Score: ${res.audit.health_score}/100).`,
      });
      await loadPreview(grid.file_path, 'Executive_KPI_Summary', 'local');
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setApplyingPack(false);
    }
  };

  const filteredRows = useMemo(() => {
    if (!grid?.rows) return [];
    const q = search.trim().toLowerCase();
    const fv = filterVal.trim().toLowerCase();
    const fColIdx = filterCol === 'all' ? -1 : Number(filterCol);

    const rowsWithMatch = grid.rows.filter((row) => {
      if (q && !row.some((c) => String(c || '').toLowerCase().includes(q))) return false;
      if (fColIdx >= 0 && fv) {
        const cell = String(row[fColIdx] ?? '').toLowerCase();
        if (!cell.includes(fv)) return false;
      }
      return true;
    });

    if (sortCol < 0) return rowsWithMatch;
    return [...rowsWithMatch].sort((a, b) => {
      const av = String(a[sortCol] ?? '');
      const bv = String(b[sortCol] ?? '');
      const an = Number(av.replace(/[, $€£₹]/g, ''));
      const bn = Number(bv.replace(/[, $€£₹]/g, ''));
      const cmp = !Number.isNaN(an) && !Number.isNaN(bn) && av !== '' && bv !== ''
        ? an - bn
        : av.localeCompare(bv, undefined, { numeric: true, sensitivity: 'base' });
      return sortDir === 'asc' ? cmp : -cmp;
    });
  }, [grid, search, filterCol, filterVal, sortCol, sortDir]);

  const isSummaryRow = (row) => /^(total|grand total|subtotal|summary total)$/i.test(String(row?.[0] ?? '').trim());

  const missingCellCount = useMemo(() => {
    if (!filteredRows.length || !grid?.headers?.length) return 0;
    let cnt = 0;
    filteredRows.forEach((r) => {
      if (isSummaryRow(r)) return;
      for (let i = 0; i < grid.headers.length; i += 1) {
        if (!String(r[i] ?? '').trim()) cnt += 1;
      }
    });
    return cnt;
  }, [filteredRows, grid]);

  const onlineReady = Boolean(dash?.excel_online?.connected && dash?.excel_online?.workbook_selected);
  const isOnlineGrid = grid?.source === 'microsoft_graph_live';

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Excel Spreadsheet Preview</h2>
          <p className="page-desc">
            Inspect live rows read back directly from Microsoft Excel Online (Graph API) or from optional local backup workbooks.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          <button
            className={`btn btn-sm ${sourceMode === 'online' ? 'btn-primary' : 'btn-secondary'}`}
            onClick={() => handleSwitchMode('online')}
            disabled={!onlineReady || loading}
            title={onlineReady ? 'Read live rows from OneDrive/SharePoint via Graph API' : 'Connect Microsoft Excel Online first'}
          >
            <Cloud size={14} /> Microsoft Excel Online
          </button>
          <a
            href={dash?.excel_online?.selected_workbook_url || 'https://excel.cloud.microsoft/'}
            target="_blank"
            rel="noopener noreferrer"
            className="btn btn-secondary btn-sm"
            style={{ textDecoration: 'none' }}
          >
            <ExternalLink size={14} /> Open in Excel Online
          </a>
          {!onlineReady && (
            <Link to="/excel" className="btn btn-primary btn-sm" style={{ textDecoration: 'none' }}>
              Connect &amp; Sync Excel Online
            </Link>
          )}
          <button
            className={`btn btn-sm ${sourceMode !== 'online' ? 'btn-primary' : 'btn-secondary'}`}
            onClick={() => handleSwitchMode('local')}
            disabled={loading}
          >
            <HardDrive size={14} /> Local Backup (.xlsx)
          </button>
          <button className="btn btn-secondary btn-sm" onClick={() => loadPreview()} disabled={loading || busy}>
            <RefreshCw size={15} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
          <button className="btn btn-secondary btn-sm" onClick={handleRegenerateLatest} disabled={busy || documents.length === 0}>
            <RotateCw size={15} /> {sourceMode === 'online' ? 'Re-Sync Online' : 'Regenerate Backup'}
          </button>
          {grid?.headers?.length > 0 && (
            <button
              className="btn btn-secondary btn-sm"
              onClick={async () => {
                const lines = [
                  grid.headers.join('\t'),
                  ...filteredRows.map((r) => grid.headers.map((_, idx) => String(r[idx] ?? '').replace(/[\t\r\n]+/g, ' ')).join('\t')),
                ];
                try {
                  await navigator.clipboard.writeText(lines.join('\n'));
                  setCopiedTsv(true);
                  setTimeout(() => setCopiedTsv(false), 2000);
                } catch {}
              }}
              title="Copy aligned rows & headers (TSV) to paste directly into Microsoft Excel"
            >
              {copiedTsv ? <Check size={14} /> : <Copy size={14} />} {copiedTsv ? 'Copied for Excel' : 'Copy for Excel'}
            </button>
          )}
          {grid && !isOnlineGrid && (
            <>
              <button
                className="btn btn-secondary btn-sm"
                onClick={() => {
                  if (!audit) handleRefreshAudit();
                  else setShowEngineerPanel((prev) => !prev);
                }}
                disabled={auditLoading}
                title="Inspect formula integrity, Qty*Rate checks, and engineered formulas"
              >
                <ShieldCheck size={15} /> {showEngineerPanel && audit ? 'Hide Engineer Audit' : 'Excel Engineer Audit'}
              </button>
              <button
                className="btn btn-primary btn-sm"
                onClick={handleApplyEngineeringPack}
                disabled={applyingPack}
                title="Add Executive_KPI_Summary and Formula_Audit_Blueprint tabs with live Excel formulas"
              >
                <Sparkles size={15} /> {applyingPack ? 'Building KPI Tabs...' : 'Build Executive KPI & Audit Tabs'}
              </button>
              <button
                className="btn btn-primary btn-sm"
                onClick={() => downloadActiveExcel(grid.file_path, grid.workbook_name).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
              >
                <Download size={15} /> Download XLSX
              </button>
              <button
                className="btn btn-secondary btn-sm"
                onClick={() => downloadActiveCsv(grid.file_path, grid.active_sheet, `${grid.workbook_name}.csv`).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
              >
                <Download size={15} /> Download CSV
              </button>
            </>
          )}
          {isOnlineGrid && grid?.web_url && (
            <a href={grid.web_url} target="_blank" rel="noopener noreferrer" className="btn btn-primary btn-sm" style={{ textDecoration: 'none' }}>
              <ExternalLink size={14} /> Open in Excel Online
            </a>
          )}
        </div>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', alignItems: 'flex-end' }}>
          {sourceMode !== 'online' && (
            <div style={{ minWidth: 220, flex: 1 }}>
              <label className="field-label" htmlFor="preview-local-workbook">Local Backup Workbook</label>
              <select
                id="preview-local-workbook"
                name="preview_local_workbook"
                className="input"
                value={selectedPath}
                onChange={(e) => loadPreview(e.target.value, null, 'local')}
              >
                <option value="">-- Select Local Backup Workbook --</option>
                {workbooks.map((w) => (
                  <option key={w.id} value={w.file_path}>{w.workbook_name}</option>
                ))}
              </select>
            </div>
          )}
          <div style={{ minWidth: 160 }}>
            <label className="field-label" htmlFor="preview-worksheet">Worksheet</label>
            <select
              id="preview-worksheet"
              name="preview_worksheet"
              className="input"
              value={selectedSheet}
              onChange={(e) => loadPreview(selectedPath, e.target.value, sourceMode)}
              disabled={!grid?.sheet_names?.length}
            >
              {(grid?.sheet_names || []).map((sn) => (
                <option key={sn} value={sn}>{sn}</option>
              ))}
            </select>
          </div>
          <div style={{ minWidth: 200, flex: 1 }}>
            <label className="field-label" htmlFor="preview-search-cells">Search All Cells</label>
            <div style={{ position: 'relative' }}>
              <Search size={14} style={{ position: 'absolute', left: 10, top: 11, color: 'var(--text-muted)' }} />
              <input
                id="preview-search-cells"
                name="preview_search_cells"
                className="input"
                style={{ paddingLeft: 30 }}
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search IDs, amounts, labels..."
              />
            </div>
          </div>
          <div style={{ minWidth: 160 }}>
            <label className="field-label" htmlFor="preview-filter-col">Filter Column</label>
            <select id="preview-filter-col" name="preview_filter_col" className="input" value={filterCol} onChange={(e) => setFilterCol(e.target.value)}>
              <option value="all">All Columns</option>
              {(grid?.headers || []).map((h, idx) => (
                <option key={`${h}-${idx}`} value={idx}>{h}</option>
              ))}
            </select>
          </div>
          {filterCol !== 'all' && (
            <div style={{ minWidth: 150 }}>
              <label className="field-label" htmlFor="preview-filter-val">Contains</label>
              <input
                id="preview-filter-val"
                name="preview_filter_val"
                className="input"
                value={filterVal}
                onChange={(e) => setFilterVal(e.target.value)}
                placeholder="Filter text..."
              />
            </div>
          )}
          {!isOnlineGrid && grid?.file_path && (
            <button
              className="btn btn-secondary btn-sm"
              onClick={() => openWorkbookInDesktop(grid.file_path).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
            >
              <ExternalLink size={14} /> Open Desktop Excel
            </button>
          )}
        </div>
      </div>

      {!isOnlineGrid && showEngineerPanel && audit && (
        <div className="card" style={{ marginBottom: 18 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10, marginBottom: 12 }}>
            <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
              <ShieldCheck size={17} color="var(--primary)" />
              Excel Engineer Audit &amp; Formula Blueprint · {audit.worksheet_name}
            </div>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
              <span className={`badge ${audit.health_score >= 85 ? 'badge-success' : audit.health_score >= 65 ? 'badge-warning' : 'badge-danger'}`}>
                Engineering Health: {audit.health_score}/100
              </span>
              <span className="meta-tag">{audit.existing_formulas?.length || 0} live formulas</span>
              <span className="meta-tag">{audit.recommendations?.length || 0} blueprint formulas</span>
              <button className="btn btn-secondary btn-sm" onClick={handleRefreshAudit} disabled={auditLoading}>
                <RefreshCw size={12} className={auditLoading ? 'animate-spin' : ''} /> Re-Audit
              </button>
            </div>
          </div>

          {(audit.findings || []).length > 0 && (
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: 8, marginBottom: 14 }}>
              {audit.findings.map((f) => (
                <div
                  key={f.id}
                  style={{
                    padding: '9px 11px',
                    borderRadius: 8,
                    border: '1px solid var(--border)',
                    background:
                      f.severity === 'warn'
                        ? 'var(--danger-bg)'
                        : f.severity === 'opportunity'
                          ? 'var(--warning-bg)'
                          : 'var(--success-bg)',
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6, marginBottom: 2 }}>
                    <strong style={{ fontSize: '0.8rem' }}>{f.title}</strong>
                    {f.target_range && <span className="meta-tag">{f.target_range}</span>}
                  </div>
                  <div style={{ fontSize: '0.75rem', color: 'var(--text-secondary)' }}>{f.detail}</div>
                </div>
              ))}
            </div>
          )}

          {(audit.recommendations || []).length > 0 && (
            <div>
              <div style={{ fontSize: '0.78rem', fontWeight: 600, color: 'var(--text-secondary)', marginBottom: 6 }}>
                Production-Ready Formulas (Syntax-Validated for Excel Desktop &amp; Online)
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(310px, 1fr))', gap: 8 }}>
                {audit.recommendations.map((rec, idx) => (
                  <div
                    key={`${rec.title}-${idx}`}
                    style={{
                      padding: '8px 10px',
                      borderRadius: 8,
                      border: '1px solid var(--border)',
                      background: 'var(--bg-subtle)',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 4,
                    }}
                  >
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                      <strong style={{ fontSize: '0.78rem' }}>{rec.title}</strong>
                      <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                        <span className={`badge ${rec.valid ? 'badge-success' : 'badge-warning'}`} style={{ fontSize: '0.68rem' }}>
                          {rec.valid ? 'VALID' : 'CHECK'}
                        </span>
                        <button
                          type="button"
                          className="btn btn-secondary btn-sm"
                          style={{ padding: '2px 7px', fontSize: '0.7rem' }}
                          onClick={async () => {
                            try {
                              await navigator.clipboard.writeText(rec.formula);
                              setCopiedFormulaIdx(idx);
                              setTimeout(() => setCopiedFormulaIdx(-1), 1600);
                            } catch {}
                          }}
                        >
                          {copiedFormulaIdx === idx ? <Check size={11} /> : <Copy size={11} />}
                          {copiedFormulaIdx === idx ? 'Copied' : 'Copy'}
                        </button>
                      </div>
                    </div>
                    <div style={{ fontSize: '0.72rem', color: 'var(--text-muted)' }}>{rec.purpose}</div>
                    <code style={{ fontSize: '0.73rem', color: 'var(--primary)', wordBreak: 'break-all' }}>{rec.formula}</code>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      )}

      {!grid ? (
        <div className="card empty-state">
          <p style={{ marginBottom: 12 }}>
            {sourceMode === 'online'
              ? 'Microsoft Excel Online is not connected or no OneDrive workbook is selected yet.'
              : 'No Excel workbook selected yet.'}
          </p>
          <Link to="/excel" className="btn btn-primary btn-sm">Connect Microsoft Excel Online</Link>
        </div>
      ) : (
        <div className="card">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12, flexWrap: 'wrap', gap: 8 }}>
            <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
              <Table2 size={17} color="var(--primary)" />
              {grid.workbook_name} · {grid.active_sheet}
            </div>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
              <span className={`badge ${isOnlineGrid ? 'badge-success' : 'badge-neutral'}`}>
                {isOnlineGrid ? 'Live Microsoft Graph Read-Back' : 'Local Backup (.xlsx)'}
              </span>
              <span className="meta-tag">Showing {filteredRows.length} / {grid.total_rows} rows</span>
              <span className="meta-tag">{grid.headers?.length || 0} columns</span>
              {missingCellCount > 0 && (
                <span className="badge badge-warning"><AlertTriangle size={11} /> {missingCellCount} empty cell(s)</span>
              )}
              {grid.is_open_in_excel && <span className="badge badge-success">Live COM Open</span>}
            </div>
          </div>

          {!grid.headers?.length ? (
            <div className="empty-state">
              Worksheet <strong>{grid.active_sheet}</strong> is empty. Upload a PDF/DOCX/image or click <strong>Re-Sync</strong> above to populate rows.
            </div>
          ) : (
            <div className="table-wrap" style={{ maxHeight: 540, overflow: 'auto' }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th style={{ width: 52 }}>#</th>
                    {grid.headers.map((h, cIdx) => (
                      <th
                        key={`${h}-${cIdx}`}
                        onClick={() => handleSort(cIdx)}
                        style={{ cursor: 'pointer', userSelect: 'none', whiteSpace: 'nowrap' }}
                        title="Click to sort column"
                      >
                        <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                          {h}
                          <ArrowUpDown size={11} color={sortCol === cIdx ? 'var(--primary)' : 'var(--text-muted)'} />
                        </span>
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {filteredRows.map((row, rIdx) => {
                    const summaryRow = isSummaryRow(row);
                    return (
                    <tr
                      key={rIdx}
                      style={summaryRow ? { background: 'var(--bg-subtle, #f8fafc)', fontWeight: 600, borderTop: '2px solid var(--border-color)' } : undefined}
                    >
                      <td style={{ color: 'var(--text-muted)', fontSize: '0.76rem', textAlign: 'center' }}>{rIdx + 1}</td>
                      {grid.headers.map((hdr, cIdx) => {
                        const val = row[cIdx] ?? '';
                        const raw = String(val).trim();
                        const isEmpty = !raw;
                        const hLow = String(hdr || '').toLowerCase();
                        const isNum = !isEmpty && /^[+-]?[$€£₹]?\s*\d[\d,]*(?:\.\d+)?%?$/.test(raw) && !/(id|code|phone|date|timestamp)/i.test(hLow);
                        const isCentered = !isEmpty && (/(status|date|timestamp|verification|illumination|head number|aspects)/i.test(hLow) || /^\d{4}-\d{2}-\d{2}/.test(raw));
                        const showMissingBadge = isEmpty && !summaryRow;
                        return (
                          <td
                            key={cIdx}
                            style={
                              showMissingBadge
                                ? { background: 'var(--warning-bg)', color: 'var(--warning-text)', fontStyle: 'italic' }
                                : {
                                    textAlign: isNum ? 'right' : isCentered ? 'center' : 'left',
                                    fontVariantNumeric: 'tabular-nums',
                                  }
                            }
                          >
                            {showMissingBadge ? 'Missing' : val}
                          </td>
                        );
                      })}
                    </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
