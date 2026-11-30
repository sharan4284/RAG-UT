import React, { useState, useEffect, useMemo } from 'react';
import { Link } from 'react-router-dom';
import {
  Table2, RefreshCw, Download, Search, ArrowUpDown, AlertTriangle, ExternalLink, RotateCw
} from 'lucide-react';
import {
  previewExcelWorkbook, getDashboardSummary, listConnectedWorkbooks,
  downloadActiveExcel, downloadActiveCsv, openWorkbookInDesktop,
  autoConnectExcel, listDocuments, updateExcelWorkbook, formatApiError
} from '../services/api';

export default function ExcelPreviewPage() {
  const [dash, setDash] = useState(null);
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
  const [banner, setBanner] = useState(null);

  const loadPreview = async (overridePath = null, overrideSheet = null) => {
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

      const pathToRead = overridePath ?? (selectedPath || d.workbook_path || '');
      const sheetToRead = overrideSheet ?? (selectedSheet || d.worksheet_name || '');
      if (pathToRead) {
        setSelectedPath(pathToRead);
        const g = await previewExcelWorkbook(pathToRead, sheetToRead || null, 1000);
        setGrid(g);
        setSelectedSheet(g.active_sheet || sheetToRead);
      } else {
        setGrid(null);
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
      const res = await updateExcelWorkbook({
        document_id: latestDoc.id,
        file_path: selectedPath || dash?.workbook_path || null,
        worksheet_name: selectedSheet || dash?.worksheet_name || null,
        include_unapproved: true,
        force_incompatible_columns: true,
      });
      setBanner({
        type: 'success',
        text: `Regenerated "${res.workbook_name}" (${res.rows_added ?? 0} added, ${res.rows_updated ?? 0} updated).`,
      });
      await loadPreview(res.file_path, res.worksheet_name);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBusy(false);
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

  const missingCellCount = useMemo(() => {
    if (!filteredRows.length || !grid?.headers?.length) return 0;
    let cnt = 0;
    filteredRows.forEach((r) => {
      for (let i = 0; i < grid.headers.length; i += 1) {
        if (!String(r[i] ?? '').trim()) cnt += 1;
      }
    });
    return cnt;
  }, [filteredRows, grid]);

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Excel Spreadsheet Preview</h2>
          <p className="page-desc">
            Inspect live Excel rows and columns, search, filter, sort, highlight missing values, regenerate, and download `.xlsx` or `.csv`.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          <button className="btn btn-secondary" onClick={() => loadPreview()} disabled={loading || busy}>
            <RefreshCw size={15} className={loading ? 'animate-spin' : ''} /> Refresh
          </button>
          <button className="btn btn-secondary" onClick={handleRegenerateLatest} disabled={busy || documents.length === 0}>
            <RotateCw size={15} /> Regenerate Excel
          </button>
          {grid && (
            <>
              <button
                className="btn btn-primary"
                onClick={() => downloadActiveExcel(grid.file_path, grid.workbook_name).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
              >
                <Download size={15} /> Download XLSX
              </button>
              <button
                className="btn btn-secondary"
                onClick={() => downloadActiveCsv(grid.file_path, grid.active_sheet, `${grid.workbook_name}.csv`).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
              >
                <Download size={15} /> Download CSV
              </button>
            </>
          )}
        </div>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      <div className="card" style={{ marginBottom: 18 }}>
        <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', alignItems: 'flex-end' }}>
          <div style={{ minWidth: 220, flex: 1 }}>
            <label className="field-label">Workbook</label>
            <select
              className="input"
              value={selectedPath}
              onChange={(e) => loadPreview(e.target.value, null)}
            >
              <option value="">-- Select Connected Workbook --</option>
              {workbooks.map((w) => (
                <option key={w.id} value={w.file_path}>{w.workbook_name}</option>
              ))}
            </select>
          </div>
          <div style={{ minWidth: 160 }}>
            <label className="field-label">Worksheet</label>
            <select
              className="input"
              value={selectedSheet}
              onChange={(e) => loadPreview(selectedPath, e.target.value)}
              disabled={!grid?.sheet_names?.length}
            >
              {(grid?.sheet_names || []).map((sn) => (
                <option key={sn} value={sn}>{sn}</option>
              ))}
            </select>
          </div>
          <div style={{ minWidth: 200, flex: 1 }}>
            <label className="field-label">Search All Cells</label>
            <div style={{ position: 'relative' }}>
              <Search size={14} style={{ position: 'absolute', left: 10, top: 11, color: 'var(--text-muted)' }} />
              <input
                className="input"
                style={{ paddingLeft: 30 }}
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search IDs, amounts, labels..."
              />
            </div>
          </div>
          <div style={{ minWidth: 160 }}>
            <label className="field-label">Filter Column</label>
            <select className="input" value={filterCol} onChange={(e) => setFilterCol(e.target.value)}>
              <option value="all">All Columns</option>
              {(grid?.headers || []).map((h, idx) => (
                <option key={`${h}-${idx}`} value={idx}>{h}</option>
              ))}
            </select>
          </div>
          {filterCol !== 'all' && (
            <div style={{ minWidth: 150 }}>
              <label className="field-label">Contains</label>
              <input
                className="input"
                value={filterVal}
                onChange={(e) => setFilterVal(e.target.value)}
                placeholder="Filter text..."
              />
            </div>
          )}
          {grid?.file_path && (
            <button
              className="btn btn-secondary btn-sm"
              onClick={() => openWorkbookInDesktop(grid.file_path).catch((e) => setBanner({ type: 'danger', text: formatApiError(e) }))}
            >
              <ExternalLink size={14} /> Open Desktop Excel
            </button>
          )}
        </div>
      </div>

      {!grid ? (
        <div className="card empty-state">
          <p style={{ marginBottom: 12 }}>No Excel workbook selected yet.</p>
          <Link to="/excel" className="btn btn-primary btn-sm">Connect or Create Excel Workbook</Link>
        </div>
      ) : (
        <div className="card">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12, flexWrap: 'wrap', gap: 8 }}>
            <div className="card-title" style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0 }}>
              <Table2 size={17} color="var(--primary)" />
              {grid.workbook_name} · {grid.active_sheet}
            </div>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <span className="badge badge-neutral">Showing {filteredRows.length} / {grid.total_rows} rows</span>
              <span className="badge badge-neutral">{grid.headers?.length || 0} columns</span>
              {missingCellCount > 0 && (
                <span className="badge badge-warning"><AlertTriangle size={11} /> {missingCellCount} empty cell(s)</span>
              )}
              {grid.is_open_in_excel && <span className="badge badge-success">Live COM Open</span>}
            </div>
          </div>

          {!grid.headers?.length ? (
            <div className="empty-state">
              Worksheet <strong>{grid.active_sheet}</strong> is empty. Upload a PDF/DOCX/CSV or click <strong>Regenerate Excel</strong> above to populate rows.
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
                  {filteredRows.map((row, rIdx) => (
                    <tr key={rIdx}>
                      <td style={{ color: 'var(--text-muted)', fontSize: '0.76rem' }}>{rIdx + 1}</td>
                      {grid.headers.map((_, cIdx) => {
                        const val = row[cIdx] ?? '';
                        const isEmpty = !String(val).trim();
                        return (
                          <td
                            key={cIdx}
                            style={isEmpty ? { background: 'var(--warning-bg)', color: 'var(--warning-text)', fontStyle: 'italic' } : undefined}
                          >
                            {isEmpty ? 'Missing' : val}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
