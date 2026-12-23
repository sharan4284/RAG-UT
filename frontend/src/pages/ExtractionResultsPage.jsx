import React, { useState, useEffect, useMemo } from 'react';
import { Link, useSearchParams } from 'react-router-dom';
import {
  CheckCircle2, Save, Send, AlertTriangle, XCircle, ZoomIn, ZoomOut, Eye, Download, Search
} from 'lucide-react';
import {
  listDocuments, getDocumentDetails, getDocumentContent, getDocumentTables,
  getDocumentStructuredJson, getDocumentEngineeringInsights, getDocumentDiagrams, getDocumentRagContext, queryDocumentRag,
  getExtractedData, updateExtractedRecord, approveBatchRecords, suggestExcelMapping,
  updateExcelWorkbook, autoConnectExcel, getDashboardSummary, getPagePreviewUrl, appendPreviewToken, downloadActiveExcel,
  downloadDocumentExcel, downloadDocumentCsv, downloadSignalMasterWorkbook, getDocumentSignals, verifyRailwaySignal, formatApiError
} from '../services/api';
import { syncRecordsToSavedHandleIfAuthorized } from '../services/browserExcelHandle';

export default function ExtractionResultsPage() {
  const [searchParams, setSearchParams] = useSearchParams();
  const [documents, setDocuments] = useState([]);
  const [selectedId, setSelectedId] = useState(searchParams.get('id') || '');
  const [docDetail, setDocDetail] = useState(null);
  const [content, setContent] = useState(null);
  const [tables, setTables] = useState([]);
  const [structuredJson, setStructuredJson] = useState(null);
  const [diagrams, setDiagrams] = useState([]);
  const [railwaySignals, setRailwaySignals] = useState([]);
  const [signalEdits, setSignalEdits] = useState({});
  const [ragContext, setRagContext] = useState(null);
  const [ragQueryText, setRagQueryText] = useState('');
  const [ragQueryResult, setRagQueryResult] = useState(null);
  const [ragSearching, setRagSearching] = useState(false);
  const [engInsights, setEngInsights] = useState(null);
  const [records, setRecords] = useState([]);
  const [editing, setEditing] = useState({});
  const [mappingInfo, setMappingInfo] = useState(null);
  const [customMapping, setCustomMapping] = useState({});
  const [dash, setDash] = useState(null);

  const [tab, setTab] = useState('records'); // records | tables | signals | mapping | json
  const [showPreview, setShowPreview] = useState(true);
  const [pageIdx, setPageIdx] = useState(1);
  const [zoom, setZoom] = useState(1);
  const [syncing, setSyncing] = useState(false);
  const [banner, setBanner] = useState(null);
  const [recordSearch, setRecordSearch] = useState('');
  const [recordStatusFilter, setRecordStatusFilter] = useState('all');
  const [provenanceFilter, setProvenanceFilter] = useState('all');
  const [selectedRecordIds, setSelectedRecordIds] = useState([]);

  const loadAll = async (docId) => {
    if (!docId) return;
    try {
      const [det, cont, tbls, sjson, engRes, diags, sigRes, ragCtx, recs, dSummary] = await Promise.all([
        getDocumentDetails(docId),
        getDocumentContent(docId),
        getDocumentTables(docId),
        getDocumentStructuredJson(docId),
        getDocumentEngineeringInsights(docId).catch(() => ({ available: false, report: null })),
        getDocumentDiagrams(docId),
        getDocumentSignals(docId).catch(() => ({ signals: [] })),
        getDocumentRagContext(docId).catch(() => null),
        getExtractedData(docId),
        getDashboardSummary(),
      ]);
      setDocDetail(det);
      setContent(cont);
      setTables(tbls);
      setStructuredJson(sjson);
      setEngInsights(engRes?.available ? engRes.report : null);
      setDiagrams(diags);
      setRailwaySignals(sigRes?.signals || []);
      if (engRes?.available && engRes?.report) {
        setTab('engineering');
      } else if ((sigRes?.signals || []).length > 0 && (tbls || []).length === 0) {
        setTab('signals');
      }
      setSignalEdits({});
      setRagContext(ragCtx);
      setRagQueryResult(null);
      setRecords(recs);
      setSelectedRecordIds([]);
      setDash(dSummary);
      setEditing({});
      if (recs.length > 0) {
        const m = await suggestExcelMapping(docId);
        setMappingInfo(m);
        setCustomMapping(m.suggested_mapping || {});
      } else {
        setMappingInfo(null);
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  useEffect(() => {
    listDocuments()
      .then((docs) => {
        setDocuments(docs);
        if (docs.length === 0) {
          setSelectedId('');
          return;
        }
        const matchUrl = selectedId && docs.some((d) => String(d.id) === String(selectedId));
        if (!matchUrl) setSelectedId(String(docs[0].id));
      })
      .catch((err) => setBanner({ type: 'danger', text: formatApiError(err) }));
  }, []);

  useEffect(() => {
    if (!selectedId) return;
    setSearchParams({ id: selectedId });
    setPageIdx(1);
    loadAll(selectedId);
  }, [selectedId]);

  const handleSaveRecord = async (rec) => {
    const patch = editing[rec.id];
    if (!patch) return;
    try {
      await updateExtractedRecord(selectedId, rec.id, patch, Boolean(dash?.workbook_connected));
      const bh = await syncRecordsToSavedHandleIfAuthorized(
        {
          documentId: Number(selectedId),
          recordIds: [rec.id],
          worksheetName: docDetail?.destination_worksheet || null,
        },
        false
      ).catch(() => null);
      if (dash?.workbook_connected || bh?.synced) {
        const targetLabel = [dash?.workbook_connected ? dash.workbook_name : null, bh?.synced ? bh.handleName : null]
          .filter(Boolean)
          .join(' & ');
        setBanner({
          type: 'success',
          text: `Saved edit for "${patch.field_name}" and synchronized to ${targetLabel}.`,
        });
      } else {
        setBanner({ type: 'success', text: `Saved edit for "${patch.field_name}".` });
      }
      await loadAll(selectedId);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleRunRagQuery = async (e) => {
    e.preventDefault();
    if (!ragQueryText.trim() || !selectedId) return;
    try {
      setRagSearching(true);
      const res = await queryDocumentRag(selectedId, { query: ragQueryText.trim(), top_k: 6 });
      setRagQueryResult(res);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setRagSearching(false);
    }
  };

  const handleSetStatus = async (recId, statusVal) => {
    try {
      await updateExtractedRecord(selectedId, recId, {
        validation_status: statusVal,
        is_approved: statusVal === 'approved',
      });
      await loadAll(selectedId);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleApproveAllAndUpdate = async () => {
    try {
      setSyncing(true);
      await approveBatchRecords(selectedId);
      const latestDash = await getDashboardSummary();
      if (!latestDash.workbook_connected) {
        setBanner({ type: 'warning', text: 'All records approved. Connect an Excel workbook on the Excel Connection page to insert rows.' });
        await loadAll(selectedId);
        return;
      }
      const res = await updateExcelWorkbook({
        document_id: Number(selectedId),
        file_path: latestDash.workbook_path,
        worksheet_name: docDetail?.destination_worksheet || null,
        column_mapping: customMapping,
        force_incompatible_columns: true,
      });
      setBanner({
        type: 'success',
        text: `Saved & Verified [${res.engine_used}]: +${res.rows_added} rows inserted, ${res.rows_updated} updated in "${res.worksheet_name}".`,
      });
      await loadAll(selectedId);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSyncing(false);
    }
  };

  const handleUpdateExcel = async (forceCompat = false) => {
    try {
      setSyncing(true);
      setBanner(null);
      let effectiveDash = dash;
      if (!effectiveDash?.workbook_connected && !effectiveDash?.excel_disconnected) {
        try {
          await autoConnectExcel(false);
          effectiveDash = await getDashboardSummary();
          setDash(effectiveDash);
        } catch {
          // Proceed cleanly if user authorized a local browser file handle
        }
      }
      if (!effectiveDash?.workbook_connected) {
        const bhOnly = await syncRecordsToSavedHandleIfAuthorized(
          {
            documentId: Number(selectedId),
            recordIds: selectedRecordIds.length ? selectedRecordIds : null,
            worksheetName: docDetail?.destination_worksheet || null,
          },
          true
        );
        if (bhOnly?.synced) {
          const sheetNote = bhOnly.stats?.worksheet_name ? ` [${bhOnly.stats.worksheet_name}]` : '';
          setBanner({
            type: 'success',
            text: `Updated browser-authorized file "${bhOnly.handleName}"${sheetNote} (+${bhOnly.stats?.rows_added ?? 0} inserted, ${bhOnly.stats?.duplicates_skipped ?? 0} duplicates skipped).`,
          });
          await loadAll(selectedId);
          return;
        }
        setBanner({ type: 'warning', text: 'Connect an Excel workbook or authorize a local Excel file under Excel Connection.' });
        return;
      }
      const targetSheet = docDetail?.destination_worksheet || null;
      const res = await updateExcelWorkbook({
        document_id: Number(selectedId),
        file_path: effectiveDash.workbook_path,
        worksheet_name: targetSheet,
        column_mapping: customMapping,
        force_incompatible_columns: forceCompat,
      });
      const bh = await syncRecordsToSavedHandleIfAuthorized(
        {
          documentId: Number(selectedId),
          recordIds: selectedRecordIds.length ? selectedRecordIds : null,
          worksheetName: res.worksheet_name || targetSheet || null,
        },
        false
      ).catch(() => null);
      const bhNote = bh?.synced ? ` Also updated authorized file "${bh.handleName}" [${bh.stats?.worksheet_name || res.worksheet_name}].` : '';
      if (res.status === 'awaiting_approval') {
        setBanner({ type: 'warning', text: res.error_message });
        setTab('mapping');
      } else {
        setBanner({
          type: 'success',
          text: `${res.verification_details || 'Updated workbook cleanly'} in "${res.worksheet_name}" (+${res.rows_added} inserted, ${res.duplicates_skipped} duplicates skipped).${bhNote}`,
        });
      }
      await loadAll(selectedId);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSyncing(false);
    }
  };

  const filteredRecords = useMemo(() => {
    const q = recordSearch.trim().toLowerCase();
    return records.filter((r) => {
      if (recordStatusFilter !== 'all' && r.validation_status !== recordStatusFilter) return false;
      const origin = r.source_origin || 'document_extracted';
      if (provenanceFilter !== 'all' && origin !== provenanceFilter) return false;
      if (q) {
        const hay = `${r.field_name || ''} ${r.value || ''} ${r.category || ''} ${origin}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [records, recordSearch, recordStatusFilter, provenanceFilter]);

  const toggleRecordSelection = (recId) => {
    setSelectedRecordIds((prev) => (prev.includes(recId) ? prev.filter((id) => id !== recId) : [...prev, recId]));
  };

  const uncertainCount = records.filter((r) => r.validation_status === 'needs_review').length;
  const totalPages = content?.page_count || 1;
  const currentPageObj = (content?.pages || []).find((p) => p.page === pageIdx);

  return (
    <div>
      <div className="page-header">
        <div>
          <h2 className="page-title">Extracted Data</h2>
          <p className="page-desc">Review detected tables, headings, signal values, page references, and insert directly into Microsoft Excel.</p>
        </div>

        <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
          <select className="input" value={selectedId} onChange={(e) => setSelectedId(e.target.value)} style={{ width: 250 }}>
            <option value="">-- Select Document --</option>
            {documents.map((d) => (
              <option key={d.id} value={d.id}>#{d.id} · {d.filename}</option>
            ))}
          </select>

          <button className="btn btn-secondary" onClick={() => setShowPreview((p) => !p)}>
            <Eye size={14} /> {showPreview ? 'Hide Preview' : 'Show Preview'}
          </button>
          <button className="btn btn-secondary" onClick={handleApproveAllAndUpdate} disabled={syncing || records.length === 0}>
            <CheckCircle2 size={14} /> Approve All & Update Excel
          </button>
          <button className="btn btn-primary" onClick={() => handleUpdateExcel(true)} disabled={syncing || records.length === 0}>
            <Send size={14} /> {syncing ? 'Updating Excel...' : 'Update Excel Now'}
          </button>
          {dash?.workbook_connected && (
            <button
              type="button"
              className="btn btn-secondary"
              onClick={() =>
                downloadActiveExcel(dash.workbook_path, dash.workbook_name || 'ExcelFlow_Workbook.xlsx').catch((err) =>
                  setBanner({ type: 'danger', text: formatApiError(err) })
                )
              }
            >
              <Download size={14} /> Download Connected Excel
            </button>
          )}
          {selectedId && records.length > 0 && (
            <>
              <button
                type="button"
                className="btn btn-secondary"
                onClick={() =>
                  downloadDocumentExcel(
                    selectedId,
                    docDetail?.filename || 'Extracted_Data',
                    selectedRecordIds.length ? selectedRecordIds : null
                  ).catch((err) => setBanner({ type: 'danger', text: formatApiError(err) }))
                }
              >
                <Download size={14} /> {selectedRecordIds.length ? `Export ${selectedRecordIds.length} (.xlsx)` : 'Download XLSX'}
              </button>
              <button
                type="button"
                className="btn btn-secondary"
                title="Download Excel workbook with an Analytics_Summary formulas sheet"
                onClick={() =>
                  downloadDocumentExcel(
                    selectedId,
                    docDetail?.filename || 'Extracted_Data',
                    selectedRecordIds.length ? selectedRecordIds : null,
                    true
                  ).catch((err) => setBanner({ type: 'danger', text: formatApiError(err) }))
                }
              >
                <Download size={14} /> XLSX + Summary
              </button>
              <button
                type="button"
                className="btn btn-secondary"
                onClick={() =>
                  downloadDocumentCsv(
                    selectedId,
                    docDetail?.filename || 'Extracted_Data',
                    selectedRecordIds.length ? selectedRecordIds : null
                  ).catch((err) => setBanner({ type: 'danger', text: formatApiError(err) }))
                }
              >
                <Download size={14} /> {selectedRecordIds.length ? `Export ${selectedRecordIds.length} (.csv)` : 'Download CSV'}
              </button>
            </>
          )}
        </div>
      </div>

      {banner && <div className={`alerts alert-${banner.type}`}>{banner.text}</div>}

      {docDetail?.failed_pages && docDetail.failed_pages.length > 0 && (
        <div className="alerts alert-warning">
          <span>
            <AlertTriangle size={15} style={{ verticalAlign: 'middle', marginRight: 6 }} />
            <strong>{docDetail.failed_pages.length} page(s) could not be fully read:</strong>{' '}
            {docDetail.failed_pages.map((fp) => `Page ${fp.page}: ${fp.error}`).join(' | ')}
          </span>
        </div>
      )}

      {uncertainCount > 0 && (
        <div className="alerts alert-warning">
          <span>
            <AlertTriangle size={15} style={{ verticalAlign: 'middle', marginRight: 6 }} />
            <strong>{uncertainCount} uncertain extraction(s)</strong> flagged for review. Verify or correct values before updating Excel.
          </span>
        </div>
      )}

      {(docDetail?.quality_report ||
        docDetail?.cleaning_report ||
        docDetail?.skills_applied?.length > 0 ||
        (docDetail?.document_metadata && Object.keys(docDetail.document_metadata).length > 0)) && (
        <div className="card" style={{ marginBottom: 14, padding: '10px 14px', display: 'flex', flexDirection: 'column', gap: 6 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, fontSize: '0.8rem' }}>
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
              <strong>Excel Intelligence &amp; Quality Audit:</strong>
              {docDetail?.domain && (
                <span className="badge badge-neutral" style={{ textTransform: 'capitalize' }}>
                  {String(docDetail.domain).replace(/_/g, ' ')} ({Math.round((docDetail.domain_confidence || 0) * 100)}%)
                </span>
              )}
              {engInsights && (
                <span className="badge badge-success">
                  Engineering Drawing Plan Detected · 10 Sheets
                </span>
              )}
              {docDetail?.cleaning_report?.category_label && (
                <span className="meta-tag">{docDetail.cleaning_report.category_label}</span>
              )}
              {docDetail?.quality_report && (
                <span className="meta-tag">
                  Avg Conf {Math.round((docDetail.quality_report.overall_confidence || 0) * 100)}%
                </span>
              )}
              {docDetail?.cleaning_report && (
                <>
                  <span className="meta-tag">
                    {docDetail.cleaning_report.records_verified_count} verified · {docDetail.cleaning_report.records_needs_review_count + docDetail.cleaning_report.records_uncertain_count} review
                  </span>
                  {docDetail.cleaning_report.artifacts_removed_count > 0 && (
                    <span className="meta-tag">
                      {docDetail.cleaning_report.artifacts_removed_count} artifact(s) stripped
                    </span>
                  )}
                  {docDetail.cleaning_report.duplicates_removed_count > 0 && (
                    <span className="meta-tag">
                      {docDetail.cleaning_report.duplicates_removed_count} duplicate(s) removed
                    </span>
                  )}
                </>
              )}
              {docDetail?.stage_timings_ms?.total_ms !== undefined && (
                <span className="meta-tag">{Math.round(docDetail.stage_timings_ms.total_ms)}ms total</span>
              )}
              {(docDetail?.skills_applied || []).map((sk) => (
                <span key={sk} className="meta-tag">{sk}</span>
              ))}
            </div>
            {docDetail?.quality_report?.total_reconciliation_note && (
              <span style={{ fontSize: '0.76rem', color: 'var(--text-secondary)' }}>
                {docDetail.quality_report.total_reconciliation_note}
              </span>
            )}
          </div>
          {docDetail?.document_metadata && Object.keys(docDetail.document_metadata).length > 0 && (
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center', fontSize: '0.77rem' }}>
              <span style={{ color: 'var(--text-secondary)', fontWeight: 600 }}>Document Metadata:</span>
              {Object.entries(docDetail.document_metadata).map(([k, v]) => (
                <span key={k} className="meta-tag">
                  {k}: {v}
                </span>
              ))}
            </div>
          )}
          {((docDetail?.quality_report?.warnings || []).length > 0 || (docDetail?.cleaning_report?.cleaning_notes || []).length > 0) && (
            <div style={{ fontSize: '0.77rem', color: 'var(--warning-text)' }}>
              {[...(docDetail?.cleaning_report?.cleaning_notes || []), ...(docDetail?.quality_report?.warnings || [])].join(' · ')}
            </div>
          )}
        </div>
      )}

      {engInsights && (
        <div className="card" style={{ marginBottom: 14, padding: '14px 16px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 10 }}>
            <div>
              <strong style={{ fontSize: '0.94rem' }}>Engineering Document Understanding Dashboard</strong>
              <div style={{ fontSize: '0.78rem', color: 'var(--text-secondary)', marginTop: 2 }}>
                {engInsights.overview?.railway_zone} · {engInsights.overview?.division} · {engInsights.overview?.drawing_title} ({engInsights.overview?.drawing_number})
              </div>
            </div>
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
              <Link to={`/railway-graph?id=${selectedId}`} className="btn btn-primary btn-sm" style={{ textDecoration: 'none' }}>
                Interactive Railway Graph
              </Link>
              <span className="badge badge-success">
                Confidence: {Math.round((engInsights.overall_confidence || 0) * 100)}%
              </span>
              <span className={`badge ${(engInsights.manual_verification_required_count || 0) > 0 ? 'badge-warning' : 'badge-success'}`}>
                {engInsights.manual_verification_required_count || 0} item(s) for review
              </span>
              <span className="badge badge-neutral">
                {engInsights.overview?.page_dimensions || `${docDetail?.page_count || 1} page(s)`}
              </span>
            </div>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(125px, 1fr))', gap: 8 }}>
            {[
              ['Signals', (engInsights.signals || []).length],
              ['Tracks & Turnouts', (engInsights.tracks || []).length],
              ['Level Crossings', (engInsights.level_crossings || []).length],
              ['Aspect Charts', (engInsights.aspect_charts || []).length],
              ['Routes / Overlaps', (engInsights.routes || []).length],
              ['Chainages / Meas.', (engInsights.measurements || []).length],
              ['Signatories', (engInsights.approvals || []).length],
              ['Annotations', (engInsights.annotations || []).length],
            ].map(([label, val]) => (
              <div key={label} style={{ padding: '8px 10px', borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)' }}>
                <div style={{ fontSize: '0.72rem', color: 'var(--text-secondary)' }}>{label}</div>
                <div style={{ fontSize: '1.05rem', fontWeight: 700 }}>{val}</div>
              </div>
            ))}
          </div>
        </div>
      )}

      {!docDetail ? (
        <div className="card empty-state">Upload and select a document to view extracted tables and data.</div>
      ) : (
        <div className={showPreview ? 'split-grid' : ''}>
          {showPreview && (
            <div className="card">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10, gap: 8, flexWrap: 'wrap' }}>
                <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                  {Array.from({ length: totalPages }, (_, i) => i + 1).map((p) => (
                    <button key={p} className={`btn btn-sm ${p === pageIdx ? 'btn-primary' : 'btn-secondary'}`} onClick={() => setPageIdx(p)}>
                      Page {p}
                    </button>
                  ))}
                </div>
                <div style={{ display: 'flex', gap: 4 }}>
                  <button className="btn btn-secondary btn-sm" onClick={() => setZoom((z) => Math.max(0.5, z - 0.15))}><ZoomOut size={13} /></button>
                  <button className="btn btn-secondary btn-sm" onClick={() => setZoom((z) => Math.min(2.0, z + 0.15))}><ZoomIn size={13} /></button>
                </div>
              </div>
              <div className="viewer-box">
                <img src={getPagePreviewUrl(selectedId, pageIdx)} alt={`Page ${pageIdx}`} style={{ width: `${Math.round(zoom * 100)}%`, maxWidth: 'none', borderRadius: 4 }} />
              </div>
              {currentPageObj && (
                <div style={{ marginTop: 8, fontSize: '0.76rem', color: 'var(--text-muted)' }}>
                  Engine: {currentPageObj.ocr_engine} · {currentPageObj.word_count} words
                </div>
              )}
            </div>
          )}

          <div className="card" style={{ minWidth: 0 }}>
            <div className="tabs">
              {engInsights && (
                <button className={`tab ${tab === 'engineering' ? 'active' : ''}`} onClick={() => setTab('engineering')}>
                  Engineering Drawing (10 Sheets)
                </button>
              )}
              <button className={`tab ${tab === 'records' ? 'active' : ''}`} onClick={() => setTab('records')}>Extracted Records ({records.length})</button>
              <button className={`tab ${tab === 'tables' ? 'active' : ''}`} onClick={() => setTab('tables')}>Detected Tables ({tables.length})</button>
              <button className={`tab ${tab === 'signals' ? 'active' : ''}`} onClick={() => setTab('signals')}>Signals & Diagrams ({railwaySignals.length + diagrams.length})</button>
              <button className={`tab ${tab === 'rag' ? 'active' : ''}`} onClick={() => setTab('rag')}>RAG Context & Vectors ({ragContext?.chunks_count || 0})</button>
              <button className={`tab ${tab === 'mapping' ? 'active' : ''}`} onClick={() => setTab('mapping')}>Excel Mapping</button>
              <button className={`tab ${tab === 'json' ? 'active' : ''}`} onClick={() => setTab('json')}>Structured JSON</button>
            </div>

            {tab === 'records' && (
              <>
                <div style={{ display: 'flex', gap: 8, marginBottom: 10, flexWrap: 'wrap', alignItems: 'center' }}>
                  <div style={{ position: 'relative', flex: 1, minWidth: 180 }}>
                    <Search size={14} style={{ position: 'absolute', left: 10, top: 11, color: 'var(--text-muted)' }} />
                    <input
                      className="input"
                      style={{ paddingLeft: 30 }}
                      value={recordSearch}
                      onChange={(e) => setRecordSearch(e.target.value)}
                      placeholder="Search fields or values..."
                    />
                  </div>
                  <select className="input" style={{ width: 'auto' }} value={recordStatusFilter} onChange={(e) => setRecordStatusFilter(e.target.value)}>
                    <option value="all">All Statuses</option>
                    <option value="valid">Valid</option>
                    <option value="approved">Approved</option>
                    <option value="needs_review">Needs Review</option>
                    <option value="rejected">Rejected</option>
                  </select>
                  <select className="input" style={{ width: 'auto' }} value={provenanceFilter} onChange={(e) => setProvenanceFilter(e.target.value)}>
                    <option value="all">All Origins</option>
                    <option value="document_extracted">Document Extracted</option>
                    <option value="calculated">Calculated</option>
                    <option value="reference_retrieved">Reference Retrieved</option>
                    <option value="ai_inferred">AI Inferred</option>
                    <option value="uncertain">Uncertain</option>
                  </select>
                  <button
                    type="button"
                    className="btn btn-secondary btn-sm"
                    onClick={() =>
                      setSelectedRecordIds(
                        selectedRecordIds.length === filteredRecords.length ? [] : filteredRecords.map((r) => r.id)
                      )
                    }
                  >
                    {selectedRecordIds.length === filteredRecords.length && filteredRecords.length > 0 ? 'Unselect All' : 'Select All'}
                  </button>
                </div>
                <div className="table-wrap" style={{ maxHeight: 500, overflowY: 'auto' }}>
                  <table className="data-table">
                    <thead>
                      <tr>
                        <th style={{ width: 34 }}></th>
                        <th>Field / Label</th>
                        <th>Value</th>
                        <th>Origin & Ref</th>
                        <th>Confidence</th>
                        <th>Validation</th>
                        <th style={{ textAlign: 'right' }}>Actions</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredRecords.map((r) => {
                        const ed = editing[r.id];
                        const origin = r.source_origin || 'document_extracted';
                        const originLabel =
                          origin === 'reference_retrieved'
                            ? 'Ref Dataset'
                            : origin === 'calculated'
                              ? 'Calculated'
                              : origin === 'ai_inferred'
                                ? 'AI Inferred'
                                : origin === 'uncertain'
                                  ? 'Uncertain'
                                  : 'Doc Extracted';
                        return (
                          <tr key={r.id}>
                            <td>
                              <input
                                type="checkbox"
                                checked={selectedRecordIds.includes(r.id)}
                                onChange={() => toggleRecordSelection(r.id)}
                              />
                            </td>
                            <td>
                              {ed ? (
                                <input className="input" value={ed.field_name} onChange={(e) => setEditing((prev) => ({ ...prev, [r.id]: { ...ed, field_name: e.target.value } }))} />
                              ) : (
                                <strong>{r.field_name}</strong>
                              )}
                            </td>
                            <td>
                              {ed ? (
                                <input className="input" value={ed.value} onChange={(e) => setEditing((prev) => ({ ...prev, [r.id]: { ...ed, value: e.target.value } }))} />
                              ) : (
                                <span style={!String(r.value || '').trim() ? { color: 'var(--warning-text)', fontStyle: 'italic' } : undefined}>
                                  {String(r.value || '').trim() ? `${r.value}${r.unit ? ` ${r.unit}` : ''}` : 'Missing value'}
                                </span>
                              )}
                            </td>
                            <td style={{ fontSize: '0.76rem', color: 'var(--text-secondary)' }}>
                              {originLabel} · Page {r.page_number || 1}
                            </td>
                            <td style={{ fontFamily: 'JetBrains Mono, monospace', fontSize: '0.78rem' }}>{Math.round((r.confidence || 0) * 100)}%</td>
                            <td>
                              <span className={`badge badge-${r.validation_status}`}>{r.validation_status.replace(/_/g, ' ')}</span>
                              {r.validation_note && <div style={{ fontSize: '0.7rem', color: 'var(--text-muted)' }}>{r.validation_note}</div>}
                            </td>
                            <td>
                              <div style={{ display: 'flex', gap: 4, justifyContent: 'flex-end' }}>
                                {ed ? (
                                  <button className="btn btn-primary btn-sm" onClick={() => handleSaveRecord(r)}><Save size={12} /> Save</button>
                                ) : (
                                  <button className="btn btn-secondary btn-sm" onClick={() => setEditing((prev) => ({ ...prev, [r.id]: { field_name: r.field_name, value: r.value || '' } }))}>Edit</button>
                                )}
                                <button className="btn btn-secondary btn-sm" onClick={() => handleSetStatus(r.id, 'approved')} title="Approve"><CheckCircle2 size={12} /></button>
                                <button className="btn btn-danger btn-sm" onClick={() => handleSetStatus(r.id, 'rejected')} title="Reject"><XCircle size={12} /></button>
                              </div>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </>
            )}

            {tab === 'tables' && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 14, maxHeight: 500, overflowY: 'auto' }}>
                {tables.length === 0 ? (
                  <p className="empty-state">No structured tables detected.</p>
                ) : (
                  tables.map((t) => (
                    <div key={t.id} style={{ border: '1px solid var(--border)', borderRadius: 8, overflow: 'hidden' }}>
                      <div style={{ padding: '8px 12px', background: 'var(--bg-subtle)', display: 'flex', justifyContent: 'space-between', fontSize: '0.82rem' }}>
                        <strong>{t.title || `Table #${t.table_index}`}</strong>
                        <span>Page {t.page_number} · {t.extraction_method} · {Math.round((t.confidence || 0.9) * 100)}%</span>
                      </div>
                      <div className="table-wrap" style={{ border: 'none', borderRadius: 0 }}>
                        <table className="data-table">
                          <thead><tr>{t.headers.map((h, i) => <th key={i}>{h}</th>)}</tr></thead>
                          <tbody>{t.rows.map((row, rIdx) => <tr key={rIdx}>{row.map((c, cIdx) => <td key={cIdx}>{c}</td>)}</tr>)}</tbody>
                        </table>
                      </div>
                    </div>
                  ))
                )}
              </div>
            )}

            {tab === 'signals' && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 14, maxHeight: 640, overflowY: 'auto' }}>
                {railwaySignals.length > 0 && (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                      <div className="alerts alert-warning" style={{ marginBottom: 0, flex: 1 }}>
                        <AlertTriangle size={15} />
                        <span>
                          <strong>Railway Signal Safety Notice:</strong> Local computer-vision signal readings require human verification (<code>REVIEW_REQUIRED</code>) and must not be relied upon for train movement authority.
                        </span>
                      </div>
                      <button
                        type="button"
                        className="btn btn-primary btn-sm"
                        onClick={() =>
                          downloadSignalMasterWorkbook(
                            selectedId,
                            `Railway_Signal_Master_Doc_${selectedId}.xlsx`
                          ).catch((err) => setBanner({ type: 'danger', text: formatApiError(err) }))
                        }
                      >
                        <Download size={14} /> Signal Master Report (.xlsx)
                      </button>
                    </div>

                    {/* Preserved Original Signal Image with Interactive SVG Lens, Feather & Board Overlay */}
                    {railwaySignals[0]?.image_url && (
                      <div style={{ border: '1px solid var(--border)', borderRadius: 10, padding: 12, background: '#0F172A' }}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8, color: '#E2E8F0', fontSize: '0.78rem', flexWrap: 'wrap', gap: 8 }}>
                          <span><strong>Preserved Original Image — Complex CV Overlay (Main + Route Feathers + Subsidiary + Boards)</strong></span>
                          <span style={{ fontFamily: 'monospace', color: '#94A3B8' }}>
                            {railwaySignals[0].image_width || 0}×{railwaySignals[0].image_height || 0}px · {railwaySignals.length} head(s)
                          </span>
                        </div>
                        <div style={{ position: 'relative', width: '100%', maxHeight: 300, display: 'flex', justifyContent: 'center', overflow: 'hidden', borderRadius: 6, background: '#020617' }}>
                          <div style={{ position: 'relative', display: 'inline-block', maxHeight: 300 }}>
                            <img
                              src={appendPreviewToken(railwaySignals[0].image_url)}
                              alt="Railway Signal Detection"
                              style={{ display: 'block', maxHeight: 300, maxWidth: '100%', width: 'auto', height: 'auto' }}
                            />
                            {railwaySignals[0].image_width > 0 && railwaySignals[0].image_height > 0 && (
                              <svg
                                viewBox={`0 0 ${railwaySignals[0].image_width} ${railwaySignals[0].image_height}`}
                                style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', pointerEvents: 'none' }}
                              >
                                {railwaySignals.map((sig) => {
                                  const strokeCol = sig.visible_light_color?.includes('RED')
                                    ? '#EF4444'
                                    : sig.visible_light_color?.includes('GREEN')
                                      ? '#10B981'
                                      : sig.visible_light_color?.includes('YELLOW')
                                        ? '#F59E0B'
                                        : '#38BDF8';
                                  const featherLenses = (sig.detected_lenses || []).filter((l) => l.role === 'ROUTE_FEATHER');
                                  const featherPoints = featherLenses.map((l) => `${l.cx},${l.cy}`).join(' ');
                                  return (
                                    <g key={sig.id}>
                                      {sig.bbox && (
                                        <rect
                                          x={sig.bbox.x}
                                          y={sig.bbox.y}
                                          width={sig.bbox.w}
                                          height={sig.bbox.h}
                                          fill="none"
                                          stroke={strokeCol}
                                          strokeWidth="3"
                                          strokeDasharray="6 3"
                                        />
                                      )}
                                      {featherLenses.length >= 2 && (
                                        <polyline
                                          points={featherPoints}
                                          fill="none"
                                          stroke="#38BDF8"
                                          strokeWidth="3"
                                          strokeDasharray="5 3"
                                        />
                                      )}
                                      {(sig.detected_lenses || []).map((lens, li) => {
                                        const isFeather = lens.role === 'ROUTE_FEATHER';
                                        const isSub = lens.role === 'SHUNT_POSITION' || lens.role === 'CALLING_ON';
                                        const ringStroke = isFeather ? '#38BDF8' : isSub ? '#FBBF24' : '#FFFFFF';
                                        const tagText = isFeather
                                          ? 'FEATHER'
                                          : lens.role === 'CALLING_ON'
                                            ? 'CALLING-ON'
                                            : lens.role === 'SHUNT_POSITION'
                                              ? 'SHUNT'
                                              : `${lens.color} (${Math.round((lens.confidence || 0) * 100)}%)`;
                                        return (
                                          <g key={li}>
                                            <circle
                                              cx={lens.cx}
                                              cy={lens.cy}
                                              r={Math.max(8, lens.r + 3)}
                                              fill="none"
                                              stroke={ringStroke}
                                              strokeWidth="2.5"
                                              strokeDasharray={isSub ? '4 2' : undefined}
                                            />
                                            <text
                                              x={lens.cx + Math.max(10, lens.r + 6)}
                                              y={Math.max(18, lens.cy + 4)}
                                              fill={ringStroke}
                                              fontSize="13"
                                              fontWeight="700"
                                              fontFamily="monospace"
                                            >
                                              {tagText}
                                            </text>
                                          </g>
                                        );
                                      })}
                                      {(sig.detected_boards || []).map((brd, bi) => (
                                        <g key={`b-${bi}`}>
                                          <rect
                                            x={brd.bbox?.x ?? brd.x}
                                            y={brd.bbox?.y ?? brd.y}
                                            width={brd.bbox?.w ?? brd.w}
                                            height={brd.bbox?.h ?? brd.h}
                                            fill="none"
                                            stroke="#FACC15"
                                            strokeWidth="3"
                                          />
                                          {brd.ocr_label && (
                                            <text
                                              x={brd.bbox?.x ?? brd.x}
                                              y={Math.max(14, (brd.bbox?.y ?? brd.y) - 4)}
                                              fill="#FACC15"
                                              fontSize="12"
                                              fontWeight="700"
                                              fontFamily="monospace"
                                            >
                                              {brd.ocr_label}
                                            </text>
                                          )}
                                        </g>
                                      ))}
                                    </g>
                                  );
                                })}
                              </svg>
                            )}
                          </div>
                        </div>
                      </div>
                    )}

                    {railwaySignals.map((sig) => {
                      const sed = signalEdits[sig.id] || {};
                      const colorVal = (sed.visible_light_color ?? sig.visible_light_color ?? 'UNKNOWN').toUpperCase();
                      const confPct = Math.round((sig.confidence_score || 0) * 100);
                      const colorBadgeCls = colorVal.includes('RED')
                        ? 'badge-danger'
                        : colorVal.includes('GREEN')
                          ? 'badge-success'
                          : colorVal.includes('YELLOW')
                            ? 'badge-warning'
                            : 'badge-neutral';
                      const alertCls =
                        sig.alert_level === 'STOP_DANGER' || sig.alert_level === 'FAULT_UNLIT'
                          ? 'badge-danger'
                          : sig.alert_level === 'CAUTION'
                            ? 'badge-warning'
                            : 'badge-success';
                      return (
                        <div key={sig.id} style={{ border: '1px solid var(--border)', borderRadius: 10, padding: 14, background: 'rgba(255,255,255,0.85)' }}>
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
                            <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                              <strong>Head #{sig.signal_head_number || 1}</strong>
                              <span className={`badge ${colorBadgeCls}`}>{sig.signal_aspect || colorVal}</span>
                              {sig.alert_level && (
                                <span className={`badge ${alertCls}`}>{sig.alert_level}</span>
                              )}
                              <span className={`badge ${sig.illumination_status === 'ILLUMINATED' ? 'badge-success' : 'badge-warning'}`}>
                                {sig.illumination_status}
                              </span>
                              <span className={`badge ${sig.verification_status === 'VERIFIED' ? 'badge-success' : (sig.verification_status === 'REJECTED' ? 'badge-danger' : 'badge-warning')}`}>
                                {sig.verification_status}
                              </span>
                            </div>
                            <span style={{ fontSize: '0.76rem', color: 'var(--text-muted)', fontFamily: 'monospace' }}>
                              {sig.signal_type} · {sig.number_of_visible_aspects ?? 0} aspect(s) · {confPct}% conf
                            </span>
                          </div>

                          {(sig.route_indication || sig.subsidiary_signal || sig.recommended_speed_kmh !== undefined || (sig.marker_plates && sig.marker_plates.length > 0)) && (
                            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center', marginBottom: 10, fontSize: '0.76rem' }}>
                              {sig.route_indication && (
                                <span className="meta-tag" style={{ borderColor: '#0284C7', color: '#0369A1' }}>
                                  Route Feather: {sig.route_indication}
                                </span>
                              )}
                              {sig.subsidiary_signal && (
                                <span className="meta-tag" style={{ borderColor: '#D97706', color: '#92400E' }}>
                                  Subsidiary: {sig.subsidiary_signal}
                                </span>
                              )}
                              {sig.recommended_speed_kmh !== undefined && (
                                <span className="meta-tag">Speed Rule: {sig.recommended_speed_kmh} km/h</span>
                              )}
                              {(sig.marker_plates || []).map((mp) => (
                                <span key={mp} className="meta-tag">Marker: {mp}</span>
                              ))}
                            </div>
                          )}

                          {/* Visual Confidence Meter */}
                          <div style={{ marginBottom: 10 }}>
                            <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.72rem', color: 'var(--text-muted)', marginBottom: 3 }}>
                              <span>Local CV Confidence</span>
                              <strong>{confPct}% {confPct < 75 ? '— Low confidence: inspect closely' : '— High confidence (still requires operator sign-off)'}</strong>
                            </div>
                            <div className="progress-track" style={{ height: 6 }}>
                              <div
                                className="progress-fill"
                                style={{
                                  width: `${confPct}%`,
                                  background: confPct >= 80 ? 'var(--success)' : confPct >= 60 ? 'var(--warning)' : 'var(--danger)',
                                }}
                              />
                            </div>
                          </div>

                          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: 8, marginBottom: 10 }}>
                            <div>
                              <label className="field-label" style={{ fontSize: '0.7rem' }}>Signal ID</label>
                              <input
                                className="input"
                                value={sed.signal_id ?? (sig.signal_id || '')}
                                placeholder="Unread / Optional"
                                onChange={(e) => setSignalEdits((p) => ({ ...p, [sig.id]: { ...p[sig.id], signal_id: e.target.value } }))}
                              />
                            </div>
                            <div>
                              <label className="field-label" style={{ fontSize: '0.7rem' }}>Light Color / Aspect</label>
                              <input
                                className="input"
                                value={sed.visible_light_color ?? (sig.visible_light_color || '')}
                                onChange={(e) => setSignalEdits((p) => ({ ...p, [sig.id]: { ...p[sig.id], visible_light_color: e.target.value } }))}
                              />
                            </div>
                            <div>
                              <label className="field-label" style={{ fontSize: '0.7rem' }}>Illumination</label>
                              <select
                                className="input"
                                value={sed.illumination_status ?? (sig.illumination_status || 'UNKNOWN')}
                                onChange={(e) => setSignalEdits((p) => ({ ...p, [sig.id]: { ...p[sig.id], illumination_status: e.target.value } }))}
                              >
                                <option value="ILLUMINATED">ILLUMINATED</option>
                                <option value="UNLIT">UNLIT</option>
                                <option value="PARTIAL_GLARE">PARTIAL_GLARE</option>
                                <option value="UNKNOWN">UNKNOWN</option>
                              </select>
                            </div>
                            <div>
                              <label className="field-label" style={{ fontSize: '0.7rem' }}>Light Position</label>
                              <input
                                className="input"
                                value={sed.light_position ?? (sig.light_position || '')}
                                onChange={(e) => setSignalEdits((p) => ({ ...p, [sig.id]: { ...p[sig.id], light_position: e.target.value } }))}
                              />
                            </div>
                            <div>
                              <label className="field-label" style={{ fontSize: '0.7rem' }}>Route Feather / Indicators</label>
                              <input
                                className="input"
                                value={sed.route_indication ?? (sig.route_indication || sig.indicators || '')}
                                placeholder="e.g. FEATHER_LEFT_45"
                                onChange={(e) => setSignalEdits((p) => ({ ...p, [sig.id]: { ...p[sig.id], route_indication: e.target.value, indicators: e.target.value } }))}
                              />
                            </div>
                            <div>
                              <label className="field-label" style={{ fontSize: '0.7rem' }}>Speed Limit (km/h)</label>
                              <input
                                type="number"
                                className="input"
                                value={sed.recommended_speed_kmh ?? (sig.recommended_speed_kmh ?? '')}
                                placeholder="km/h"
                                onChange={(e) => setSignalEdits((p) => ({ ...p, [sig.id]: { ...p[sig.id], recommended_speed_kmh: e.target.value } }))}
                              />
                            </div>
                            <div style={{ gridColumn: '1 / -1' }}>
                              <label className="field-label" style={{ fontSize: '0.7rem' }}>Engineering Annotations &amp; Signalling Notes</label>
                              <input
                                className="input"
                                value={sed.annotations ?? (sig.annotations || '')}
                                placeholder="Markers, interlocking notes, speed boards..."
                                onChange={(e) => setSignalEdits((p) => ({ ...p, [sig.id]: { ...p[sig.id], annotations: e.target.value } }))}
                              />
                            </div>
                          </div>
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                            <span style={{ fontSize: '0.75rem', color: 'var(--text-secondary)' }}>
                              {sig.extracted_text ? `Text: ${sig.extracted_text.slice(0, 120)}` : `${(sig.detected_boards || []).length} board(s) · No mast text detected`}
                            </span>
                            <div style={{ display: 'flex', gap: 6 }}>
                              <button
                                className="btn btn-primary btn-sm"
                                onClick={async () => {
                                  try {
                                    await verifyRailwaySignal(sig.id, { ...sed, verification_status: 'VERIFIED' });
                                    setBanner({ type: 'success', text: `Signal Head #${sig.signal_head_number || 1} verified by operator and synced to Excel.` });
                                    await loadAll(selectedId);
                                  } catch (err) {
                                    setBanner({ type: 'danger', text: formatApiError(err) });
                                  }
                                }}
                              >
                                <CheckCircle2 size={12} /> Verify Signal
                              </button>
                              <button
                                className="btn btn-danger btn-sm"
                                onClick={async () => {
                                  try {
                                    await verifyRailwaySignal(sig.id, { ...sed, verification_status: 'REJECTED' });
                                    await loadAll(selectedId);
                                  } catch (err) {
                                    setBanner({ type: 'danger', text: formatApiError(err) });
                                  }
                                }}
                              >
                                <XCircle size={12} /> Reject
                              </button>
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}

                {diagrams.length === 0 && railwaySignals.length === 0 ? (
                  <p className="empty-state">No diagrams or visual signal schematics detected.</p>
                ) : (
                  diagrams.map((d) => (
                    <div key={d.id} style={{ border: '1px solid var(--border)', borderRadius: 8, padding: 14 }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 8 }}>
                        <strong>Page {d.page_number} · {d.analysis?.diagram_type?.replace(/_/g, ' ')}</strong>
                        <span className="badge badge-neutral">{d.provider} · {Math.round((d.analysis?.confidence || 0) * 100)}%</span>
                      </div>
                      <img src={appendPreviewToken(d.url)} alt={d.filename} style={{ width: '100%', maxHeight: 200, objectFit: 'contain', background: '#0F172A', borderRadius: 6, marginBottom: 10 }} />
                      {(d.analysis?.symbols || []).length > 0 && (
                        <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 6 }}>
                          {d.analysis.symbols.map((s, i) => <span key={i} className="meta-tag">{s.designator} ({s.symbol_name})</span>)}
                        </div>
                      )}
                      {d.analysis?.description && <p style={{ fontSize: '0.84rem', color: 'var(--text-secondary)' }}>{d.analysis.description}</p>}
                    </div>
                  ))
                )}
              </div>
            )}

            {tab === 'rag' && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 14, maxHeight: 540, overflowY: 'auto' }}>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 12, alignItems: 'center', padding: 12, borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--border)', fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
                  <span className="badge badge-success">{ragContext?.vector_store?.vector_db || 'Local Persistent Vector Index'}</span>
                  <span>Model: <strong style={{ color: 'var(--text-primary)' }}>{ragContext?.vector_store?.embedding_model || 'all-MiniLM-L6-v2'}</strong> ({ragContext?.vector_store?.dimension || 384}-d)</span>
                  <span>Chunks: <strong style={{ color: 'var(--text-primary)' }}>{ragContext?.chunks_count || 0}</strong></span>
                  {ragContext?.content_hash && (
                    <span style={{ fontFamily: 'JetBrains Mono, monospace', fontSize: '0.75rem' }}>SHA256: {ragContext.content_hash.slice(0, 12)}</span>
                  )}
                  {ragContext?.duplicate_of_document_id && (
                    <span className="badge badge-warning">Duplicate of Doc #{ragContext.duplicate_of_document_id}</span>
                  )}
                </div>

                <form onSubmit={handleRunRagQuery} style={{ display: 'flex', gap: 8 }}>
                  <input
                    className="input"
                    value={ragQueryText}
                    onChange={(e) => setRagQueryText(e.target.value)}
                    placeholder="Semantic RAG query (e.g. 'operating voltage tolerances' or 'debit transactions')..."
                  />
                  <button type="submit" className="btn btn-primary" disabled={ragSearching}>
                    {ragSearching ? 'Retrieving...' : 'Semantic Retrieve'}
                  </button>
                </form>

                {ragQueryResult && (
                  <div style={{ border: '1px solid var(--primary-border)', borderRadius: 8, padding: 12, background: 'var(--primary-tint)' }}>
                    <div style={{ fontWeight: 600, fontSize: '0.84rem', marginBottom: 6 }}>
                      Hybrid Retrieval ({ragQueryResult.retrieval_strategy}) · {ragQueryResult.retrieved_count} hit(s)
                    </div>
                    <pre style={{ whiteSpace: 'pre-wrap', fontSize: '0.79rem', marginBottom: 10 }}>{ragQueryResult.grounded_answer}</pre>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                      {(ragQueryResult.results || []).map((hit) => (
                        <div key={hit.vector_id} style={{ background: '#FFFFFF', padding: 8, borderRadius: 6, border: '1px solid var(--border)', fontSize: '0.78rem' }}>
                          <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 4, flexWrap: 'wrap', gap: 6 }}>
                            <strong>{hit.source_ref || `Page ${hit.page_number}`}</strong>
                            <span style={{ fontFamily: 'monospace', color: 'var(--text-muted)' }}>
                              cos={hit.cosine_score} · bm25={hit.bm25_score} · rrf={hit.rrf_score}
                            </span>
                          </div>
                          <div style={{ color: 'var(--text-secondary)', whiteSpace: 'pre-wrap' }}>{hit.content.slice(0, 320)}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                <div>
                  <div style={{ fontWeight: 600, fontSize: '0.84rem', marginBottom: 6 }}>
                    Contextual Retrieval Logs ({ragContext?.retrieval_logs?.length || 0})
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                    {(ragContext?.retrieval_logs || []).map((lg) => (
                      <div key={lg.id} style={{ padding: 10, borderRadius: 6, border: '1px solid var(--border)', fontSize: '0.78rem' }}>
                        <div style={{ fontWeight: 600 }}>{lg.query_text}</div>
                        <div style={{ color: 'var(--text-secondary)', marginTop: 2 }}>{lg.context_summary}</div>
                      </div>
                    ))}
                  </div>
                </div>

                <div>
                  <div style={{ fontWeight: 600, fontSize: '0.84rem', marginBottom: 6 }}>
                    Indexed Structure-Aware Chunks ({ragContext?.chunks?.length || 0})
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                    {(ragContext?.chunks || []).map((chk) => (
                      <div key={chk.vector_id} style={{ padding: 10, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)', fontSize: '0.78rem' }}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', gap: 8, marginBottom: 4, flexWrap: 'wrap' }}>
                          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                            <span className="badge badge-neutral">{chk.chunk_type}</span>
                            <strong>Page {chk.page_number}</strong>
                            <span>{chk.table_title || chk.section_heading}</span>
                          </div>
                          <span style={{ fontFamily: 'monospace', color: 'var(--text-muted)' }}>
                            {chk.vector_id} · {chk.embedding_dim}d · {chk.token_count} tok
                          </span>
                        </div>
                        <pre style={{ whiteSpace: 'pre-wrap', fontFamily: 'inherit', color: 'var(--text-secondary)', margin: 0 }}>
                          {chk.content.slice(0, 360)}
                        </pre>
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            )}

            {tab === 'mapping' && !mappingInfo && (
              <div className="empty-state">
                <p style={{ marginBottom: 10 }}>
                  Connect or auto-attach a workbook first to preview schema-to-column mapping rules.
                </p>
                <Link to="/excel" className="btn btn-primary btn-sm">Open Excel Connection</Link>
              </div>
            )}

            {tab === 'mapping' && mappingInfo && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
                <div style={{ fontSize: '0.84rem', color: 'var(--text-secondary)' }}>
                  Workbook: <strong>{mappingInfo.workbook_name}</strong> · Worksheet: <strong>{mappingInfo.worksheet_name}</strong> ({mappingInfo.total_candidate_records} rows staged)
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                  {(mappingInfo.target_headers || []).map((hdr) => (
                    <div key={hdr} style={{ display: 'grid', gridTemplateColumns: '180px 24px 1fr', alignItems: 'center', gap: 6 }}>
                      <span style={{ fontWeight: 600, fontSize: '0.83rem' }}>{hdr}</span>
                      <span style={{ color: 'var(--text-muted)' }}>←</span>
                      <select
                        className="input"
                        value={customMapping[hdr] || ''}
                        onChange={(e) => setCustomMapping((prev) => ({ ...prev, [hdr]: e.target.value }))}
                      >
                        <option value="">(unmapped / leave blank)</option>
                        {(mappingInfo.source_fields || []).map((sf) => <option key={sf} value={sf}>{sf}</option>)}
                      </select>
                    </div>
                  ))}
                </div>
                <div className="table-wrap">
                  <table className="data-table">
                    <thead><tr>{(mappingInfo.target_headers || []).map((h) => <th key={h}>{h}</th>)}</tr></thead>
                    <tbody>
                      {(mappingInfo.preview_rows || []).map((row, idx) => (
                        <tr key={idx}>{(mappingInfo.target_headers || []).map((h) => <td key={h}>{String(row[h] ?? '')}</td>)}</tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {tab === 'engineering' && engInsights && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
                <div>
                  <h4 style={{ fontSize: '0.9rem', fontWeight: 600, marginBottom: 8 }}>
                    Level Crossing Schedule ({(engInsights.level_crossings || []).length})
                  </h4>
                  <div className="table-wrap">
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>LC Number</th>
                          <th>Class</th>
                          <th>Manning</th>
                          <th>Chainage</th>
                          <th>KM Ref</th>
                          <th>OHE Mast</th>
                          <th>TVU Details</th>
                          <th>Status</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(engInsights.level_crossings || []).map((lc, i) => (
                          <tr key={i}>
                            <td><strong>{lc.lc_number}</strong></td>
                            <td>{lc.classification}</td>
                            <td>{lc.manning_status}</td>
                            <td>{lc.chainage}</td>
                            <td>{lc.km_reference}</td>
                            <td>{lc.ohe_mast_ref}</td>
                            <td>{lc.tvu_details}</td>
                            <td>
                              <span className={`badge ${lc.verification_status === 'valid' ? 'badge-success' : 'badge-warning'}`}>
                                {lc.verification_status}
                              </span>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div>
                  <h4 style={{ fontSize: '0.9rem', fontWeight: 600, marginBottom: 8 }}>
                    Signal Aspect Control Charts ({(engInsights.aspect_charts || []).length} rows)
                  </h4>
                  <div className="table-wrap">
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>Direction</th>
                          <th>Line / Row</th>
                          <th>Signal Columns</th>
                          <th>Confidence</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(engInsights.aspect_charts || []).map((ch, i) => (
                          <tr key={i}>
                            <td><strong>{ch.direction}</strong></td>
                            <td>{ch.line_no}</td>
                            <td style={{ fontFamily: 'monospace', fontSize: '0.78rem' }}>
                              {Object.entries(ch.signal_columns || {}).filter(([, v]) => v).map(([k, v]) => `${k}: ${v}`).join(' · ') || '—'}
                            </td>
                            <td>{Math.round((ch.confidence || 0) * 100)}%</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div>
                  <h4 style={{ fontSize: '0.9rem', fontWeight: 600, marginBottom: 8 }}>
                    Approval &amp; Digital Signatures ({(engInsights.approvals || []).length})
                  </h4>
                  <div className="table-wrap">
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>Designation</th>
                          <th>Signatory Name</th>
                          <th>Signature Date</th>
                          <th>Status</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(engInsights.approvals || []).map((ap, i) => (
                          <tr key={i}>
                            <td><strong>{ap.designation}</strong></td>
                            <td>{ap.name}</td>
                            <td>{ap.signature_date}</td>
                            <td>
                              <span className={`badge ${ap.verification_status === 'valid' ? 'badge-success' : 'badge-warning'}`}>
                                {ap.verification_status}
                              </span>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div>
                  <h4 style={{ fontSize: '0.9rem', fontWeight: 600, marginBottom: 8 }}>
                    Verification &amp; Uncertainty Log ({(engInsights.verification_items || []).length})
                  </h4>
                  <div className="table-wrap" style={{ maxHeight: 260, overflowY: 'auto' }}>
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>Section</th>
                          <th>Item / Key</th>
                          <th>Status</th>
                          <th>Confidence</th>
                          <th>Notes</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(engInsights.verification_items || []).map((vi, i) => (
                          <tr key={i}>
                            <td>{vi.section}</td>
                            <td><strong>{vi.item_key}</strong></td>
                            <td>
                              <span className={`badge ${vi.status === 'VERIFIED' ? 'badge-success' : 'badge-warning'}`}>
                                {vi.status}
                              </span>
                            </td>
                            <td>{Math.round((vi.confidence || 0) * 100)}%</td>
                            <td style={{ fontSize: '0.78rem' }}>{vi.reason}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            )}

            {tab === 'json' && (
              <pre style={{ whiteSpace: 'pre-wrap', fontFamily: 'monospace', fontSize: '0.78rem', background: 'var(--bg-canvas)', padding: 14, borderRadius: 8, border: '1px solid var(--border)', maxHeight: 500, overflowY: 'auto' }}>
                {JSON.stringify(structuredJson, null, 2)}
              </pre>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
