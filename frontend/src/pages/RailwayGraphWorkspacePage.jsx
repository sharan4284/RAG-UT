import React, { useState, useEffect, useMemo, useRef } from 'react';
import { Link, useSearchParams } from 'react-router-dom';
import {
  GitBranch, UploadCloud, ZoomIn, ZoomOut, RotateCcw, Maximize2, Minimize2,
  Eye, Layers, AlertTriangle, CheckCircle2, Search, Download, RefreshCw,
  Send, ArrowLeftRight, Sun, Moon, Play
} from 'lucide-react';
import {
  listDocuments, uploadFiles, processDocument, getProcessingStatus,
  getDocumentDetails, getDocumentRailwayGraph, getOriginalDrawingImageUrl,
  compareRailwayGraphs, getRailwayProjectSummary, askRailwayAssistant,
  downloadConsolidatedRailwayExcel, syncConsolidatedRailwayOnline,
  previewRailwayChannelBoq, downloadRailwayChannelBoq, syncRailwayChannelBoqOnline,
  verifyRailwayGraphItem, signoffRailwayGraph,
  queryDocumentRag, downloadDocumentExcel,
  triggerUnifiedSync, getDashboardSummary, getWebSocketProcessingUrl,
  createReconnectingWebSocket, formatApiError
} from '../services/api';

const TABLE_TABS = [
  ['station_information', 'A. Station'],
  ['track_information', 'B. Tracks'],
  ['signal_information', 'C. Signals'],
  ['route_information', 'D. Routes'],
  ['point_information', 'E. Points'],
  ['track_circuit_information', 'F. Track Circuits'],
  ['chainage_information', 'G. Chainages'],
  ['curve_information', 'H. Curves'],
  ['platform_information', 'I. Platforms'],
  ['level_crossing_information', 'J. Level Crossings'],
  ['interlocking_information', 'K. Interlocking & Charts'],
];

const NODE_COLORS = {
  station: '#1E3A8A',
  track_junction: '#475569',
  turnout: '#D97706',
  signal: '#DC2626',
  point: '#7C3AED',
  track_circuit: '#0284C7',
  chainage: '#0D9488',
  curve: '#DB2777',
  platform: '#4F46E5',
  level_crossing: '#EA580C',
};

const QUICK_RAG_QUESTIONS = [
  'How many signals were identified?',
  'Show all UP signals.',
  'Show all DOWN signals.',
  'Find all level crossings in the document.',
  'Identify missing signal information.',
  'Find conflicting engineering references.',
  'Compare the station remodeling plan with the EI SIP plan.',
  'Explain this railway drawing using its source information.',
];

export default function RailwayGraphWorkspacePage() {
  const [searchParams, setSearchParams] = useSearchParams();
  const [documents, setDocuments] = useState([]);
  const [selectedId, setSelectedId] = useState(searchParams.get('id') || '');
  const [docDetail, setDocDetail] = useState(null);
  const [graphData, setGraphData] = useState(null);
  const [dash, setDash] = useState(null);

  // Real-time processing telemetry
  const [uploading, setUploading] = useState(false);
  const [procStatus, setProcStatus] = useState(null);
  const [wsLive, setWsLive] = useState(false);
  const fileInputRef = useRef(null);

  // Viewer controls (Mode A = original drawing, Mode B = extracted graph)
  const [viewMode, setViewMode] = useState('graph'); // 'original' | 'graph'
  const [showOverlay, setShowOverlay] = useState(true);
  const [darkCanvas, setDarkCanvas] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [zoom, setZoom] = useState(1);
  const [pan, setPan] = useState({ x: 0, y: 0 });
  const [draggingPan, setDraggingPan] = useState(false);
  const dragStartRef = useRef({ x: 0, y: 0 });

  // Filters & Selection
  const [dirFilter, setDirFilter] = useState('ALL');
  const [typeFilter, setTypeFilter] = useState('ALL');
  const [chainageJump, setChainageJump] = useState('');
  const [confidenceFloor, setConfidenceFloor] = useState(0);
  const [selectedNode, setSelectedNode] = useState(null);
  const [selectedEdge, setSelectedEdge] = useState(null);

  // Tables, Comparison & RAG Chat
  const [activeTable, setActiveTable] = useState('track_information');
  const [compareDocB, setCompareDocB] = useState('');
  const [compareResult, setCompareResult] = useState(null);
  const [comparing, setComparing] = useState(false);
  const [ragInput, setRagInput] = useState('');
  const [ragCrossDoc, setRagCrossDoc] = useState(false);
  const [ragLoading, setRagLoading] = useState(false);
  const [ragHistory, setRagHistory] = useState([]);
  const [banner, setBanner] = useState(null);

  // Multi-PDF Signalling Intelligence Project Consolidation
  const [projectDocIds, setProjectDocIds] = useState([]);
  const [projectSummary, setProjectSummary] = useState(null);
  const [projectLoading, setProjectLoading] = useState(false);
  const [syncing9Sheet, setSyncing9Sheet] = useState(false);
  const [boqData, setBoqData] = useState(null);
  const [boqLoading, setBoqLoading] = useState(false);
  const [syncingBoq, setSyncingBoq] = useState(false);
  const [origImgError, setOrigImgError] = useState(false);

  // Interactive Engineering Verification & Human Sign-Off Workflow
  const [showVerifyPanel, setShowVerifyPanel] = useState(false);
  const [reviewerName, setReviewerName] = useState('');
  const [reviewerDesignation, setReviewerDesignation] = useState('');
  const [reviewerStaffId, setReviewerStaffId] = useState('');
  const [signoffRemarks, setSignoffRemarks] = useState('');
  const [confirmHumanReview, setConfirmHumanReview] = useState(false);
  const [verifyBusyId, setVerifyBusyId] = useState('');
  const [signingOff, setSigningOff] = useState(false);

  const loadWorkspace = async (preferDocId = null) => {
    try {
      const [docs, dSum] = await Promise.all([listDocuments(), getDashboardSummary().catch(() => null)]);
      setDocuments(docs || []);
      if (dSum) setDash(dSum);
      const targetId = preferDocId || selectedId;
      const railwayDocs = (docs || []).filter(
        (d) => d.domain === 'railway_signalling' || d.domain === 'engineering_drawing'
      );
      if ((!targetId || !(docs || []).some((d) => String(d.id) === String(targetId))) && docs.length > 0) {
        const pick = railwayDocs[0] || docs[0];
        setSelectedId(String(pick.id));
        setSearchParams({ id: String(pick.id) });
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const loadDocumentGraph = async (docId) => {
    if (!docId) return;
    try {
      const [det, gRes, st] = await Promise.all([
        getDocumentDetails(docId),
        getDocumentRailwayGraph(docId).catch(() => ({ available: false, graph: null })),
        getProcessingStatus(docId).catch(() => null),
      ]);
      setDocDetail(det);
      setProcStatus(st);
      if (gRes?.available && gRes?.graph) {
        setGraphData(gRes.graph);
      } else {
        setGraphData(null);
      }
      setSelectedNode(null);
      setSelectedEdge(null);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const loadProjectIntelligence = async (idsOverride = null) => {
    try {
      setProjectLoading(true);
      const ids = idsOverride ?? projectDocIds;
      const sum = await getRailwayProjectSummary(ids);
      setProjectSummary(sum);
    } catch (err) {
      // Non-fatal if session has no processed railway graphs yet
      setProjectSummary(null);
    } finally {
      setProjectLoading(false);
    }
  };

  useEffect(() => {
    loadWorkspace();
    loadProjectIntelligence([]);
  }, []);

  useEffect(() => {
    if (!selectedId) return;
    loadDocumentGraph(selectedId);

    const disposeWs = createReconnectingWebSocket(
      () => getWebSocketProcessingUrl(selectedId),
      {
        onOpen: () => setWsLive(true),
        onClose: () => setWsLive(false),
        onMessage: (evt) => {
          try {
            const msg = JSON.parse(evt.data);
            setProcStatus((prev) => ({
              ...(prev || {}),
              document_id: Number(selectedId),
              current_stage: msg.stage || prev?.current_stage,
              progress_percent: msg.progress_percent ?? prev?.progress_percent ?? 0,
              overall_status:
                msg.stage === 'completed' && msg.status === 'completed'
                  ? 'completed'
                  : msg.status === 'failed'
                  ? 'failed'
                  : 'processing',
              stages: [...(prev?.stages || []), { stage: msg.stage, status: msg.status, message: msg.message }].slice(-20),
            }));
            if (msg.stage === 'graph_construction' && msg.status === 'completed') {
              loadDocumentGraph(selectedId);
            }
            if (msg.stage === 'completed' && msg.status === 'completed') {
              loadWorkspace(selectedId);
              loadDocumentGraph(selectedId);
            }
          } catch {}
        },
      }
    );
    return () => disposeWs();
  }, [selectedId]);

  const handleUploadDrawing = async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    try {
      setUploading(true);
      setBanner(null);
      const uploaded = await uploadFiles(files, null, { autoProcess: true });
      if (uploaded?.length > 0) {
        const newId = String(uploaded[0].id);
        setSelectedId(newId);
        setSearchParams({ id: newId });
        await loadWorkspace(newId);
        setBanner({ type: 'success', text: `Uploaded ${uploaded.length} file(s) — real-time extraction & graph build started.` });
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setUploading(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleRetryProcessing = async () => {
    if (!selectedId) return;
    try {
      setBanner(null);
      await processDocument(selectedId, { operatingMode: dash?.operating_mode || 'auto' });
      loadDocumentGraph(selectedId);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const filteredNodes = useMemo(() => {
    const list = graphData?.nodes || [];
    return list.filter((n) => {
      if (dirFilter !== 'ALL' && String(n.direction || 'COMMON').toUpperCase() !== dirFilter) return false;
      if (typeFilter !== 'ALL' && n.component_type !== typeFilter) return false;
      if (Number(n.confidence || 0) * 100 < confidenceFloor) return false;
      return true;
    });
  }, [graphData, dirFilter, typeFilter, confidenceFloor]);

  const filteredNodeIds = useMemo(() => new Set(filteredNodes.map((n) => n.id)), [filteredNodes]);

  const filteredEdges = useMemo(() => {
    const list = graphData?.edges || [];
    return list.filter((e) => {
      if (dirFilter !== 'ALL' && String(e.direction || 'COMMON').toUpperCase() !== dirFilter && e.edge_type !== 'main_track') {
        return false;
      }
      return filteredNodeIds.has(e.source) || filteredNodeIds.has(e.target);
    });
  }, [graphData, dirFilter, filteredNodeIds]);

  const chainageNodes = useMemo(
    () => (graphData?.nodes || []).filter((n) => n.component_type === 'chainage'),
    [graphData]
  );

  const handleSelectChainage = (nodeId) => {
    setChainageJump(nodeId);
    const found = (graphData?.nodes || []).find((n) => n.id === nodeId);
    if (found) {
      setSelectedNode(found);
      setSelectedEdge(null);
      setZoom(1.65);
    }
  };

  const handleCompare = async () => {
    if (!selectedId || !compareDocB) return;
    try {
      setComparing(true);
      setBanner(null);
      const res = await compareRailwayGraphs(selectedId, compareDocB);
      setCompareResult(res);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setComparing(false);
    }
  };

  const handleAskRag = async (qOverride = null) => {
    const q = (qOverride ?? ragInput).trim();
    if (!q) return;
    try {
      setRagLoading(true);
      const scopeIds = ragCrossDoc
        ? (projectDocIds.length ? projectDocIds : [])
        : (selectedId ? [Number(selectedId)] : []);
      const res = await askRailwayAssistant(q, scopeIds, 6);
      setRagHistory((prev) => [{ query: q, result: res, at: new Date().toLocaleTimeString() }, ...prev]);
      if (!qOverride) setRagInput('');
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setRagLoading(false);
    }
  };

  const handleToggleProjectDoc = (docId) => {
    const idNum = Number(docId);
    const next = projectDocIds.includes(idNum)
      ? projectDocIds.filter((x) => x !== idNum)
      : [...projectDocIds, idNum];
    setProjectDocIds(next);
    loadProjectIntelligence(next);
  };

  const handleDownload9Sheet = async () => {
    try {
      setBanner(null);
      const res = await downloadConsolidatedRailwayExcel(projectDocIds);
      setBanner({ type: 'success', text: `Downloaded 9-sheet consolidated workbook: ${res.filename}` });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleSync9SheetOnline = async () => {
    try {
      setSyncing9Sheet(true);
      setBanner(null);
      const res = await syncConsolidatedRailwayOnline(projectDocIds);
      if (res?.verified) {
        setBanner({
          type: 'success',
          text: `Synced ${res.sheet_count} sheets to Microsoft Excel Online '${res.workbook_name}' (${res.rows_added} added, ${res.rows_updated} updated — read-back verified).`,
          url: res?.web_url || null,
          urlLabel: `Open '${res.workbook_name}' in Excel Online`,
        });
      } else {
        setBanner({
          type: 'warning',
          text: `Partial/Failed online sync (${res?.status}): ${(res?.errors || []).join('; ') || 'Check Excel Online connection.'}`,
          url: res?.web_url || null,
          urlLabel: res?.workbook_name ? `Open '${res.workbook_name}'` : null,
        });
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSyncing9Sheet(false);
    }
  };

  const handleLoadChannelBoq = async () => {
    try {
      setBoqLoading(true);
      setBanner(null);
      const data = await previewRailwayChannelBoq(projectDocIds);
      setBoqData(data);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setBoqLoading(false);
    }
  };

  const handleDownloadChannelBoq = async () => {
    try {
      setBanner(null);
      const res = await downloadRailwayChannelBoq(projectDocIds);
      setBanner({ type: 'success', text: `Downloaded Channel Estimation BOQ workbook: ${res.filename}` });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleSyncChannelBoqOnline = async () => {
    try {
      setSyncingBoq(true);
      setBanner(null);
      const res = await syncRailwayChannelBoqOnline(projectDocIds);
      if (res?.verified || res?.web_url) {
        setBanner({
          type: res?.verified ? 'success' : 'warning',
          text: `Saved formatted Channel BOQ '${res.workbook_name}' (${res.sheet_count} tab(s): ${(res.synced_sheets || []).join(', ')}) to Microsoft Excel Online${res?.verified ? ' — live formulas, merges & colors verified.' : ` (${res.verification_details || 'check workbook'}).`}`,
          url: res?.web_url || null,
          urlLabel: `Open '${res.workbook_name}' in Excel Online`,
        });
      } else {
        setBanner({
          type: 'warning',
          text: `Channel BOQ sync (${res?.status}): ${(res?.errors || []).join('; ') || 'Check Excel Online connection.'}`,
        });
      }
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSyncingBoq(false);
    }
  };

  const handleOnlineSync = async () => {
    if (!selectedId) return;
    try {
      setBanner(null);
      const res = await triggerUnifiedSync({
        document_id: Number(selectedId),
        destinations: ['online'],
        force: true,
      });
      const ol = res?.destinations?.online;
      if (ol?.verified) {
        setBanner({ type: 'success', text: `Excel Online synced (${ol.rows_synced} rows verified across sheets).` });
      } else {
        setBanner({ type: 'warning', text: ol?.error || 'Connect Microsoft Excel Online in Excel Automation to sync.' });
      }
      loadDocumentGraph(selectedId);
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    }
  };

  const handleVerifyItem = async (itemType, itemId, decision, note = '') => {
    if (!selectedId) return;
    if (!reviewerName.trim() || !reviewerDesignation.trim()) {
      setShowVerifyPanel(true);
      setBanner({ type: 'warning', text: 'Enter Reviewer Name and Designation in the Engineering Verification panel before marking items.' });
      return;
    }
    try {
      setVerifyBusyId(`${itemType}:${itemId}`);
      setBanner(null);
      const res = await verifyRailwayGraphItem(selectedId, {
        item_type: itemType,
        item_id: itemId,
        decision,
        reviewer_name: reviewerName.trim(),
        reviewer_designation: reviewerDesignation.trim(),
        note,
      });
      if (res?.graph) setGraphData(res.graph);
      setBanner({ type: 'success', text: `Marked ${itemType} '${itemId}' as ${decision} by ${reviewerName.trim()} (${reviewerDesignation.trim()}).` });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setVerifyBusyId('');
    }
  };

  const handleRecordSignoff = async () => {
    if (!selectedId) return;
    if (!reviewerName.trim() || !reviewerDesignation.trim()) {
      setBanner({ type: 'warning', text: 'Engineer Name and Designation are required to record sign-off.' });
      return;
    }
    if (!confirmHumanReview) {
      setBanner({ type: 'warning', text: 'Please check the confirmation box acknowledging human document review.' });
      return;
    }
    try {
      setSigningOff(true);
      setBanner(null);
      const res = await signoffRailwayGraph(selectedId, {
        reviewer_name: reviewerName.trim(),
        reviewer_designation: reviewerDesignation.trim(),
        employee_id: reviewerStaffId.trim(),
        remarks: signoffRemarks.trim(),
        confirm_human_review: true,
      });
      if (res?.graph) setGraphData(res.graph);
      setBanner({
        type: 'success',
        text: `Human engineering review recorded (${res?.signoff?.status}) by ${reviewerName.trim()} (${reviewerDesignation.trim()}). Click "Sync 9-Sheet to Excel Online" to push to OneDrive.`,
      });
    } catch (err) {
      setBanner({ type: 'danger', text: formatApiError(err) });
    } finally {
      setSigningOff(false);
    }
  };

  const reviewItems = useMemo(() => {
    if (!graphData) return [];
    const list = [];
    for (const n of graphData.nodes || []) {
      list.push({
        item_type: 'node',
        item_id: n.id,
        label: n.label || n.id,
        category: n.component_type,
        page: n.page || 1,
        confidence: n.confidence || 0,
        status: n.verification_status || 'NEEDS VERIFICATION',
        reviewed_by: n.reviewed_by || '',
        note: n.review_note || '',
      });
    }
    for (const e of graphData.edges || []) {
      if (e.uncertain || e.verification_status === 'NEEDS VERIFICATION' || e.reviewed_by) {
        list.push({
          item_type: 'edge',
          item_id: e.id,
          label: e.label || `${e.source} -> ${e.target}`,
          category: e.edge_type,
          page: 1,
          confidence: e.confidence || 0,
          status: e.verification_status || 'NEEDS VERIFICATION',
          reviewed_by: e.reviewed_by || '',
          note: e.review_note || '',
        });
      }
    }
    // Sort NEEDS VERIFICATION & REJECTED to the top so reviewers see unresolved items immediately
    const rank = (s) => (s === 'NEEDS VERIFICATION' ? 0 : s === 'REJECTED' ? 1 : 2);
    list.sort((a, b) => rank(a.status) - rank(b.status) || a.confidence - b.confidence);
    return list;
  }, [graphData]);

  const nodeMap = useMemo(() => {
    const m = {};
    for (const n of graphData?.nodes || []) m[n.id] = n;
    return m;
  }, [graphData]);

  const currentTableRows = (graphData?.categorized_tables || {})[activeTable] || [];
  const otherGraphDocs = (documents || []).filter((d) => String(d.id) !== String(selectedId));

  return (
    <div style={isFullscreen ? { position: 'fixed', inset: 0, zIndex: 90, background: 'var(--bg-canvas)', overflowY: 'auto', padding: 18 } : undefined}>
      <div className="page-header">
        <div>
          <h2 className="page-title" style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <GitBranch size={20} /> Railway Engineering &amp; Track Graph Workspace
          </h2>
          <p className="page-desc">
            Real-time vector extraction, track topology graph, signalling aspect charts, original drawing overlay, cross-document comparison &amp; Excel sync.
          </p>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          <input
            ref={fileInputRef}
            type="file"
            multiple
            accept=".pdf,.png,.jpg,.jpeg"
            style={{ display: 'none' }}
            onChange={handleUploadDrawing}
          />
          <button type="button" className="btn btn-primary" disabled={uploading} onClick={() => fileInputRef.current?.click()}>
            <UploadCloud size={15} /> {uploading ? 'Uploading...' : 'Upload Railway Drawing'}
          </button>
          <select
            className="input"
            style={{ width: 'auto', maxWidth: 320, minWidth: 200, textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap' }}
            value={selectedId}
            onChange={(e) => {
              setOrigImgError(false);
              setSelectedId(e.target.value);
              setSearchParams(e.target.value ? { id: e.target.value } : {});
            }}
          >
            {documents.map((d) => (
              <option key={d.id} value={d.id}>
                #{d.id} · {d.filename} ({d.status})
              </option>
            ))}
          </select>
          {selectedId && docDetail?.status === 'failed' && (
            <button type="button" className="btn btn-secondary" onClick={handleRetryProcessing}>
              <Play size={14} /> Retry Failed Job
            </button>
          )}
          {selectedId && (
            <>
              <button
                type="button"
                className="btn btn-secondary"
                onClick={() => downloadDocumentExcel(selectedId, docDetail?.filename || 'Railway_Graph')}
              >
                <Download size={14} /> Export 10+ Sheets (.xlsx)
              </button>
              <button type="button" className="btn btn-secondary" onClick={handleOnlineSync}>
                <RefreshCw size={14} /> Sync Excel Online
              </button>
            </>
          )}
        </div>
      </div>

      {banner && (
        <div className={`alerts alert-${banner.type}`} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10 }}>
          <span>{banner.text}</span>
          {banner.url && (
            <a
              href={banner.url}
              target="_blank"
              rel="noopener noreferrer"
              className="btn btn-primary btn-sm"
              style={{ textDecoration: 'none', flexShrink: 0 }}
            >
              {banner.urlLabel || 'Open in Excel Online'} ↗
            </a>
          )}
        </div>
      )}

      {(() => {
        const vsum = graphData?.verification_summary || { total_items: 0, verified_count: 0, pending_count: 0, rejected_count: 0, completion_pct: 0 };
        const signoff = graphData?.engineer_signoff;
        const isReviewComplete = signoff?.status === 'ENGINEERING_REVIEW_COMPLETE';
        return (
          <>
            <div
              className="card"
              style={{
                marginBottom: 14,
                padding: '12px 16px',
                borderLeft: `4px solid ${isReviewComplete ? '#16A34A' : '#2563EB'}`,
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                gap: 14,
                flexWrap: 'wrap',
              }}
            >
              <div style={{ flex: 1, minWidth: 260 }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 4, flexWrap: 'wrap' }}>
                  {isReviewComplete ? (
                    <CheckCircle2 size={15} style={{ color: '#16A34A' }} />
                  ) : (
                    <AlertTriangle size={15} style={{ color: '#2563EB' }} />
                  )}
                  <strong style={{ fontSize: '0.86rem' }}>
                    {isReviewComplete ? 'Engineering Review Complete' : 'Engineering Review & Compliance Status'}
                  </strong>
                  {graphData && (
                    <span className={`badge ${isReviewComplete ? 'badge-success' : 'badge-info'}`} style={{ fontSize: '0.7rem' }}>
                      {vsum.verified_count} Verified · {vsum.pending_count} Pending · {vsum.rejected_count} Rejected ({vsum.completion_pct}%)
                    </span>
                  )}
                  {signoff?.reviewer_name && (
                    <span className="badge badge-success" style={{ fontSize: '0.7rem' }}>
                      Signed: {signoff.reviewer_name} ({signoff.reviewer_designation})
                    </span>
                  )}
                </div>
                {graphData && (
                  <div style={{ height: 5, background: 'var(--border)', borderRadius: 4, overflow: 'hidden', maxWidth: 420, marginBottom: 5 }}>
                    <div style={{ height: '100%', width: `${Math.min(100, vsum.completion_pct || 0)}%`, background: isReviewComplete ? '#16A34A' : '#2563EB', transition: 'width 0.2s ease' }} />
                  </div>
                )}
                <div style={{ fontSize: '0.74rem', color: 'var(--text-secondary)' }}>
                  Decision-support &amp; extraction intelligence platform. Final signalling approval remains with qualified engineering authorities; CAD colours represent drawing markup unless confirmed by legend/chart.
                </div>
              </div>
              {selectedId && graphData && (
                <button
                  type="button"
                  className={`btn btn-sm ${isReviewComplete ? 'btn-secondary' : 'btn-primary'}`}
                  onClick={() => setShowVerifyPanel((p) => !p)}
                >
                  {showVerifyPanel ? 'Hide Checklist' : 'Review & Sign Off'}
                </button>
              )}
            </div>

            {showVerifyPanel && selectedId && graphData && (
              <div className="card" style={{ marginBottom: 16 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 10 }}>
                  <div>
                    <h3 style={{ fontSize: '0.95rem', fontWeight: 700, margin: 0 }}>
                      Human Engineering Verification Checklist &amp; Sign-Off
                    </h3>
                    <p style={{ fontSize: '0.77rem', color: 'var(--text-secondary)', margin: '2px 0 0' }}>
                      Review flagged components against the source PDF, record decisions, and sign off with your name and designation. All reviews persist and export to Sheet 9 (<code>VALIDATION &amp; UNCERTAINTY</code>) and Sheet 1.
                    </p>
                  </div>
                  <button type="button" className="btn btn-secondary btn-sm" disabled={syncing9Sheet} onClick={handleSync9SheetOnline}>
                    <RefreshCw size={13} /> Sync Verified Status to Excel Online
                  </button>
                </div>

                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: 8, marginBottom: 12 }}>
                  <input
                    className="input"
                    placeholder="Engineer Name *"
                    value={reviewerName}
                    onChange={(e) => setReviewerName(e.target.value)}
                  />
                  <input
                    className="input"
                    placeholder="Designation (e.g. SSE Signal) *"
                    value={reviewerDesignation}
                    onChange={(e) => setReviewerDesignation(e.target.value)}
                  />
                  <input
                    className="input"
                    placeholder="Staff / Employee ID (optional)"
                    value={reviewerStaffId}
                    onChange={(e) => setReviewerStaffId(e.target.value)}
                  />
                  <input
                    className="input"
                    placeholder="Verification remarks (optional)"
                    value={signoffRemarks}
                    onChange={(e) => setSignoffRemarks(e.target.value)}
                  />
                </div>

                <div className="table-wrap" style={{ maxHeight: 240, overflowY: 'auto', marginBottom: 12 }}>
                  <table className="data-table">
                    <thead>
                      <tr>
                        <th>Type</th>
                        <th>Component</th>
                        <th>Page</th>
                        <th>Conf</th>
                        <th>Status</th>
                        <th>Reviewer</th>
                        <th>Action</th>
                      </tr>
                    </thead>
                    <tbody>
                      {reviewItems.slice(0, 80).map((it) => {
                        const busy = verifyBusyId === `${it.item_type}:${it.item_id}`;
                        return (
                          <tr key={`${it.item_type}:${it.item_id}`}>
                            <td>{it.category}</td>
                            <td><strong>{it.label}</strong></td>
                            <td>P{it.page}</td>
                            <td>{Math.round((it.confidence || 0) * 100)}%</td>
                            <td>
                              <span className={`badge ${it.status === 'VERIFIED' ? 'badge-success' : it.status === 'REJECTED' ? 'badge-danger' : 'badge-warning'}`}>
                                {it.status}
                              </span>
                            </td>
                            <td style={{ fontSize: '0.74rem' }}>{it.reviewed_by || '—'}</td>
                            <td style={{ display: 'flex', gap: 4 }}>
                              <button type="button" className="btn btn-secondary btn-sm" style={{ padding: '2px 7px', fontSize: '0.72rem' }} disabled={busy} onClick={() => handleVerifyItem(it.item_type, it.item_id, 'VERIFIED')}>
                                Verify
                              </button>
                              <button type="button" className="btn btn-secondary btn-sm" style={{ padding: '2px 7px', fontSize: '0.72rem' }} disabled={busy} onClick={() => handleVerifyItem(it.item_type, it.item_id, 'NEEDS VERIFICATION')}>
                                Pending
                              </button>
                              <button type="button" className="btn btn-secondary btn-sm" style={{ padding: '2px 7px', fontSize: '0.72rem' }} disabled={busy} onClick={() => handleVerifyItem(it.item_type, it.item_id, 'REJECTED')}>
                                Reject
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10 }}>
                  <label style={{ fontSize: '0.78rem', display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                    <input type="checkbox" checked={confirmHumanReview} onChange={(e) => setConfirmHumanReview(e.target.checked)} />
                    <span>I confirm a qualified human engineer reviewed the extracted values against the source drawing (not statutory commissioning approval).</span>
                  </label>
                  <button type="button" className="btn btn-primary btn-sm" disabled={signingOff} onClick={handleRecordSignoff}>
                    <CheckCircle2 size={14} /> {signingOff ? 'Recording...' : 'Record Human Verification Sign-Off'}
                  </button>
                </div>
              </div>
            )}
          </>
        );
      })()}

      {/* Multi-PDF Railway Signalling Intelligence & Consolidated 9-Sheet Workbook */}
      <div className="card" style={{ marginBottom: 16 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10, marginBottom: 10 }}>
          <div>
            <h3 style={{ fontSize: '0.95rem', fontWeight: 700, margin: 0 }}>
              Multi-PDF Signalling Intelligence &amp; 9-Sheet Consolidated Workbook
            </h3>
            <p style={{ fontSize: '0.78rem', color: 'var(--text-secondary)', margin: '2px 0 0' }}>
              Select one or more railway PDFs to consolidate signals, tracks, points, axle counters, conflicts, revision diffs, and validation flags.
            </p>
          </div>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <button type="button" className="btn btn-secondary btn-sm" onClick={() => loadProjectIntelligence(projectDocIds)}>
              <RefreshCw size={13} /> {projectLoading ? 'Refreshing...' : 'Refresh Project Audit'}
            </button>
            <button type="button" className="btn btn-secondary btn-sm" onClick={handleDownload9Sheet}>
              <Download size={13} /> Export 9-Sheet Workbook (.xlsx)
            </button>
            <button type="button" className="btn btn-secondary btn-sm" onClick={handleLoadChannelBoq} disabled={boqLoading}>
              {boqLoading ? 'Computing BOQ...' : 'Preview Channel BOQ'}
            </button>
            <button type="button" className="btn btn-secondary btn-sm" onClick={handleDownloadChannelBoq}>
              <Download size={13} /> Channel BOQ (.xlsx)
            </button>
            <button type="button" className="btn btn-primary btn-sm" disabled={syncingBoq} onClick={handleSyncChannelBoqOnline}>
              <RefreshCw size={13} /> {syncingBoq ? 'Syncing BOQ...' : 'Sync BOQ Online'}
            </button>
            <button type="button" className="btn btn-primary btn-sm" disabled={syncing9Sheet} onClick={handleSync9SheetOnline}>
              <RefreshCw size={13} /> {syncing9Sheet ? 'Syncing Online...' : 'Sync 9-Sheet to Excel Online'}
            </button>
          </div>
        </div>

        {(documents || []).length > 0 && (
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 10 }}>
            {(documents || []).map((d) => {
              const checked = projectDocIds.includes(Number(d.id));
              return (
                <label key={d.id} style={{ fontSize: '0.75rem', padding: '4px 8px', borderRadius: 6, border: '1px solid var(--border)', background: checked ? 'var(--bg-hover)' : 'var(--bg-canvas)', display: 'inline-flex', alignItems: 'center', gap: 5, cursor: 'pointer' }}>
                  <input type="checkbox" checked={checked} onChange={() => handleToggleProjectDoc(d.id)} />
                  <span>#{d.id} {d.filename}</span>
                </label>
              );
            })}
          </div>
        )}

        {projectSummary && (
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: 8, fontSize: '0.78rem' }}>
            <div style={{ padding: 8, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)' }}>
              <div style={{ color: 'var(--text-secondary)' }}>Documents</div>
              <div style={{ fontWeight: 700, fontSize: '1.05rem' }}>{projectSummary.document_count || 0}</div>
            </div>
            <div style={{ padding: 8, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)' }}>
              <div style={{ color: 'var(--text-secondary)' }}>Shared Links</div>
              <div style={{ fontWeight: 700, fontSize: '1.05rem' }}>{projectSummary.total_shared_count || 0}</div>
            </div>
            <div style={{ padding: 8, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)' }}>
              <div style={{ color: 'var(--text-secondary)' }}>Conflicts</div>
              <div style={{ fontWeight: 700, fontSize: '1.05rem', color: (projectSummary.conflicts || []).length ? '#B45309' : undefined }}>
                {(projectSummary.conflicts || []).length}
              </div>
            </div>
            <div style={{ padding: 8, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)' }}>
              <div style={{ color: 'var(--text-secondary)' }}>Revision Diffs</div>
              <div style={{ fontWeight: 700, fontSize: '1.05rem' }}>{(projectSummary.revision_differences || []).length}</div>
            </div>
            <div style={{ padding: 8, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)' }}>
              <div style={{ color: 'var(--text-secondary)' }}>Missing Fields</div>
              <div style={{ fontWeight: 700, fontSize: '1.05rem' }}>{projectSummary.total_missing_count || 0}</div>
            </div>
            {graphData?.railway_doc_subtype && (
              <div style={{ padding: 8, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)' }}>
                <div style={{ color: 'var(--text-secondary)' }}>Active Sub-Type</div>
                <div style={{ fontWeight: 700, fontSize: '0.8rem' }}>{graphData.railway_doc_subtype}</div>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Live WebSocket Pipeline Progress Bar */}
      {procStatus && (() => {
        const displayStatus =
          procStatus.current_stage === 'completed' || (procStatus.progress_percent ?? 0) >= 100 || docDetail?.status === 'completed'
            ? 'completed'
            : procStatus.overall_status;
        return (
        <div className="card" style={{ marginBottom: 14, padding: '10px 14px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, fontSize: '0.82rem' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <span className={`badge ${wsLive ? 'badge-success' : 'badge-neutral'}`}>
                {wsLive ? 'Live Stream Connected' : 'Snapshot'}
              </span>
              <strong>Status: {displayStatus}</strong>
              <span style={{ color: 'var(--text-secondary)' }}>
                Stage: <code>{procStatus.current_stage || 'idle'}</code> ({procStatus.progress_percent ?? 0}%)
              </span>
            </div>
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
              {docDetail?.domain && (
                <span className="badge badge-neutral">
                  {String(docDetail.domain).replace(/_/g, ' ')} ({Math.round((docDetail.domain_confidence || 0) * 100)}%)
                </span>
              )}
              <span className={`badge ${docDetail?.sync_status === 'synchronized' ? 'badge-success' : 'badge-neutral'}`}>
                Excel Sync: {docDetail?.sync_status || 'pending'}
              </span>
            </div>
          </div>
          {displayStatus !== 'completed' && (
            <div style={{ marginTop: 8, height: 6, borderRadius: 99, background: 'var(--border)', overflow: 'hidden' }}>
              <div style={{ width: `${Math.min(100, Math.max(4, procStatus.progress_percent || 0))}%`, height: '100%', background: 'var(--primary)', transition: 'width 250ms ease' }} />
            </div>
          )}
        </div>
        );
      })()}

      {!graphData ? (
        <div className="card empty-state">
          <p style={{ marginBottom: 10 }}>
            {docDetail?.status === 'processing' || docDetail?.status === 'queued'
              ? 'Extracting CAD vectors, OCR tiles, and building railway topology graph in real time...'
              : 'Select or upload a Railway Signalling / Station Yard PDF to inspect its interactive topology graph.'}
          </p>
        </div>
      ) : (
        <>
          {/* Summary KPI Strip */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(145px, 1fr))', gap: 8, marginBottom: 14 }}>
            {[
              ['Station', graphData.station_code || graphData.station_name],
              ['Drawing No.', graphData.drawing_number || 'NOT FOUND'],
              ['Track Corridors', graphData.validation_summary?.track_corridors ?? 0],
              ['Turnouts', graphData.validation_summary?.turnouts_detected ?? 0],
              ['Signals', graphData.validation_summary?.signals ?? 0],
              ['Routes', graphData.validation_summary?.routes ?? 0],
              ['Points', graphData.validation_summary?.points ?? 0],
              ['Curves', graphData.validation_summary?.curves ?? 0],
              ['Level Crossings', graphData.validation_summary?.level_crossings ?? 0],
              ['Confidence', `${Math.round((graphData.overall_confidence || 0) * 100)}%`],
            ].map(([lbl, val]) => (
              <div key={lbl} className="card" style={{ padding: '8px 10px' }} title={String(val ?? '')}>
                <div style={{ fontSize: '0.72rem', color: 'var(--text-muted)' }}>{lbl}</div>
                <div style={{ fontSize: '0.94rem', fontWeight: 700, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{val}</div>
              </div>
            ))}
          </div>

          {/* Station-wise Voltage / Current Channel BOQ Preview */}
          {boqData?.stations?.length > 0 && (
            <div className="card" style={{ marginBottom: 16 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10, flexWrap: 'wrap', gap: 8 }}>
                <div>
                  <h3 style={{ fontSize: '0.95rem', fontWeight: 700, margin: 0 }}>
                    Station-Wise Voltage &amp; Current Channel BOQ ({boqData.station_count} Station{boqData.station_count === 1 ? '' : 's'} + {boqData.summary_sheet})
                  </h3>
                  <p style={{ fontSize: '0.76rem', color: 'var(--text-secondary)', margin: '2px 0 0' }}>
                    Matches standard Indian Railways data-logger channel sizing format with live Excel formulas &amp; fixed PFC calculations. Amber rows need engineer verification.
                  </p>
                </div>
                <button type="button" className="btn btn-secondary btn-sm" onClick={() => setBoqData(null)}>Close Preview</button>
              </div>
              {boqData.stations.length > 1 && (() => {
                const sumV = boqData.stations.reduce((s, stn) => s + Number(stn.totals?.voltage_channels || 0), 0);
                const sumI = boqData.stations.reduce((s, stn) => s + Number(stn.totals?.current_channels || 0), 0);
                const sumT = boqData.stations.reduce((s, stn) => s + Number(stn.totals?.total_channels || 0), 0);
                const sumP = boqData.stations.reduce((s, stn) => s + Number(stn.totals?.pfc || 0), 0);
                return (
                  <div style={{ marginBottom: 14, padding: '10px 12px', borderRadius: 8, background: 'rgba(30, 58, 95, 0.08)', border: '1px solid var(--border)' }}>
                    <div style={{ fontWeight: 700, fontSize: '0.84rem', marginBottom: 6 }}>
                      <span style={{ background: '#1E3A5F', color: '#FFFFFF', padding: '2px 8px', borderRadius: 4, marginRight: 8 }}>
                        {boqData.summary_sheet || `total ${boqData.stations.length} stn`}
                      </span>
                      Consolidated Rollup — {sumV} V-Ch · {sumI} I-Ch · {sumT} Total Channels · {sumP} PFC
                    </div>
                    <div className="table-wrap">
                      <table className="data-table" style={{ fontSize: '0.76rem' }}>
                        <thead>
                          <tr>
                            <th>Station</th>
                            <th>Name</th>
                            <th style={{ textAlign: 'right' }}>V-Ch</th>
                            <th style={{ textAlign: 'right' }}>I-Ch</th>
                            <th style={{ textAlign: 'right' }}>Total Ch</th>
                            <th style={{ textAlign: 'right' }}>PFC</th>
                          </tr>
                        </thead>
                        <tbody>
                          {boqData.stations.map((s) => (
                            <tr key={`sum_${s.station_code}`}>
                              <td><strong style={{ background: '#92D050', color: '#111827', padding: '1px 6px', borderRadius: 3 }}>{s.station_code}</strong></td>
                              <td>{s.station_name && s.station_name !== s.station_code ? s.station_name : s.station_code}</td>
                              <td style={{ textAlign: 'right' }}>{s.totals.voltage_channels}</td>
                              <td style={{ textAlign: 'right' }}>{s.totals.current_channels}</td>
                              <td style={{ textAlign: 'right', fontWeight: 700 }}>{s.totals.total_channels}</td>
                              <td style={{ textAlign: 'right' }}>{s.totals.pfc}</td>
                            </tr>
                          ))}
                          <tr style={{ fontWeight: 700, background: 'rgba(217, 225, 242, 0.6)' }}>
                            <td colSpan={2}>Total ({boqData.stations.length} Stations)</td>
                            <td style={{ textAlign: 'right' }}>{sumV}</td>
                            <td style={{ textAlign: 'right' }}>{sumI}</td>
                            <td style={{ textAlign: 'right' }}>{sumT}</td>
                            <td style={{ textAlign: 'right' }}>{sumP}</td>
                          </tr>
                        </tbody>
                      </table>
                    </div>
                  </div>
                );
              })()}
              {boqData.stations.map((stn) => (
                <div key={stn.station_code} style={{ marginBottom: 14 }}>
                  <div style={{ fontWeight: 700, fontSize: '0.84rem', marginBottom: 6, color: 'var(--text-primary)' }}>
                    <span style={{ background: '#92D050', color: '#111827', padding: '2px 8px', borderRadius: 4, marginRight: 8 }}>{stn.station_code}</span>
                    {stn.station_name && stn.station_name !== stn.station_code ? `${stn.station_name} · ` : ''}{stn.totals.voltage_channels} V-Ch · {stn.totals.current_channels} I-Ch · {stn.totals.total_channels} Total Channels · {stn.totals.pfc} PFC
                  </div>
                  <div className="table-wrap">
                    <table className="data-table" style={{ fontSize: '0.76rem' }}>
                      <thead>
                        <tr>
                          <th>Sl.</th>
                          <th>Category</th>
                          <th>Sub-Item</th>
                          <th style={{ textAlign: 'right' }}>{stn.station_code}</th>
                          <th style={{ textAlign: 'right' }}>V-Mult</th>
                          <th style={{ textAlign: 'right' }}>V-Ch</th>
                          <th style={{ textAlign: 'right' }}>I-Mult</th>
                          <th style={{ textAlign: 'right' }}>I-Ch</th>
                          <th style={{ textAlign: 'right' }}>Total Ch</th>
                          <th style={{ textAlign: 'right' }}>PFC</th>
                          <th>Remark / Evidence</th>
                        </tr>
                      </thead>
                      <tbody>
                        {stn.rows.map((r) => (
                          <tr key={r.key} style={r.needs_review ? { background: 'rgba(255, 242, 204, 0.55)' } : undefined}>
                            <td>{r.sl_no}</td>
                            <td style={{ fontWeight: 600 }}>{r.category}</td>
                            <td>{r.sub_item || '—'}</td>
                            <td style={{ textAlign: 'right', fontWeight: 700 }}>{r.qty}</td>
                            <td style={{ textAlign: 'right' }}>{r.voltage_mult ?? '—'}</td>
                            <td style={{ textAlign: 'right' }}>{r.voltage_channels}</td>
                            <td style={{ textAlign: 'right' }}>{r.current_mult ?? '—'}</td>
                            <td style={{ textAlign: 'right' }}>{r.current_channels ?? '—'}</td>
                            <td style={{ textAlign: 'right', fontWeight: 700 }}>{r.total_channels}</td>
                            <td style={{ textAlign: 'right' }}>{r.pfc ?? '—'}</td>
                            <td style={{ fontSize: '0.72rem' }}>{r.remark}</td>
                          </tr>
                        ))}
                        <tr style={{ fontWeight: 700, background: 'rgba(217, 225, 242, 0.6)' }}>
                          <td colSpan={5}>Total</td>
                          <td style={{ textAlign: 'right' }}>{stn.totals.voltage_channels}</td>
                          <td />
                          <td style={{ textAlign: 'right' }}>{stn.totals.current_channels}</td>
                          <td style={{ textAlign: 'right' }}>{stn.totals.total_channels}</td>
                          <td style={{ textAlign: 'right' }}>{stn.totals.pfc}</td>
                          <td />
                        </tr>
                      </tbody>
                    </table>
                  </div>
                </div>
              ))}
            </div>
          )}

          {/* Dual-Mode Interactive Railway Graph + Original Drawing Viewer */}
          <div className="card" style={{ marginBottom: 16 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 10 }}>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
                <button
                  type="button"
                  className={`btn btn-sm ${viewMode === 'original' ? 'btn-primary' : 'btn-secondary'}`}
                  onClick={() => setViewMode('original')}
                >
                  <Eye size={14} /> Mode A: Original Drawing
                </button>
                <button
                  type="button"
                  className={`btn btn-sm ${viewMode === 'graph' ? 'btn-primary' : 'btn-secondary'}`}
                  onClick={() => setViewMode('graph')}
                >
                  <GitBranch size={14} /> Mode B: Extracted Graph
                </button>
                {viewMode === 'original' && (
                  <button
                    type="button"
                    className={`btn btn-sm ${showOverlay ? 'btn-primary' : 'btn-secondary'}`}
                    onClick={() => setShowOverlay((v) => !v)}
                  >
                    <Layers size={14} /> {showOverlay ? 'Overlay ON' : 'Overlay OFF'}
                  </button>
                )}
                <button
                  type="button"
                  className="btn btn-secondary btn-sm"
                  onClick={() => setDarkCanvas((d) => !d)}
                  title="Toggle Canvas Dark/Light Mode"
                >
                  {darkCanvas ? <Sun size={14} /> : <Moon size={14} />}
                </button>
              </div>

              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
                <select className="input" style={{ width: 'auto', padding: '4px 8px', fontSize: '0.78rem' }} value={dirFilter} onChange={(e) => setDirFilter(e.target.value)}>
                  <option value="ALL">Dir: ALL</option>
                  <option value="UP">UP Line</option>
                  <option value="DN">DN Line</option>
                  <option value="COMMON">Common / Loop</option>
                </select>
                <select className="input" style={{ width: 'auto', padding: '4px 8px', fontSize: '0.78rem' }} value={typeFilter} onChange={(e) => setTypeFilter(e.target.value)}>
                  <option value="ALL">All Components ({graphData.nodes?.length || 0})</option>
                  <option value="signal">Signals</option>
                  <option value="point">Points</option>
                  <option value="turnout">Turnouts</option>
                  <option value="track_circuit">Track Circuits</option>
                  <option value="level_crossing">Level Crossings</option>
                  <option value="chainage">Chainages</option>
                  <option value="curve">Curves</option>
                  <option value="platform">Platforms</option>
                  <option value="track_junction">Track Junctions</option>
                </select>
                {chainageNodes.length > 0 && (
                  <select className="input" style={{ width: 'auto', padding: '4px 8px', fontSize: '0.78rem' }} value={chainageJump} onChange={(e) => handleSelectChainage(e.target.value)}>
                    <option value="">Jump to Chainage...</option>
                    {chainageNodes.map((cn) => (
                      <option key={cn.id} value={cn.id}>{cn.label}</option>
                    ))}
                  </select>
                )}
                <label style={{ fontSize: '0.75rem', display: 'flex', alignItems: 'center', gap: 4 }}>
                  Min Conf {confidenceFloor}%
                  <input type="range" min={0} max={95} step={5} value={confidenceFloor} onChange={(e) => setConfidenceFloor(Number(e.target.value))} />
                </label>
                <button type="button" className="btn btn-secondary btn-sm" aria-label="Zoom out" title="Zoom out" onClick={() => setZoom((z) => Math.max(0.6, Number((z - 0.25).toFixed(2))))}><ZoomOut size={13} /></button>
                <button type="button" className="btn btn-secondary btn-sm" aria-label="Zoom in" title="Zoom in" onClick={() => setZoom((z) => Math.min(4.0, Number((z + 0.25).toFixed(2))))}><ZoomIn size={13} /></button>
                <button type="button" className="btn btn-secondary btn-sm" aria-label="Reset zoom and pan" title="Reset zoom and pan" onClick={() => { setZoom(1); setPan({ x: 0, y: 0 }); }}><RotateCcw size={13} /></button>
                <button type="button" className="btn btn-secondary btn-sm" aria-label={isFullscreen ? 'Exit fullscreen' : 'Fullscreen'} title={isFullscreen ? 'Exit fullscreen' : 'Fullscreen'} onClick={() => setIsFullscreen((f) => !f)}>
                  {isFullscreen ? <Minimize2 size={13} /> : <Maximize2 size={13} />}
                </button>
              </div>
            </div>

            <div className="split-grid" style={{ gridTemplateColumns: '1fr 310px', alignItems: 'start' }}>
              {/* Interactive Canvas Area */}
              <div
                style={{
                  position: 'relative',
                  height: isFullscreen ? '70vh' : 460,
                  overflow: 'hidden',
                  borderRadius: 8,
                  border: '1px solid var(--border)',
                  background: darkCanvas ? '#0B1120' : '#F8FAFC',
                  cursor: draggingPan ? 'grabbing' : 'grab',
                }}
                onMouseDown={(e) => {
                  setDraggingPan(true);
                  dragStartRef.current = { x: e.clientX - pan.x, y: e.clientY - pan.y };
                }}
                onMouseMove={(e) => {
                  if (draggingPan) {
                    setPan({ x: e.clientX - dragStartRef.current.x, y: e.clientY - dragStartRef.current.y });
                  }
                }}
                onMouseUp={() => setDraggingPan(false)}
                onMouseLeave={() => setDraggingPan(false)}
              >
                <div
                  style={{
                    transform: `translate(${pan.x}px, ${pan.y}px) scale(${zoom})`,
                    transformOrigin: 'center center',
                    width: '100%',
                    height: '100%',
                    position: 'relative',
                  }}
                >
                  {viewMode === 'original' ? (
                    origImgError ? (
                      <div style={{ width: '100%', height: '100%', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', padding: 24, textAlign: 'center', color: darkCanvas ? '#CBD5E1' : 'var(--text-secondary)' }}>
                        <Eye size={28} style={{ opacity: 0.55, marginBottom: 8 }} />
                        <div style={{ fontWeight: 600, marginBottom: 4 }}>Original Drawing Preview Not Cached</div>
                        <div style={{ fontSize: '0.78rem', maxWidth: 420, marginBottom: 12 }}>
                          The source PDF preview image for this earlier upload is not stored on the current server instance. Your extracted graph and structured records remain safely stored in PostgreSQL.
                        </div>
                        <button type="button" className="btn btn-primary btn-sm" onClick={() => setViewMode('graph')}>
                          Switch to Mode B: Extracted Graph
                        </button>
                      </div>
                    ) : (
                    <div style={{ position: 'relative', width: '100%', height: '100%', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                      <img
                        src={getOriginalDrawingImageUrl(selectedId, 1)}
                        alt={graphData.filename}
                        draggable={false}
                        onError={() => setOrigImgError(true)}
                        style={{ width: '100%', height: '100%', objectFit: 'contain', userSelect: 'none' }}
                      />
                      {showOverlay && (
                        <svg viewBox="0 0 1000 320" preserveAspectRatio="xMidYMid meet" style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', pointerEvents: 'all' }}>
                          {filteredNodes.map((n) => {
                            const cx = (n.x_pct / 100) * 1000;
                            const cy = (n.y_pct / 100) * 320;
                            const isSel = selectedNode?.id === n.id;
                            const col = NODE_COLORS[n.component_type] || '#2563EB';
                            return (
                              <g key={n.id} style={{ cursor: 'pointer' }} onClick={(ev) => { ev.stopPropagation(); setSelectedNode(n); setSelectedEdge(null); }}>
                                <circle
                                  cx={cx}
                                  cy={cy}
                                  r={isSel ? 8 : 3.5}
                                  fill={isSel ? '#FACC15' : col}
                                  fillOpacity={isSel ? 0.9 : 0.72}
                                  stroke={isSel ? '#111827' : '#FFFFFF'}
                                  strokeWidth={isSel ? 1.8 : 0.7}
                                />
                                {isSel && (
                                  <text x={Math.min(920, cx + 10)} y={Math.max(14, cy - 6)} fill="#111827" stroke="#FEF08A" strokeWidth="0.6" fontSize="11" fontWeight="700">
                                    {n.label}
                                  </text>
                                )}
                              </g>
                            );
                          })}
                        </svg>
                      )}
                    </div>
                    )
                  ) : (
                    <svg viewBox="0 0 1000 420" style={{ width: '100%', height: '100%' }}>
                      {/* Background Grid */}
                      <defs>
                        <pattern id="engGrid" width="40" height="40" patternUnits="userSpaceOnUse">
                          <path d="M 40 0 L 0 0 0 40" fill="none" stroke={darkCanvas ? '#1E293B' : '#E2E8F0'} strokeWidth="0.7" />
                        </pattern>
                      </defs>
                      <rect width="1000" height="420" fill="url(#engGrid)" />

                      {/* Edges */}
                      {filteredEdges.map((e) => {
                        const src = nodeMap[e.source];
                        const tgt = nodeMap[e.target];
                        if (!src || !tgt) return null;
                        const x1 = (src.x_pct / 100) * 960 + 20;
                        const y1 = (src.y_pct / 100) * 380 + 20;
                        const x2 = (tgt.x_pct / 100) * 960 + 20;
                        const y2 = (tgt.y_pct / 100) * 380 + 20;
                        const isSelEdge = selectedEdge?.id === e.id;
                        const strokeColor = e.crossing_only
                          ? '#F97316'
                          : e.uncertain
                          ? '#EAB308'
                          : e.line_color === 'red'
                          ? '#DC2626'
                          : e.line_color === 'green'
                          ? '#059669'
                          : darkCanvas
                          ? '#94A3B8'
                          : '#1E293B';
                        return (
                          <g key={e.id} style={{ cursor: 'pointer' }} onClick={(ev) => { ev.stopPropagation(); setSelectedEdge(e); setSelectedNode(null); }}>
                            <line
                              x1={x1} y1={y1} x2={x2} y2={y2}
                              stroke={isSelEdge ? '#38BDF8' : strokeColor}
                              strokeWidth={isSelEdge ? 3.5 : e.edge_type === 'main_track' ? 2.6 : 1.5}
                              strokeDasharray={e.crossing_only || e.uncertain ? '5 3' : undefined}
                              strokeOpacity={e.edge_type === 'route_link' ? 0.45 : 0.9}
                            />
                          </g>
                        );
                      })}

                      {/* Nodes */}
                      {filteredNodes.map((n) => {
                        const cx = (n.x_pct / 100) * 960 + 20;
                        const cy = (n.y_pct / 100) * 380 + 20;
                        const isSel = selectedNode?.id === n.id;
                        const col = NODE_COLORS[n.component_type] || '#2563EB';
                        const isUncertain = n.verification_status === 'NEEDS VERIFICATION';
                        return (
                          <g key={n.id} style={{ cursor: 'pointer' }} onClick={(ev) => { ev.stopPropagation(); setSelectedNode(n); setSelectedEdge(null); }}>
                            <circle
                              cx={cx}
                              cy={cy}
                              r={isSel ? 8.5 : n.component_type === 'station' ? 9 : 4.5}
                              fill={col}
                              stroke={isSel ? '#FACC15' : isUncertain ? '#F59E0B' : '#FFFFFF'}
                              strokeWidth={isSel ? 2.6 : 1.2}
                            />
                            {(isSel || n.component_type === 'station' || n.component_type === 'level_crossing' || n.component_type === 'turnout') && (
                              <text
                                x={Math.min(890, cx + 8)}
                                y={cy + 3}
                                fill={darkCanvas ? '#F1F5F9' : '#0F172A'}
                                fontSize="9.5"
                                fontWeight={isSel ? '700' : '600'}
                              >
                                {n.normalized_value || n.label}
                              </text>
                            )}
                          </g>
                        );
                      })}
                    </svg>
                  )}
                </div>
              </div>

              {/* Inspector Panel for Selected Node / Edge */}
              <div style={{ border: '1px solid var(--border)', borderRadius: 8, padding: 12, background: 'var(--bg-canvas)' }}>
                <div style={{ fontWeight: 700, fontSize: '0.88rem', marginBottom: 8 }}>Component Traceability</div>
                {selectedNode ? (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 6, fontSize: '0.8rem' }}>
                    <div><strong>ID:</strong> <code>{selectedNode.id}</code></div>
                    <div><strong>Type:</strong> {selectedNode.component_type}</div>
                    <div><strong>Label:</strong> {selectedNode.label}</div>
                    <div><strong>Normalized:</strong> {selectedNode.normalized_value}</div>
                    <div><strong>Direction:</strong> {selectedNode.direction}</div>
                    <div><strong>Track Ref:</strong> {selectedNode.track_ref || '—'}</div>
                    <div><strong>Chainage:</strong> {selectedNode.chainage || '—'}</div>
                    <div><strong>Position:</strong> P{selectedNode.page} ({Math.round(selectedNode.x)}, {Math.round(selectedNode.y)}) [{selectedNode.x_pct}%, {selectedNode.y_pct}%]</div>
                    <div><strong>Confidence:</strong> {Math.round((selectedNode.confidence || 0) * 100)}%</div>
                    <div>
                      <span className={`badge ${selectedNode.verification_status === 'VERIFIED' ? 'badge-success' : 'badge-warning'}`}>
                        {selectedNode.verification_status}
                      </span>
                    </div>
                    <button type="button" className="btn btn-primary btn-sm" style={{ marginTop: 6 }} onClick={() => { setViewMode('original'); setShowOverlay(true); setZoom(1.8); }}>
                      <Eye size={13} /> Highlight on Original Drawing
                    </button>
                  </div>
                ) : selectedEdge ? (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 6, fontSize: '0.8rem' }}>
                    <div><strong>Edge ID:</strong> <code>{selectedEdge.id}</code></div>
                    <div><strong>Type:</strong> {selectedEdge.edge_type}</div>
                    <div><strong>Label:</strong> {selectedEdge.label}</div>
                    <div><strong>Crossing Only:</strong> {selectedEdge.crossing_only ? 'Yes (Non-Connected)' : 'No'}</div>
                    <div><strong>Color:</strong> {selectedEdge.line_color}</div>
                    <div><strong>Confidence:</strong> {Math.round((selectedEdge.confidence || 0) * 100)}%</div>
                    <div>
                      <span className={`badge ${selectedEdge.uncertain ? 'badge-warning' : 'badge-success'}`}>
                        {selectedEdge.verification_status}
                      </span>
                    </div>
                  </div>
                ) : (
                  <div style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
                    Click any node, turnout, signal, level crossing, or track edge in Mode A or Mode B (or any table row below) to inspect coordinates and highlight its source location.
                    <div style={{ marginTop: 10, display: 'flex', flexDirection: 'column', gap: 4 }}>
                      <strong style={{ fontSize: '0.75rem' }}>Legend:</strong>
                      {[['Signal', '#DC2626'], ['Point', '#7C3AED'], ['Turnout', '#D97706'], ['Track Circuit', '#0284C7'], ['Level Crossing', '#EA580C'], ['Chainage', '#0D9488'], ['Curve', '#DB2777']].map(([n, c]) => (
                        <span key={n} style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: '0.75rem' }}>
                          <span style={{ width: 9, height: 9, borderRadius: '50%', background: c, display: 'inline-block' }} /> {n}
                        </span>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>

          {/* 11-Category Structured Tables */}
          <div className="card" style={{ marginBottom: 16 }}>
            <h3 style={{ fontSize: '0.96rem', fontWeight: 700, marginBottom: 8 }}>Structured Railway Components (11 Categories)</h3>
            <div className="tabs" style={{ marginBottom: 10, flexWrap: 'wrap', gap: 4 }}>
              {TABLE_TABS.map(([k, lbl]) => {
                const cnt = ((graphData.categorized_tables || {})[k] || []).length;
                return (
                  <button key={k} className={`tab ${activeTable === k ? 'active' : ''}`} onClick={() => setActiveTable(k)}>
                    {lbl} ({cnt})
                  </button>
                );
              })}
            </div>
            <div className="table-wrap" style={{ maxHeight: 320, overflowY: 'auto' }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>Doc ID</th>
                    <th>Page</th>
                    <th>Component ID</th>
                    <th>Original Text</th>
                    <th>Normalized</th>
                    <th>Confidence</th>
                    <th>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {currentTableRows.length === 0 ? (
                    <tr><td colSpan={7} style={{ color: 'var(--text-muted)' }}>No components extracted in this category.</td></tr>
                  ) : currentTableRows.map((row, i) => (
                    <tr
                      key={i}
                      style={{ cursor: 'pointer' }}
                      onClick={() => {
                        const hit = (graphData.nodes || []).find((n) => n.normalized_value === row.normalized_value || n.id.endsWith(String(row.component_id || '').replace(/[^A-Z0-9]/gi, '').toUpperCase()));
                        if (hit) setSelectedNode(hit);
                      }}
                    >
                      <td>#{row.document_id}</td>
                      <td>P{row.page_number}</td>
                      <td><strong>{row.component_id}</strong></td>
                      <td style={{ maxWidth: 260, overflow: 'hidden', textOverflow: 'ellipsis' }}>{row.original_text}</td>
                      <td>{row.normalized_value}</td>
                      <td>{Math.round((row.confidence || 0) * 100)}%</td>
                      <td>
                        <span className={`badge ${row.verification_status === 'VERIFIED' ? 'badge-success' : 'badge-warning'}`}>
                          {row.verification_status}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* Bottom Split: Cross-Document Comparison + Railway RAG Chat */}
          <div className="split-grid" style={{ gap: 16 }}>
            <div className="card">
              <h3 style={{ fontSize: '0.95rem', fontWeight: 700, marginBottom: 8, display: 'flex', alignItems: 'center', gap: 6 }}>
                <ArrowLeftRight size={15} /> Compare Railway Drawings (e.g. Remodeling Plan vs EI SIP)
              </h3>
              <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginBottom: 10 }}>
                <select className="input" style={{ flex: 1 }} value={compareDocB} onChange={(e) => setCompareDocB(e.target.value)}>
                  <option value="">Select 2nd drawing to compare against #{selectedId}...</option>
                  {otherGraphDocs.map((d) => (
                    <option key={d.id} value={d.id}>#{d.id} · {d.filename}</option>
                  ))}
                </select>
                <button type="button" className="btn btn-primary btn-sm" disabled={!compareDocB || comparing} onClick={handleCompare}>
                  {comparing ? 'Comparing...' : 'Compare Graphs'}
                </button>
              </div>
              {compareResult && (
                <div style={{ fontSize: '0.8rem' }}>
                  <div style={{ marginBottom: 8 }}>
                    <strong>Shared Components Found:</strong> {compareResult.total_shared_components} ({compareResult.doc_a?.drawing_number} vs {compareResult.doc_b?.drawing_number})
                  </div>
                  <div className="table-wrap" style={{ maxHeight: 240, overflowY: 'auto' }}>
                    <table className="data-table">
                      <thead>
                        <tr><th>Category</th><th>Shared</th><th>Only Doc A</th><th>Only Doc B</th></tr>
                      </thead>
                      <tbody>
                        {Object.entries(compareResult.categories || {}).map(([cat, info]) => (
                          <tr key={cat}>
                            <td><strong>{cat}</strong></td>
                            <td>{info.shared_count}: {(info.shared || []).slice(0, 6).join(', ') || '—'}</td>
                            <td>{info.only_in_doc_a_count}</td>
                            <td>{info.only_in_doc_b_count}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>

            <div className="card">
              <h3 style={{ fontSize: '0.95rem', fontWeight: 700, marginBottom: 8, display: 'flex', alignItems: 'center', gap: 6 }}>
                <Search size={15} /> Railway Graph RAG Intelligence Chat
              </h3>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 8 }}>
                {QUICK_RAG_QUESTIONS.slice(0, 5).map((q) => (
                  <button key={q} type="button" className="btn btn-secondary btn-sm" style={{ fontSize: '0.73rem' }} onClick={() => handleAskRag(q)}>
                    {q}
                  </button>
                ))}
              </div>
              <div style={{ display: 'flex', gap: 8, marginBottom: 8, alignItems: 'center' }}>
                <input
                  className="input"
                  style={{ flex: 1 }}
                  value={ragInput}
                  placeholder="Ask about UP/DN signals, tracks, chainages, curves, points, or compare docs..."
                  onChange={(e) => setRagInput(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && handleAskRag()}
                />
                <label style={{ fontSize: '0.75rem', whiteSpace: 'nowrap', display: 'flex', alignItems: 'center', gap: 4 }}>
                  <input type="checkbox" checked={ragCrossDoc} onChange={(e) => setRagCrossDoc(e.target.checked)} /> Cross-Doc
                </label>
                <button type="button" className="btn btn-primary btn-sm" disabled={ragLoading} onClick={() => handleAskRag()}>
                  <Send size={13} /> Ask
                </button>
              </div>
              <div style={{ maxHeight: 280, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 8 }}>
                {ragHistory.map((item, idx) => {
                  const res = item.result || {};
                  const srcs = res.sources || [];
                  const hits = res.results || [];
                  return (
                    <div key={idx} style={{ padding: 8, borderRadius: 6, border: '1px solid var(--border)', background: 'var(--bg-canvas)', fontSize: '0.78rem' }}>
                      <div style={{ fontWeight: 700, marginBottom: 3 }}>Q: {item.query}</div>
                      <div style={{ whiteSpace: 'pre-wrap', marginBottom: 4 }}>{res.answer || (hits[0]?.content?.slice(0, 260)) || 'NOT FOUND in uploaded railway documents.'}</div>
                      {srcs.length > 0 ? (
                        <div style={{ color: 'var(--text-secondary)', fontSize: '0.72rem' }}>
                          Sources: {srcs.slice(0, 4).map((s, si) => (
                            <span key={si} style={{ marginRight: 8 }}>
                              <strong>{s.document_name}</strong> P{s.page} · {s.component_id} ({Math.round((s.confidence || 0) * 100)}% · {s.verification_status})
                            </span>
                          ))}
                        </div>
                      ) : hits.length > 0 ? (
                        <div style={{ color: 'var(--text-secondary)', fontSize: '0.72rem' }}>
                          Source: <strong>{hits[0].filename}</strong> · Page {hits[0].page_number}
                        </div>
                      ) : null}
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        </>
      )}
    </div>
  );
}
