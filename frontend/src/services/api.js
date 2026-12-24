import axios from 'axios';

const RAW_API_URL = (import.meta.env.VITE_API_URL || import.meta.env.VITE_API_BASE_URL || '')
  .trim()
  .replace(/\/+$/, '')
  .replace(/\/api$/i, '');
const RAW_WS_URL = (import.meta.env.VITE_WS_URL || '').trim().replace(/\/+$/, '');
const RUNTIME_API_KEY = 'excelflow_runtime_api_url';
const DEFAULT_CLOUD_API_URL = 'https://excelflow-backend.onrender.com';

function isSameOriginHost(host) {
  return !/\.vercel\.app$/i.test(host || '');
}

function normalizeApiOrigin(raw) {
  const val = (raw || '').trim().replace(/\/+$/, '').replace(/\/api$/i, '');
  if (!val) return '';
  if (/^https?:\/\//i.test(val)) return val;
  return `https://${val}`;
}

export function getEffectiveApiOrigin() {
  if (RAW_API_URL) return RAW_API_URL;
  try {
    const params = new URLSearchParams(window.location.search || '');
    const qApi = params.get('api');
    if (qApi) {
      const norm = normalizeApiOrigin(qApi);
      if (norm) window.localStorage.setItem(RUNTIME_API_KEY, norm);
      return norm;
    }
    const stored = normalizeApiOrigin(window.localStorage.getItem(RUNTIME_API_KEY) || '');
    const sameOriginHost =
      typeof window !== 'undefined' && window.location?.hostname ? isSameOriginHost(window.location.hostname) : true;
    if (stored) {
      if (sameOriginHost && stored === DEFAULT_CLOUD_API_URL) {
        window.localStorage.removeItem(RUNTIME_API_KEY);
        return '';
      }
      return stored;
    }
    if (!sameOriginHost) {
      return DEFAULT_CLOUD_API_URL;
    }
  } catch {}
  return '';
}

export function setRuntimeApiUrl(rawUrl) {
  const norm = normalizeApiOrigin(rawUrl);
  try {
    if (norm) {
      window.localStorage.setItem(RUNTIME_API_KEY, norm);
    } else {
      window.localStorage.removeItem(RUNTIME_API_KEY);
    }
  } catch {}
  return norm;
}

export function getApiBase() {
  const origin = getEffectiveApiOrigin();
  return origin ? `${origin}/api` : '/api';
}

export const API_ORIGIN = getEffectiveApiOrigin();

let memoryAccessToken = '';
let memoryRefreshToken = '';
let memoryPreviewToken = '';

export function getStoredToken() {
  return memoryAccessToken;
}

export function setAuthTokens(accessToken, refreshToken, previewToken = '') {
  if (accessToken) memoryAccessToken = String(accessToken);
  if (refreshToken) memoryRefreshToken = String(refreshToken);
  if (previewToken) memoryPreviewToken = String(previewToken);
}

export function clearAuthTokens() {
  memoryAccessToken = '';
  memoryRefreshToken = '';
  memoryPreviewToken = '';
}

export function appendPreviewToken(rawUrl) {
  if (!rawUrl) return rawUrl;
  let url = rawUrl;
  if (memoryPreviewToken && !/[?&]pt=/.test(url)) {
    url += `${url.includes('?') ? '&' : '?'}pt=${encodeURIComponent(memoryPreviewToken)}`;
  }
  const wsSid = getWorkspaceSessionHeader();
  if (wsSid && !/[?&]ws=/.test(url)) {
    url += `${url.includes('?') ? '&' : '?'}ws=${encodeURIComponent(wsSid)}`;
  }
  return url;
}

const WORKSPACE_SID_KEY = 'excelflow_ws_sid';

export function getWorkspaceSessionHeader() {
  try {
    let sid = window.localStorage.getItem(WORKSPACE_SID_KEY);
    if (!sid || sid.length < 8) {
      sid = `ws_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 12)}`;
      window.localStorage.setItem(WORKSPACE_SID_KEY, sid);
    }
    return sid;
  } catch {
    return '';
  }
}

const api = axios.create({
  timeout: 120000,
  withCredentials: true,
});

api.interceptors.request.use((config) => {
  if (!config.baseURL) config.baseURL = getApiBase();
  const tok = getStoredToken();
  if (tok && !config.headers.Authorization) {
    config.headers.Authorization = `Bearer ${tok}`;
  } else if (!config.headers['X-Workspace-Session']) {
    const wsid = getWorkspaceSessionHeader();
    if (wsid) config.headers['X-Workspace-Session'] = wsid;
  }
  return config;
});

export function isTransientConnectionError(err) {
  if (!err) return false;
  if (err._isHtmlFallback) return true;
  if (axios.isCancel?.(err)) return false;
  const status = err.response?.status;
  if (status === 408 || status === 429 || status === 502 || status === 503 || status === 504) {
    return true;
  }
  if (!err.response) {
    return true;
  }
  return false;
}

api.interceptors.response.use(
  (resp) => {
    if (
      typeof resp.data === 'string' &&
      resp.config?.responseType !== 'blob' &&
      resp.data.trim().startsWith('<')
    ) {
      const htmlErr = new Error('Backend API URL is not connected. Check your backend endpoint in Settings or set VITE_API_URL.');
      htmlErr._isHtmlFallback = true;
      htmlErr.config = resp.config;
      return Promise.reject(htmlErr);
    }
    return resp;
  },
  async (err) => {
    const orig = err?.config;
    const ref = memoryRefreshToken;
    if (err?.response?.status === 401 && ref && orig && !orig._retried && !String(orig.url || '').includes('/auth/')) {
      orig._retried = true;
      try {
        const headers = { Authorization: `Bearer ${ref}` };
        const r = await axios.post(`${getApiBase()}/auth/refresh`, null, { withCredentials: true, headers });
        if (r.data?.access_token) {
          setAuthTokens(r.data.access_token, r.data.refresh_token);
          orig.headers.Authorization = `Bearer ${r.data.access_token}`;
          return api(orig);
        }
      } catch {
        clearAuthTokens();
      }
    }

    const method = String(orig?.method || 'get').toLowerCase();
    const maxRetries = typeof orig?.maxTransientRetries === 'number' ? orig.maxTransientRetries : 2;
    if (method === 'get' && orig && !orig._noRetry && isTransientConnectionError(err)) {
      const attempt = orig._transientRetry || 0;
      if (attempt < maxRetries) {
        orig._transientRetry = attempt + 1;
        await new Promise((r) => setTimeout(r, 250 * (attempt + 1)));
        return api(orig);
      }
    }
    return Promise.reject(err);
  }
);

export function formatApiError(err) {
  if (!err) return 'Unexpected error.';
  const detail = err.response?.data?.detail;
  if (detail) return detail;
  const status = err.response?.status;
  const effOrigin = getEffectiveApiOrigin();
  if (status === 500 || status === 502 || status === 503 || status === 504 || err.code === 'ERR_NETWORK' || err.code === 'ECONNABORTED') {
    return effOrigin
      ? `Backend server (${effOrigin}) is unreachable right now. Retry shortly.`
      : 'Backend connection was interrupted briefly. Retrying automatically...';
  }
  return err.message || 'Request failed.';
}

// ── Authentication & Multi-User Isolation ──────────────────────────────────
export const registerUser = async (payload) => {
  const res = (await api.post('/auth/register', payload)).data;
  if (res.access_token) setAuthTokens(res.access_token, res.refresh_token, res.preview_token || '');
  return res;
};
export const loginUser = async (payload) => {
  const res = (await api.post('/auth/login', payload)).data;
  if (res.access_token) setAuthTokens(res.access_token, res.refresh_token, res.preview_token || '');
  return res;
};
export const logoutUser = async () => {
  clearAuthTokens();
  return (await api.post('/auth/logout')).data;
};
export const getCurrentUser = async () => {
  const res = (await api.get('/auth/me')).data;
  if (res?.preview_token) memoryPreviewToken = String(res.preview_token);
  return res;
};

// ── Health, Readiness & Dashboard ──────────────────────────────────────────
export const getBasicHealth = async () => {
  const origin = getEffectiveApiOrigin();
  const baseUrl = origin ? `${origin}/health` : '/health';
  let lastErr = null;
  for (let attempt = 0; attempt < 2; attempt += 1) {
    try {
      const resp = await axios.get(baseUrl, {
        timeout: 48000,
        withCredentials: true,
        headers: { 'Cache-Control': 'no-cache' },
      });
      if (resp.data && typeof resp.data === 'object' && resp.data.status) {
        return resp.data;
      }
      throw new Error('Invalid health payload received.');
    } catch (err) {
      lastErr = err;
      if (attempt === 0) {
        await new Promise((r) => setTimeout(r, 350));
      }
    }
  }
  throw lastErr;
};
export const getDetailedHealth = async () => (await api.get('/health/detailed', { timeout: 15000 })).data;
export const getDashboardSummary = async () => (await api.get('/dashboard')).data;
export const getWorkspaceQualitySummary = async () => (await api.get('/evaluation/quality-summary')).data;

// ── Upload & Processing ────────────────────────────────────────────────────
export const uploadFiles = async (files, onUploadProgress, options = {}) => {
  const formData = new FormData();
  for (let i = 0; i < files.length; i++) {
    formData.append('files', files[i]);
  }
  const params = {};
  if (options.autoProcess !== undefined) params.auto_process = options.autoProcess;
  if (options.operatingMode) params.operating_mode = options.operatingMode;
  if (options.workbookPath) params.workbook_path = options.workbookPath;
  if (options.worksheetName) params.worksheet_name = options.worksheetName;
  if (options.pdfPassword) params.pdf_password = options.pdfPassword;
  if (options.targetFields) params.target_fields = options.targetFields;

  return (
    await api.post('/upload', formData, {
      params,
      headers: { 'Content-Type': 'multipart/form-data' },
      onUploadProgress,
    })
  ).data;
};

export const listDocuments = async () => (await api.get('/documents')).data;
export const getDocumentDetails = async (docId) => (await api.get(`/documents/${docId}`)).data;
export const deleteDocument = async (docId) => (await api.delete(`/documents/${docId}`)).data;
export const clearWorkspace = async (options = {}) => (await api.post('/workspace/clear', options)).data;

export const processDocument = async (docId, options = {}) => {
  const params = {};
  if (options.operatingMode) params.operating_mode = options.operatingMode;
  if (options.workbookPath) params.workbook_path = options.workbookPath;
  if (options.worksheetName) params.worksheet_name = options.worksheetName;
  if (options.pdfPassword) params.pdf_password = options.pdfPassword;
  if (options.targetFields) params.target_fields = options.targetFields;
  return (await api.post(`/process/${docId}`, null, { params })).data;
};

export const listJobs = async (limit = 30) => (await api.get('/jobs', { params: { limit } })).data;
export const getProcessingStatus = async (docId) => (await api.get(`/documents/${docId}/processing-status`)).data;
export const cancelJob = async (jobId) => (await api.post(`/jobs/${jobId}/cancel`)).data;

// ── Extracted Data, Tables, Signals, JSON & Previews ───────────────────────
export const getDocumentContent = async (docId) => (await api.get(`/documents/${docId}/content`)).data;
export const getDocumentTables = async (docId) => (await api.get(`/documents/${docId}/tables`)).data;
export const getDocumentStructuredJson = async (docId) => (await api.get(`/documents/${docId}/structured-json`)).data;
export const getDocumentEngineeringInsights = async (docId) => (await api.get(`/documents/${docId}/engineering-insights`)).data;
export const getDocumentRailwayGraph = async (docId) => (await api.get(`/documents/${docId}/railway-graph`)).data;
export const getOriginalDrawingImageUrl = (docId, page = 1) =>
  appendPreviewToken(`${getApiBase()}/documents/${docId}/original-page-image?page=${page}`);
export const compareRailwayGraphs = async (docIdA, docIdB) =>
  (await api.post('/railway-graph/compare', { doc_id_a: Number(docIdA), doc_id_b: Number(docIdB) })).data;
export const getRailwayProjectSummary = async (docIds = []) =>
  (await api.get('/railway-intelligence/project-summary', {
    params: docIds.length ? { doc_ids: docIds.join(',') } : {},
  })).data;
export const askRailwayAssistant = async (question, docIds = [], topK = 6) =>
  (await api.post('/railway-intelligence/assistant', {
    question,
    doc_ids: docIds.map(Number).filter(Boolean),
    top_k: topK,
  })).data;
export const downloadConsolidatedRailwayExcel = async (docIds = []) => {
  const resp = await api.post(
    '/railway-intelligence/export-consolidated-excel',
    { doc_ids: docIds.map(Number).filter(Boolean) },
    { responseType: 'blob' }
  );
  const cd = resp.headers['content-disposition'] || '';
  const match = cd.match(/filename="([^"]+)"/i);
  const fname = match ? match[1] : 'Railway_Signalling_Intelligence_9Sheet.xlsx';
  const url = window.URL.createObjectURL(new Blob([resp.data]));
  const link = document.createElement('a');
  link.href = url;
  link.setAttribute('download', fname);
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.URL.revokeObjectURL(url);
  return { filename: fname };
};
export const syncConsolidatedRailwayOnline = async (docIds = []) =>
  (await api.post('/railway-intelligence/sync-consolidated-online', {
    doc_ids: docIds.map(Number).filter(Boolean),
  })).data;
export const previewRailwayChannelBoq = async (docIds = []) =>
  (await api.post('/railway-intelligence/channel-boq-preview', {
    doc_ids: docIds.map(Number).filter(Boolean),
  })).data;
export const downloadRailwayChannelBoq = async (docIds = []) => {
  const resp = await api.post(
    '/railway-intelligence/export-channel-boq',
    { doc_ids: docIds.map(Number).filter(Boolean) },
    { responseType: 'blob' }
  );
  const cd = resp.headers?.['content-disposition'] || '';
  const match = cd.match(/filename="?([^"]+)"?/i);
  const filename = match ? match[1] : 'Railway_Channel_BOQ.xlsx';
  const url = window.URL.createObjectURL(new Blob([resp.data]));
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.URL.revokeObjectURL(url);
  return { filename };
};
export const syncRailwayChannelBoqOnline = async (docIds = []) =>
  (await api.post('/railway-intelligence/sync-channel-boq-online', {
    doc_ids: docIds.map(Number).filter(Boolean),
  })).data;
export const verifyRailwayGraphItem = async (docId, payload) =>
  (await api.post(`/documents/${docId}/railway-graph/verify-item`, payload)).data;
export const signoffRailwayGraph = async (docId, payload) =>
  (await api.post(`/documents/${docId}/railway-graph/signoff`, payload)).data;
export const getDocumentDiagrams = async (docId) => (await api.get(`/documents/${docId}/diagrams`)).data;
export const getDocumentRagContext = async (docId) => (await api.get(`/documents/${docId}/rag-context`)).data;
export const queryDocumentRag = async (docId, payload) => (await api.post(`/documents/${docId}/rag-query`, payload)).data;
export const getPagePreviewUrl = (docId, pageNum = 1) =>
  appendPreviewToken(`${getApiBase()}/documents/${docId}/pages/${pageNum}/preview`);

export const getExtractedData = async (docId, validationStatus = null) => {
  const params = {};
  if (validationStatus) params.validation_status = validationStatus;
  return (await api.get(`/documents/${docId}/extracted-data`, { params })).data;
};

export const updateExtractedRecord = async (docId, recordId, data, syncExcel = false) =>
  (await api.put(`/documents/${docId}/extracted-data/${recordId}`, data, { params: syncExcel ? { sync_excel: true } : {} })).data;

export const approveBatchRecords = async (docId, recordIds = null) =>
  (await api.post(`/documents/${docId}/extracted-data/approve-batch`, recordIds)).data;

// ── Local & Remote Microsoft Excel Integration ─────────────────────────────
export const getExcelEnvironment = async (refresh = false) =>
  (await api.get('/excel/environment', { params: refresh ? { refresh: true } : {} })).data;
export const browseExcelFilesystem = async (dirPath = null) =>
  (await api.get('/excel/browse-fs', { params: dirPath ? { dir_path: dirPath } : {} })).data;
export const browseExcelDialog = async () => (await api.post('/excel/browse-dialog')).data;

export const connectExcelWorkbook = async (payload) => (await api.post('/excel/connect', payload)).data;
export const autoConnectExcel = async (openInDesktop = false) =>
  (await api.post('/excel/auto-connect', { open_in_desktop: openInDesktop })).data;
export const createExcelWorkbook = async (payload) => (await api.post('/excel/create-workbook', payload)).data;
export const createExcelWorksheet = async (payload) => (await api.post('/excel/create-worksheet', payload)).data;
export const renameExcelWorksheet = async (payload) => (await api.post('/excel/rename-worksheet', payload)).data;
export const openWorkbookInDesktop = async (filePath) => (await api.post('/excel/open-desktop', { file_path: filePath })).data;

export const listConnectedWorkbooks = async () => (await api.get('/excel/workbooks')).data;
export const disconnectWorkbook = async (workbookId) => (await api.delete(`/excel/workbooks/${workbookId}`)).data;
export const disconnectActiveExcel = async () => (await api.post('/excel/disconnect')).data;
export const listPendingExcelUpdates = async () => (await api.get('/excel/pending')).data;
export const retryPendingExcelUpdates = async () => (await api.post('/excel/retry-pending')).data;

export const suggestExcelMapping = async (docId, filePath = null, worksheetName = null) =>
  (await api.post('/excel/suggest-mapping', {
    document_id: Number(docId),
    file_path: filePath,
    worksheet_name: worksheetName,
  })).data;

export const updateExcelWorkbook = async (payload) => (await api.post('/excel/update', payload)).data;
export const listExcelAudits = async (limit = 50) => (await api.get('/excel/audits', { params: { limit } })).data;
export const getExcelDownloadUrl = (filePath = null) =>
  filePath ? `${getApiBase()}/excel/download?file_path=${encodeURIComponent(filePath)}` : `${getApiBase()}/excel/download`;

export const previewExcelWorkbook = async (filePath = null, worksheetName = null, limit = 500) =>
  (await api.get('/excel/preview', {
    params: {
      ...(filePath ? { file_path: filePath } : {}),
      ...(worksheetName ? { worksheet_name: worksheetName } : {}),
      limit,
    },
  })).data;

export const updateAuthorizedWorkbookBytes = async (fileObj, options = {}) => {
  const fd = new FormData();
  fd.append('workbook_file', fileObj);
  if (options.documentId) fd.append('document_id', String(options.documentId));
  if (options.documentIds?.length) fd.append('document_ids', options.documentIds.join(','));
  if (options.recordIds?.length) fd.append('record_ids', options.recordIds.join(','));
  if (options.worksheetName) fd.append('worksheet_name', options.worksheetName);
  if (options.duplicateHandling) fd.append('duplicate_handling', options.duplicateHandling);
  const resp = await api.post('/excel/update-bytes', fd, {
    headers: { 'Content-Type': 'multipart/form-data' },
    responseType: 'blob',
  });
  let stats = null;
  try {
    const raw = resp.headers?.['x-excelflow-sync-stats'];
    if (raw) stats = JSON.parse(raw);
  } catch {}
  return { blob: resp.data, stats };
};

function triggerBlobDownload(blobData, fallbackName, contentDisposition = '', mimeType = null) {
  let filename = fallbackName || 'ExcelFlow_Workbook.xlsx';
  const match = /filename="?([^";\n]+)"?/i.exec(contentDisposition || '');
  if (match && match[1]) filename = match[1].trim();
  const type =
    mimeType ||
    (filename.toLowerCase().endsWith('.csv')
      ? 'text/csv; charset=utf-8'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  const url = window.URL.createObjectURL(new Blob([blobData], { type }));
  const link = document.createElement('a');
  link.href = url;
  link.setAttribute('download', filename);
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => window.URL.revokeObjectURL(url), 1000);
}

export const downloadActiveExcel = async (filePath = null, filename = 'ExcelFlow_Workbook.xlsx') => {
  const resp = await api.get('/excel/download', {
    params: filePath ? { file_path: filePath } : {},
    responseType: 'blob',
  });
  triggerBlobDownload(resp.data, filename, resp.headers?.['content-disposition']);
};

export const downloadActiveCsv = async (filePath = null, worksheetName = null, filename = 'ExcelFlow_Workbook.csv') => {
  const resp = await api.get('/excel/export-csv', {
    params: {
      ...(filePath ? { file_path: filePath } : {}),
      ...(worksheetName ? { worksheet_name: worksheetName } : {}),
    },
    responseType: 'blob',
  });
  triggerBlobDownload(resp.data, filename, resp.headers?.['content-disposition'], 'text/csv; charset=utf-8');
};

export const downloadDocumentExcel = async (docId, sourceFilename = 'Extracted_Data', recordIds = null, includeSummary = false) => {
  const stem = String(sourceFilename || 'Extracted_Data').replace(/\.[^.]+$/, '');
  const params = {};
  if (recordIds?.length) params.record_ids = recordIds.join(',');
  if (includeSummary) params.include_summary = 'true';
  const resp = await api.get(`/documents/${docId}/export-excel`, {
    params,
    responseType: 'blob',
  });
  triggerBlobDownload(resp.data, `${stem}_extracted.xlsx`, resp.headers?.['content-disposition']);
};

export const downloadDocumentCsv = async (docId, sourceFilename = 'Extracted_Data', recordIds = null) => {
  const stem = String(sourceFilename || 'Extracted_Data').replace(/\.[^.]+$/, '');
  const resp = await api.get(`/documents/${docId}/export-csv`, {
    params: recordIds?.length ? { record_ids: recordIds.join(',') } : {},
    responseType: 'blob',
  });
  triggerBlobDownload(resp.data, `${stem}_extracted.csv`, resp.headers?.['content-disposition'], 'text/csv; charset=utf-8');
};

export const downloadDataset = async (format = 'xlsx', documentIds = null) => {
  const ext = format === 'csv' ? 'csv' : 'xlsx';
  const resp = await api.get('/documents/export-dataset', {
    params: {
      format: ext,
      ...(documentIds?.length ? { document_ids: documentIds.join(',') } : {}),
    },
    responseType: 'blob',
  });
  triggerBlobDownload(
    resp.data,
    `ExcelFlow_Dataset.${ext}`,
    resp.headers?.['content-disposition'],
    ext === 'csv' ? 'text/csv; charset=utf-8' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  );
};

// ── Bidirectional Excel Sync & Conflicts ───────────────────────────────────
export const syncFromWorkbook = async () => (await api.post('/excel/sync-from-workbook')).data;
export const syncFromWorkbookBytes = async (fileObj, worksheetName = null) => {
  const fd = new FormData();
  fd.append('workbook_file', fileObj);
  if (worksheetName) fd.append('worksheet_name', worksheetName);
  return (await api.post('/excel/sync-from-workbook-bytes', fd, {
    headers: { 'Content-Type': 'multipart/form-data' },
  })).data;
};
export const listSyncConflicts = async (status = 'open') =>
  (await api.get('/excel/conflicts', { params: { status } })).data;
export const resolveSyncConflict = async (conflictId, resolution) =>
  (await api.post(`/excel/conflicts/${conflictId}/resolve`, { resolution })).data;

// ── History & Settings ─────────────────────────────────────────────────────
export const getProcessingHistory = async (limit = 50) => (await api.get('/history', { params: { limit } })).data;
export const getUserSettings = async () => (await api.get('/settings')).data;
export const updateUserSettings = async (payload) => (await api.put('/settings', payload)).data;

// ── Railway Signal Vision & Human Verification ─────────────────────────────
export const getDocumentSignals = async (docId) => (await api.get(`/documents/${docId}/signals`)).data;
export const verifyRailwaySignal = async (signalRecordId, payload) =>
  (await api.put(`/signals/${signalRecordId}/verify`, payload)).data;
export const downloadSignalMasterWorkbook = async (docId = null, filename = 'Railway_Signal_Master_Report.xlsx') => {
  const resp = await api.get('/signals/export-master-workbook', {
    params: docId ? { document_id: docId } : {},
    responseType: 'blob',
  });
  triggerBlobDownload(resp.data, filename, resp.headers?.['content-disposition']);
};

// ── Excel Engineer Audit & Automated KPI Pack ──────────────────────────────
export const getExcelFormulaAudit = async (filePath = null, worksheetName = null) =>
  (
    await api.get('/excel/formula-audit', {
      params: {
        ...(filePath ? { file_path: filePath } : {}),
        ...(worksheetName ? { worksheet_name: worksheetName } : {}),
      },
    })
  ).data;

export const applyExcelEngineeringPack = async (filePath = null, worksheetName = null) =>
  (
    await api.post('/excel/apply-engineering-pack', {
      ...(filePath ? { file_path: filePath } : {}),
      ...(worksheetName ? { worksheet_name: worksheetName } : {}),
    })
  ).data;

// ── Microsoft Graph Excel Online & Dual-Destination Unified Sync ───────────
function getBrowserOriginParam() {
  try {
    return typeof window !== 'undefined' && window.location?.origin ? window.location.origin : '';
  } catch {
    return '';
  }
}

export const getExcelOnlineStatus = async () => {
  const origin = getBrowserOriginParam();
  return (await api.get('/excel/online/status', { params: origin ? { client_origin: origin } : {} })).data;
};
export const getExcelOnlineDiagnostics = async (probe = false) => {
  const origin = getBrowserOriginParam();
  return (
    await api.get('/excel/online/diagnostics', {
      params: {
        ...(probe ? { probe: 'true' } : {}),
        ...(origin ? { client_origin: origin } : {}),
      },
    })
  ).data;
};
export const previewExcelOnlineWorkbook = async (worksheetName = null, limit = 500) =>
  (await api.get('/excel/online/preview', {
    params: {
      ...(worksheetName ? { worksheet_name: worksheetName } : {}),
      limit,
    },
  })).data;
export const getExcelOnlineAuthUrl = async () => {
  const origin = getBrowserOriginParam();
  return (await api.get('/excel/online/auth-url', { params: origin ? { client_origin: origin } : {} })).data;
};
export const startExcelOnlineDeviceCode = async (tenantPreference = null) =>
  (
    await api.post(
      '/excel/online/device-code',
      tenantPreference ? { tenant_preference: tenantPreference } : {}
    )
  ).data;
export const pollExcelOnlineDeviceCode = async (deviceCode, tenantUsed = null, orgDeviceCode = null) =>
  (
    await api.post('/excel/online/device-code/poll', {
      device_code: deviceCode,
      ...(tenantUsed ? { tenant_used: tenantUsed } : {}),
      ...(orgDeviceCode ? { org_device_code: orgDeviceCode } : {}),
    })
  ).data;
export const exchangeExcelOnlineCallbackCode = async (payload) =>
  (await api.post('/excel/online/callback/exchange', payload)).data;
export const disconnectExcelOnline = async () => (await api.post('/excel/online/disconnect')).data;
export const listOnlineWorkbooks = async () => (await api.get('/excel/online/workbooks')).data;
export const createOnlineWorkbook = async (payload) =>
  (await api.post('/excel/online/workbooks/create', payload)).data;
export const selectOnlineWorkbook = async (payload) =>
  (await api.post('/excel/online/workbooks/select', payload)).data;
export const listOnlineWorksheets = async (itemId = null) =>
  (await api.get('/excel/online/worksheets', { params: itemId ? { item_id: itemId } : {} })).data;
export const discoverOnlineWorksheetHeaders = async (worksheetName, itemId = null) =>
  (await api.get(`/excel/online/worksheets/${encodeURIComponent(worksheetName)}/headers`, {
    params: itemId ? { item_id: itemId } : {},
  })).data;
export const createOnlineWorksheet = async (payload) =>
  (await api.post('/excel/online/worksheets/create', payload)).data;

export const getUnifiedSyncStatus = async (docId = null) =>
  (await api.get('/sync/status', { params: docId ? { document_id: docId } : {} })).data;
export const triggerUnifiedSync = async (payload) => (await api.post('/sync/trigger', payload)).data;
export const retryUnifiedSync = async (payload) => (await api.post('/sync/retry', payload)).data;

// ── Dataset Intelligence System ────────────────────────────────────────────
export const getLocalInferenceStatus = async () => (await api.get('/inference/status')).data;
export const listDatasets = async (category = 'all', approvalStatus = 'all') =>
  (await api.get('/datasets', {
    params: {
      ...(category && category !== 'all' ? { category } : {}),
      ...(approvalStatus && approvalStatus !== 'all' ? { approval_status: approvalStatus } : {}),
    },
  })).data;
export const getDatasetDetails = async (datasetId) => (await api.get(`/datasets/${datasetId}`)).data;
export const uploadReferenceDataset = async (fileObj, { category = 'professional_excel', name = '', autoApprove = false } = {}) => {
  const fd = new FormData();
  fd.append('file', fileObj);
  fd.append('category', category);
  if (name) fd.append('name', name);
  fd.append('auto_approve', autoApprove ? 'true' : 'false');
  return (await api.post('/datasets/upload', fd, {
    headers: { 'Content-Type': 'multipart/form-data' },
  })).data;
};
export const approveDataset = async (datasetId) => (await api.post(`/datasets/${datasetId}/approve`)).data;
export const rejectDataset = async (datasetId) => (await api.post(`/datasets/${datasetId}/reject`)).data;
export const reindexDataset = async (datasetId) => (await api.post(`/datasets/${datasetId}/reindex`)).data;
export const searchDatasets = async (query, category = null, topK = 6) =>
  (await api.post('/datasets/search', { query, ...(category && category !== 'all' ? { category } : {}), top_k: topK })).data;
export const deleteDataset = async (datasetId) => (await api.delete(`/datasets/${datasetId}`)).data;

// ── Excel Skills Library & Workflow Learning ───────────────────────────────
export const listExcelSkills = async (category = 'all') =>
  (await api.get('/skills', {
    params: category && category !== 'all' ? { category } : {},
  })).data;
export const getSkillsCatalog = async () => (await api.get('/skills/catalog')).data;
export const evaluateExcelSkills = async () => (await api.post('/skills/evaluate')).data;
export const learnSkillFromWorkbook = async (fileObj, { category = '', autoApprove = false } = {}) => {
  const fd = new FormData();
  fd.append('file', fileObj);
  if (category) fd.append('category', category);
  fd.append('auto_approve', autoApprove ? 'true' : 'false');
  return (await api.post('/skills/learn-workbook', fd, {
    headers: { 'Content-Type': 'multipart/form-data' },
  })).data;
};
export const approveExcelSkill = async (skillId) => (await api.post(`/skills/${skillId}/approve`)).data;
export const rejectExcelSkill = async (skillId) => (await api.post(`/skills/${skillId}/reject`)).data;
export const updateExcelSkill = async (skillId, payload) => (await api.put(`/skills/${skillId}`, payload)).data;
export const deleteExcelSkill = async (skillId) => (await api.delete(`/skills/${skillId}`)).data;

function deriveWsBase() {
  if (RAW_WS_URL) return RAW_WS_URL;
  const origin = getEffectiveApiOrigin();
  if (origin) {
    return origin.replace(/^https:\/\//i, 'wss://').replace(/^http:\/\//i, 'ws://');
  }
  const loc = window.location;
  const protocol = loc.protocol === 'https:' ? 'wss:' : 'ws:';
  return `${protocol}//${loc.host}`;
}

export const getWebSocketProcessingUrl = (docId) => {
  const wsSid = getWorkspaceSessionHeader();
  const base = `${deriveWsBase()}/api/ws/processing/${docId}`;
  return wsSid ? `${base}?ws=${encodeURIComponent(wsSid)}` : base;
};
export const getWebSocketGlobalUrl = () => `${deriveWsBase()}/api/ws/events`;

export function createReconnectingWebSocket(getUrl, handlers = {}) {
  let ws = null;
  let disposed = false;
  let reconnectTimer = null;
  let pingTimer = null;
  let backoffMs = 900;
  const pingIntervalMs = handlers.pingIntervalMs || 20000;

  const clearTimers = () => {
    if (reconnectTimer) {
      clearTimeout(reconnectTimer);
      reconnectTimer = null;
    }
    if (pingTimer) {
      clearInterval(pingTimer);
      pingTimer = null;
    }
  };

  const scheduleReconnect = (delayOverride = null) => {
    if (disposed || reconnectTimer) return;
    const jitter = Math.floor(Math.random() * 350);
    const delay = typeof delayOverride === 'number' ? delayOverride : backoffMs + jitter;
    backoffMs = Math.min(10000, Math.round(backoffMs * 1.7));
    reconnectTimer = setTimeout(() => {
      reconnectTimer = null;
      connect();
    }, delay);
  };

  const connect = () => {
    if (disposed) return;
    if (ws && (ws.readyState === WebSocket.OPEN || ws.readyState === WebSocket.CONNECTING)) {
      return;
    }
    const url = typeof getUrl === 'function' ? getUrl() : getUrl;
    if (!url) return;
    try {
      const sock = new WebSocket(url);
      ws = sock;

      sock.onopen = (ev) => {
        if (disposed || ws !== sock) return;
        backoffMs = 900;
        if (pingTimer) clearInterval(pingTimer);
        pingTimer = setInterval(() => {
          if (sock.readyState === WebSocket.OPEN) {
            try {
              sock.send('ping');
            } catch {
              // ignore transient ping failure
            }
          }
        }, pingIntervalMs);
        handlers.onOpen?.(ev, sock);
      };

      sock.onmessage = (evt) => {
        if (disposed || ws !== sock) return;
        if (evt?.data === 'pong') return;
        handlers.onMessage?.(evt, sock);
      };

      sock.onerror = (err) => {
        if (disposed || ws !== sock) return;
        handlers.onError?.(err, sock);
      };

      sock.onclose = (ev) => {
        if (ws === sock) {
          if (pingTimer) {
            clearInterval(pingTimer);
            pingTimer = null;
          }
          ws = null;
        }
        if (disposed) return;
        handlers.onClose?.(ev);
        scheduleReconnect();
      };
    } catch (err) {
      handlers.onError?.(err);
      scheduleReconnect();
    }
  };

  const handleOnlineOrVisible = () => {
    if (disposed) return;
    if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
    if (!ws || ws.readyState === WebSocket.CLOSED || ws.readyState === WebSocket.CLOSING) {
      if (reconnectTimer) {
        clearTimeout(reconnectTimer);
        reconnectTimer = null;
      }
      backoffMs = 900;
      connect();
    }
  };

  if (typeof window !== 'undefined') {
    window.addEventListener('online', handleOnlineOrVisible);
  }
  if (typeof document !== 'undefined') {
    document.addEventListener('visibilitychange', handleOnlineOrVisible);
  }

  connect();

  return () => {
    disposed = true;
    clearTimers();
    if (typeof window !== 'undefined') {
      window.removeEventListener('online', handleOnlineOrVisible);
    }
    if (typeof document !== 'undefined') {
      document.removeEventListener('visibilitychange', handleOnlineOrVisible);
    }
    if (ws) {
      try {
        ws.onopen = null;
        ws.onmessage = null;
        ws.onerror = null;
        ws.onclose = null;
        ws.close();
      } catch {
        // ignore cleanup error
      }
      ws = null;
    }
  };
}

export default api;
