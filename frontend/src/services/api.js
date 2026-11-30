import axios from 'axios';

const RAW_API_URL = (import.meta.env.VITE_API_URL || '').trim().replace(/\/+$/, '');
const RAW_WS_URL = (import.meta.env.VITE_WS_URL || '').trim().replace(/\/+$/, '');
export const API_ORIGIN = RAW_API_URL;
const API_BASE = RAW_API_URL ? `${RAW_API_URL}/api` : '/api';

const TOKEN_STORAGE_KEY = 'excelflow_access_token';
const REFRESH_STORAGE_KEY = 'excelflow_refresh_token';

export function getStoredToken() {
  try {
    return window.localStorage.getItem(TOKEN_STORAGE_KEY) || '';
  } catch {
    return '';
  }
}

export function setAuthTokens(accessToken, refreshToken) {
  try {
    if (accessToken) window.localStorage.setItem(TOKEN_STORAGE_KEY, accessToken);
    if (refreshToken) window.localStorage.setItem(REFRESH_STORAGE_KEY, refreshToken);
  } catch {}
}

export function clearAuthTokens() {
  try {
    window.localStorage.removeItem(TOKEN_STORAGE_KEY);
    window.localStorage.removeItem(REFRESH_STORAGE_KEY);
  } catch {}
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
  baseURL: API_BASE,
  timeout: 120000,
  withCredentials: true,
});

api.interceptors.request.use((config) => {
  const tok = getStoredToken();
  if (tok && !config.headers.Authorization) {
    config.headers.Authorization = `Bearer ${tok}`;
  } else if (!config.headers['X-Workspace-Session']) {
    const wsid = getWorkspaceSessionHeader();
    if (wsid) config.headers['X-Workspace-Session'] = wsid;
  }
  return config;
});

api.interceptors.response.use(
  (resp) => {
    if (
      typeof resp.data === 'string' &&
      resp.config?.responseType !== 'blob' &&
      resp.data.trim().startsWith('<')
    ) {
      return Promise.reject(
        new Error('Backend API URL is not connected. Set VITE_API_URL in Vercel Environment Variables or run locally.')
      );
    }
    return resp;
  },
  async (err) => {
    const orig = err.config;
    if (err.response?.status === 401 && orig && !orig._retried && !String(orig.url || '').includes('/auth/')) {
      orig._retried = true;
      try {
        const ref = window.localStorage.getItem(REFRESH_STORAGE_KEY) || '';
        const headers = ref ? { Authorization: `Bearer ${ref}` } : {};
        const r = await axios.post(`${API_BASE}/auth/refresh`, null, { withCredentials: true, headers });
        if (r.data?.access_token) {
          setAuthTokens(r.data.access_token, r.data.refresh_token);
          orig.headers.Authorization = `Bearer ${r.data.access_token}`;
          return api(orig);
        }
      } catch {
        clearAuthTokens();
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
  if (status === 500 || status === 502 || status === 504 || err.code === 'ERR_NETWORK') {
    return API_ORIGIN
      ? `Backend server (${API_ORIGIN}) is unreachable right now. Retry shortly.`
      : 'Backend server is not reachable on port 8000. Run start.bat or launch uvicorn and retry.';
  }
  return err.message || 'Request failed.';
}

// ── Authentication & Multi-User Isolation ──────────────────────────────────
export const registerUser = async (payload) => {
  const res = (await api.post('/auth/register', payload)).data;
  if (res.access_token) setAuthTokens(res.access_token, res.refresh_token);
  return res;
};
export const loginUser = async (payload) => {
  const res = (await api.post('/auth/login', payload)).data;
  if (res.access_token) setAuthTokens(res.access_token, res.refresh_token);
  return res;
};
export const logoutUser = async () => {
  clearAuthTokens();
  return (await api.post('/auth/logout')).data;
};
export const getCurrentUser = async () => (await api.get('/auth/me')).data;

// ── Health, Readiness & Dashboard ──────────────────────────────────────────
export const getDetailedHealth = async () => (await api.get('/health/detailed')).data;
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

export const processDocument = async (docId, options = {}) => {
  const params = {};
  if (options.operatingMode) params.operating_mode = options.operatingMode;
  if (options.workbookPath) params.workbook_path = options.workbookPath;
  if (options.worksheetName) params.worksheet_name = options.worksheetName;
  if (options.pdfPassword) params.pdf_password = options.pdfPassword;
  return (await api.post(`/process/${docId}`, null, { params })).data;
};

export const listJobs = async (limit = 30) => (await api.get('/jobs', { params: { limit } })).data;
export const getProcessingStatus = async (docId) => (await api.get(`/documents/${docId}/processing-status`)).data;
export const cancelJob = async (jobId) => (await api.post(`/jobs/${jobId}/cancel`)).data;

// ── Extracted Data, Tables, Signals, JSON & Previews ───────────────────────
export const getDocumentContent = async (docId) => (await api.get(`/documents/${docId}/content`)).data;
export const getDocumentTables = async (docId) => (await api.get(`/documents/${docId}/tables`)).data;
export const getDocumentStructuredJson = async (docId) => (await api.get(`/documents/${docId}/structured-json`)).data;
export const getDocumentDiagrams = async (docId) => (await api.get(`/documents/${docId}/diagrams`)).data;
export const getDocumentRagContext = async (docId) => (await api.get(`/documents/${docId}/rag-context`)).data;
export const queryDocumentRag = async (docId, payload) => (await api.post(`/documents/${docId}/rag-query`, payload)).data;
export const getPagePreviewUrl = (docId, pageNum = 1) => `${API_BASE}/documents/${docId}/pages/${pageNum}/preview`;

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
  filePath ? `${API_BASE}/excel/download?file_path=${encodeURIComponent(filePath)}` : `${API_BASE}/excel/download`;

// ── Bidirectional Excel Sync & Conflicts ───────────────────────────────────
export const syncFromWorkbook = async () => (await api.post('/excel/sync-from-workbook')).data;
export const listSyncConflicts = async (status = 'open') =>
  (await api.get('/excel/conflicts', { params: { status } })).data;
export const resolveSyncConflict = async (conflictId, resolution) =>
  (await api.post(`/excel/conflicts/${conflictId}/resolve`, { resolution })).data;

// ── Paired Windows Excel Agent Management ──────────────────────────────────
export const generateAgentPairingCode = async (deviceName = null) =>
  (await api.post('/agent/pair-code', deviceName ? { device_name: deviceName } : {})).data;
export const listPairedAgents = async () => (await api.get('/agent/devices')).data;
export const revokePairedAgent = async (agentId) => (await api.delete(`/agent/devices/${agentId}`)).data;
export const getAgentBundleDownloadUrl = () => `${API_BASE}/agent/download-bundle`;

// ── History & Settings ─────────────────────────────────────────────────────
export const getProcessingHistory = async (limit = 50) => (await api.get('/history', { params: { limit } })).data;
export const getUserSettings = async () => (await api.get('/settings')).data;
export const updateUserSettings = async (payload) => (await api.put('/settings', payload)).data;

function deriveWsBase() {
  if (RAW_WS_URL) return RAW_WS_URL;
  if (RAW_API_URL) {
    return RAW_API_URL.replace(/^https:\/\//i, 'wss://').replace(/^http:\/\//i, 'ws://');
  }
  const loc = window.location;
  const protocol = loc.protocol === 'https:' ? 'wss:' : 'ws:';
  return `${protocol}//${loc.host}`;
}

export const getWebSocketProcessingUrl = (docId) => `${deriveWsBase()}/api/ws/processing/${docId}`;
export const getWebSocketGlobalUrl = () => `${deriveWsBase()}/api/ws/events`;

export default api;
