import axios from 'axios';

const api = axios.create({
  baseURL: '/api',
  timeout: 60000,
});

export const getDashboardStats = async () => {
  const res = await api.get('/dashboard/stats');
  return res.data;
};

export const uploadFiles = async (files, onUploadProgress, localExcelPath = null) => {
  const formData = new FormData();
  for (let i = 0; i < files.length; i++) {
    formData.append('files', files[i]);
  }
  const params = {};
  if (localExcelPath) params.local_excel_path = localExcelPath;

  const res = await api.post('/upload', formData, {
    params,
    headers: { 'Content-Type': 'multipart/form-data' },
    onUploadProgress,
  });
  return res.data;
};

export const listDocuments = async () => {
  const res = await api.get('/documents');
  return res.data;
};

export const getDocument = async (id) => {
  const res = await api.get(`/documents/${id}`);
  return res.data;
};

export const getDocumentDomain = async (id) => {
  const res = await api.get(`/documents/${id}/domain`);
  return res.data;
};

export const deleteDocument = async (id) => {
  const res = await api.delete(`/documents/${id}`);
  return res.data;
};

export const processDocument = async (id, localExcelPath = null) => {
  const params = {};
  if (localExcelPath) params.local_excel_path = localExcelPath;
  const res = await api.post(`/process/${id}`, null, { params });
  return res.data;
};

export const getProcessingStatus = async (id) => {
  const res = await api.get(`/documents/${id}/status`);
  return res.data;
};

export const getExtractedData = async (docId, category = null, minConfidence = null) => {
  const params = {};
  if (category) params.category = category;
  if (minConfidence !== null) params.min_confidence = minConfidence;
  const res = await api.get(`/documents/${docId}/extracted-data`, { params });
  return res.data;
};

export const updateExtractedRecord = async (docId, recordId, data) => {
  const res = await api.put(`/documents/${docId}/extracted-data/${recordId}`, data);
  return res.data;
};

export const generateExcel = async (docId, options = {}) => {
  const res = await api.post(`/documents/${docId}/generate-excel`, options);
  return res.data;
};

export const getExcelDownloadUrl = (docId) => {
  return `/api/documents/${docId}/download-excel`;
};

export const getDocumentDiagrams = async (docId) => {
  const res = await api.get(`/documents/${docId}/diagrams`);
  return res.data;
};

export const getPagePreviewUrl = (docId, pageNum = 1) => {
  return `/api/documents/${docId}/pages/${pageNum}/preview`;
};

export const sendChatMessage = async (question, documentIds = null) => {
  const res = await api.post('/chat', {
    question,
    document_ids: documentIds && documentIds.length > 0 ? documentIds : null,
  });
  return res.data;
};

export const getProcessingHistory = async (limit = 50) => {
  const res = await api.get('/processing-history', { params: { limit } });
  return res.data;
};

// ── LOCAL EXCEL AUTOMATION ENDPOINTS ───────────────────────────────────────
export const inspectLocalExcel = async (filePath) => {
  const res = await api.post('/excel/inspect-local', { file_path: filePath });
  return res.data;
};

export const createLocalExcel = async (filePath, sheetName = 'Extracted_Data', headers = null) => {
  const res = await api.post('/excel/create-local', {
    file_path: filePath,
    sheet_name: sheetName,
    headers,
  });
  return res.data;
};

export const updateLocalExcel = async (docId, filePath, sheetName, columnMapping = null) => {
  const res = await api.post('/excel/update-local', {
    document_id: docId,
    file_path: filePath,
    sheet_name: sheetName,
    column_mapping: columnMapping,
  });
  return res.data;
};

export const getWebSocketProcessingUrl = (docId) => {
  const loc = window.location;
  const protocol = loc.protocol === 'https:' ? 'wss:' : 'ws:';
  // If Vite dev server proxying, use current host or backend port 8000
  const host = loc.port === '5173' ? `${loc.hostname}:8000` : loc.host;
  return `${protocol}//${host}/api/ws/processing/${docId}`;
};

export default api;
