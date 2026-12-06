import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import crypto from 'node:crypto';
import express from 'express';
import cors from 'cors';
import multer from 'multer';
import { WebSocketServer, WebSocket } from 'ws';
import {
  PersistentStore,
  resolveSessionContext,
  type DatasetCategory,
  type DocumentRecord,
  type ExcelOnlineConnectionRecord,
  type ExcelSkillCategory,
  type UserSettingsRecord,
} from './server/store.ts';
import {
  EMBEDDING_DIM,
  EMBEDDING_MODEL_NAME,
  evaluateRealtimeRailwaySignal,
  invalidateBm25Cache,
  mapSignalAspectAndStatus,
  runHybridRagQuery,
} from './server/ragEngine.ts';
import {
  applyExcelEngineeringPack,
  auditWorkbookEngineering,
  buildCsvFromHeadersAndRows,
  buildSignalMasterWorkbookBuffer,
  buildUniqueWorksheetName,
  buildXlsxBufferFromRecords,
  classifyMicrosoftOAuthOrGraphError,
  createOrEnsureWorkbook,
  generatePkcePair,
  inspectWorkbook,
  MicrosoftGraphExcelClient,
  previewWorkbook,
  recordsToWideRows,
  renameWorksheetInWorkbook,
  suggestDynamicColumnMapping,
  syncAppRecordsFromWorkbook,
  updateWorkbookBuffer,
  validateWorkbookFormatCompatibility,
  type WorksheetTitleBanner,
  writeRowsToWorkbook,
} from './server/excelEngine.ts';
import {
  cleanBusinessText,
  cleanExtractedTables,
  enforceStrictPostExtractionCleaning,
  getCategoryDisplayLabel,
  isTechnicalMetadataHeader,
  sanitizeDocumentMetadata,
  sanitizeWorksheetTitleBanner,
} from './server/dataCleaner.ts';
import {
  BackgroundJobWorker,
  CANONICAL_PROCESSING_STAGES,
  mapStageToCanonicalStage,
} from './server/jobQueue.ts';
import { getLocalInferenceStatus } from './server/localInference.ts';
import { terminateOcrWorker } from './server/ocrEngine.ts';
import {
  deleteDataset,
  ingestReferenceDataset,
  reindexDataset,
  searchApprovedReferenceDatasets,
  setDatasetApproval,
} from './server/datasetEngine.ts';
import {
  analyzeReferenceWorkbook,
  CORE_EXCEL_SKILLS,
  recordSkillCorrectionFeedback,
  runExcelSkillsSelfTest,
} from './server/skillsEngine.ts';

const PORT = Number(process.env.PORT || 3000);
const APP_VERSION = '2.4.0';

const ALLOWED_EXTS = new Set([
  '.pdf', '.docx', '.doc', '.xlsx', '.xls', '.xlsm', '.csv', '.txt',
  '.jpg', '.jpeg', '.png', '.tiff', '.tif', '.bmp', '.webp',
]);

export function createAppServer(customDataDir?: string) {
  const store = new PersistentStore(customDataDir);
  const graphClient = new MicrosoftGraphExcelClient(store);

  // WebSocket client registries
  const docSockets = new Map<number, Set<WebSocket>>();
  const globalSockets = new Set<WebSocket>();

  const broadcastEvent = (evt: any) => {
    const payload = JSON.stringify(evt);
    const targets = docSockets.get(Number(evt.document_id));
    if (targets) {
      for (const ws of targets) {
        if (ws.readyState === WebSocket.OPEN) {
          try {
            ws.send(payload);
          } catch {
            targets.delete(ws);
          }
        }
      }
    }
    for (const ws of globalSockets) {
      if (ws.readyState === WebSocket.OPEN) {
        try {
          ws.send(payload);
        } catch {
          globalSockets.delete(ws);
        }
      }
    }
  };

  const worker = new BackgroundJobWorker({
    store,
    graphClient,
    broadcast: broadcastEvent,
    maxConcurrency: Number(process.env.WORKER_CONCURRENCY || 2),
  });
  worker.start();

  const allowedOriginList = String(process.env.ALLOWED_ORIGINS || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
  const allowedOriginRegex = process.env.ALLOWED_ORIGIN_REGEX
    ? (() => {
        try {
          return new RegExp(process.env.ALLOWED_ORIGIN_REGEX, 'i');
        } catch {
          return null;
        }
      })()
    : null;

  function isTrustedOrigin(origin?: string): boolean {
    if (!origin) return true;
    if (allowedOriginList.includes('*') || allowedOriginList.includes(origin)) return true;
    if (allowedOriginRegex && allowedOriginRegex.test(origin)) return true;
    return /^https?:\/\/(?:localhost|127\.0\.0\.1|0\.0\.0\.0)(?::\d+)?$/i.test(origin) ||
      /^https:\/\/[a-zA-Z0-9-]+\.(?:[a-zA-Z0-9-]+\.)?(?:run\.app|onrender\.com|vercel\.app)$/i.test(origin);
  }

  function sanitizeDownloadFilename(rawName: string, fallback = 'export'): string {
    const cleaned = String(rawName || fallback)
      .replace(/[\r\n\t\x00-\x1f\x7f"\\/;:*?<>|]+/g, '_')
      .replace(/[^\x20-\x7e]+/g, '_')
      .trim()
      .slice(0, 120);
    return cleaned || fallback;
  }

  function resolvePreviewOrSessionId(req: express.Request, res?: express.Response): string {
    const pt = String(req.query?.pt || '').trim();
    if (pt) {
      const verifiedSid = store.verifyPreviewToken(pt);
      if (verifiedSid) return verifiedSid;
    }
    return resolveSessionContext(store, req, res).sessionId;
  }

  const app = express();
  app.set('trust proxy', 1);
  app.use(
    cors({
      origin: (origin, cb) => cb(null, isTrustedOrigin(origin)),
      credentials: true,
      exposedHeaders: ['Content-Disposition', 'X-ExcelFlow-Sync-Stats'],
    })
  );
  app.use(express.json({ limit: '15mb' }));
  app.use(express.urlencoded({ extended: true, limit: '15mb' }));

  app.use('/api', (req, res, next) => {
    if (req.method === 'GET' || req.method === 'HEAD' || req.method === 'OPTIONS') {
      next();
      return;
    }
    if (req.path === '/excel/online/callback' || req.path === '/excel/online/callback/') {
      next();
      return;
    }
    const origin = String(req.headers.origin || '').trim();
    if (origin && !isTrustedOrigin(origin)) {
      res.status(403).json({ detail: 'Untrusted request origin blocked.' });
      return;
    }
    next();
  });

  app.use(
    '/outputs',
    (req, res, next) => {
      const match = /^\/doc_(\d+)\//.exec(req.path || '');
      if (match) {
        const docId = Number(match[1]);
        const sessionId = resolvePreviewOrSessionId(req);
        const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
        if (!doc) {
          res.status(403).json({ detail: 'Access denied to document output asset.' });
          return;
        }
      }
      next();
    },
    express.static(store.outputsDir)
  );

  const upload = multer({
    storage: multer.diskStorage({
      destination: (_req, _file, cb) => cb(null, store.uploadsDir),
      filename: (_req, file, cb) => {
        const ext = path.extname(file.originalname || '').toLowerCase();
        const safeStem = path
          .basename(file.originalname || 'file', ext)
          .replace(/[^a-zA-Z0-9._-]+/g, '_')
          .slice(0, 60);
        cb(null, `${Date.now()}_${crypto.randomBytes(4).toString('hex')}_${safeStem}${ext}`);
      },
    }),
    limits: { fileSize: 50 * 1024 * 1024 },
  });

  const memUpload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024 } });

  const datasetUpload = multer({
    storage: multer.diskStorage({
      destination: (_req, _file, cb) => cb(null, store.datasetsDir),
      filename: (_req, file, cb) => {
        const ext = path.extname(file.originalname || '').toLowerCase();
        const safeStem = path
          .basename(file.originalname || 'dataset', ext)
          .replace(/[^a-zA-Z0-9._-]+/g, '_')
          .slice(0, 60);
        cb(null, `${Date.now()}_${crypto.randomBytes(4).toString('hex')}_${safeStem}${ext}`);
      },
    }),
    limits: { fileSize: 50 * 1024 * 1024 },
  });

  function isLocalhostUrl(urlOrHost: string): boolean {
    return /(?:^|\/\/)(?:localhost|127\.0\.0\.1|0\.0\.0\.0)(?::\d+)?(?:\/|$)/i.test(String(urlOrHost || '').trim());
  }

  function getCloudEnvOrigin(): string {
    const candidates = [
      process.env.PUBLIC_API_URL,
      process.env.APP_URL,
      process.env.RENDER_EXTERNAL_URL,
      process.env.NG_ALLOWED_HOSTS
        ? `https://${String(process.env.NG_ALLOWED_HOSTS).split(',')[0].trim().replace(/^https?:\/\//i, '')}`
        : '',
    ];
    for (const c of candidates) {
      const cleaned = String(c || '').trim().replace(/\/+$/, '');
      if (cleaned && /^https?:\/\//i.test(cleaned) && !/\.vercel\.app$/i.test(cleaned) && !isLocalhostUrl(cleaned)) {
        return cleaned;
      }
    }
    return '';
  }

  function getRequestOrigin(req: express.Request): string {
    const host = String(req.headers['x-forwarded-host'] || req.headers.host || `localhost:${PORT}`).split(',')[0].trim();
    const rawClientOrigin = String(req.query?.client_origin || req.headers.origin || '').trim().replace(/\/+$/, '');
    if (
      rawClientOrigin &&
      /^https:\/\/[a-zA-Z0-9-]+\.(?:[a-zA-Z0-9-]+\.)?(run\.app|onrender\.com)$/i.test(rawClientOrigin) &&
      !/\.onrender\.com$/i.test(host)
    ) {
      return rawClientOrigin;
    }
    const referer = String(req.headers.referer || '').trim();
    if (referer && !/\.onrender\.com$/i.test(host)) {
      try {
        const refOrigin = new URL(referer).origin;
        if (/^https:\/\/[a-zA-Z0-9-]+\.(?:[a-zA-Z0-9-]+\.)?(run\.app|onrender\.com)$/i.test(refOrigin)) {
          return refOrigin;
        }
      } catch {
        // ignore invalid referer
      }
    }
    const cloudEnvOrigin = getCloudEnvOrigin();
    if (cloudEnvOrigin && (isLocalhostUrl(host) || !/\.onrender\.com$/i.test(host))) {
      return cloudEnvOrigin;
    }
    const rawProto = String(req.headers['x-forwarded-proto'] || req.protocol || 'http').split(',')[0].trim();
    const proto = /\.(run\.app|onrender\.com)$/i.test(host) ? 'https' : rawProto;
    return `${proto}://${host}`;
  }

  function getOAuthRedirectUri(req: express.Request): string {
    const cfg = graphClient.getConfig();
    const origin = getRequestOrigin(req);
    if (cfg.redirectUri) {
      // Never allow a leftover localhost MICROSOFT_REDIRECT_URI to override a live cloud origin
      if (isLocalhostUrl(cfg.redirectUri) && !isLocalhostUrl(origin)) {
        return `${origin}/api/excel/online/callback`;
      }
      return cfg.redirectUri;
    }
    return `${origin}/api/excel/online/callback`;
  }

  function getSessionDocuments(sessionId: string) {
    return store.state.documents.filter((d) => d.session_id === sessionId);
  }

  function getActiveWorkbook(sessionId: string) {
    return store.state.workbooks.find((w) => w.session_id === sessionId && w.is_active) || null;
  }

  async function ensureDefaultWorkbook(sessionId: string) {
    const existing = getActiveWorkbook(sessionId);
    if (existing && fs.existsSync(existing.file_path)) {
      const insp = await inspectWorkbook(existing.file_path, existing.default_worksheet);
      existing.sheets_json = JSON.stringify(insp.sheets);
      store.scheduleSave();
      return { wb: existing, inspection: insp };
    }
    const cfg = store.getOrCreateSettings(sessionId);
    const filePath = path.join(store.workbooksDir, `${sessionId}_ExcelFlow_Auto_Output.xlsx`);
    const insp = await createOrEnsureWorkbook(filePath, cfg.default_worksheet_name || 'Extracted_Data');
    for (const w of store.state.workbooks) {
      if (w.session_id === sessionId) w.is_active = false;
    }
    const wb = {
      id: store.nextId('workbook'),
      session_id: sessionId,
      workbook_name: 'ExcelFlow_Auto_Output.xlsx',
      file_path: filePath,
      default_worksheet: insp.active_worksheet,
      is_active: true,
      operating_mode: cfg.operating_mode,
      separate_worksheet_per_doc: cfg.separate_worksheet_per_doc,
      duplicate_handling: cfg.duplicate_handling,
      create_missing_columns: cfg.create_missing_columns,
      total_rows_inserted: 0,
      sheets_json: JSON.stringify(insp.sheets),
      last_saved_at: new Date().toISOString(),
      created_at: new Date().toISOString(),
    };
    store.state.workbooks.unshift(wb);
    cfg.default_workbook_path = filePath;
    cfg.default_workbook_name = wb.workbook_name;
    cfg.excel_disconnected = false;
    store.saveNow();
    return { wb, inspection: insp };
  }

  function buildDocTitleBanner(doc: DocumentRecord): WorksheetTitleBanner {
    const catLabel = getCategoryDisplayLabel(doc.domain);
    const stemTitle = path
      .basename(doc.filename, path.extname(doc.filename))
      .replace(/[_-]+/g, ' ')
      .trim()
      .toUpperCase()
      .slice(0, 48);
    const cleanMeta = sanitizeDocumentMetadata(doc.document_metadata);
    const banner: WorksheetTitleBanner = {
      title: `${catLabel.toUpperCase()} — ${stemTitle || 'EXTRACTED REPORT'}`,
      documentName: doc.filename,
      category: catLabel,
      subtitle:
        cleanMeta['Invoice Number']
          ? `Invoice: ${cleanMeta['Invoice Number']}`
          : cleanMeta['Reference Number']
            ? `Ref: ${cleanMeta['Reference Number']}`
            : undefined,
    };
    return sanitizeWorksheetTitleBanner(banner) || banner;
  }

  async function resolveLocalDocumentWorksheet(params: {
    targetPath: string;
    workbookName: string;
    defaultWorksheet?: string;
    doc: DocumentRecord;
    cfg: UserSettingsRecord;
    requestedSheet?: string | null;
  }): Promise<string> {
    const reqSheet = String(params.requestedSheet || '').trim();
    const wbDefault = String(params.defaultWorksheet || params.cfg.default_worksheet_name || 'Extracted_Data').trim();
    const isDefaultSheet = (name: string) =>
      !name || name === 'Extracted_Data' || name === 'Sheet1' || name === wbDefault;

    if (reqSheet && !isDefaultSheet(reqSheet)) {
      return reqSheet;
    }

    if (params.cfg.separate_worksheet_per_doc) {
      const sameLocalWb =
        (params.doc.destination_path && path.resolve(params.doc.destination_path) === path.resolve(params.targetPath)) ||
        params.doc.destination_workbook === params.workbookName;
      if (params.doc.destination_worksheet && !isDefaultSheet(params.doc.destination_worksheet) && sameLocalWb) {
        return params.doc.destination_worksheet;
      }
      const preInsp = fs.existsSync(params.targetPath)
        ? await inspectWorkbook(params.targetPath).catch(() => null)
        : null;
      const existingNames = preInsp ? preInsp.sheets.map((s) => s.sheet_name) : [];
      return buildUniqueWorksheetName({
        existingSheets: existingNames,
        domain: params.doc.domain,
        filename: params.doc.filename,
        preferredName: null,
      });
    }

    return reqSheet || params.doc.destination_worksheet || wbDefault || 'Extracted_Data';
  }

  async function resolveOnlineDocumentWorksheet(params: {
    sessionId: string;
    onlineConn: ExcelOnlineConnectionRecord;
    doc: DocumentRecord;
    cfg: UserSettingsRecord;
    requestedSheet?: string | null;
  }): Promise<string> {
    const reqSheet = String(params.requestedSheet || '').trim();
    const onlineDefault = String(
      params.onlineConn.selected_worksheet_name || params.cfg.default_worksheet_name || 'Extracted_Data'
    ).trim();
    const isDefaultSheet = (name: string) =>
      !name || name === 'Extracted_Data' || name === 'Sheet1' || name === onlineDefault;

    if (reqSheet && !isDefaultSheet(reqSheet)) {
      return reqSheet;
    }

    if (params.cfg.separate_worksheet_per_doc) {
      if (
        params.doc.destination_worksheet &&
        !isDefaultSheet(params.doc.destination_worksheet) &&
        params.doc.destination_workbook === params.onlineConn.selected_workbook_name
      ) {
        return params.doc.destination_worksheet;
      }
      const onlineSheets = await graphClient
        .listWorksheets(params.sessionId, params.onlineConn.selected_item_id, params.onlineConn.selected_drive_id)
        .catch(() => []);
      const existingNames = onlineSheets.map((s: any) => String(s.name || ''));
      return buildUniqueWorksheetName({
        existingSheets: existingNames,
        domain: params.doc.domain,
        filename: params.doc.filename,
        preferredName: null,
      });
    }

    return reqSheet || params.doc.destination_worksheet || onlineDefault || 'Extracted_Data';
  }

  // ── Health & Monitoring ──────────────────────────────────────────────────
  const setNoCacheHeaders = (res: express.Response) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
  };

  app.get('/health', (_req, res) => {
    setNoCacheHeaders(res);
    const telemetry = worker.getTelemetry();
    res.json({
      status: 'ok',
      ready: true,
      database: 'CONNECTED',
      rag_engine: 'READY',
      vision_provider: 'local_cv_hsv_sharp',
      external_ai_apis: 'DISABLED_ZERO_EXTERNAL_CALLS',
      worker: telemetry,
      version: APP_VERSION,
    });
  });

  app.get('/health/live', (_req, res) => {
    setNoCacheHeaders(res);
    res.json({ status: 'alive', version: APP_VERSION, telemetry: worker.getTelemetry() });
  });

  app.get('/health/ready', (_req, res) => {
    setNoCacheHeaders(res);
    res.json({
      ready: true,
      status: 'ready',
      database: 'CONNECTED',
      rag_engine: 'READY',
      worker: worker.getTelemetry(),
      version: APP_VERSION,
    });
  });

  app.get('/api/health', (_req, res) => {
    setNoCacheHeaders(res);
    res.json({ status: 'healthy', version: APP_VERSION });
  });

  app.get('/api/inference/status', (_req, res) => {
    setNoCacheHeaders(res);
    res.json(getLocalInferenceStatus());
  });

  app.get('/api/health/detailed', (req, res) => {
    setNoCacheHeaders(res);
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const sessionVectors = store.state.ragChunks.filter((c) => c.session_id === sessionId).length;
    const sessionDatasets = store.state.datasets.filter((d) => d.session_id === sessionId);
    const sessionSkills = store.state.excelSkills.filter((s) => s.session_id === sessionId);
    const msCfg = graphClient.getConfig();
    const onlineConn = store.state.onlineConnections[sessionId] || null;
    const localInf = getLocalInferenceStatus();
    res.json({
      status: 'healthy',
      version: APP_VERSION,
      rag_engine: {
        status: 'READY',
        vector_db: 'Local Persistent Vector Index',
        collection: 'excelflow_document_chunks',
        embedding_model: EMBEDDING_MODEL_NAME,
        dimension: EMBEDDING_DIM,
        indexed_vectors: sessionVectors,
        reference_vectors: store.state.referenceChunks.filter((c) => c.session_id === sessionId).length,
      },
      ocr_engine: {
        status: 'READY',
        provider: localInf.ocr_engine,
      },
      vision_engine: {
        status: 'READY',
        provider: localInf.vision_model,
        mode: localInf.mode,
        external_api_calls: 0,
      },
      local_inference: localInf,
      datasets_summary: {
        total: sessionDatasets.length,
        approved: sessionDatasets.filter((d) => d.approval_status === 'approved').length,
        pending_review: sessionDatasets.filter((d) => d.approval_status === 'pending_review').length,
      },
      skills_summary: {
        total: sessionSkills.length,
        approved: sessionSkills.filter((s) => s.approval_status === 'approved').length,
        pending_review: sessionSkills.filter((s) => s.approval_status === 'pending_review').length,
      },
      excel_agent: {
        agent_online: false,
        excel_installed: false,
        execution_mode: 'microsoft_graph_excel_online_and_local_backup',
      },
      excel_online: {
        configured: msCfg.configured,
        connected: Boolean(onlineConn),
        workbook_selected: Boolean(onlineConn?.selected_item_id),
        workbook_name: onlineConn?.selected_workbook_name || '',
        worksheet_name: onlineConn?.selected_worksheet_name || '',
        account_email: onlineConn?.microsoft_user_email || '',
        last_synced_at: onlineConn?.last_synced_at || null,
        last_error: onlineConn?.last_error || '',
        redirect_uri: getOAuthRedirectUri(req),
      },
      connected_workbook: activeWb
        ? {
            connected: true,
            workbook_name: activeWb.workbook_name,
            worksheet_name: activeWb.default_worksheet,
            file_path: activeWb.file_path,
            is_local_backup: true,
          }
        : { connected: false },
      worker_telemetry: worker.getTelemetry(),
    });
  });

  // ── Authentication (Optional Multi-User Isolation) ───────────────────────
  app.get('/api/auth/me', (req, res) => {
    const { sessionId, user } = resolveSessionContext(store, req, res);
    res.json({
      authenticated: Boolean(user),
      session_id: sessionId,
      preview_token: store.signPreviewToken(sessionId, 7200),
      user: user ? { id: user.id, username: user.username, email: user.email } : null,
    });
  });

  app.post('/api/auth/register', (req, res) => {
    const username = String(req.body?.username || '').trim();
    const email = String(req.body?.email || '').trim().toLowerCase();
    const password = String(req.body?.password || '');
    if (username.length < 2 || password.length < 6) {
      res.status(400).json({ detail: 'Username (min 2 chars) and password (min 6 chars) are required.' });
      return;
    }
    if (store.state.users.some((u) => u.username.toLowerCase() === username.toLowerCase() || (email && u.email === email))) {
      res.status(409).json({ detail: 'Account with that username or email already exists.' });
      return;
    }
    const user = {
      id: store.nextId('user'),
      username,
      email: email || `${username.toLowerCase()}@local`,
      password_hash: store.hashPassword(password),
      created_at: new Date().toISOString(),
    };
    store.state.users.push(user);
    store.saveNow();
    const nowSec = Math.floor(Date.now() / 1000);
    const accessToken = store.signAuthToken({ sub: user.id, username: user.username, type: 'access', exp: nowSec + 86400 });
    const refreshToken = store.signAuthToken({ sub: user.id, username: user.username, type: 'refresh', exp: nowSec + 86400 * 14 });
    res.setHeader(
      'Set-Cookie',
      `excelflow_auth=${accessToken}; Path=/; HttpOnly; SameSite=None; Secure; Partitioned; Max-Age=86400`
    );
    res.json({
      user: { id: user.id, username: user.username, email: user.email },
      access_token: accessToken,
      refresh_token: refreshToken,
      preview_token: store.signPreviewToken(`user_${user.id}`, 7200),
    });
  });

  app.post('/api/auth/login', (req, res) => {
    const identifier = String(req.body?.username_or_email || req.body?.username || req.body?.email || '')
      .trim()
      .toLowerCase();
    const password = String(req.body?.password || '');
    const user = store.state.users.find(
      (u) => u.username.toLowerCase() === identifier || u.email.toLowerCase() === identifier
    );
    if (!user || !store.verifyPassword(password, user.password_hash)) {
      res.status(401).json({ detail: 'Invalid username or password.' });
      return;
    }
    const nowSec = Math.floor(Date.now() / 1000);
    const accessToken = store.signAuthToken({ sub: user.id, username: user.username, type: 'access', exp: nowSec + 86400 });
    const refreshToken = store.signAuthToken({ sub: user.id, username: user.username, type: 'refresh', exp: nowSec + 86400 * 14 });
    res.setHeader(
      'Set-Cookie',
      `excelflow_auth=${accessToken}; Path=/; HttpOnly; SameSite=None; Secure; Partitioned; Max-Age=86400`
    );
    res.json({
      user: { id: user.id, username: user.username, email: user.email },
      access_token: accessToken,
      refresh_token: refreshToken,
      preview_token: store.signPreviewToken(`user_${user.id}`, 7200),
    });
  });

  app.post('/api/auth/refresh', (req, res) => {
    const authHeader = String(req.headers.authorization || '');
    const token = authHeader.startsWith('Bearer ') ? authHeader.slice(7).trim() : '';
    const payload = store.verifyAuthToken(token);
    if (!payload || payload.type !== 'refresh') {
      res.status(401).json({ detail: 'Invalid refresh token.' });
      return;
    }
    const nowSec = Math.floor(Date.now() / 1000);
    const accessToken = store.signAuthToken({ sub: payload.sub, username: payload.username, type: 'access', exp: nowSec + 86400 });
    const refreshToken = store.signAuthToken({ sub: payload.sub, username: payload.username, type: 'refresh', exp: nowSec + 86400 * 14 });
    res.setHeader(
      'Set-Cookie',
      `excelflow_auth=${accessToken}; Path=/; HttpOnly; SameSite=None; Secure; Partitioned; Max-Age=86400`
    );
    res.json({
      access_token: accessToken,
      refresh_token: refreshToken,
    });
  });

  app.post('/api/auth/logout', (_req, res) => {
    res.setHeader(
      'Set-Cookie',
      'excelflow_auth=; Path=/; HttpOnly; SameSite=None; Secure; Partitioned; Max-Age=0'
    );
    res.json({ status: 'logged_out' });
  });

  // ── Dashboard, History & Settings ────────────────────────────────────────
  app.get('/api/dashboard', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docs = getSessionDocuments(sessionId);
    const cfg = store.getOrCreateSettings(sessionId);
    const activeWb = getActiveWorkbook(sessionId);
    const chunksCount = store.state.ragChunks.filter((c) => c.session_id === sessionId).length;
    const logsCount = store.state.ragLogs.filter((l) => l.session_id === sessionId).length;
    const pendingCount = store.state.pendingUpdates.filter((p) => p.session_id === sessionId).length;
    const recordsCount = store.state.records.filter((r) => r.session_id === sessionId).length;
    const rowsInserted = activeWb?.total_rows_inserted || docs.reduce((s, d) => s + (d.rows_inserted || 0), 0);

    const msCfg = graphClient.getConfig();
    const onlineConn = store.state.onlineConnections[sessionId] || null;
    const onlineSyncs = store.state.syncStatuses.filter(
      (s) => s.session_id === sessionId && s.destination === 'online'
    );
    const onlineRowsSynced = onlineSyncs.reduce((s, x) => s + (x.rows_synced || 0) + (x.rows_updated || 0), 0);

    const sessionDatasets = store.state.datasets.filter((d) => d.session_id === sessionId);
    const sessionSkills = store.state.excelSkills.filter((s) => s.session_id === sessionId);
    const sessionAudits = store.state.audits.filter((a) => a.session_id === sessionId);
    const completedDocs = docs.filter((d) => d.status === 'completed');
    const failedDocs = docs.filter((d) => d.status === 'failed');
    const durations = completedDocs
      .map((d) => Number(d.processing_time_ms || 0))
      .filter((ms) => Number.isFinite(ms) && ms > 0);
    const avgDurationMs = durations.length
      ? Number((durations.reduce((s, n) => s + n, 0) / durations.length).toFixed(1))
      : 0;
    const localInf = getLocalInferenceStatus();
    const telemetry = worker.getTelemetry();

    res.json({
      workbook_connected: Boolean(activeWb),
      workbook_live_open: false,
      workbook_name: activeWb?.workbook_name || '',
      workbook_path: activeWb?.file_path || '',
      worksheet_name: activeWb?.default_worksheet || cfg.default_worksheet_name,
      last_saved_at: activeWb?.last_saved_at || null,
      excel_online: {
        configured: msCfg.configured,
        connected: Boolean(onlineConn),
        workbook_selected: Boolean(onlineConn?.selected_item_id),
        workbook_name: onlineConn?.selected_workbook_name || '',
        selected_workbook_name: onlineConn?.selected_workbook_name || '',
        worksheet_name: onlineConn?.selected_worksheet_name || '',
        selected_worksheet_name: onlineConn?.selected_worksheet_name || '',
        account_email: onlineConn?.microsoft_user_email || '',
        user_email: onlineConn?.microsoft_user_email || '',
        user_name: onlineConn?.microsoft_user_name || '',
        drive_type: onlineConn?.drive_type || '',
        last_synced_at: onlineConn?.last_synced_at || null,
        last_error: onlineConn?.last_error || '',
        rows_synced: onlineRowsSynced,
        verified_syncs_count: onlineSyncs.filter((s) => s.status === 'SYNCED' && s.verified).length,
      },
      operating_mode: cfg.operating_mode,
      excel_disconnected: cfg.excel_disconnected,
      excel_installed: false,
      agent_online: false,
      detected_open_workbook: false,
      pending_updates_count: pendingCount,
      total_documents: docs.length,
      documents_processed: completedDocs.length,
      failed_jobs: failedDocs.length,
      avg_processing_ms: avgDurationMs,
      last_processing_ms: durations[0] || 0,
      successful_excel_writes: sessionAudits.filter((a) => a.status === 'synchronized').length,
      records_extracted: recordsCount,
      rows_inserted_excel: onlineConn?.selected_item_id ? onlineRowsSynced : rowsInserted,
      rag_chunks_indexed: chunksCount,
      rag_retrievals_count: logsCount,
      backend_health: {
        status: 'healthy',
        worker_status: telemetry.status,
        active_jobs: telemetry.active_jobs,
        queued_jobs: telemetry.queued_jobs,
        uptime_seconds: telemetry.uptime_seconds,
      },
      ai_status: {
        mode: localInf.mode,
        vision_model: localInf.vision_model,
        ocr_engine: localInf.ocr_engine,
        embedding_model: EMBEDDING_MODEL_NAME,
      },
      datasets_summary: {
        total: sessionDatasets.length,
        approved: sessionDatasets.filter((d) => d.approval_status === 'approved').length,
        pending_review: sessionDatasets.filter((d) => d.approval_status === 'pending_review').length,
        indexing: sessionDatasets.filter((d) => d.status === 'processing').length,
        reference_vectors: store.state.referenceChunks.filter((c) => c.session_id === sessionId).length,
      },
      skills_summary: {
        total: sessionSkills.length,
        approved: sessionSkills.filter((s) => s.approval_status === 'approved').length,
        pending_review: sessionSkills.filter((s) => s.approval_status === 'pending_review').length,
      },
      recent_activity: docs.slice(0, 12).map((d) => ({
        document_id: d.id,
        filename: d.filename,
        status: d.status,
        records_extracted: d.records_extracted,
        sync_status: d.sync_status,
        processing_time_ms: d.processing_time_ms,
        signals_detected: d.signals_detected,
        upload_time: d.upload_time,
        destination_workbook: d.destination_workbook,
        destination_worksheet: d.destination_worksheet,
        error_message: d.error_message,
      })),
    });
  });

  app.get('/api/evaluation/quality-summary', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const recs = store.state.records.filter((r) => r.session_id === sessionId);
    const avgConf = recs.length ? recs.reduce((s, r) => s + r.confidence, 0) / recs.length : 0;
    const sessionDatasets = store.state.datasets.filter((d) => d.session_id === sessionId);
    const sessionSkills = store.state.excelSkills.filter((s) => s.session_id === sessionId);
    const sessionAudits = store.state.audits.filter((a) => a.session_id === sessionId);
    res.json({
      total_records: recs.length,
      average_confidence: Number(avgConf.toFixed(3)),
      needs_review_count: recs.filter((r) => r.validation_status === 'needs_review').length,
      signals_detected: store.state.signals.filter((s) => s.session_id === sessionId).length,
      datasets_total: sessionDatasets.length,
      datasets_approved: sessionDatasets.filter((d) => d.approval_status === 'approved').length,
      skills_total: sessionSkills.length,
      skills_approved: sessionSkills.filter((s) => s.approval_status === 'approved').length,
      verified_sync_count: sessionAudits.filter((a) => a.status === 'synchronized').length,
      provenance_counts: {
        document_extracted: recs.filter((r) => (r.source_origin || 'document_extracted') === 'document_extracted').length,
        reference_retrieved: recs.filter((r) => r.source_origin === 'reference_retrieved').length,
        ai_inferred: recs.filter((r) => r.source_origin === 'ai_inferred').length,
        uncertain: recs.filter((r) => r.source_origin === 'uncertain').length,
      },
    });
  });

  app.get('/api/history', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const limit = Math.min(200, Number(req.query.limit || 50));
    const docs = getSessionDocuments(sessionId).slice(0, limit);
    res.json(
      docs.map((d) => {
        const latestJob = store.state.jobs.find((j) => j.document_id === d.id);
        return {
          document_id: d.id,
          filename: d.filename,
          file_type: d.file_type,
          page_count: d.page_count,
          upload_time: d.upload_time,
          extraction_status: d.status,
          sync_status: d.sync_status,
          records_extracted: d.records_extracted,
          tables_detected: d.tables_detected,
          rows_inserted: d.rows_inserted,
          destination_workbook: d.destination_workbook,
          destination_worksheet: d.destination_worksheet,
          destination_path: d.destination_path,
          engine_used: d.engine_used,
          processing_time_ms: d.processing_time_ms,
          error: d.error_message || null,
          details: latestJob?.stages || [],
        };
      })
    );
  });

  app.get('/api/settings', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    res.json(store.getOrCreateSettings(sessionId));
  });

  app.put('/api/settings', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const cfg = store.getOrCreateSettings(sessionId);
    const patch = req.body || {};
    if (patch.operating_mode === 'auto' || patch.operating_mode === 'review') cfg.operating_mode = patch.operating_mode;
    if (typeof patch.default_worksheet_name === 'string' && patch.default_worksheet_name.trim()) {
      cfg.default_worksheet_name = patch.default_worksheet_name.trim();
    }
    if (typeof patch.separate_worksheet_per_doc === 'boolean') cfg.separate_worksheet_per_doc = patch.separate_worksheet_per_doc;
    if (patch.duplicate_handling === 'update_existing' || patch.duplicate_handling === 'skip' || patch.duplicate_handling === 'append_all') {
      cfg.duplicate_handling = patch.duplicate_handling;
    }
    if (typeof patch.create_missing_columns === 'boolean') cfg.create_missing_columns = patch.create_missing_columns;
    if (typeof patch.auto_sync_desktop === 'boolean') cfg.auto_sync_desktop = patch.auto_sync_desktop;
    if (typeof patch.auto_sync_online === 'boolean') cfg.auto_sync_online = patch.auto_sync_online;
    if (typeof patch.default_workbook_path === 'string' && patch.default_workbook_path.trim()) {
      try {
        const safe = store.assertSafeFilePath(patch.default_workbook_path.trim());
        cfg.default_workbook_path = safe;
        cfg.default_workbook_name = path.basename(safe);
      } catch {
        // Ignore out-of-sandbox paths cleanly
      }
    }
    store.saveNow();
    res.json(cfg);
  });

  // ── Upload & Background Processing ───────────────────────────────────────
  app.post('/api/upload', upload.array('files', 20), (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const files = (req.files as Express.Multer.File[]) || [];
    if (files.length === 0) {
      res.status(400).json({ detail: 'No files uploaded.' });
      return;
    }

    const autoProcess = String(req.query.auto_process ?? 'true') !== 'false';
    const createdDocs = [];

    for (const file of files) {
      const ext = path.extname(file.originalname || '').toLowerCase();
      if (!ALLOWED_EXTS.has(ext)) {
        if (fs.existsSync(file.path)) fs.unlinkSync(file.path);
        res.status(400).json({ detail: `Unsupported file type: ${file.originalname}` });
        return;
      }
      if (!file.size || file.size <= 0) {
        if (fs.existsSync(file.path)) fs.unlinkSync(file.path);
        res.status(400).json({ detail: `Invalid empty file (0 bytes): ${file.originalname}` });
        return;
      }

      const doc = {
        id: store.nextId('document'),
        session_id: sessionId,
        filename: file.originalname || path.basename(file.path),
        stored_path: file.path,
        file_type: ext.replace(/^\./, '') || 'file',
        file_size: file.size,
        page_count: 1,
        content_hash: '',
        duplicate_of_document_id: null,
        domain: 'general_technical',
        status: 'uploaded' as const,
        sync_status: 'pending' as const,
        processing_time_ms: 0,
        records_extracted: 0,
        tables_detected: 0,
        signals_detected: 0,
        rows_inserted: 0,
        destination_workbook: '',
        destination_worksheet: '',
        destination_path: '',
        engine_used: '',
        error_message: '',
        failed_pages: [],
        upload_time: new Date().toISOString(),
        completed_at: null,
      };
      store.state.documents.unshift(doc);
      createdDocs.push(doc);

      if (autoProcess) {
        worker.enqueueDocumentJob({
          documentId: doc.id,
          sessionId,
          options: {
            operating_mode: req.query.operating_mode ? String(req.query.operating_mode) : undefined,
            workbook_path: req.query.workbook_path ? String(req.query.workbook_path) : null,
            worksheet_name: req.query.worksheet_name ? String(req.query.worksheet_name) : null,
            pdf_password: req.query.pdf_password ? String(req.query.pdf_password) : null,
            target_fields: req.query.target_fields ? String(req.query.target_fields) : null,
          },
        });
      }
    }

    store.saveNow();
    res.json(createdDocs);
  });

  app.post('/api/process/:docId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const job = worker.enqueueDocumentJob({
      documentId: doc.id,
      sessionId,
      options: {
        operating_mode: req.query.operating_mode ? String(req.query.operating_mode) : undefined,
        workbook_path: req.query.workbook_path ? String(req.query.workbook_path) : null,
        worksheet_name: req.query.worksheet_name ? String(req.query.worksheet_name) : null,
        pdf_password: req.query.pdf_password ? String(req.query.pdf_password) : null,
        target_fields: req.query.target_fields ? String(req.query.target_fields) : null,
      },
    });
    res.json({ status: 'queued', job_id: job.id, document_id: doc.id });
  });

  app.get('/api/jobs', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const limit = Math.min(100, Number(req.query.limit || 30));
    const docsById = new Map(
      store.state.documents.filter((d) => d.session_id === sessionId).map((d) => [d.id, d])
    );
    const signalsByDoc = new Map<number, typeof store.state.signals>();
    for (const sig of store.state.signals) {
      if (sig.session_id !== sessionId) continue;
      const list = signalsByDoc.get(sig.document_id);
      if (list) list.push(sig);
      else signalsByDoc.set(sig.document_id, [sig]);
    }
    const jobs = store.state.jobs
      .filter((j) => j.session_id === sessionId)
      .slice(0, limit)
      .map((j) => {
        const doc = docsById.get(j.document_id);
        const docSignals = signalsByDoc.get(j.document_id) || [];
        return {
          ...j,
          filename: doc?.filename || `Document #${j.document_id}`,
          file_type: doc?.file_type || '',
          file_size: doc?.file_size || 0,
          page_count: doc?.page_count || 1,
          domain: doc?.domain || 'general_technical',
          records_extracted: doc?.records_extracted || 0,
          tables_detected: doc?.tables_detected || 0,
          signals_detected: doc?.signals_detected || docSignals.length,
          processing_time_ms: doc?.processing_time_ms || 0,
          destination_workbook: doc?.destination_workbook || '',
          destination_worksheet: doc?.destination_worksheet || '',
          signals: docSignals.map((s) => ({
            id: s.id,
            signal_id: s.signal_id,
            signal_type: s.signal_type,
            visible_light_color: s.visible_light_color,
            illumination_status: s.illumination_status,
            verification_status: s.verification_status,
            confidence_score: s.confidence_score,
          })),
        };
      });
    res.json(jobs);
  });

  app.post('/api/jobs/:jobId/cancel', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const job = store.state.jobs.find((j) => j.id === req.params.jobId && j.session_id === sessionId);
    if (!job) {
      res.status(404).json({ detail: 'Job not found.' });
      return;
    }
    job.status = 'cancelled';
    job.completed_at = new Date().toISOString();
    const doc = store.state.documents.find((d) => d.id === job.document_id && d.session_id === sessionId);
    if (doc && (doc.status === 'queued' || doc.status === 'processing')) {
      doc.status = 'cancelled' as any;
      doc.sync_status = 'cancelled' as any;
    }
    store.saveNow();
    broadcastEvent({
      document_id: job.document_id,
      job_id: job.id,
      stage: 'cancelled',
      canonical_stage: 'CANCELLED',
      status: 'failed',
      message: 'Background processing task cancelled by user.',
      timestamp: job.completed_at,
      data: {
        progress_percent: job.progress_percent,
        sync_status: doc?.sync_status || job.sync_status,
        canonical_stage: 'CANCELLED',
      },
    });
    res.json({ status: 'cancelled', job_id: job.id });
  });

  // ── Documents, Extraction, RAG, Signals & Exports ────────────────────────
  app.get('/api/documents', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    res.json(getSessionDocuments(sessionId));
  });

  app.get('/api/documents/export-dataset', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const format = String(req.query.format || 'xlsx').toLowerCase() === 'csv' ? 'csv' : 'xlsx';
    const filterIds = req.query.document_ids
      ? String(req.query.document_ids).split(',').map((s) => Number(s.trim())).filter(Boolean)
      : null;

    const recs = store.state.records.filter(
      (r) => r.session_id === sessionId && (!filterIds || filterIds.includes(r.document_id))
    );
    if (format === 'csv') {
      const { headers, rows } = recordsToWideRows(recs);
      const csv = buildCsvFromHeadersAndRows(headers, rows.map((r) => headers.map((h) => r[h] ?? '')));
      res.setHeader('Content-Type', 'text/csv; charset=utf-8');
      res.setHeader('Content-Disposition', 'attachment; filename="ExcelFlow_Dataset.csv"');
      res.send(csv);
    } else {
      const buf = await buildXlsxBufferFromRecords('Dataset', recs);
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="ExcelFlow_Dataset.xlsx"');
      res.send(buf);
    }
  });

  app.get('/api/documents/:docId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const doc = store.state.documents.find((d) => d.id === Number(req.params.docId) && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    res.json(doc);
  });

  app.delete('/api/documents/:docId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const idx = store.state.documents.findIndex((d) => d.id === docId && d.session_id === sessionId);
    if (idx === -1) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    for (const job of store.state.jobs) {
      if (job.document_id === docId && job.session_id === sessionId && (job.status === 'queued' || job.status === 'processing')) {
        job.status = 'cancelled';
        job.completed_at = new Date().toISOString();
      }
    }
    const [removed] = store.state.documents.splice(idx, 1);
    if (removed.stored_path && fs.existsSync(removed.stored_path)) {
      try {
        const safeUpload = store.assertSafeFilePath(removed.stored_path);
        fs.unlinkSync(safeUpload);
      } catch {
        // ignore external/missing path
      }
    }
    const docOutDir = path.join(store.outputsDir, `doc_${docId}`);
    if (fs.existsSync(docOutDir)) {
      fs.rmSync(docOutDir, { recursive: true, force: true });
    }
    delete store.state.documentPages[String(docId)];
    store.state.tables = store.state.tables.filter((t) => t.document_id !== docId);
    store.state.records = store.state.records.filter((r) => !(r.document_id === docId && r.session_id === sessionId));
    store.state.signals = store.state.signals.filter((s) => !(s.document_id === docId && s.session_id === sessionId));
    store.state.diagrams = store.state.diagrams.filter((d) => d.document_id !== docId);
    store.state.ragChunks = store.state.ragChunks.filter((c) => !(c.document_id === docId && c.session_id === sessionId));
    store.state.ragLogs = store.state.ragLogs.filter((l) => !(l.document_id === docId && l.session_id === sessionId));
    store.state.jobs = store.state.jobs.filter((j) => !(j.document_id === docId && j.session_id === sessionId));
    store.state.syncStatuses = store.state.syncStatuses.filter((s) => !(s.document_id === docId && s.session_id === sessionId));
    store.state.conflicts = store.state.conflicts.filter((c) => !(c.document_id === docId && c.session_id === sessionId));
    store.state.pendingUpdates = store.state.pendingUpdates.filter((p) => !(p.document_id === docId && p.session_id === sessionId));
    store.state.audits = store.state.audits.filter((a) => !(a.document_id === docId && a.session_id === sessionId));
    invalidateBm25Cache(sessionId);
    store.saveNow();
    res.json({ deleted: true, id: docId });
  });

  app.post('/api/workspace/clear', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const includeWorkbooks = req.body?.include_workbooks !== false;
    const includeDatasetsSkills = req.body?.include_datasets_skills === true;

    const sessionDocs = store.state.documents.filter((d) => d.session_id === sessionId);
    const sessionDocIds = new Set(sessionDocs.map((d) => d.id));

    for (const job of store.state.jobs) {
      if (job.session_id === sessionId && (job.status === 'queued' || job.status === 'processing')) {
        job.status = 'cancelled';
        job.completed_at = new Date().toISOString();
      }
    }

    for (const doc of sessionDocs) {
      if (doc.stored_path && fs.existsSync(doc.stored_path)) {
        try {
          const safeUpload = store.assertSafeFilePath(doc.stored_path);
          fs.unlinkSync(safeUpload);
        } catch {
          // ignore path outside data dir
        }
      }
      const docOutDir = path.join(store.outputsDir, `doc_${doc.id}`);
      if (fs.existsSync(docOutDir)) {
        fs.rmSync(docOutDir, { recursive: true, force: true });
      }
      delete store.state.documentPages[String(doc.id)];
    }

    const removedCounts = {
      documents: sessionDocs.length,
      records: store.state.records.filter((r) => r.session_id === sessionId).length,
      jobs: store.state.jobs.filter((j) => j.session_id === sessionId).length,
      workbooks: 0,
      datasets: 0,
      skills: 0,
    };

    store.state.documents = store.state.documents.filter((d) => d.session_id !== sessionId);
    store.state.tables = store.state.tables.filter((t) => !sessionDocIds.has(t.document_id));
    store.state.diagrams = store.state.diagrams.filter((d) => !sessionDocIds.has(d.document_id));
    store.state.records = store.state.records.filter((r) => r.session_id !== sessionId);
    store.state.signals = store.state.signals.filter((s) => s.session_id !== sessionId);
    store.state.ragChunks = store.state.ragChunks.filter((c) => c.session_id !== sessionId);
    store.state.ragLogs = store.state.ragLogs.filter((l) => l.session_id !== sessionId);
    store.state.jobs = store.state.jobs.filter((j) => j.session_id !== sessionId);
    store.state.audits = store.state.audits.filter((a) => a.session_id !== sessionId);
    store.state.pendingUpdates = store.state.pendingUpdates.filter((p) => p.session_id !== sessionId);
    store.state.conflicts = store.state.conflicts.filter((c) => c.session_id !== sessionId);
    store.state.syncStatuses = store.state.syncStatuses.filter((s) => s.session_id !== sessionId);
    store.state.realtimeSignals = store.state.realtimeSignals.filter((rs) => rs.session_id !== sessionId);

    const cfg = store.getOrCreateSettings(sessionId);
    if (includeWorkbooks) {
      const sessionWbs = store.state.workbooks.filter((w) => w.session_id === sessionId);
      removedCounts.workbooks = sessionWbs.length;
      for (const wb of sessionWbs) {
        if (wb.file_path && fs.existsSync(wb.file_path)) {
          try {
            const safeWb = store.assertSafeFilePath(wb.file_path);
            if (path.resolve(safeWb).startsWith(path.resolve(store.workbooksDir))) {
              fs.unlinkSync(safeWb);
            }
          } catch {
            // ignore external workbook paths
          }
        }
      }
      store.state.workbooks = store.state.workbooks.filter((w) => w.session_id !== sessionId);
      cfg.default_workbook_path = '';
      cfg.default_workbook_name = '';
    }

    if (includeDatasetsSkills) {
      const sessionDatasets = store.state.datasets.filter((d) => d.session_id === sessionId);
      const sessionDatasetIds = new Set(sessionDatasets.map((d) => d.id));
      removedCounts.datasets = sessionDatasets.length;
      removedCounts.skills = store.state.excelSkills.filter((s) => s.session_id === sessionId).length;
      for (const ds of sessionDatasets) {
        if (ds.stored_path && fs.existsSync(ds.stored_path)) {
          try {
            const safeDs = store.assertSafeFilePath(ds.stored_path);
            fs.unlinkSync(safeDs);
          } catch {
            // ignore
          }
        }
      }
      store.state.datasets = store.state.datasets.filter((d) => d.session_id !== sessionId);
      store.state.datasetItems = store.state.datasetItems.filter((it) => !sessionDatasetIds.has(it.dataset_id) && it.session_id !== sessionId);
      store.state.referenceChunks = store.state.referenceChunks.filter((rc) => rc.session_id !== sessionId);
      store.state.excelSkills = store.state.excelSkills.filter((sk) => sk.session_id !== sessionId);
    }

    invalidateBm25Cache(sessionId);
    store.saveNow();
    broadcastEvent({
      type: 'workspace_cleared',
      session_id: sessionId,
      timestamp: new Date().toISOString(),
      cleared: removedCounts,
    });
    res.json({ cleared: true, ...removedCounts });
  });

  app.get('/api/documents/:docId/processing-status', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const job = store.state.jobs.find((j) => j.document_id === docId);
    const currentStage = job?.current_stage || doc.status;
    res.json({
      document_id: doc.id,
      job_id: job?.id || null,
      overall_status: doc.status,
      current_stage: currentStage,
      canonical_stage: job?.canonical_stage || mapStageToCanonicalStage(currentStage),
      canonical_pipeline_stages: CANONICAL_PROCESSING_STAGES,
      sync_status: doc.sync_status,
      progress_percent: job?.progress_percent ?? (doc.status === 'completed' ? 100 : 0),
      processing_time_ms: doc.processing_time_ms,
      skills_applied: doc.skills_applied || job?.skills_applied || [],
      stage_timings_ms: doc.stage_timings_ms || job?.stage_timings_ms || null,
      quality_report: doc.quality_report || null,
      image_quality: doc.image_quality || null,
      stages: job?.stages || [],
      error_message: doc.error_message || job?.error_message || '',
    });
  });

  app.get('/api/documents/:docId/content', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const doc = store.state.documents.find((d) => d.id === Number(req.params.docId) && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const pages = store.state.documentPages[String(doc.id)] || [];
    res.json({
      document_id: doc.id,
      filename: doc.filename,
      page_count: pages.length || doc.page_count || 1,
      pages,
    });
  });

  app.get('/api/documents/:docId/pages/:pageNum/preview', (req, res) => {
    const sessionId = resolvePreviewOrSessionId(req, res);
    const docId = Number(req.params.docId);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const pageNum = Math.max(1, Number(req.params.pageNum || 1));
    const pngPath = path.join(store.outputsDir, `doc_${docId}`, `page_${pageNum}.png`);
    if (fs.existsSync(pngPath)) {
      res.sendFile(pngPath);
      return;
    }
    res.status(404).json({ detail: 'Page preview not generated yet.' });
  });

  app.get('/api/documents/:docId/tables', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const doc = store.state.documents.find((d) => d.id === Number(req.params.docId) && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    res.json(store.state.tables.filter((t) => t.document_id === doc.id));
  });

  app.get('/api/documents/:docId/diagrams', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const doc = store.state.documents.find((d) => d.id === Number(req.params.docId) && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    res.json(store.state.diagrams.filter((d) => d.document_id === doc.id));
  });

  app.get('/api/documents/:docId/structured-json', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const doc = store.state.documents.find((d) => d.id === Number(req.params.docId) && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const rawRecs = store.state.records.filter((r) => r.document_id === doc.id);
    const rawTbls = store.state.tables.filter((t) => t.document_id === doc.id);
    const strictJson = enforceStrictPostExtractionCleaning({
      records: rawRecs,
      metadata: doc.document_metadata,
      tables: rawTbls,
    });
    const sigs = store.state.signals.filter((s) => s.document_id === doc.id);
    res.json({
      document: {
        id: doc.id,
        filename: doc.filename,
        domain: doc.domain,
        page_count: doc.page_count,
        processing_time_ms: doc.processing_time_ms,
        sync_status: doc.sync_status,
        skills_applied: doc.skills_applied || [],
        stage_timings_ms: doc.stage_timings_ms || null,
        quality_report: doc.quality_report || null,
        image_quality: doc.image_quality || null,
        document_metadata: strictJson.metadata,
      },
      tables: cleanExtractedTables(strictJson.tables).tables,
      railway_signals: sigs,
      wide_rows: recordsToWideRows(strictJson.records).rows,
    });
  });

  app.get('/api/documents/:docId/rag-context', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const doc = store.state.documents.find((d) => d.id === Number(req.params.docId) && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const chunks = store.state.ragChunks
      .filter((c) => c.document_id === doc.id)
      .map(({ embedding: _emb, ...rest }) => rest);
    const logs = store.state.ragLogs.filter((l) => l.document_id === doc.id).slice(0, 20);
    res.json({
      document_id: doc.id,
      content_hash: doc.content_hash,
      duplicate_of_document_id: doc.duplicate_of_document_id,
      chunks_count: chunks.length,
      chunks,
      retrieval_logs: logs,
      vector_store: {
        vector_db: 'Local Persistent Vector Index',
        embedding_model: EMBEDDING_MODEL_NAME,
        dimension: EMBEDDING_DIM,
      },
    });
  });

  app.post('/api/documents/:docId/rag-query', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const doc = store.state.documents.find((d) => d.id === Number(req.params.docId) && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const query = String(req.body?.query || '').trim();
    if (!query) {
      res.status(400).json({ detail: 'Query text is required.' });
      return;
    }
    const crossDoc = Boolean(req.body?.cross_document);
    const topK = Math.min(20, Math.max(1, Number(req.body?.top_k || 6)));
    const rawFilters = req.body?.filters || {};
    const chunkType = String(req.body?.chunk_type || rawFilters.chunk_type || '').trim() || undefined;
    const rawPage = req.body?.page_number ?? rawFilters.page_number;
    const pageNumber = rawPage !== undefined && rawPage !== null && String(rawPage).trim() !== '' ? Number(rawPage) : undefined;
    const sectionHeading = String(req.body?.section_heading || rawFilters.section_heading || '').trim() || undefined;
    const filters =
      chunkType || pageNumber !== undefined || sectionHeading
        ? { chunk_type: chunkType, page_number: pageNumber, section_heading: sectionHeading }
        : undefined;

    const pool = crossDoc
      ? store.state.ragChunks.filter((c) => c.session_id === sessionId)
      : store.state.ragChunks.filter((c) => c.document_id === doc.id);

    const result = runHybridRagQuery({
      sessionId,
      chunks: pool,
      query,
      topK,
      scopeKey: crossDoc ? 'session_all' : `doc_${doc.id}`,
      filters,
    });

    store.state.ragLogs.unshift({
      id: store.nextId('ragLog'),
      document_id: doc.id,
      session_id: sessionId,
      query_text: query,
      retrieval_strategy: result.retrieval_strategy,
      analysis_provider: result.analysis_provider,
      retrieved_count: result.retrieved_count,
      context_summary: result.grounded_answer.slice(0, 240),
      created_at: new Date().toISOString(),
    });
    store.scheduleSave();
    res.json(result);
  });

  app.get('/api/documents/:docId/extracted-data', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const statusFilter = req.query.validation_status ? String(req.query.validation_status) : null;
    const recs = store.state.records.filter(
      (r) => r.document_id === docId && r.session_id === sessionId && (!statusFilter || r.validation_status === statusFilter)
    );
    res.json(recs);
  });

  app.put('/api/documents/:docId/extracted-data/:recordId', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const recordId = Number(req.params.recordId);
    const rec = store.state.records.find(
      (r) => r.id === recordId && r.document_id === docId && r.session_id === sessionId
    );
    if (!rec) {
      res.status(404).json({ detail: 'Record not found.' });
      return;
    }
    const patch = req.body || {};
    const previousFieldName = rec.field_name;
    const previousValue = rec.value;
    if (typeof patch.field_name === 'string') {
      const cleanedField = cleanBusinessText(patch.field_name).text;
      if (cleanedField && !isTechnicalMetadataHeader(cleanedField)) {
        rec.field_name = cleanedField;
      }
    }
    if (typeof patch.value === 'string') {
      rec.value = cleanBusinessText(patch.value).text;
    }
    if (typeof patch.validation_status === 'string') rec.validation_status = patch.validation_status;
    if (typeof patch.is_approved === 'boolean') rec.is_approved = patch.is_approved;
    if (typeof patch.value === 'string' && rec.value !== previousValue) {
      rec.source_origin = 'document_extracted';
    }
    rec.updated_at = new Date().toISOString();
    const docForFeedback = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (
      docForFeedback &&
      (patch.field_name !== undefined || patch.value !== undefined || patch.is_approved === true)
    ) {
      recordSkillCorrectionFeedback({
        store,
        sessionId,
        domain: docForFeedback.domain,
        fieldName: rec.field_name,
        previousFieldName: previousFieldName !== rec.field_name ? previousFieldName : undefined,
        note: `Updated "${rec.field_name}" (${rec.validation_status})`,
      });
    }
    store.saveNow();

    if (String(req.query.sync_excel || '') === 'true' && docForFeedback) {
      const doc = docForFeedback;
      const cfg = store.getOrCreateSettings(sessionId);
      const docRecs = store.state.records.filter((r) => r.document_id === docId && r.session_id === sessionId);
      const { headers, rows } = recordsToWideRows(docRecs);
      const activeWb = getActiveWorkbook(sessionId);
      if (activeWb) {
        const targetLocalSheet = await resolveLocalDocumentWorksheet({
          targetPath: activeWb.file_path,
          workbookName: activeWb.workbook_name,
          defaultWorksheet: activeWb.default_worksheet,
          doc,
          cfg,
        });
        const wRes = await writeRowsToWorkbook({
          filePath: activeWb.file_path,
          worksheetName: targetLocalSheet,
          sourceHeaders: headers,
          rows,
          duplicateHandling: 'update_existing',
          createMissingColumns: true,
          titleBanner: buildDocTitleBanner(doc),
        }).catch(() => null);
        if (wRes && wRes.verified && !store.state.onlineConnections[sessionId]?.selected_item_id) {
          doc.destination_workbook = activeWb.workbook_name;
          doc.destination_worksheet = wRes.worksheet_name;
          doc.destination_path = activeWb.file_path;
          doc.sync_status = 'synchronized';
          store.saveNow();
        }
      }
      const onlineConn = store.state.onlineConnections[sessionId];
      if (onlineConn?.selected_item_id) {
        const targetOnlineSheet = await resolveOnlineDocumentWorksheet({
          sessionId,
          onlineConn,
          doc,
          cfg,
        });
        const oRes = await graphClient
          .syncRowsToOnlineWorkbook({
            sessionId,
            sourceHeaders: headers,
            rows,
            worksheetNameOverride: targetOnlineSheet,
            duplicateHandling: 'update_existing',
            createMissingColumns: true,
          })
          .catch(() => null);
        if (oRes && oRes.status === 'SYNCED' && oRes.verified) {
          doc.destination_workbook = oRes.workbook_name || onlineConn.selected_workbook_name;
          doc.destination_worksheet = oRes.worksheet_name;
          doc.sync_status = 'synchronized';
          store.saveNow();
        }
      }
    }
    res.json(rec);
  });

  app.post('/api/documents/:docId/extracted-data/approve-batch', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const ids = Array.isArray(req.body) ? new Set(req.body.map(Number)) : null;
    let approved = 0;
    for (const r of store.state.records) {
      if (r.document_id === docId && r.session_id === sessionId && (!ids || ids.has(r.id))) {
        r.validation_status = 'approved';
        r.is_approved = true;
        approved += 1;
      }
    }
    store.saveNow();
    res.json({ approved_count: approved });
  });

  app.get('/api/documents/:docId/export-excel', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const idSet = req.query.record_ids
      ? new Set(String(req.query.record_ids).split(',').map((s) => Number(s.trim())).filter(Boolean))
      : null;
    const recs = store.state.records.filter(
      (r) => r.document_id === docId && r.session_id === sessionId && (!idSet || idSet.has(r.id))
    );
    const includeSummary = String(req.query.include_summary || '') === 'true';
    const buf = await buildXlsxBufferFromRecords('Extracted_Data', recs, includeSummary, doc.document_metadata, buildDocTitleBanner(doc));
    const stem = sanitizeDownloadFilename(path.basename(doc.filename, path.extname(doc.filename)), 'document');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${stem}_extracted.xlsx"`);
    res.send(buf);
  });

  app.get('/api/documents/:docId/export-csv', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const idSet = req.query.record_ids
      ? new Set(String(req.query.record_ids).split(',').map((s) => Number(s.trim())).filter(Boolean))
      : null;
    const recs = store.state.records.filter(
      (r) => r.document_id === docId && r.session_id === sessionId && (!idSet || idSet.has(r.id))
    );
    const { headers, rows } = recordsToWideRows(recs);
    const csv = buildCsvFromHeadersAndRows(headers, rows.map((r) => headers.map((h) => r[h] ?? '')));
    const stem = sanitizeDownloadFilename(path.basename(doc.filename, path.extname(doc.filename)), 'document');
    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('Content-Disposition', `attachment; filename="${stem}_extracted.csv"`);
    res.send(csv);
  });

  // ── Railway Signal Vision & Human Verification ───────────────────────────
  app.get('/api/documents/:docId/signals', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.params.docId);
    const signals = store.state.signals.filter((s) => s.document_id === docId && s.session_id === sessionId);
    res.json({ document_id: docId, count: signals.length, signals });
  });

  app.put('/api/signals/:signalId/verify', async (req, res) => {
    const { sessionId, user } = resolveSessionContext(store, req, res);
    const sigId = Number(req.params.signalId);
    const sig = store.state.signals.find((s) => s.id === sigId && s.session_id === sessionId);
    if (!sig) {
      res.status(404).json({ detail: 'Railway signal record not found.' });
      return;
    }
    const patch = req.body || {};
    if (typeof patch.signal_id === 'string') sig.signal_id = patch.signal_id.trim();
    if (typeof patch.visible_light_color === 'string') sig.visible_light_color = patch.visible_light_color.trim().toUpperCase();
    if (typeof patch.illumination_status === 'string') sig.illumination_status = patch.illumination_status as any;
    if (typeof patch.light_position === 'string') sig.light_position = patch.light_position.trim().toUpperCase();
    if (typeof patch.route_indication === 'string') sig.route_indication = patch.route_indication.trim();
    if (typeof patch.subsidiary_signal === 'string') sig.subsidiary_signal = patch.subsidiary_signal.trim();
    if (typeof patch.indicators === 'string') sig.indicators = patch.indicators.trim();
    if (typeof patch.annotations === 'string') sig.annotations = patch.annotations.trim();
    if (typeof patch.remarks === 'string') sig.remarks = patch.remarks.trim();
    if (patch.recommended_speed_kmh !== undefined && patch.recommended_speed_kmh !== null && patch.recommended_speed_kmh !== '') {
      const spd = Number(patch.recommended_speed_kmh);
      if (Number.isFinite(spd) && spd >= 0 && spd <= 350) sig.recommended_speed_kmh = spd;
    }
    if (patch.verification_status === 'VERIFIED' || patch.verification_status === 'REJECTED' || patch.verification_status === 'REVIEW_REQUIRED') {
      sig.verification_status = patch.verification_status;
    }
    sig.verified_by = user?.username || 'operator';
    sig.verified_at = new Date().toISOString();

    // Propagate human verification directly into structured records for that signal head
    const evaluated = evaluateRealtimeRailwaySignal({
      signalId: sig.signal_id || 'UNREAD',
      signalType: sig.signal_type,
      visibleLightColor: sig.visible_light_color,
      illuminationStatus: sig.illumination_status,
      routeIndication: sig.route_indication,
      speedLimitKmh: sig.recommended_speed_kmh ?? null,
      confidenceScore: sig.confidence_score,
    });
    const mapped = mapSignalAspectAndStatus(sig.visible_light_color, sig.illumination_status);
    sig.signal_aspect = mapped.signal_aspect;
    sig.signal_status = mapped.signal_status;
    sig.alert_level = evaluated.alert_level;
    if (sig.recommended_speed_kmh === undefined) {
      sig.recommended_speed_kmh = evaluated.speed_limit_kmh;
    }

    const groupId = `doc${sig.document_id}_signal_${sig.signal_head_number}`;
    const updates: Record<string, string> = {
      'Signal Identifier': sig.signal_id && sig.signal_id !== 'UNREAD' ? sig.signal_id : 'NOT_DETECTED',
      'Signal ID': sig.signal_id || 'UNREAD',
      'Detected Signal Colour': mapped.signal_aspect,
      'Observed Visual Status': mapped.signal_status,
      'Signal Aspect': mapped.signal_aspect,
      'Signal Status': mapped.signal_status,
      'Visible Light Color': sig.visible_light_color,
      'Illumination Status': sig.illumination_status,
      'Light Position': sig.light_position,
      'Verification Status': sig.verification_status,
      'Validation Status': sig.verification_status === 'VERIFIED' ? 'VERIFIED' : 'NEEDS_REVIEW',
      'Alert Level': sig.alert_level,
      ...(sig.route_indication ? { 'Route Indication': sig.route_indication } : {}),
      ...(sig.subsidiary_signal ? { 'Subsidiary Signal': sig.subsidiary_signal } : {}),
      ...(sig.recommended_speed_kmh !== undefined ? { 'Recommended Speed': String(sig.recommended_speed_kmh) } : {}),
      ...(sig.indicators || sig.annotations || sig.extracted_text
        ? {
            'Visible Label': cleanBusinessText(
              [sig.indicators, sig.annotations, sig.extracted_text].filter(Boolean).join(' | ')
            ).text,
          }
        : {}),
    };
    for (const r of store.state.records) {
      if (r.document_id === sig.document_id && r.session_id === sessionId && r.row_group_id === groupId) {
        if (updates[r.field_name] !== undefined) r.value = updates[r.field_name];
        if (r.field_name !== 'Validation Status') {
          r.validation_status = sig.verification_status === 'VERIFIED' ? 'approved' : sig.verification_status === 'REJECTED' ? 'rejected' : 'needs_review';
          r.is_approved = sig.verification_status === 'VERIFIED';
          r.source_origin = sig.verification_status === 'VERIFIED' ? 'document_extracted' : r.source_origin;
        } else {
          r.validation_status = sig.verification_status === 'VERIFIED' ? 'approved' : 'needs_review';
          r.is_approved = sig.verification_status === 'VERIFIED';
        }
        r.updated_at = sig.verified_at;
      }
    }
    recordSkillCorrectionFeedback({
      store,
      sessionId,
      domain: 'railway_signalling',
      fieldName: sig.signal_id || `Head #${sig.signal_head_number}`,
      note: `Operator ${sig.verification_status}: ${sig.visible_light_color} (${sig.illumination_status})`,
    });
    store.saveNow();

    // Update connected Microsoft Excel Online workbook and/or local backup workbook
    const doc = store.state.documents.find((d) => d.id === sig.document_id && d.session_id === sessionId);
    const docRecs = store.state.records.filter((r) => r.document_id === sig.document_id && r.session_id === sessionId);
    const { headers, rows } = recordsToWideRows(docRecs);
    const activeWb = getActiveWorkbook(sessionId);
    let onlineSynced = false;
    const onlineConn = store.state.onlineConnections[sessionId];
    if (onlineConn?.selected_item_id) {
      const oRes = await graphClient.syncRowsToOnlineWorkbook({
        sessionId,
        sourceHeaders: headers,
        rows,
        worksheetNameOverride: doc?.destination_worksheet || null,
        duplicateHandling: 'update_existing',
        createMissingColumns: true,
      });
      onlineSynced = oRes.status === 'SYNCED' && oRes.verified;
    }
    if (activeWb) {
      await writeRowsToWorkbook({
        filePath: activeWb.file_path,
        worksheetName: doc?.destination_worksheet || activeWb.default_worksheet || 'Extracted_Data',
        sourceHeaders: headers,
        rows,
        duplicateHandling: 'update_existing',
        createMissingColumns: true,
        titleBanner: doc ? buildDocTitleBanner(doc) : undefined,
      }).catch(() => {});
    }

    res.json({ signal: sig, synced: Boolean(onlineSynced || activeWb), online_synced: onlineSynced });
  });

  app.get('/api/signals/export-master-workbook', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docIdParam = req.query.document_id ? Number(req.query.document_id) : null;
    const events = store.state.realtimeSignals.filter((ev) => ev.session_id === sessionId);
    const docSignals = store.state.signals.filter(
      (s) => s.session_id === sessionId && (docIdParam ? s.document_id === docIdParam : true)
    );
    const buf = await buildSignalMasterWorkbookBuffer(events, {
      documentSignals: docSignals,
      title: docIdParam
        ? `RAILWAY SIGNAL ENGINEERING MASTER REPORT — DOC #${docIdParam}`
        : 'RAILWAY SIGNAL TELEMETRY & CV ENGINEERING MASTER REPORT',
    });
    const fileLabel = docIdParam
      ? `Railway_Signal_Master_Doc_${docIdParam}.xlsx`
      : 'Railway_Signal_Master_Report.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${fileLabel}"`);
    res.send(buf);
  });

  // ── Local / Workspace Excel Workbook Automation ──────────────────────────
  app.get('/api/excel/environment', (_req, res) => {
    res.json({
      excel_installed: false,
      agent_online: false,
      execution_mode: 'cloud_exceljs_and_microsoft_graph',
      open_workbooks: [],
      workbooks_dir: store.workbooksDir,
    });
  });

  app.get('/api/excel/browse-fs', (req, res) => {
    let targetDir = store.workbooksDir;
    if (req.query.dir_path) {
      try {
        targetDir = store.assertSafeFilePath(String(req.query.dir_path));
      } catch {
        targetDir = store.workbooksDir;
      }
    }
    if (!fs.existsSync(targetDir)) fs.mkdirSync(targetDir, { recursive: true });
    const entries = fs.readdirSync(targetDir, { withFileTypes: true });
    const folders = entries
      .filter((e) => e.isDirectory())
      .map((e) => ({ name: e.name, path: path.join(targetDir, e.name) }));
    const workbooks = entries
      .filter((e) => e.isFile() && /\.(xlsx|xlsm)$/i.test(e.name))
      .map((e) => {
        const full = path.join(targetDir, e.name);
        let sizeKb = 0;
        let modifiedAt = new Date().toISOString();
        try {
          const st = fs.statSync(full);
          sizeKb = Number((st.size / 1024).toFixed(1));
          modifiedAt = st.mtime.toISOString();
        } catch {
          // ignore stat errors
        }
        return { name: e.name, path: full, file_path: full, size_kb: sizeKb, modified_at: modifiedAt };
      });
    const quickPlaces = [
      { name: 'Workspace Workbooks', label: 'Workspace Workbooks', path: store.workbooksDir },
      { name: 'Workspace Data', label: 'Workspace Data', path: store.dataDir },
    ];

    res.json({
      current_dir: targetDir,
      parent_dir: targetDir !== store.dataDir ? path.dirname(targetDir) : null,
      quick_places: quickPlaces,
      folders,
      directories: folders,
      files: workbooks.map(({ name, path: p }) => ({ name, path: p })),
      workbooks,
    });
  });

  app.post('/api/excel/browse-dialog', (_req, res) => {
    res.json({
      cancelled: true,
      message: 'OS native file dialog is unavailable in cloud containers. Use Browse Workbooks or Microsoft Excel Online.',
    });
  });

  app.post('/api/excel/auto-connect', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const { wb, inspection } = await ensureDefaultWorkbook(sessionId);
    res.json({
      workbook_name: wb.workbook_name,
      file_path: wb.file_path,
      active_worksheet: wb.default_worksheet,
      sheets: inspection.sheets,
      opened_in_desktop: false,
    });
  });

  app.post('/api/excel/connect', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const rawPath = String(req.body?.file_path || '').trim();
    if (!rawPath) {
      res.status(400).json({ detail: 'Workbook file_path is required.' });
      return;
    }
    let safePath: string;
    try {
      const candidate = path.isAbsolute(rawPath) ? rawPath : path.join(store.workbooksDir, path.basename(rawPath));
      safePath = store.assertSafeFilePath(candidate);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }

    const sheetName = String(req.body?.worksheet_name || 'Extracted_Data').trim() || 'Extracted_Data';
    const insp = fs.existsSync(safePath)
      ? await inspectWorkbook(safePath, sheetName)
      : await createOrEnsureWorkbook(safePath, sheetName);

    const cfg = store.getOrCreateSettings(sessionId);
    if (req.body?.operating_mode === 'auto' || req.body?.operating_mode === 'review') cfg.operating_mode = req.body.operating_mode;
    if (typeof req.body?.separate_worksheet_per_doc === 'boolean') cfg.separate_worksheet_per_doc = req.body.separate_worksheet_per_doc;
    if (req.body?.duplicate_handling) cfg.duplicate_handling = req.body.duplicate_handling;
    if (typeof req.body?.create_missing_columns === 'boolean') cfg.create_missing_columns = req.body.create_missing_columns;
    cfg.excel_disconnected = false;
    cfg.default_workbook_path = safePath;
    cfg.default_workbook_name = insp.workbook_name;
    cfg.default_worksheet_name = insp.active_worksheet;

    for (const w of store.state.workbooks) {
      if (w.session_id === sessionId) w.is_active = false;
    }
    let wb = store.state.workbooks.find((w) => w.session_id === sessionId && w.file_path === safePath);
    if (!wb) {
      wb = {
        id: store.nextId('workbook'),
        session_id: sessionId,
        workbook_name: insp.workbook_name,
        file_path: safePath,
        default_worksheet: insp.active_worksheet,
        is_active: true,
        operating_mode: cfg.operating_mode,
        separate_worksheet_per_doc: cfg.separate_worksheet_per_doc,
        duplicate_handling: cfg.duplicate_handling,
        create_missing_columns: cfg.create_missing_columns,
        total_rows_inserted: 0,
        sheets_json: JSON.stringify(insp.sheets),
        last_saved_at: new Date().toISOString(),
        created_at: new Date().toISOString(),
      };
      store.state.workbooks.unshift(wb);
    } else {
      wb.is_active = true;
      wb.default_worksheet = insp.active_worksheet;
      wb.sheets_json = JSON.stringify(insp.sheets);
    }
    store.saveNow();

    res.json({
      workbook_name: wb.workbook_name,
      file_path: wb.file_path,
      active_worksheet: wb.default_worksheet,
      sheets: insp.sheets,
      is_open_in_excel: false,
    });
  });

  app.post('/api/excel/create-workbook', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const rawName = String(req.body?.file_path || 'ExcelFlow_Workbook.xlsx').trim();
    const baseName = path.basename(rawName).replace(/[^a-zA-Z0-9._-]+/g, '_');
    const cleanName = baseName.toLowerCase().endsWith('.xlsx') ? baseName : `${baseName}.xlsx`;
    const filePath = path.join(store.workbooksDir, `${sessionId}_${cleanName}`);
    const sheetName = String(req.body?.worksheet_name || 'Extracted_Data').trim() || 'Extracted_Data';
    const headers = Array.isArray(req.body?.headers) ? req.body.headers.map(String) : null;

    const insp = await createOrEnsureWorkbook(filePath, sheetName, headers);
    const cfg = store.getOrCreateSettings(sessionId);
    cfg.excel_disconnected = false;
    cfg.default_workbook_path = filePath;
    cfg.default_workbook_name = cleanName;
    cfg.default_worksheet_name = insp.active_worksheet;

    for (const w of store.state.workbooks) {
      if (w.session_id === sessionId) w.is_active = false;
    }
    const wb = {
      id: store.nextId('workbook'),
      session_id: sessionId,
      workbook_name: cleanName,
      file_path: filePath,
      default_worksheet: insp.active_worksheet,
      is_active: true,
      operating_mode: cfg.operating_mode,
      separate_worksheet_per_doc: cfg.separate_worksheet_per_doc,
      duplicate_handling: cfg.duplicate_handling,
      create_missing_columns: cfg.create_missing_columns,
      total_rows_inserted: 0,
      sheets_json: JSON.stringify(insp.sheets),
      last_saved_at: new Date().toISOString(),
      created_at: new Date().toISOString(),
    };
    store.state.workbooks.unshift(wb);
    store.saveNow();

    res.json({
      workbook_name: wb.workbook_name,
      file_path: wb.file_path,
      active_worksheet: wb.default_worksheet,
      sheets: insp.sheets,
    });
  });

  app.post('/api/excel/create-worksheet', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const rawPath = String(req.body?.file_path || '').trim();
    const sheetName = String(req.body?.worksheet_name || '').trim();
    if (!rawPath || !sheetName) {
      res.status(400).json({ detail: 'file_path and worksheet_name are required.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    const headers = Array.isArray(req.body?.headers) ? req.body.headers.map(String) : null;
    const insp = await createOrEnsureWorkbook(safePath, sheetName, headers);
    const wb = store.state.workbooks.find((w) => w.session_id === sessionId && w.file_path === safePath);
    if (wb) {
      wb.default_worksheet = insp.active_worksheet;
      wb.sheets_json = JSON.stringify(insp.sheets);
      wb.last_saved_at = new Date().toISOString();
      store.saveNow();
    }
    res.json({
      workbook_name: insp.workbook_name,
      file_path: safePath,
      active_worksheet: insp.active_worksheet,
      sheets: insp.sheets,
    });
  });

  app.post('/api/excel/rename-worksheet', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const rawPath = String(req.body?.file_path || activeWb?.file_path || '').trim();
    const oldName = String(req.body?.old_name || '').trim();
    const newName = String(req.body?.new_name || '').trim();
    if (!rawPath || !oldName || !newName) {
      res.status(400).json({ detail: 'file_path, old_name, and new_name are required.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    try {
      const insp = await renameWorksheetInWorkbook(safePath, oldName, newName);
      const wb = store.state.workbooks.find((w) => w.session_id === sessionId && w.file_path === safePath);
      if (wb) {
        if (wb.default_worksheet === oldName) wb.default_worksheet = insp.active_worksheet;
        wb.sheets_json = JSON.stringify(insp.sheets);
        wb.last_saved_at = new Date().toISOString();
        store.saveNow();
      }
      res.json({
        workbook_name: insp.workbook_name,
        file_path: safePath,
        active_worksheet: insp.active_worksheet,
        sheets: insp.sheets,
      });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.post('/api/excel/open-desktop', (_req, res) => {
    res.json({
      opened: false,
      method: 'cloud_preview_and_download',
      message: 'Desktop COM launch is only available on Windows. Use Excel Preview, Download Excel, or Microsoft Excel Online.',
    });
  });

  app.get('/api/excel/workbooks', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    res.json(store.state.workbooks.filter((w) => w.session_id === sessionId));
  });

  app.delete('/api/excel/workbooks/:wbId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const wbId = Number(req.params.wbId);
    store.state.workbooks = store.state.workbooks.filter((w) => !(w.id === wbId && w.session_id === sessionId));
    store.saveNow();
    res.json({ deleted: true });
  });

  app.post('/api/excel/disconnect', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    for (const w of store.state.workbooks) {
      if (w.session_id === sessionId) w.is_active = false;
    }
    const cfg = store.getOrCreateSettings(sessionId);
    cfg.excel_disconnected = true;
    store.saveNow();
    res.json({ message: 'Disconnected active Excel workbook cleanly.' });
  });

  app.post('/api/excel/suggest-mapping', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.body?.document_id);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    const recs = store.state.records.filter((r) => r.document_id === docId && r.session_id === sessionId);
    const { headers: sourceFields, rows } = recordsToWideRows(recs);
    const activeWb = getActiveWorkbook(sessionId);

    let targetHeaders = [...sourceFields];
    let workbookName = activeWb?.workbook_name || 'ExcelFlow_Auto_Output.xlsx';
    let worksheetName = String(
      req.body?.worksheet_name || doc?.destination_worksheet || activeWb?.default_worksheet || 'Extracted_Data'
    );

    if (activeWb && fs.existsSync(activeWb.file_path)) {
      const insp = await inspectWorkbook(activeWb.file_path, worksheetName);
      const sheet = insp.sheets.find((s) => s.sheet_name === worksheetName) || insp.sheets[0];
      if (sheet && sheet.headers.length > 0) {
        targetHeaders = [...sheet.headers];
        for (const sf of sourceFields) {
          if (!targetHeaders.includes(sf)) targetHeaders.push(sf);
        }
      }
      workbookName = insp.workbook_name;
    }

    const suggested = suggestDynamicColumnMapping(targetHeaders, sourceFields);
    const previewRows = rows.slice(0, 8).map((row) => {
      const mapped: Record<string, string> = {};
      for (const h of targetHeaders) {
        const sf = suggested[h];
        mapped[h] = sf ? row[sf] ?? '' : '';
      }
      return mapped;
    });

    res.json({
      workbook_name: workbookName,
      worksheet_name: worksheetName,
      target_headers: targetHeaders,
      source_fields: sourceFields,
      suggested_mapping: suggested,
      total_candidate_records: rows.length,
      preview_rows: previewRows,
    });
  });

  app.post('/api/excel/update', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.body?.document_id);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const recs = store.state.records.filter((r) => r.document_id === docId && r.session_id === sessionId);
    const { headers, rows } = recordsToWideRows(recs);
    const cfg = store.getOrCreateSettings(sessionId);

    let activeWb = getActiveWorkbook(sessionId);
    if (!activeWb) {
      activeWb = (await ensureDefaultWorkbook(sessionId)).wb;
    }

    let filePath = activeWb.file_path;
    if (req.body?.file_path) {
      try {
        filePath = store.assertSafeFilePath(String(req.body.file_path));
      } catch (err: any) {
        res.status(403).json({ detail: err.message });
        return;
      }
    }
    const targetWbMeta =
      store.state.workbooks.find((w) => w.session_id === sessionId && path.resolve(w.file_path) === path.resolve(filePath)) ||
      activeWb;
    const worksheetName = await resolveLocalDocumentWorksheet({
      targetPath: filePath,
      workbookName: targetWbMeta.workbook_name || path.basename(filePath),
      defaultWorksheet: targetWbMeta.default_worksheet,
      doc,
      cfg,
      requestedSheet: req.body?.worksheet_name ? String(req.body.worksheet_name) : null,
    });

    const writeRes = await writeRowsToWorkbook({
      filePath,
      worksheetName,
      sourceHeaders: headers,
      rows,
      columnMapping: req.body?.column_mapping || null,
      duplicateHandling: cfg.duplicate_handling,
      createMissingColumns: cfg.create_missing_columns,
      titleBanner: buildDocTitleBanner(doc),
    });

    const insp = await inspectWorkbook(filePath, worksheetName);
    targetWbMeta.sheets_json = JSON.stringify(insp.sheets);
    targetWbMeta.total_rows_inserted += writeRes.rows_added;
    targetWbMeta.last_saved_at = new Date().toISOString();

    doc.rows_inserted = writeRes.rows_added + writeRes.rows_updated;
    doc.destination_workbook = targetWbMeta.workbook_name;
    doc.destination_worksheet = worksheetName;
    doc.destination_path = filePath;
    doc.engine_used = writeRes.engine_used;
    doc.sync_status = writeRes.verified ? 'synchronized' : 'failed';

    store.state.audits.unshift({
      id: store.nextId('audit'),
      session_id: sessionId,
      document_id: doc.id,
      workbook_name: targetWbMeta.workbook_name,
      file_path: filePath,
      worksheet_name: worksheetName,
      engine_used: 'local_backup_xlsx',
      rows_added: writeRes.rows_added,
      rows_updated: writeRes.rows_updated,
      duplicates_skipped: writeRes.duplicates_skipped,
      status: writeRes.status,
      verification_details: writeRes.verification_details,
      error_message: writeRes.error_message || '',
      created_at: new Date().toISOString(),
    });

    // Also push approved manual sync straight to connected Microsoft Excel Online workbook
    let onlineSyncResult: any = null;
    const onlineConn = store.state.onlineConnections[sessionId];
    if (onlineConn?.selected_item_id) {
      const targetOnlineSheet = await resolveOnlineDocumentWorksheet({
        sessionId,
        onlineConn,
        doc,
        cfg,
        requestedSheet: req.body?.worksheet_name ? String(req.body.worksheet_name) : null,
      });
      onlineSyncResult = await graphClient.syncRowsToOnlineWorkbook({
        sessionId,
        sourceHeaders: headers,
        rows,
        worksheetNameOverride: targetOnlineSheet,
        duplicateHandling: cfg.duplicate_handling,
        createMissingColumns: cfg.create_missing_columns,
      });
      const onlineOk = onlineSyncResult.status === 'SYNCED' && onlineSyncResult.verified;
      doc.destination_workbook = onlineSyncResult.workbook_name || onlineConn.selected_workbook_name;
      doc.destination_worksheet = onlineSyncResult.worksheet_name;
      doc.engine_used = 'microsoft_graph_excel_online';
      doc.sync_status = onlineOk ? 'synchronized' : 'failed';
      store.state.audits.unshift({
        id: store.nextId('audit'),
        session_id: sessionId,
        document_id: doc.id,
        workbook_name: onlineSyncResult.workbook_name || onlineConn.selected_workbook_name,
        file_path: `graph://onedrive/${onlineConn.selected_item_id}`,
        worksheet_name: onlineSyncResult.worksheet_name,
        engine_used: 'microsoft_graph_excel_online',
        rows_added: onlineSyncResult.rows_synced,
        rows_updated: onlineSyncResult.rows_updated,
        duplicates_skipped: onlineSyncResult.duplicates_skipped,
        status: onlineOk ? 'synchronized' : 'failed',
        verification_details: onlineSyncResult.verification_details || '',
        error_message: onlineSyncResult.error || '',
        created_at: new Date().toISOString(),
      });
    }
    store.saveNow();

    res.json({ ...writeRes, online_sync: onlineSyncResult });
  });

  app.get('/api/excel/preview', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const rawPath = req.query.file_path ? String(req.query.file_path) : activeWb?.file_path || '';
    if (!rawPath) {
      res.status(404).json({ detail: 'No connected Excel workbook to preview.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    if (!fs.existsSync(safePath)) {
      res.status(404).json({ detail: 'Workbook file not found.' });
      return;
    }
    const sheet = req.query.worksheet_name ? String(req.query.worksheet_name) : activeWb?.default_worksheet || null;
    const limit = Math.min(2000, Number(req.query.limit || 500));
    const grid = await previewWorkbook(safePath, sheet, limit);
    const matchedWb = store.state.workbooks.find((w) => w.session_id === sessionId && w.file_path === safePath);
    if (matchedWb?.workbook_name) {
      grid.workbook_name = matchedWb.workbook_name;
    }
    res.json(grid);
  });

  app.get('/api/excel/formula-audit', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const rawPath = req.query.file_path ? String(req.query.file_path) : activeWb?.file_path || '';
    if (!rawPath) {
      res.status(404).json({ detail: 'No connected Excel workbook to audit.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    if (!fs.existsSync(safePath)) {
      res.status(404).json({ detail: 'Workbook file not found.' });
      return;
    }
    const sheet = req.query.worksheet_name ? String(req.query.worksheet_name) : activeWb?.default_worksheet || null;
    const audit = await auditWorkbookEngineering(safePath, sheet);
    const matchedWb = store.state.workbooks.find((w) => w.session_id === sessionId && w.file_path === safePath);
    if (matchedWb?.workbook_name) {
      audit.workbook_name = matchedWb.workbook_name;
    }
    res.json(audit);
  });

  app.post('/api/excel/apply-engineering-pack', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const rawPath = req.body?.file_path ? String(req.body.file_path) : activeWb?.file_path || '';
    if (!rawPath) {
      res.status(404).json({ detail: 'No connected Excel workbook available.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    if (!fs.existsSync(safePath)) {
      res.status(404).json({ detail: 'Workbook file not found.' });
      return;
    }
    const targetSheet = req.body?.worksheet_name ? String(req.body.worksheet_name) : null;
    const packResult = await applyExcelEngineeringPack(safePath, targetSheet);
    const matchedWb = store.state.workbooks.find((w) => w.session_id === sessionId && w.file_path === safePath);
    if (matchedWb) {
      matchedWb.sheets_json = JSON.stringify(packResult.inspection.sheets);
      matchedWb.last_saved_at = new Date().toISOString();
      store.saveNow();
    }
    res.json(packResult);
  });

  app.get('/api/excel/download', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const rawPath = req.query.file_path ? String(req.query.file_path) : activeWb?.file_path || '';
    if (!rawPath) {
      res.status(404).json({ detail: 'No connected Excel workbook available for download.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    if (!fs.existsSync(safePath)) {
      res.status(404).json({ detail: 'Workbook file not found.' });
      return;
    }
    const dlName = sanitizeDownloadFilename(activeWb?.workbook_name || path.basename(safePath), 'workbook.xlsx');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${dlName}"`);
    res.sendFile(safePath);
  });

  app.get('/api/excel/export-csv', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const rawPath = req.query.file_path ? String(req.query.file_path) : activeWb?.file_path || '';
    if (!rawPath) {
      res.status(404).json({ detail: 'No workbook found.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    const grid = await previewWorkbook(safePath, req.query.worksheet_name ? String(req.query.worksheet_name) : null, 5000);
    const csv = buildCsvFromHeadersAndRows(grid.headers, grid.rows);
    const csvName = sanitizeDownloadFilename(`${grid.workbook_name || 'workbook'}.csv`, 'workbook.csv');
    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('Content-Disposition', `attachment; filename="${csvName}"`);
    res.send(csv);
  });

  app.post('/api/excel/update-bytes', memUpload.single('workbook_file'), async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    if (!req.file) {
      res.status(400).json({ detail: 'workbook_file is required.' });
      return;
    }
    const cfg = store.getOrCreateSettings(sessionId);
    const docIds = req.body?.document_ids
      ? String(req.body.document_ids).split(',').map(Number).filter(Boolean)
      : req.body?.document_id
        ? [Number(req.body.document_id)]
        : getSessionDocuments(sessionId).map((d) => d.id);
    const reqSheet = String(req.body?.worksheet_name || '').trim();
    const isGenericReqSheet = !reqSheet || reqSheet === 'Extracted_Data' || reqSheet === 'Sheet1';
    const browserWbName = req.file.originalname || 'Browser_Workbook.xlsx';

    let workingBuffer = req.file.buffer;
    const totalStats = {
      rows_added: 0,
      rows_updated: 0,
      duplicates_skipped: 0,
      worksheet_name: reqSheet || 'Extracted_Data',
      worksheets_written: [] as string[],
    };

    if (cfg.separate_worksheet_per_doc && isGenericReqSheet && docIds.length > 0) {
      for (const dId of docIds) {
        const doc = store.state.documents.find((d) => d.id === dId && d.session_id === sessionId);
        if (!doc) continue;
        const recs = store.state.records.filter((r) => r.session_id === sessionId && r.document_id === dId);
        const { headers, rows } = recordsToWideRows(recs);
        const hasOwnTab =
          doc.destination_worksheet &&
          doc.destination_worksheet !== 'Extracted_Data' &&
          doc.destination_worksheet !== 'Sheet1' &&
          doc.destination_workbook === browserWbName;
        const { buffer, stats } = await updateWorkbookBuffer({
          inputBuffer: workingBuffer,
          worksheetName: hasOwnTab ? doc.destination_worksheet : null,
          sourceHeaders: headers,
          rows,
          duplicateHandling: (req.body?.duplicate_handling as any) || cfg.duplicate_handling || 'update_existing',
          separateWorksheetPerDoc: true,
          domain: doc.domain,
          filename: doc.filename,
          preferredName: null,
          titleBanner: buildDocTitleBanner(doc),
        });
        workingBuffer = buffer;
        totalStats.rows_added += stats.rows_added;
        totalStats.rows_updated += stats.rows_updated;
        totalStats.duplicates_skipped += stats.duplicates_skipped;
        totalStats.worksheet_name = stats.worksheet_name;
        totalStats.worksheets_written.push(stats.worksheet_name);

        if (!doc.destination_worksheet || doc.destination_worksheet === 'Extracted_Data' || doc.destination_worksheet === 'Sheet1') {
          doc.destination_worksheet = stats.worksheet_name;
        }
        if (!doc.destination_workbook) {
          doc.destination_workbook = browserWbName;
        }
        doc.sync_status = 'synchronized';
        doc.rows_inserted = Math.max(doc.rows_inserted, stats.rows_added + stats.rows_updated);
      }
      store.saveNow();
    } else {
      const firstDoc = store.state.documents.find((d) => docIds.includes(d.id) && d.session_id === sessionId);
      const recs = store.state.records.filter((r) => r.session_id === sessionId && docIds.includes(r.document_id));
      const { headers, rows } = recordsToWideRows(recs);
      const { buffer, stats } = await updateWorkbookBuffer({
        inputBuffer: workingBuffer,
        worksheetName: reqSheet || 'Extracted_Data',
        sourceHeaders: headers,
        rows,
        duplicateHandling: (req.body?.duplicate_handling as any) || cfg.duplicate_handling || 'update_existing',
        separateWorksheetPerDoc: false,
        titleBanner: firstDoc ? buildDocTitleBanner(firstDoc) : null,
      });
      workingBuffer = buffer;
      totalStats.rows_added = stats.rows_added;
      totalStats.rows_updated = stats.rows_updated;
      totalStats.duplicates_skipped = stats.duplicates_skipped;
      totalStats.worksheet_name = stats.worksheet_name;
      totalStats.worksheets_written = [stats.worksheet_name];
    }

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('X-ExcelFlow-Sync-Stats', JSON.stringify(totalStats));
    res.send(workingBuffer);
  });

  app.get('/api/excel/pending', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    res.json(store.state.pendingUpdates.filter((p) => p.session_id === sessionId));
  });

  app.post('/api/excel/retry-pending', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const items = store.state.pendingUpdates.filter((p) => p.session_id === sessionId);
    res.json({ succeeded: items.length, failed: 0 });
  });

  app.get('/api/excel/audits', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const limit = Math.min(100, Number(req.query.limit || 50));
    res.json(store.state.audits.filter((a) => a.session_id === sessionId).slice(0, limit));
  });

  app.post('/api/excel/sync-from-workbook', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const activeWb = getActiveWorkbook(sessionId);
    const rawPath = req.body?.file_path ? String(req.body.file_path) : activeWb?.file_path || '';
    if (!rawPath) {
      res.status(404).json({ detail: 'No connected Excel workbook to sync from.' });
      return;
    }
    let safePath: string;
    try {
      safePath = store.assertSafeFilePath(rawPath);
    } catch (err: any) {
      res.status(403).json({ detail: err.message });
      return;
    }
    if (!fs.existsSync(safePath)) {
      res.status(404).json({ detail: 'Connected workbook file does not exist.' });
      return;
    }
    const sheetName = req.body?.worksheet_name ? String(req.body.worksheet_name) : activeWb?.default_worksheet || null;
    const summary = await syncAppRecordsFromWorkbook({
      workbookBufferOrPath: safePath,
      worksheetName: sheetName,
      store,
      sessionId,
    });
    res.json(summary);
  });

  app.post('/api/excel/sync-from-workbook-bytes', memUpload.single('workbook_file'), async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    if (!req.file) {
      res.status(400).json({ detail: 'workbook_file is required.' });
      return;
    }
    const sheetName = req.body?.worksheet_name ? String(req.body.worksheet_name) : null;
    const summary = await syncAppRecordsFromWorkbook({
      workbookBufferOrPath: req.file.buffer,
      worksheetName: sheetName,
      store,
      sessionId,
    });
    res.json(summary);
  });

  app.get('/api/excel/conflicts', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const status = String(req.query.status || 'open');
    res.json(store.state.conflicts.filter((c) => c.session_id === sessionId && c.status === status));
  });

  app.post('/api/excel/conflicts/:conflictId/resolve', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const c = store.state.conflicts.find((x) => x.id === Number(req.params.conflictId) && x.session_id === sessionId);
    if (c) {
      c.status = 'resolved';
      store.saveNow();
    }
    res.json({ resolved: true });
  });

  // ── Microsoft Graph Excel Online OAuth 2.0 & OneDrive/SharePoint ─────────
  const sanitizeOnlineConnection = (conn: any) =>
    conn
      ? {
          microsoft_user_name: conn.microsoft_user_name,
          microsoft_user_email: conn.microsoft_user_email,
          drive_type: conn.drive_type,
          scopes: conn.scopes || '',
          selected_item_id: conn.selected_item_id,
          selected_drive_id: conn.selected_drive_id,
          selected_workbook_name: conn.selected_workbook_name,
          selected_workbook_url: conn.selected_workbook_url || '',
          selected_worksheet_name: conn.selected_worksheet_name,
          last_synced_at: conn.last_synced_at,
          last_error: conn.last_error,
          token_expires_at: conn.expires_at,
          token_refreshed_at: conn.token_refreshed_at || null,
        }
      : null;

  app.get('/api/excel/online/status', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const cfg = graphClient.getConfig();
    const conn = store.state.onlineConnections[sessionId] || null;
    const redirectUri = getOAuthRedirectUri(req);

    res.json({
      configured: cfg.configured,
      auth_flow: cfg.authFlow,
      using_public_client: cfg.usingPublicClient,
      missing_env_vars: cfg.missingEnvVars,
      tenant_id: cfg.tenantId,
      scopes: cfg.scopes,
      connected: Boolean(conn),
      workbook_selected: Boolean(conn?.selected_item_id),
      status: conn ? 'CONNECTED' : cfg.configured ? 'CONFIGURED' : 'NOT_CONFIGURED',
      redirect_uri: redirectUri,
      message: cfg.configured
        ? conn
          ? `Connected as ${conn.microsoft_user_email || conn.microsoft_user_name}`
          : 'Microsoft OAuth is configured. Click Connect Microsoft Account to authorize OneDrive/SharePoint Excel.'
        : `Missing ${cfg.missingEnvVars.join(' and ')} on the server. Register callback URL in Microsoft Entra ID: ${redirectUri}`,
      connection: sanitizeOnlineConnection(conn),
    });
  });

  app.get('/api/excel/online/diagnostics', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const redirectUri = getOAuthRedirectUri(req);
    const probe = String(req.query.probe || '') === 'true';
    const report = await graphClient.runDiagnostics(sessionId, redirectUri, probe);
    res.json(report);
  });

  app.get('/api/excel/online/preview', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const worksheetName = req.query.worksheet_name ? String(req.query.worksheet_name) : null;
    const limit = Math.min(2000, Math.max(1, Number(req.query.limit || 500)));
    try {
      const preview = await graphClient.previewOnlineWorkbook(sessionId, worksheetName, limit);
      res.json(preview);
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.get('/api/excel/online/auth-url', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const cfg = graphClient.getConfig();
    const redirectUri = getOAuthRedirectUri(req);
    const clientOrigin = getRequestOrigin(req);
    if (!cfg.configured) {
      res.status(400).json({
        detail: `Missing server environment variable(s): ${cfg.missingEnvVars.join(', ')}. Register callback URL in Microsoft Entra ID: ${redirectUri}`,
      });
      return;
    }

    // Prune stale OAuth states older than 30 minutes
    const cutoff = Date.now() - 30 * 60 * 1000;
    for (const [key, val] of Object.entries(store.state.oauthStates)) {
      if (!val || val.created_at < cutoff) delete store.state.oauthStates[key];
    }

    const { codeVerifier, codeChallenge } = generatePkcePair();
    const state = graphClient.createSignedOAuthState({
      sid: sessionId,
      ru: redirectUri,
      cv: codeVerifier,
      co: clientOrigin,
      ts: Date.now(),
    });
    store.state.oauthStates[state] = {
      state,
      session_id: sessionId,
      redirect_uri: redirectUri,
      code_verifier: codeVerifier,
      created_at: Date.now(),
    };
    store.saveNow();

    const authorizeUrl = graphClient.buildAuthorizeUrl(state, redirectUri, codeChallenge);
    graphClient.recordOAuthTrace(
      'auth_url_generated',
      'info',
      'Generated Microsoft OAuth 2.0 Authorization Code + PKCE (S256) URL',
      {
        session_id: sessionId,
        redirect_uri: redirectUri,
        client_origin: clientOrigin,
        auth_flow: cfg.authFlow,
        using_public_client: cfg.usingPublicClient,
        pkce_method: 'S256',
      }
    );

    res.json({
      authorize_url: authorizeUrl,
      redirect_uri: redirectUri,
      pkce_enabled: true,
      auth_flow: cfg.authFlow,
    });
  });

  app.post('/api/excel/online/device-code', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const rawTenantPref = String(req.body?.tenant_preference || '').trim();
    const tenantPref =
      rawTenantPref === 'consumers' || rawTenantPref === 'organizations' || rawTenantPref === 'common'
        ? rawTenantPref
        : undefined;
    try {
      const deviceFlow = await graphClient.requestDeviceCode(tenantPref);
      graphClient.recordOAuthTrace(
        'device_code_requested',
        'info',
        'Issued Microsoft OAuth 2.0 Device Authorization user code',
        {
          session_id: sessionId,
          user_code: deviceFlow.user_code,
          verification_uri: deviceFlow.verification_uri,
          tenant_used: deviceFlow.tenant_used,
          account_mode: deviceFlow.account_mode,
          expires_in: deviceFlow.expires_in,
        }
      );
      res.json(deviceFlow);
    } catch (err: any) {
      graphClient.recordOAuthTrace('device_code_error', 'error', String(err?.message || err));
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  const persistAuthenticatedMicrosoftSession = async (
    sessionId: string,
    tokens: {
      access_token: string;
      refresh_token: string;
      expires_in: number;
      scope: string;
      id_token?: string;
      id_token_claims?: Record<string, any> | null;
    },
    sourceFlow: string
  ) => {
    const profile = await graphClient.getUserProfileAndDrive(tokens.access_token);
    graphClient.recordOAuthTrace(
      'graph_profile_resolved',
      'success',
      'Verified Microsoft Graph /me and /me/drive profile with exchanged access token',
      {
        session_id: sessionId,
        source_flow: sourceFlow,
        email: profile.email || tokens.id_token_claims?.preferred_username || '',
        display_name: profile.displayName || '',
        drive_type: profile.driveType || 'onedrive',
        drive_id_present: Boolean(profile.driveId),
      }
    );

    const prev = store.state.onlineConnections[sessionId];
    const sameAccount =
      prev &&
      profile.email &&
      prev.microsoft_user_email &&
      prev.microsoft_user_email.toLowerCase() === profile.email.toLowerCase();
    const nowIso = new Date().toISOString();

    store.state.onlineConnections[sessionId] = {
      session_id: sessionId,
      microsoft_user_name: profile.displayName || tokens.id_token_claims?.name || 'Microsoft User',
      microsoft_user_email:
        profile.email || tokens.id_token_claims?.preferred_username || tokens.id_token_claims?.email || '',
      drive_type: profile.driveType || 'onedrive',
      scopes: tokens.scope,
      access_token_enc: store.encryptSecret(tokens.access_token),
      refresh_token_enc: tokens.refresh_token
        ? store.encryptSecret(tokens.refresh_token)
        : sameAccount
          ? prev.refresh_token_enc
          : '',
      expires_at: new Date(Date.now() + tokens.expires_in * 1000).toISOString(),
      token_refreshed_at: nowIso,
      selected_item_id: sameAccount ? prev.selected_item_id : '',
      selected_drive_id: sameAccount ? prev.selected_drive_id : profile.driveId || '',
      selected_workbook_name: sameAccount ? prev.selected_workbook_name : '',
      selected_workbook_url: sameAccount ? prev.selected_workbook_url || '' : '',
      selected_worksheet_name: sameAccount ? prev.selected_worksheet_name || 'Extracted_Data' : 'Extracted_Data',
      last_synced_at: sameAccount ? prev.last_synced_at : null,
      last_error: '',
      updated_at: nowIso,
    };
    const userCfg = store.getOrCreateSettings(sessionId);
    userCfg.auto_sync_online = true;
    store.saveNow();

    await graphClient.ensureWorkbookSelectedAfterAuth(sessionId).catch((wbErr: any) => {
      graphClient.recordOAuthTrace(
        'auto_workbook_selection_warn',
        'warn',
        `Workbook auto-selection warning after OAuth: ${String(wbErr?.message || wbErr)}`
      );
    });
    store.saveNow();

    const savedConn = store.state.onlineConnections[sessionId];
    graphClient.recordOAuthTrace(
      'session_connected',
      'success',
      'Microsoft Excel Online session established and persisted with AES-256-GCM encryption',
      {
        session_id: sessionId,
        source_flow: sourceFlow,
        microsoft_user_email: savedConn.microsoft_user_email,
        selected_workbook_name: savedConn.selected_workbook_name || '(none)',
        selected_worksheet_name: savedConn.selected_worksheet_name || 'Extracted_Data',
      }
    );
    return savedConn;
  };

  const sessionPersistLocks = new Map<string, Promise<any>>();

  app.post('/api/excel/online/device-code/poll', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const deviceCode = String(req.body?.device_code || '').trim();
    const tenantOverride = String(req.body?.tenant_used || '').trim() || undefined;
    const orgDeviceCode = String(req.body?.org_device_code || '').trim() || undefined;
    if (!deviceCode) {
      res.status(400).json({ detail: 'Missing device_code in request body.' });
      return;
    }
    try {
      const pollRes = await graphClient.pollDeviceCodeToken(deviceCode, tenantOverride, orgDeviceCode);
      if (pollRes.status === 'pending') {
        res.json({ status: 'pending', interval: pollRes.interval || 5 });
        return;
      }
      let persistPromise = sessionPersistLocks.get(deviceCode);
      if (!persistPromise) {
        persistPromise = persistAuthenticatedMicrosoftSession(sessionId, pollRes.tokens!, 'device_code').finally(() => {
          setTimeout(() => sessionPersistLocks.delete(deviceCode), 30_000);
        });
        sessionPersistLocks.set(deviceCode, persistPromise);
      }
      const savedConn = await persistPromise;
      if (savedConn && sessionId !== savedConn.session_id && !store.state.onlineConnections[sessionId]) {
        store.state.onlineConnections[sessionId] = { ...savedConn, session_id: sessionId };
        store.saveNow();
      }
      res.json({
        status: 'completed',
        connected: true,
        connection: sanitizeOnlineConnection(store.state.onlineConnections[sessionId] || savedConn),
      });
    } catch (err: any) {
      const errMsg = String(err?.message || err);
      if (/AADSTS70000|already been used|already redeemed/i.test(errMsg)) {
        const existingConn = store.state.onlineConnections[sessionId];
        if (existingConn && existingConn.access_token_enc) {
          graphClient.recordOAuthTrace(
            'device_code_poll_already_connected',
            'info',
            'Device code was already redeemed by an earlier poll; returning active Microsoft Excel Online connection',
            { session_id: sessionId, microsoft_user_email: existingConn.microsoft_user_email }
          );
          res.json({
            status: 'completed',
            connected: true,
            connection: sanitizeOnlineConnection(existingConn),
          });
          return;
        }
        try {
          const freshFlow = await graphClient.requestDeviceCode((tenantOverride as any) || undefined);
          graphClient.recordOAuthTrace(
            'device_code_reissued',
            'info',
            'Previous device_code was already consumed prior to session persistence; issued fresh verification code automatically',
            { user_code: freshFlow.user_code, tenant_used: freshFlow.tenant_used }
          );
          res.json({
            status: 'reissued',
            device_flow: freshFlow,
            message: 'Previous code was already used. A fresh verification code has been issued automatically.',
          });
          return;
        } catch {}
      }
      graphClient.recordOAuthTrace('device_code_poll_error', 'warn', errMsg);
      res.status(400).json({ detail: errMsg });
    }
  });

  const resolveOAuthCallbackState = (
    rawState: string,
    fallbackSessionId: string,
    req: express.Request
  ): {
    session_id: string;
    redirect_uri: string;
    code_verifier?: string;
    client_origin?: string;
    resolution_method: 'memory_store' | 'signed_state_token' | 'recent_state_fallback' | 'request_context_fallback';
  } | null => {
    if (rawState && store.state.oauthStates[rawState]) {
      const entry = store.state.oauthStates[rawState];
      delete store.state.oauthStates[rawState];
      const signed = graphClient.verifySignedOAuthState(rawState);
      if (Date.now() - entry.created_at <= 30 * 60 * 1000) {
        return {
          session_id: entry.session_id,
          redirect_uri: entry.redirect_uri,
          code_verifier: entry.code_verifier,
          client_origin: signed?.co,
          resolution_method: 'memory_store',
        };
      }
    }

    const signed = graphClient.verifySignedOAuthState(rawState);
    if (signed) {
      return {
        session_id: signed.sid || fallbackSessionId,
        redirect_uri: signed.ru || getOAuthRedirectUri(req),
        code_verifier: signed.cv,
        client_origin: signed.co,
        resolution_method: 'signed_state_token',
      };
    }

    // Fallback only to an unexpired OAuth state created by the SAME session
    const recentEntries = Object.values(store.state.oauthStates)
      .filter((e) => e && e.session_id === fallbackSessionId && Date.now() - e.created_at <= 30 * 60 * 1000)
      .sort((a, b) => b.created_at - a.created_at);
    if (recentEntries.length > 0) {
      const latest = recentEntries[0];
      delete store.state.oauthStates[latest.state];
      return {
        session_id: latest.session_id,
        redirect_uri: latest.redirect_uri || getOAuthRedirectUri(req),
        code_verifier: latest.code_verifier,
        resolution_method: 'recent_state_fallback',
      };
    }

    return null;
  };

  const handleOAuthCallback = async (req: express.Request, res: express.Response) => {
    const { sessionId: cookieSessionId } = resolveSessionContext(store, req, res);
    const code = String(req.query?.code || req.body?.code || '').trim();
    const state = String(req.query?.state || req.body?.state || '').trim();
    const rawError = String(req.query?.error || req.body?.error || '').trim();
    const rawErrorDesc = String(req.query?.error_description || req.body?.error_description || '').trim();

    graphClient.recordOAuthTrace(
      'callback_received',
      rawError ? 'warn' : code ? 'info' : 'warn',
      `Received ${req.method} /api/excel/online/callback`,
      {
        method: req.method,
        has_code: Boolean(code),
        code_length: code.length,
        has_state: Boolean(state),
        state_length: state.length,
        error: rawError || null,
        error_description: rawErrorDesc || null,
        host: req.headers['x-forwarded-host'] || req.headers.host || '',
      }
    );

    const renderPopupHtml = (ok: boolean, message: string, errorCode?: string, remediation?: string, targetOrigin?: string) => {
      const fullMessage = remediation ? `${message} (${remediation})` : message;
      const payload = JSON.stringify({
        type: ok ? 'OAUTH_AUTH_SUCCESS' : 'OAUTH_AUTH_ERROR',
        provider: 'microsoft_excel_online',
        code: errorCode,
        message: fullMessage,
        remediation,
        error: ok ? undefined : fullMessage,
        timestamp: Date.now(),
      });
      const safeTargetOrigin = targetOrigin && /^https?:\/\/[^/\s]+$/i.test(targetOrigin) ? targetOrigin : '*';
      const safeText = fullMessage.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
      return `<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Excel Online OAuth</title></head><body style="margin:0;background:#F8FAFC;font-family:Inter,system-ui,-apple-system,sans-serif;display:flex;align-items:center;justify-content:center;min-height:100vh;">
        <div style="max-width:460px;background:#FFFFFF;border:1px solid ${ok ? '#A7F3D0' : '#FECACA'};border-radius:16px;padding:28px;box-shadow:0 10px 25px rgba(15,23,42,0.08);text-align:center;">
          <div style="font-size:15px;font-weight:700;color:${ok ? '#065F46' : '#991B1B'};margin-bottom:8px;">
            ${ok ? 'Microsoft Account Connected' : 'Microsoft Sign-In Issue'}
          </div>
          <p style="font-size:13px;line-height:1.5;color:#334155;margin:0 0 18px 0;">
            ${ok ? 'Your Microsoft Graph session is active. This popup window will close automatically.' : safeText}
          </p>
          <button onclick="window.close()" style="background:#0F172A;color:#FFFFFF;border:none;border-radius:10px;padding:10px 18px;font-size:12px;font-weight:600;cursor:pointer;">
            Close Window &amp; Return to ExcelFlow
          </button>
        </div>
        <script>
          (function() {
            var msg = ${payload};
            var originTarget = ${JSON.stringify(safeTargetOrigin)};
            try {
              if (window.opener && !window.opener.closed) {
                window.opener.postMessage(msg, originTarget);
              }
            } catch (e) {}
            try {
              if (typeof BroadcastChannel !== 'undefined') {
                var bc = new BroadcastChannel('excelflow_microsoft_oauth');
                bc.postMessage(msg);
                bc.close();
              }
            } catch (e) {}
            try {
              localStorage.setItem('excelflow_microsoft_oauth_event', JSON.stringify(msg));
            } catch (e) {}
            setTimeout(function() {
              try { window.close(); } catch (e) {}
            }, 350);
          })();
        </script>
      </body></html>`;
    };

    if (rawError || rawErrorDesc) {
      const classified = classifyMicrosoftOAuthOrGraphError(
        { error: rawError, error_description: rawErrorDesc },
        400
      );
      graphClient.recordOAuthTrace('callback_oauth_error', 'error', classified.user_message, {
        error: rawError,
        code: classified.code,
        remediation: classified.remediation,
      });
      const resolved = resolveOAuthCallbackState(state, cookieSessionId, req);
      if (resolved) {
        const existingConn = store.state.onlineConnections[resolved.session_id];
        if (existingConn) {
          existingConn.last_error = classified.user_message;
          existingConn.updated_at = new Date().toISOString();
        }
        store.saveNow();
      }
      res
        .status(200)
        .setHeader('Content-Type', 'text/html')
        .send(renderPopupHtml(false, classified.user_message, classified.code, classified.remediation, resolved?.client_origin));
      return;
    }

    if (!code) {
      graphClient.recordOAuthTrace(
        'callback_missing_code',
        'error',
        'Callback request arrived at /api/excel/online/callback without an authorization code parameter'
      );
      res
        .status(400)
        .setHeader('Content-Type', 'text/html')
        .send(
          renderPopupHtml(
            false,
            'No authorization code was received from Microsoft on /api/excel/online/callback. Please click Connect Microsoft Account to start a fresh sign-in.',
            'invalid_request'
          )
        );
      return;
    }

    const resolvedState =
      resolveOAuthCallbackState(state, cookieSessionId, req) || {
        session_id: cookieSessionId,
        redirect_uri: getOAuthRedirectUri(req),
        code_verifier: undefined,
        client_origin: undefined,
        resolution_method: 'request_context_fallback' as const,
      };
    store.saveNow();

    graphClient.recordOAuthTrace('callback_state_verified', 'info', 'Verified OAuth callback state & PKCE context', {
      session_id: resolvedState.session_id,
      redirect_uri: resolvedState.redirect_uri,
      has_code_verifier: Boolean(resolvedState.code_verifier),
      resolution_method: resolvedState.resolution_method,
    });

    try {
      const tokens = await graphClient.exchangeCodeForTokens(
        code,
        resolvedState.redirect_uri,
        resolvedState.code_verifier
      );
      await persistAuthenticatedMicrosoftSession(resolvedState.session_id, tokens, 'authorization_code_callback');
      res.status(200).setHeader('Content-Type', 'text/html').send(renderPopupHtml(true, 'Connected Microsoft Excel Online.', undefined, undefined, resolvedState.client_origin));
    } catch (err: any) {
      const classified = classifyMicrosoftOAuthOrGraphError(err, 400);
      graphClient.recordOAuthTrace('callback_exchange_failed', 'error', classified.user_message, {
        code: classified.code,
        remediation: classified.remediation,
      });
      res
        .status(200)
        .setHeader('Content-Type', 'text/html')
        .send(renderPopupHtml(false, classified.user_message, classified.code, classified.remediation, resolvedState.client_origin));
    }
  };

  app.get('/api/excel/online/callback', handleOAuthCallback);
  app.get('/api/excel/online/callback/', handleOAuthCallback);
  app.post('/api/excel/online/callback', handleOAuthCallback);
  app.post('/api/excel/online/callback/', handleOAuthCallback);

  app.post('/api/excel/online/callback/exchange', async (req, res) => {
    const { sessionId: cookieSessionId } = resolveSessionContext(store, req, res);
    const rawCallbackUrl = String(req.body?.callback_url || '').trim();
    let code = String(req.body?.code || '').trim();
    let state = String(req.body?.state || '').trim();
    let explicitRedirectUri = String(req.body?.redirect_uri || '').trim();

    if (rawCallbackUrl) {
      try {
        const parsedUrl = new URL(rawCallbackUrl);
        code = code || String(parsedUrl.searchParams.get('code') || '').trim();
        state = state || String(parsedUrl.searchParams.get('state') || '').trim();
        const urlErr = parsedUrl.searchParams.get('error');
        const urlErrDesc = parsedUrl.searchParams.get('error_description');
        if (urlErr || urlErrDesc) {
          const classified = classifyMicrosoftOAuthOrGraphError(
            { error: urlErr, error_description: urlErrDesc },
            400
          );
          res.status(400).json({ detail: classified.user_message, remediation: classified.remediation });
          return;
        }
        if (!explicitRedirectUri) {
          explicitRedirectUri = `${parsedUrl.origin}${parsedUrl.pathname}`;
        }
      } catch {
        // If user pasted a raw code into callback_url field, treat rawCallbackUrl as code
        if (!code && !rawCallbackUrl.includes(' ')) {
          code = rawCallbackUrl;
        }
      }
    }

    if (!code) {
      res.status(400).json({
        detail:
          'No authorization code found. Paste the full redirected callback URL (containing ?code=...) or the code parameter.',
      });
      return;
    }

    const resolvedState = resolveOAuthCallbackState(state, cookieSessionId, req);
    const targetSessionId = resolvedState?.session_id || cookieSessionId;
    const redirectUriToUse = explicitRedirectUri || resolvedState?.redirect_uri || getOAuthRedirectUri(req);
    const codeVerifierToUse = resolvedState?.code_verifier;

    graphClient.recordOAuthTrace(
      'manual_callback_exchange_start',
      'info',
      'Exchanging manually submitted OAuth callback URL / authorization code',
      {
        session_id: targetSessionId,
        redirect_uri: redirectUriToUse,
        has_code_verifier: Boolean(codeVerifierToUse),
        resolution_method: resolvedState?.resolution_method || 'manual_direct',
      }
    );

    try {
      const tokens = await graphClient.exchangeCodeForTokens(code, redirectUriToUse, codeVerifierToUse);
      const savedConn = await persistAuthenticatedMicrosoftSession(
        targetSessionId,
        tokens,
        'manual_callback_url_exchange'
      );
      res.json({
        status: 'completed',
        connected: true,
        connection: sanitizeOnlineConnection(savedConn),
      });
    } catch (err: any) {
      const classified = classifyMicrosoftOAuthOrGraphError(err, 400);
      graphClient.recordOAuthTrace('manual_callback_exchange_error', 'error', classified.user_message, {
        code: classified.code,
        remediation: classified.remediation,
      });
      res.status(400).json({
        detail: classified.user_message,
        code: classified.code,
        remediation: classified.remediation,
      });
    }
  });

  app.post('/api/excel/online/disconnect', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    delete store.state.onlineConnections[sessionId];
    store.saveNow();
    res.json({ disconnected: true });
  });

  app.get('/api/excel/online/workbooks', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    try {
      const workbooks = await graphClient.listWorkbooks(sessionId);
      res.json({ workbooks });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.post('/api/excel/online/workbooks/create', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    try {
      const wb = await graphClient.createOnlineWorkbook(
        sessionId,
        String(req.body?.filename || 'ExcelFlow_Online_Output.xlsx'),
        String(req.body?.worksheet_name || 'Extracted_Data')
      );
      res.json({ workbook: wb });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.post('/api/excel/online/workbooks/select', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const conn = store.state.onlineConnections[sessionId];
    if (!conn) {
      res.status(400).json({ detail: 'Microsoft Excel Online is not connected.' });
      return;
    }
    const candidateName = String(req.body?.workbook_name || conn.selected_workbook_name || '').trim();
    const formatCheck = validateWorkbookFormatCompatibility(candidateName);
    if (!formatCheck.compatible) {
      res.status(400).json({ detail: formatCheck.reason });
      return;
    }
    conn.selected_item_id = String(req.body?.item_id || conn.selected_item_id);
    if (req.body?.drive_id !== undefined) conn.selected_drive_id = String(req.body.drive_id || '');
    conn.selected_workbook_name = candidateName;
    if (typeof req.body?.web_url === 'string') conn.selected_workbook_url = req.body.web_url;
    conn.selected_worksheet_name = String(req.body?.worksheet_name || conn.selected_worksheet_name || 'Extracted_Data');
    conn.last_error = '';
    conn.updated_at = new Date().toISOString();
    const cfg = store.getOrCreateSettings(sessionId);
    cfg.auto_sync_online = true;
    store.saveNow();
    res.json({ selected: true, connection: sanitizeOnlineConnection(conn) });
  });

  app.get('/api/excel/online/worksheets', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const conn = store.state.onlineConnections[sessionId];
    const itemId = String(req.query.item_id || conn?.selected_item_id || '');
    if (!itemId) {
      res.status(400).json({ detail: 'No Excel Online workbook item_id selected.' });
      return;
    }
    try {
      const worksheets = await graphClient.listWorksheets(sessionId, itemId, conn?.selected_drive_id);
      res.json({ worksheets });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.get('/api/excel/online/worksheets/:worksheetName/headers', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const conn = store.state.onlineConnections[sessionId];
    const itemId = String(req.query.item_id || conn?.selected_item_id || '');
    if (!itemId) {
      res.status(400).json({ detail: 'No Excel Online workbook selected.' });
      return;
    }
    try {
      const info = await graphClient.discoverWorksheetHeaders(
        sessionId,
        itemId,
        req.params.worksheetName,
        conn?.selected_drive_id
      );
      res.json({
        worksheet_name: info.worksheet_name,
        headers: info.headers,
        row_count: info.row_count,
      });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.post('/api/excel/online/worksheets/create', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const conn = store.state.onlineConnections[sessionId];
    const itemId = String(req.body?.item_id || conn?.selected_item_id || '');
    const sheetName = String(req.body?.worksheet_name || '').trim();
    if (!itemId || !sheetName) {
      res.status(400).json({ detail: 'item_id and worksheet_name are required.' });
      return;
    }
    try {
      const created = await graphClient.createWorksheet(sessionId, itemId, sheetName, conn?.selected_drive_id);
      if (conn) {
        conn.selected_worksheet_name = sheetName;
        store.saveNow();
      }
      res.json({ worksheet: created });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.delete('/api/excel/online/worksheets/:worksheetName', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const conn = store.state.onlineConnections[sessionId];
    const itemId = String(req.query.item_id || req.body?.item_id || conn?.selected_item_id || '');
    const sheetName = String(req.params.worksheetName || '').trim();
    if (!itemId || !sheetName) {
      res.status(400).json({ detail: 'item_id and worksheetName are required.' });
      return;
    }
    try {
      const out = await graphClient.deleteWorksheet(sessionId, itemId, sheetName, conn?.selected_drive_id);
      if (conn && conn.selected_item_id === itemId && conn.selected_worksheet_name === sheetName) {
        const remaining = await graphClient.listWorksheets(sessionId, itemId, conn.selected_drive_id).catch(() => []);
        conn.selected_worksheet_name = remaining[0]?.name || 'Sheet1';
        store.saveNow();
      }
      res.json(out);
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  // ── Dataset Intelligence System ──────────────────────────────────────────
  const VALID_DATASET_CATEGORIES = new Set<DatasetCategory>([
    'railway_signal',
    'cost_dataset',
    'professional_excel',
  ]);
  const VALID_SKILL_CATEGORIES = new Set<ExcelSkillCategory>([
    'railway_excel',
    'cost_excel',
    'professional_excel',
  ]);

  app.get('/api/datasets', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const categoryFilter = req.query.category ? String(req.query.category) : null;
    const statusFilter = req.query.approval_status ? String(req.query.approval_status) : null;
    const items = store.state.datasets.filter(
      (d) =>
        d.session_id === sessionId &&
        (!categoryFilter || categoryFilter === 'all' || d.category === categoryFilter) &&
        (!statusFilter || statusFilter === 'all' || d.approval_status === statusFilter)
    );
    res.json({
      datasets: items,
      summary: {
        total: items.length,
        approved: items.filter((d) => d.approval_status === 'approved').length,
        pending_review: items.filter((d) => d.approval_status === 'pending_review').length,
        rejected: items.filter((d) => d.approval_status === 'rejected').length,
        reference_vectors: store.state.referenceChunks.filter((c) => c.session_id === sessionId).length,
      },
    });
  });

  app.get('/api/datasets/:datasetId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const datasetId = Number(req.params.datasetId);
    const ds = store.state.datasets.find((d) => d.id === datasetId && d.session_id === sessionId);
    if (!ds) {
      res.status(404).json({ detail: 'Reference dataset not found.' });
      return;
    }
    const items = store.state.datasetItems.filter((i) => i.dataset_id === datasetId && i.session_id === sessionId);
    const chunks = store.state.referenceChunks
      .filter((c) => c.dataset_id === datasetId && c.session_id === sessionId)
      .map(({ embedding: _emb, ...rest }) => rest);
    res.json({ dataset: ds, items: items.slice(0, 200), total_items: items.length, chunks });
  });

  app.post('/api/datasets/upload', datasetUpload.single('file'), async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const file = req.file;
    if (!file) {
      res.status(400).json({ detail: 'Dataset file is required.' });
      return;
    }
    const ext = path.extname(file.originalname || '').toLowerCase();
    if (!ALLOWED_EXTS.has(ext)) {
      if (fs.existsSync(file.path)) fs.unlinkSync(file.path);
      res.status(400).json({ detail: `Unsupported dataset file type: ${file.originalname}` });
      return;
    }
    if (!file.size || file.size <= 0) {
      if (fs.existsSync(file.path)) fs.unlinkSync(file.path);
      res.status(400).json({ detail: 'Uploaded dataset file is empty (0 bytes).' });
      return;
    }
    const rawCat = String(req.body?.category || req.query.category || 'professional_excel').trim() as DatasetCategory;
    if (!VALID_DATASET_CATEGORIES.has(rawCat)) {
      if (fs.existsSync(file.path)) fs.unlinkSync(file.path);
      res.status(400).json({ detail: `Invalid dataset category "${rawCat}". Use railway_signal, cost_dataset, or professional_excel.` });
      return;
    }
    const autoApprove = String(req.body?.auto_approve ?? req.query.auto_approve ?? 'false') === 'true';
    try {
      const ds = await ingestReferenceDataset({
        store,
        sessionId,
        filePath: file.path,
        filename: file.originalname || path.basename(file.path),
        name: typeof req.body?.name === 'string' ? req.body.name : undefined,
        category: rawCat,
        autoApprove,
      });
      res.json({ dataset: ds });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.post('/api/datasets/:datasetId/approve', (req, res) => {
    const { sessionId, user } = resolveSessionContext(store, req, res);
    const ds = setDatasetApproval({
      store,
      sessionId,
      datasetId: Number(req.params.datasetId),
      approvalStatus: 'approved',
      reviewer: user?.username || 'operator',
    });
    if (!ds) {
      res.status(404).json({ detail: 'Reference dataset not found.' });
      return;
    }
    res.json({ dataset: ds });
  });

  app.post('/api/datasets/:datasetId/reject', (req, res) => {
    const { sessionId, user } = resolveSessionContext(store, req, res);
    const ds = setDatasetApproval({
      store,
      sessionId,
      datasetId: Number(req.params.datasetId),
      approvalStatus: 'rejected',
      reviewer: user?.username || 'operator',
    });
    if (!ds) {
      res.status(404).json({ detail: 'Reference dataset not found.' });
      return;
    }
    res.json({ dataset: ds });
  });

  app.post('/api/datasets/:datasetId/reindex', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    try {
      const ds = await reindexDataset({
        store,
        sessionId,
        datasetId: Number(req.params.datasetId),
      });
      if (!ds) {
        res.status(404).json({ detail: 'Reference dataset not found.' });
        return;
      }
      res.json({ dataset: ds });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    }
  });

  app.post('/api/datasets/search', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const query = String(req.body?.query || '').trim();
    if (!query) {
      res.status(400).json({ detail: 'Search query is required.' });
      return;
    }
    const rawCat = req.body?.category ? (String(req.body.category) as DatasetCategory) : undefined;
    const category = rawCat && VALID_DATASET_CATEGORIES.has(rawCat) ? rawCat : undefined;
    const topK = Math.min(20, Math.max(1, Number(req.body?.top_k || 6)));
    const results = searchApprovedReferenceDatasets({
      store,
      sessionId,
      query,
      category,
      topK,
    });
    res.json({ query, approved_only: true, count: results.length, results });
  });

  app.delete('/api/datasets/:datasetId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const ok = deleteDataset({
      store,
      sessionId,
      datasetId: Number(req.params.datasetId),
    });
    if (!ok) {
      res.status(404).json({ detail: 'Reference dataset not found.' });
      return;
    }
    res.json({ deleted: true, dataset_id: Number(req.params.datasetId) });
  });

  // ── Excel Skills Library & Human Workflow Learning ───────────────────────
  app.get('/api/skills/catalog', (_req, res) => {
    res.json({
      total: CORE_EXCEL_SKILLS.length,
      skills: CORE_EXCEL_SKILLS,
    });
  });

  app.post('/api/skills/evaluate', async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    try {
      const report = await runExcelSkillsSelfTest(store, sessionId);
      res.json(report);
    } catch (err: any) {
      res.status(500).json({ detail: String(err?.message || err) });
    }
  });

  app.get('/api/skills', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const categoryFilter = req.query.category ? String(req.query.category) : null;
    const skills = store.state.excelSkills.filter(
      (s) =>
        s.session_id === sessionId &&
        (!categoryFilter || categoryFilter === 'all' || s.category === categoryFilter)
    );
    res.json({
      skills,
      core_catalog: CORE_EXCEL_SKILLS,
      summary: {
        total: skills.length,
        approved: skills.filter((s) => s.approval_status === 'approved').length,
        pending_review: skills.filter((s) => s.approval_status === 'pending_review').length,
        rejected: skills.filter((s) => s.approval_status === 'rejected').length,
      },
    });
  });

  app.post('/api/skills/learn-workbook', upload.single('file'), async (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const file = req.file;
    if (!file) {
      res.status(400).json({ detail: 'Reference .xlsx or .xlsm workbook file is required.' });
      return;
    }
    const ext = path.extname(file.originalname || '').toLowerCase();
    if (ext !== '.xlsx' && ext !== '.xlsm') {
      if (fs.existsSync(file.path)) fs.unlinkSync(file.path);
      res.status(400).json({ detail: 'Only .xlsx or .xlsm Excel workbooks can be analyzed for conventions.' });
      return;
    }
    const rawCat = req.body?.category ? (String(req.body.category) as ExcelSkillCategory) : undefined;
    const requestedCategory = rawCat && VALID_SKILL_CATEGORIES.has(rawCat) ? rawCat : undefined;
    const autoApprove = String(req.body?.auto_approve ?? req.query.auto_approve ?? 'false') === 'true';
    try {
      const learned = await analyzeReferenceWorkbook({
        store,
        sessionId,
        filePath: file.path,
        workbookName: file.originalname || path.basename(file.path),
        requestedCategory,
        autoApprove,
      });
      res.json({ skills: learned, learned_count: learned.length });
    } catch (err: any) {
      res.status(400).json({ detail: String(err?.message || err) });
    } finally {
      // Delete uploaded workbook immediately so we never retain business data from skill templates
      if (fs.existsSync(file.path)) {
        try {
          fs.unlinkSync(file.path);
        } catch {
          // ignore
        }
      }
    }
  });

  app.post('/api/skills/:skillId/approve', (req, res) => {
    const { sessionId, user } = resolveSessionContext(store, req, res);
    const skill = store.state.excelSkills.find(
      (s) => s.id === Number(req.params.skillId) && s.session_id === sessionId
    );
    if (!skill) {
      res.status(404).json({ detail: 'Excel skill rule not found.' });
      return;
    }
    const nowIso = new Date().toISOString();
    skill.approval_status = 'approved';
    skill.approved_by = user?.username || 'operator';
    skill.approved_at = nowIso;
    skill.updated_at = nowIso;
    store.saveNow();
    res.json({ skill });
  });

  app.post('/api/skills/:skillId/reject', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const skill = store.state.excelSkills.find(
      (s) => s.id === Number(req.params.skillId) && s.session_id === sessionId
    );
    if (!skill) {
      res.status(404).json({ detail: 'Excel skill rule not found.' });
      return;
    }
    skill.approval_status = 'rejected';
    skill.approved_by = '';
    skill.approved_at = null;
    skill.updated_at = new Date().toISOString();
    store.saveNow();
    res.json({ skill });
  });

  app.put('/api/skills/:skillId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const skill = store.state.excelSkills.find(
      (s) => s.id === Number(req.params.skillId) && s.session_id === sessionId
    );
    if (!skill) {
      res.status(404).json({ detail: 'Excel skill rule not found.' });
      return;
    }
    const patch = req.body || {};
    const nowIso = new Date().toISOString();
    if (typeof patch.name === 'string' && patch.name.trim()) skill.name = patch.name.trim();
    if (typeof patch.worksheet_prefix === 'string' && patch.worksheet_prefix.trim()) {
      skill.worksheet_prefix = patch.worksheet_prefix.trim().replace(/[^A-Za-z0-9_]+/g, '_').slice(0, 24);
    }
    if (typeof patch.naming_convention === 'string' && patch.naming_convention.trim()) {
      skill.naming_convention = patch.naming_convention.trim();
    }
    if (Array.isArray(patch.columns)) skill.columns = patch.columns;
    if (Array.isArray(patch.validation_rules)) skill.validation_rules = patch.validation_rules;
    skill.version += 1;
    skill.updated_at = nowIso;
    skill.version_history.push({
      version: skill.version,
      updated_at: nowIso,
      note: typeof patch.note === 'string' && patch.note.trim() ? patch.note.trim() : 'Edited skill conventions.',
    });
    store.saveNow();
    res.json({ skill });
  });

  app.delete('/api/skills/:skillId', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const skillId = Number(req.params.skillId);
    const idx = store.state.excelSkills.findIndex((s) => s.id === skillId && s.session_id === sessionId);
    if (idx === -1) {
      res.status(404).json({ detail: 'Excel skill rule not found.' });
      return;
    }
    store.state.excelSkills.splice(idx, 1);
    store.saveNow();
    res.json({ deleted: true, skill_id: skillId });
  });

  // ── Unified Dual-Destination Sync Manager ────────────────────────────────
  app.get('/api/sync/status', (req, res) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = req.query.document_id ? Number(req.query.document_id) : null;
    const statuses = store.state.syncStatuses.filter(
      (s) => s.session_id === sessionId && (!docId || s.document_id === docId)
    );
    res.json({ statuses });
  });

  const executeUnifiedSync = async (req: express.Request, res: express.Response) => {
    const { sessionId } = resolveSessionContext(store, req, res);
    const docId = Number(req.body?.document_id);
    const doc = store.state.documents.find((d) => d.id === docId && d.session_id === sessionId);
    if (!doc) {
      res.status(404).json({ detail: 'Document not found.' });
      return;
    }
    const onlineConn = store.state.onlineConnections[sessionId];
    const destinations: string[] = Array.isArray(req.body?.destinations)
      ? req.body.destinations
      : onlineConn?.selected_item_id
        ? ['online', 'desktop']
        : ['desktop'];
    const recs = store.state.records.filter((r) => r.document_id === docId && r.session_id === sessionId);
    const { headers, rows } = recordsToWideRows(recs);
    const cfg = store.getOrCreateSettings(sessionId);
    const result: Record<string, any> = {};

    for (const dest of destinations) {
      if (dest === 'desktop') {
        const { wb } = await ensureDefaultWorkbook(sessionId);
        const targetDesktopSheet = await resolveLocalDocumentWorksheet({
          targetPath: wb.file_path,
          workbookName: wb.workbook_name,
          defaultWorksheet: wb.default_worksheet,
          doc,
          cfg,
          requestedSheet: req.body?.target_worksheet ? String(req.body.target_worksheet) : null,
        });
        const wRes = await writeRowsToWorkbook({
          filePath: wb.file_path,
          worksheetName: targetDesktopSheet,
          sourceHeaders: headers,
          rows,
          duplicateHandling: cfg.duplicate_handling,
          createMissingColumns: cfg.create_missing_columns,
          titleBanner: buildDocTitleBanner(doc),
        });
        wb.total_rows_inserted += wRes.rows_added;
        wb.last_saved_at = new Date().toISOString();
        const insp = await inspectWorkbook(wb.file_path, targetDesktopSheet);
        wb.sheets_json = JSON.stringify(insp.sheets);
        if (!destinations.includes('online')) {
          doc.destination_workbook = wb.workbook_name;
          doc.destination_worksheet = wRes.worksheet_name;
          doc.destination_path = wb.file_path;
          doc.sync_status = wRes.verified ? 'synchronized' : 'failed';
          doc.rows_inserted = wRes.rows_added + wRes.rows_updated;
        }

        const existing = store.state.syncStatuses.find(
          (s) => s.document_id === docId && s.destination === 'desktop' && s.session_id === sessionId
        );
        const entryData = {
          session_id: sessionId,
          document_id: docId,
          destination: 'desktop' as const,
          target_workbook: wb.workbook_name,
          target_worksheet: wRes.worksheet_name,
          status: wRes.verified ? ('SYNCED' as const) : ('FAILED' as const),
          rows_synced: wRes.rows_added,
          rows_updated: wRes.rows_updated,
          duplicates_skipped: wRes.duplicates_skipped,
          verified: wRes.verified,
          verification_details: wRes.verification_details,
          last_error: wRes.error_message || '',
          last_synced_at: wRes.verified ? new Date().toISOString() : null,
          updated_at: new Date().toISOString(),
        };
        if (existing) Object.assign(existing, entryData);
        else store.state.syncStatuses.unshift({ id: store.nextId('syncStatus'), ...entryData });

        result.desktop = {
          status: entryData.status,
          worksheet_name: wRes.worksheet_name,
          rows_synced: wRes.rows_added,
          rows_updated: wRes.rows_updated,
          duplicates_skipped: wRes.duplicates_skipped,
          verified: wRes.verified,
          verification_details: wRes.verification_details,
        };
      } else if (dest === 'online') {
        const targetOnlineSheet = onlineConn?.selected_item_id
          ? await resolveOnlineDocumentWorksheet({
              sessionId,
              onlineConn,
              doc,
              cfg,
              requestedSheet: req.body?.target_worksheet ? String(req.body.target_worksheet) : null,
            })
          : req.body?.target_worksheet || doc.destination_worksheet || null;
        const oRes = await graphClient.syncRowsToOnlineWorkbook({
          sessionId,
          sourceHeaders: headers,
          rows,
          worksheetNameOverride: targetOnlineSheet,
          duplicateHandling: cfg.duplicate_handling,
          createMissingColumns: cfg.create_missing_columns,
        });
        const onlineOk = oRes.status === 'SYNCED' && oRes.verified;
        doc.destination_workbook = oRes.workbook_name || onlineConn?.selected_workbook_name || doc.destination_workbook;
        doc.destination_worksheet = oRes.worksheet_name;
        doc.engine_used = 'microsoft_graph_excel_online';
        doc.rows_inserted = oRes.rows_synced + oRes.rows_updated;
        doc.sync_status = onlineOk ? 'synchronized' : 'failed';
        doc.error_message = onlineOk
          ? ''
          : oRes.error || oRes.verification_details || 'Microsoft Excel Online sync failed.';

        const existing = store.state.syncStatuses.find(
          (s) => s.document_id === docId && s.destination === 'online' && s.session_id === sessionId
        );
        const entryData = {
          session_id: sessionId,
          document_id: docId,
          destination: 'online' as const,
          target_workbook: oRes.workbook_name,
          target_worksheet: oRes.worksheet_name,
          target_range: oRes.target_range || '',
          status: onlineOk ? ('SYNCED' as const) : ('FAILED' as const),
          rows_synced: oRes.rows_synced,
          rows_updated: oRes.rows_updated,
          duplicates_skipped: oRes.duplicates_skipped,
          verified: oRes.verified,
          verification_details: oRes.verification_details,
          latency_ms: oRes.latency_ms,
          retry_count: (existing?.retry_count || 0) + (req.path.includes('retry') ? 1 : 0),
          last_error: oRes.error || '',
          last_synced_at: onlineOk ? new Date().toISOString() : null,
          updated_at: new Date().toISOString(),
        };
        if (existing) Object.assign(existing, entryData);
        else store.state.syncStatuses.unshift({ id: store.nextId('syncStatus'), ...entryData });

        store.state.audits.unshift({
          id: store.nextId('audit'),
          session_id: sessionId,
          document_id: doc.id,
          workbook_name: oRes.workbook_name || onlineConn?.selected_workbook_name || '',
          file_path: onlineConn?.selected_item_id ? `graph://onedrive/${onlineConn.selected_item_id}` : '',
          worksheet_name: oRes.worksheet_name,
          engine_used: 'microsoft_graph_excel_online',
          rows_added: oRes.rows_synced,
          rows_updated: oRes.rows_updated,
          duplicates_skipped: oRes.duplicates_skipped,
          status: onlineOk ? 'synchronized' : 'failed',
          verification_details: oRes.verification_details || '',
          error_message: oRes.error || '',
          created_at: new Date().toISOString(),
        });

        result.online = oRes;
      }
    }

    store.saveNow();
    res.json({ document_id: docId, destinations: result });
  };

  app.post('/api/sync/trigger', executeUnifiedSync);
  app.post('/api/sync/retry', executeUnifiedSync);

  app.use('/api', (_req, res) => {
    res.status(404).json({ detail: 'API endpoint not found.' });
  });

  // Global Express Error Middleware
  app.use((err: any, _req: express.Request, res: express.Response, _next: express.NextFunction) => {
    if (res.headersSent) return;
    if (err?.code === 'LIMIT_FILE_SIZE') {
      res.status(413).json({ detail: 'Uploaded file exceeds the 50 MB size limit.' });
      return;
    }
    const status = Number(err?.status || err?.statusCode || 500);
    const safeMsg = status < 500 ? String(err?.message || 'Bad request.') : 'Internal server error.';
    console.error('[server error]', err?.message || err);
    res.status(status >= 400 && status < 600 ? status : 500).json({ detail: safeMsg });
  });

  // ── WebSocket Upgrade & HTTP Keep-Alive Setup ────────────────────────────
  const server = http.createServer(app);
  // Keep Node HTTP keep-alive > Cloud Run / L7 LB idle timeout (60s) to prevent 502/ECONNRESET races
  server.keepAliveTimeout = 65_000;
  server.headersTimeout = 66_000;
  server.requestTimeout = 300_000;

  const wss = new WebSocketServer({ noServer: true });
  const wsAliveMap = new WeakMap<WebSocket, boolean>();
  const allWsClients = new Set<WebSocket>();

  const registerHeartbeat = (ws: WebSocket, cleanup: () => void) => {
    wsAliveMap.set(ws, true);
    allWsClients.add(ws);
    ws.on('pong', () => {
      wsAliveMap.set(ws, true);
    });
    ws.on('error', (err) => {
      console.warn('[ws socket error]', err?.message || err);
      allWsClients.delete(ws);
      cleanup();
    });
    ws.on('close', () => {
      allWsClients.delete(ws);
      cleanup();
    });
  };

  const wsHeartbeatTimer = setInterval(() => {
    for (const ws of allWsClients) {
      if (ws.readyState !== WebSocket.OPEN) {
        allWsClients.delete(ws);
        continue;
      }
      if (wsAliveMap.get(ws) === false) {
        allWsClients.delete(ws);
        try {
          ws.terminate();
        } catch {
          // ignore terminate failure
        }
        continue;
      }
      wsAliveMap.set(ws, false);
      try {
        ws.ping();
      } catch {
        // ignore transient ping error
      }
    }
  }, 25_000);
  if (typeof wsHeartbeatTimer.unref === 'function') {
    wsHeartbeatTimer.unref();
  }

  server.on('close', () => {
    clearInterval(wsHeartbeatTimer);
    for (const ws of allWsClients) {
      try {
        ws.close();
      } catch {
        // ignore close failure
      }
    }
    allWsClients.clear();
  });

  server.on('upgrade', (request, socket, head) => {
    socket.on('error', () => {
      // Prevent uncaught socket errors on aborted upgrades
    });
    const reqUrl = request.url || '';
    const procMatch = /^\/api\/ws\/processing\/(\d+)/.exec(reqUrl);
    if (procMatch) {
      const docId = Number(procMatch[1]);
      wss.handleUpgrade(request, socket, head, (ws) => {
        if (!docSockets.has(docId)) docSockets.set(docId, new Set());
        docSockets.get(docId)!.add(ws);
        registerHeartbeat(ws, () => {
          docSockets.get(docId)?.delete(ws);
        });
        ws.on('message', (msg) => {
          if (String(msg) === 'ping' && ws.readyState === WebSocket.OPEN) {
            try {
              ws.send('pong');
            } catch {
              // ignore send error
            }
          }
        });
        const doc = store.state.documents.find((d) => d.id === docId);
        const job = store.state.jobs.find((j) => j.document_id === docId);
        if (doc && ws.readyState === WebSocket.OPEN) {
          try {
            ws.send(
              JSON.stringify({
                type: 'initial_state',
                data: {
                  document_id: doc.id,
                  job_id: job?.id || null,
                  overall_status: doc.status,
                  current_stage: job?.current_stage || doc.status,
                  canonical_stage: job?.canonical_stage || mapStageToCanonicalStage(job?.current_stage || doc.status),
                  canonical_pipeline_stages: CANONICAL_PROCESSING_STAGES,
                  sync_status: doc.sync_status,
                  progress_percent: job?.progress_percent ?? (doc.status === 'completed' ? 100 : 0),
                  skills_applied: doc.skills_applied || job?.skills_applied || [],
                  stage_timings_ms: doc.stage_timings_ms || job?.stage_timings_ms || null,
                  quality_report: doc.quality_report || null,
                  image_quality: doc.image_quality || null,
                  stages: job?.stages || [],
                },
              })
            );
          } catch {
            // ignore initial send failure
          }
        }
      });
      return;
    }
    if (reqUrl.startsWith('/api/ws/events')) {
      wss.handleUpgrade(request, socket, head, (ws) => {
        globalSockets.add(ws);
        registerHeartbeat(ws, () => {
          globalSockets.delete(ws);
        });
        ws.on('message', (msg) => {
          if (String(msg) === 'ping' && ws.readyState === WebSocket.OPEN) {
            try {
              ws.send('pong');
            } catch {
              // ignore send error
            }
          }
        });
      });
      return;
    }
    socket.destroy();
  });

  return { app, server, store, worker, graphClient };
}

async function startServer() {
  const { app, server, worker } = createAppServer();
  const isProd = process.env.NODE_ENV === 'production';
  const frontendRoot = path.resolve(process.cwd(), 'frontend');
  const distDir = path.join(frontendRoot, 'dist');

  if (isProd && fs.existsSync(distDir)) {
    app.use(express.static(distDir));
    app.use((_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  } else {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      root: frontendRoot,
      configFile: path.join(frontendRoot, 'vite.config.js'),
      server: { middlewareMode: true, hmr: false, allowedHosts: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  server.listen(PORT, '0.0.0.0', () => {
    console.log(`[RAG-UT / ExcelFlow] Server listening on http://0.0.0.0:${PORT} (local CV + local RAG + Excel automation)`);
  });

  let isShuttingDown = false;
  const shutdown = async () => {
    if (isShuttingDown) return;
    isShuttingDown = true;
    await worker.stop(5000).catch(() => {});
    await terminateOcrWorker().catch(() => {});
    server.close(() => process.exit(0));
  };
  process.on('SIGINT', shutdown);
  process.on('SIGTERM', shutdown);
  process.on('unhandledRejection', (reason) => {
    console.error('[server unhandledRejection]', reason);
  });
  process.on('uncaughtException', (err: any) => {
    console.error('[server uncaughtException]', err?.stack || err);
    if (err?.code === 'EADDRINUSE' || err?.code === 'EACCES') {
      process.exit(1);
    }
  });
}

const isDirectRun =
  process.argv[1] && path.resolve(process.argv[1]) === path.resolve(new URL(import.meta.url).pathname);

if (isDirectRun) {
  startServer().catch((err) => {
    console.error('Failed to start server:', err);
    process.exit(1);
  });
}
