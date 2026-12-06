import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import type { Request, Response } from 'express';

export interface UserRecord {
  id: number;
  username: string;
  email: string;
  password_hash: string;
  created_at: string;
}

export interface DocumentPage {
  page: number;
  text: string;
  word_count: number;
  ocr_engine: string;
  image_path?: string;
  original_image_path?: string;
  confidence?: number;
  error?: string;
}

export interface ExtractedTableRecord {
  id: number;
  document_id: number;
  page_number: number;
  table_index: number;
  title: string;
  headers: string[];
  rows: string[][];
  extraction_method: string;
  confidence: number;
}

export interface ExtractedDataRecord {
  id: number;
  document_id: number;
  session_id: string;
  row_group_id: string;
  field_name: string;
  value: string;
  unit: string;
  category: string;
  page_number: number;
  confidence: number;
  validation_status: 'valid' | 'approved' | 'needs_review' | 'rejected';
  validation_note: string;
  is_approved: boolean;
  source_ref: string;
  source_origin?: 'document_extracted' | 'reference_retrieved' | 'ai_inferred' | 'calculated' | 'uncertain';
  bbox?: { x0: number; y0: number; x1: number; y1: number };
  reference_dataset_id?: number | null;
  synced_to_excel: boolean;
  excel_row_number?: number;
  updated_at: string;
}

export interface QualityControlReport {
  overall_confidence: number;
  total_records: number;
  duplicate_rows_count: number;
  missing_values_count: number;
  outliers_count: number;
  unit_inconsistencies_count: number;
  arithmetic_discrepancies_count: number;
  total_reconciliation_status: 'reconciled' | 'mismatch' | 'not_applicable';
  total_reconciliation_note: string;
  warnings: string[];
}

export interface PipelineStageTimings {
  preprocessing_ms?: number;
  ocr_ms?: number;
  vision_ms?: number;
  table_reconstruction_ms?: number;
  rag_retrieval_ms?: number;
  extraction_ms?: number;
  validation_ms?: number;
  excel_mapping_ms?: number;
  excel_writing_ms?: number;
  verification_ms?: number;
  total_ms?: number;
}

export interface DetectedLens {
  cx: number;
  cy: number;
  r: number;
  x: number;
  y: number;
  w: number;
  h: number;
  color: string;
  illumination: 'ILLUMINATED' | 'UNLIT' | 'PARTIAL_GLARE' | 'UNKNOWN';
  confidence: number;
  mean_s: number;
  mean_v: number;
  role?: 'MAIN_ASPECT' | 'ROUTE_FEATHER' | 'CALLING_ON' | 'SHUNT_POSITION' | 'REPEATER' | 'GLARE';
}

export interface DetectedBoard {
  x: number;
  y: number;
  w: number;
  h: number;
  board_type: string;
  dominant_color: string;
  confidence: number;
  ocr_label?: string;
}

export interface RailwaySignalRecord {
  id: number;
  document_id: number;
  session_id: string;
  signal_head_number: number;
  signal_id: string;
  signal_type: string;
  signal_aspect?: string;
  signal_status?: string;
  route_indication?: string;
  subsidiary_signal?: string;
  recommended_speed_kmh?: number;
  alert_level?: 'NORMAL' | 'CAUTION' | 'STOP_DANGER' | 'FAULT_UNLIT';
  marker_plates?: string[];
  indicators?: string;
  annotations?: string;
  location?: string;
  direction?: string;
  technical_code?: string;
  remarks?: string;
  visible_light_color: string;
  illumination_status: 'ILLUMINATED' | 'UNLIT' | 'PARTIAL_GLARE' | 'UNKNOWN';
  light_position: string;
  number_of_visible_aspects: number;
  confidence_score: number;
  verification_status: 'REVIEW_REQUIRED' | 'VERIFIED' | 'REJECTED';
  extracted_text: string;
  image_url: string;
  image_width: number;
  image_height: number;
  bbox: { x: number; y: number; w: number; h: number };
  detected_lenses: DetectedLens[];
  detected_boards: DetectedBoard[];
  safety_notice: string;
  verified_by?: string;
  verified_at?: string;
  created_at: string;
}

export interface DiagramRecord {
  id: number;
  document_id: number;
  page_number: number;
  filename: string;
  url: string;
  provider: string;
  analysis: {
    diagram_type: string;
    confidence: number;
    description: string;
    symbols: Array<{ designator: string; symbol_name: string }>;
    labels: string[];
  };
}

export interface RagChunkRecord {
  vector_id: string;
  document_id: number;
  session_id: string;
  chunk_index: number;
  chunk_type: 'section' | 'table' | 'diagram' | 'signal';
  page_number: number;
  section_heading: string;
  table_title: string;
  source_ref: string;
  content: string;
  token_count: number;
  embedding_dim: number;
  embedding: number[];
}

export interface RagRetrievalLog {
  id: number;
  document_id: number;
  session_id: string;
  query_text: string;
  retrieval_strategy: string;
  analysis_provider: string;
  retrieved_count: number;
  context_summary: string;
  created_at: string;
}

export interface DocumentRecord {
  id: number;
  session_id: string;
  filename: string;
  stored_path: string;
  file_type: string;
  file_size: number;
  page_count: number;
  content_hash: string;
  duplicate_of_document_id: number | null;
  domain: string;
  status: 'uploaded' | 'queued' | 'processing' | 'completed' | 'failed';
  sync_status: 'pending' | 'processing' | 'synchronized' | 'awaiting_review' | 'awaiting_approval' | 'failed' | 'queued';
  processing_time_ms: number;
  records_extracted: number;
  tables_detected: number;
  signals_detected: number;
  rows_inserted: number;
  destination_workbook: string;
  destination_worksheet: string;
  destination_path: string;
  engine_used: string;
  error_message: string;
  failed_pages: Array<{ page: number; error: string }>;
  skills_applied?: string[];
  stage_timings_ms?: PipelineStageTimings;
  quality_report?: QualityControlReport;
  cleaning_report?: {
    category_detected: string;
    category_label: string;
    schema_columns: string[];
    artifacts_removed_count: number;
    repeated_headers_removed_count: number;
    noise_rows_removed_count: number;
    duplicates_removed_count: number;
    records_verified_count: number;
    records_needs_review_count: number;
    records_uncertain_count: number;
    records_not_detected_count: number;
    cleaning_notes: string[];
  };
  document_metadata?: Record<string, string>;
  image_quality?: {
    is_low_resolution: boolean;
    is_blurry: boolean;
    warnings: string[];
  };
  upload_time: string;
  completed_at: string | null;
}

export interface ProcessingStageEvent {
  stage: string;
  canonical_stage?: string;
  status: 'running' | 'completed' | 'failed' | 'needs_review';
  message: string;
  job_id: string;
  timestamp: string;
}

export interface ProcessingJobRecord {
  id: string;
  document_id: number;
  session_id: string;
  status: 'queued' | 'processing' | 'completed' | 'failed' | 'cancelled';
  current_stage: string;
  canonical_stage?: string;
  sync_status: string;
  progress_percent: number;
  attempts: number;
  max_attempts: number;
  idempotency_key: string;
  options: {
    operating_mode?: string;
    workbook_path?: string | null;
    worksheet_name?: string | null;
    pdf_password?: string | null;
    target_fields?: string | null;
  };
  stages: ProcessingStageEvent[];
  skills_applied?: string[];
  stage_timings_ms?: PipelineStageTimings;
  error_message: string;
  created_at: string;
  started_at: string | null;
  heartbeat_at: string | null;
  completed_at: string | null;
}

export interface ExcelWorkbookRecord {
  id: number;
  session_id: string;
  workbook_name: string;
  file_path: string;
  default_worksheet: string;
  is_active: boolean;
  operating_mode: 'auto' | 'review';
  separate_worksheet_per_doc: boolean;
  duplicate_handling: 'update_existing' | 'skip' | 'append_all';
  create_missing_columns: boolean;
  total_rows_inserted: number;
  sheets_json: string;
  last_saved_at: string | null;
  created_at: string;
}

export interface ExcelAuditRecord {
  id: number;
  session_id: string;
  document_id: number | null;
  workbook_name: string;
  file_path: string;
  worksheet_name: string;
  engine_used: string;
  rows_added: number;
  rows_updated: number;
  duplicates_skipped: number;
  status: string;
  verification_details: string;
  error_message: string;
  created_at: string;
}

export interface PendingExcelUpdate {
  id: number;
  session_id: string;
  document_id: number;
  worksheet_name: string;
  attempts: number;
  last_error: string;
  created_at: string;
}

export interface SyncConflictRecord {
  id: number;
  session_id: string;
  document_id: number;
  record_id: number;
  field_name: string;
  app_value: string;
  excel_value: string;
  status: 'open' | 'resolved';
  created_at: string;
}

export interface ExcelOnlineConnectionRecord {
  session_id: string;
  microsoft_user_name: string;
  microsoft_user_email: string;
  drive_type: string;
  access_token_enc: string;
  refresh_token_enc: string;
  expires_at: string;
  scopes?: string;
  selected_item_id: string;
  selected_drive_id: string;
  selected_workbook_name: string;
  selected_workbook_url?: string;
  selected_worksheet_name: string;
  last_synced_at: string | null;
  last_error: string;
  token_refreshed_at?: string | null;
  updated_at: string;
}

export interface UnifiedSyncStatusRecord {
  id: number;
  session_id: string;
  document_id: number;
  destination: 'desktop' | 'online';
  target_workbook: string;
  target_worksheet: string;
  target_range?: string;
  status: 'PENDING' | 'SYNCING' | 'SYNCED' | 'FAILED' | 'RETRYING' | 'REVIEW_REQUIRED';
  rows_synced: number;
  rows_updated: number;
  duplicates_skipped: number;
  verified: boolean;
  verification_details: string;
  retry_count?: number;
  latency_ms?: number;
  last_error: string;
  last_synced_at: string | null;
  updated_at: string;
}

export interface UserSettingsRecord {
  session_id: string;
  operating_mode: 'auto' | 'review';
  default_workbook_path: string;
  default_workbook_name: string;
  default_worksheet_name: string;
  separate_worksheet_per_doc: boolean;
  duplicate_handling: 'update_existing' | 'skip' | 'append_all';
  create_missing_columns: boolean;
  auto_sync_desktop: boolean;
  auto_sync_online: boolean;
  excel_disconnected: boolean;
}

export interface OAuthStateRecord {
  state: string;
  session_id: string;
  redirect_uri: string;
  code_verifier: string;
  created_at: number;
}

export type DatasetCategory = 'railway_signal' | 'cost_dataset' | 'professional_excel';

export interface ReferenceDatasetRecord {
  id: number;
  session_id: string;
  name: string;
  category: DatasetCategory;
  filename: string;
  file_type: string;
  file_size: number;
  stored_path: string;
  content_hash: string;
  version: number;
  duplicate_of_id: number | null;
  domain: string;
  status: 'processing' | 'ready' | 'failed';
  approval_status: 'pending_review' | 'approved' | 'rejected';
  approved_by: string;
  approved_at: string | null;
  records_count: number;
  tables_count: number;
  chunks_count: number;
  metadata: Record<string, any>;
  processing_history: Array<{ timestamp: string; action: string; details: string }>;
  error_message: string;
  created_at: string;
  updated_at: string;
}

export interface ReferenceDatasetItem {
  id: number;
  dataset_id: number;
  session_id: string;
  category: DatasetCategory;
  item_type: 'signal_rule' | 'cost_item' | 'excel_convention' | 'table_row' | 'terminology';
  key_code: string;
  title: string;
  value: string;
  unit: string;
  attributes: Record<string, string>;
  page_number: number;
  source_ref: string;
  confidence: number;
  approved: boolean;
}

export interface ReferenceChunkRecord {
  vector_id: string;
  dataset_id: number;
  session_id: string;
  category: DatasetCategory;
  dataset_name: string;
  approval_status: 'pending_review' | 'approved' | 'rejected';
  chunk_index: number;
  page_number: number;
  title: string;
  content: string;
  embedding_dim: number;
  embedding: number[];
}

export type ExcelSkillCategory = 'railway_excel' | 'cost_excel' | 'professional_excel';

export interface ExcelSkillColumnConvention {
  header: string;
  normalized_key: string;
  data_type: 'text' | 'code_text' | 'number' | 'currency' | 'percentage' | 'date';
  num_fmt: string;
  formula_hint?: string;
  required?: boolean;
}

export interface ExcelSkillRuleRecord {
  id: number;
  session_id: string;
  name: string;
  category: ExcelSkillCategory;
  domain: string;
  source_dataset_id: number | null;
  source_workbook_name: string;
  worksheet_prefix: string;
  columns: ExcelSkillColumnConvention[];
  formula_patterns: string[];
  naming_convention: string;
  formatting_rules: {
    header_fill: string;
    freeze_row: number;
    auto_filter: boolean;
    border_style: string;
  };
  validation_rules: string[];
  correction_mappings?: Record<string, string>;
  learned_from_corrections_count: number;
  version: number;
  version_history: Array<{ version: number; updated_at: string; note: string }>;
  approval_status: 'pending_review' | 'approved' | 'rejected';
  approved_by: string;
  approved_at: string | null;
  created_at: string;
  updated_at: string;
}

export interface RealtimeSignalEventRecord {
  id: number;
  session_id: string;
  signal_id: string;
  station_code: string;
  track_circuit: string;
  signal_type: string;
  visible_light_color: string;
  illumination_status: 'ILLUMINATED' | 'UNLIT' | 'PARTIAL_GLARE' | 'UNKNOWN';
  signal_aspect: string;
  signal_status: string;
  speed_limit_kmh: number;
  route_indication: string;
  confidence_score: number;
  source_mode: 'camera_frame' | 'interlocking_telemetry' | 'websocket_stream';
  alert_level: 'NORMAL' | 'CAUTION' | 'STOP_DANGER' | 'FAULT_UNLIT';
  previous_aspect: string;
  aspect_changed: boolean;
  excel_synced: boolean;
  excel_worksheet: string;
  verification_status: 'REVIEW_REQUIRED' | 'VERIFIED' | 'REJECTED';
  verified_by?: string;
  verified_at?: string;
  safety_notice: string;
  captured_at: string;
}

export interface AppState {
  counters: Record<string, number>;
  users: UserRecord[];
  documents: DocumentRecord[];
  documentPages: Record<string, DocumentPage[]>;
  tables: ExtractedTableRecord[];
  records: ExtractedDataRecord[];
  signals: RailwaySignalRecord[];
  diagrams: DiagramRecord[];
  ragChunks: RagChunkRecord[];
  ragLogs: RagRetrievalLog[];
  workbooks: ExcelWorkbookRecord[];
  audits: ExcelAuditRecord[];
  pendingUpdates: PendingExcelUpdate[];
  conflicts: SyncConflictRecord[];
  onlineConnections: Record<string, ExcelOnlineConnectionRecord>;
  syncStatuses: UnifiedSyncStatusRecord[];
  jobs: ProcessingJobRecord[];
  settings: Record<string, UserSettingsRecord>;
  oauthStates: Record<string, OAuthStateRecord>;
  datasets: ReferenceDatasetRecord[];
  datasetItems: ReferenceDatasetItem[];
  referenceChunks: ReferenceChunkRecord[];
  excelSkills: ExcelSkillRuleRecord[];
  realtimeSignals: RealtimeSignalEventRecord[];
}

function resolveDataDir(): string {
  const envDir = process.env.EXCELFLOW_DATA_DIR;
  if (envDir) {
    fs.mkdirSync(envDir, { recursive: true });
    return path.resolve(envDir);
  }
  const localDir = path.resolve(process.cwd(), 'data');
  fs.mkdirSync(localDir, { recursive: true });
  return localDir;
}

const inMemoryFallbackKeys = new Map<string, Buffer>();

export class PersistentStore {
  public readonly dataDir: string;
  public readonly uploadsDir: string;
  public readonly outputsDir: string;
  public readonly workbooksDir: string;
  public readonly datasetsDir: string;
  private readonly statePath: string;
  private readonly secretKey: Buffer;
  public state: AppState;
  private saveTimer: NodeJS.Timeout | null = null;

  constructor(customDataDir?: string) {
    this.dataDir = customDataDir ? path.resolve(customDataDir) : resolveDataDir();
    this.uploadsDir = path.join(this.dataDir, 'uploads');
    this.outputsDir = path.join(this.dataDir, 'outputs');
    this.workbooksDir = path.join(this.dataDir, 'workbooks');
    this.datasetsDir = path.join(this.dataDir, 'datasets');
    this.statePath = path.join(this.dataDir, 'app_state.json');

    fs.mkdirSync(this.uploadsDir, { recursive: true });
    fs.mkdirSync(this.outputsDir, { recursive: true });
    fs.mkdirSync(this.workbooksDir, { recursive: true });
    fs.mkdirSync(this.datasetsDir, { recursive: true });

    this.secretKey = this.loadOrGenerateSecretKey();
    this.state = this.loadState();
  }

  private loadOrGenerateSecretKey(): Buffer {
    const legacyKeyFile = path.join(this.dataDir, '.secret_key');
    if (fs.existsSync(legacyKeyFile)) {
      try {
        fs.unlinkSync(legacyKeyFile);
      } catch {
        // ignore cleanup failure
      }
    }
    const envSecret = process.env.EXCELFLOW_SECRET_KEY;
    if (envSecret && envSecret.length >= 16) {
      return crypto.createHash('sha256').update(envSecret).digest();
    }
    const existing = inMemoryFallbackKeys.get(this.dataDir);
    if (existing) {
      return existing;
    }
    const generated = crypto.randomBytes(32);
    inMemoryFallbackKeys.set(this.dataDir, generated);
    return generated;
  }

  private createEmptyState(): AppState {
    return {
      counters: {
        user: 1,
        document: 1,
        table: 1,
        record: 1,
        signal: 1,
        diagram: 1,
        ragLog: 1,
        workbook: 1,
        audit: 1,
        pending: 1,
        conflict: 1,
        syncStatus: 1,
        dataset: 1,
        datasetItem: 1,
        excelSkill: 1,
        realtimeSignal: 1,
      },
      users: [],
      documents: [],
      documentPages: {},
      tables: [],
      records: [],
      signals: [],
      diagrams: [],
      ragChunks: [],
      ragLogs: [],
      workbooks: [],
      audits: [],
      pendingUpdates: [],
      conflicts: [],
      onlineConnections: {},
      syncStatuses: [],
      jobs: [],
      settings: {},
      oauthStates: {},
      datasets: [],
      datasetItems: [],
      referenceChunks: [],
      excelSkills: [],
      realtimeSignals: [],
    };
  }

  private loadState(): AppState {
    const base = this.createEmptyState();
    if (!fs.existsSync(this.statePath)) return base;
    try {
      const raw = fs.readFileSync(this.statePath, 'utf8');
      const parsed = JSON.parse(raw) as Partial<AppState>;
      return {
        ...base,
        ...parsed,
        counters: { ...base.counters, ...(parsed.counters || {}) },
      };
    } catch {
      return base;
    }
  }

  public nextId(key: string): number {
    const cur = this.state.counters[key] || 1;
    this.state.counters[key] = cur + 1;
    return cur;
  }

  public saveNow(): void {
    if (this.saveTimer) {
      clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    const tmpPath = `${this.statePath}.tmp.${process.pid}.${Date.now()}.${crypto.randomBytes(3).toString('hex')}`;
    try {
      fs.writeFileSync(tmpPath, JSON.stringify(this.state), 'utf8');
      fs.renameSync(tmpPath, this.statePath);
    } finally {
      if (fs.existsSync(tmpPath)) {
        try {
          fs.unlinkSync(tmpPath);
        } catch {
          // ignore cleanup failure
        }
      }
    }
  }

  public scheduleSave(): void {
    if (this.saveTimer) return;
    this.saveTimer = setTimeout(() => {
      this.saveTimer = null;
      try {
        this.saveNow();
      } catch {
        // retry on next write
      }
    }, 60);
  }

  public encryptSecret(plaintext: string): string {
    if (!plaintext) return '';
    const iv = crypto.randomBytes(12);
    const cipher = crypto.createCipheriv('aes-256-gcm', this.secretKey, iv);
    const enc = Buffer.concat([cipher.update(plaintext, 'utf8'), cipher.final()]);
    const tag = cipher.getAuthTag();
    return `${iv.toString('base64')}.${tag.toString('base64')}.${enc.toString('base64')}`;
  }

  public decryptSecret(ciphertext: string): string {
    if (!ciphertext) return '';
    const parts = ciphertext.split('.');
    if (parts.length !== 3) return '';
    try {
      const iv = Buffer.from(parts[0], 'base64');
      const tag = Buffer.from(parts[1], 'base64');
      const data = Buffer.from(parts[2], 'base64');
      const decipher = crypto.createDecipheriv('aes-256-gcm', this.secretKey, iv);
      decipher.setAuthTag(tag);
      return Buffer.concat([decipher.update(data), decipher.final()]).toString('utf8');
    } catch {
      return '';
    }
  }

  public hashPassword(password: string): string {
    const salt = crypto.randomBytes(16).toString('hex');
    const derived = crypto.scryptSync(password, salt, 64).toString('hex');
    return `${salt}:${derived}`;
  }

  public verifyPassword(password: string, stored: string): boolean {
    const [salt, keyHex] = stored.split(':');
    if (!salt || !keyHex) return false;
    const derived = crypto.scryptSync(password, salt, 64);
    const keyBuf = Buffer.from(keyHex, 'hex');
    if (derived.length !== keyBuf.length) return false;
    return crypto.timingSafeEqual(derived, keyBuf);
  }

  public signAuthToken(payload: { sub: number; username: string; type: 'access' | 'refresh'; exp: number }): string {
    const body = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
    const sig = crypto.createHmac('sha256', this.secretKey).update(body).digest('base64url');
    return `${body}.${sig}`;
  }

  public verifyAuthToken(token: string): { sub: number; username: string; type: 'access' | 'refresh'; exp: number } | null {
    const parts = token.split('.');
    if (parts.length !== 2) return null;
    const [body, sig] = parts;
    const expected = crypto.createHmac('sha256', this.secretKey).update(body).digest('base64url');
    const a = Buffer.from(sig);
    const b = Buffer.from(expected);
    if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
    try {
      const parsed = JSON.parse(Buffer.from(body, 'base64url').toString('utf8'));
      if (typeof parsed.exp !== 'number' || parsed.exp < Math.floor(Date.now() / 1000)) return null;
      return parsed;
    } catch {
      return null;
    }
  }

  public signPreviewToken(sessionId: string, ttlSeconds = 3600): string {
    const exp = Math.floor(Date.now() / 1000) + ttlSeconds;
    const body = Buffer.from(JSON.stringify({ sid: sessionId, exp }), 'utf8').toString('base64url');
    const sig = crypto.createHmac('sha256', this.secretKey).update(`preview:${body}`).digest('base64url');
    return `${body}.${sig}`;
  }

  public verifyPreviewToken(token: string): string | null {
    const parts = String(token || '').trim().split('.');
    if (parts.length !== 2) return null;
    const [body, sig] = parts;
    const expected = crypto.createHmac('sha256', this.secretKey).update(`preview:${body}`).digest('base64url');
    const a = Buffer.from(sig);
    const b = Buffer.from(expected);
    if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
    try {
      const parsed = JSON.parse(Buffer.from(body, 'base64url').toString('utf8'));
      if (typeof parsed?.sid !== 'string' || typeof parsed?.exp !== 'number') return null;
      if (parsed.exp < Math.floor(Date.now() / 1000)) return null;
      return parsed.sid;
    } catch {
      return null;
    }
  }

  public deriveHmacKey(purpose: string): Buffer {
    return crypto.createHmac('sha256', this.secretKey).update(purpose).digest();
  }

  public getOrCreateSettings(sessionId: string): UserSettingsRecord {
    let cfg = this.state.settings[sessionId];
    if (!cfg) {
      cfg = {
        session_id: sessionId,
        operating_mode: 'auto',
        default_workbook_path: '',
        default_workbook_name: '',
        default_worksheet_name: 'Extracted_Data',
        separate_worksheet_per_doc: true,
        duplicate_handling: 'update_existing',
        create_missing_columns: true,
        auto_sync_desktop: true,
        auto_sync_online: true,
        excel_disconnected: false,
      };
      this.state.settings[sessionId] = cfg;
      this.scheduleSave();
    }
    return cfg;
  }

  public assertSafeFilePath(candidatePath: string): string {
    const resolved = path.resolve(candidatePath);
    const allowedRoots = [
      path.resolve(this.dataDir),
      path.resolve(process.cwd(), 'data'),
    ];
    for (const root of allowedRoots) {
      if (resolved === root || resolved.startsWith(root + path.sep)) {
        return resolved;
      }
    }
    throw new Error('Access denied: file path is outside the allowed workspace storage directory.');
  }

  public recoverInterruptedJobs(): number {
    let recovered = 0;
    const nowIso = new Date().toISOString();
    for (const job of this.state.jobs) {
      if (job.status === 'processing') {
        job.status = 'queued';
        job.current_stage = 'recovered_after_restart';
        job.heartbeat_at = nowIso;
        job.stages.push({
          stage: 'recovered_after_restart',
          status: 'running',
          message: 'Recovered interrupted background job automatically after server restart.',
          job_id: job.id,
          timestamp: nowIso,
        });
        const doc = this.state.documents.find((d) => d.id === job.document_id);
        if (doc && doc.status === 'processing') {
          doc.status = 'queued';
        }
        recovered += 1;
      }
    }
    if (recovered > 0) this.saveNow();
    return recovered;
  }
}

export function resolveSessionContext(
  store: PersistentStore,
  req: Request,
  res?: Response
): { sessionId: string; user: UserRecord | null } {
  const authHeader = String(req.headers.authorization || '');
  if (authHeader.startsWith('Bearer ')) {
    const token = authHeader.slice(7).trim();
    const payload = store.verifyAuthToken(token);
    if (payload && payload.type === 'access') {
      const user = store.state.users.find((u) => u.id === payload.sub) || null;
      if (user) {
        return { sessionId: `user_${user.id}`, user };
      }
    }
  }

  const cookieHeader = String(req.headers.cookie || '');
  const authCookieMatch = /(?:^|;\s*)excelflow_auth=([a-zA-Z0-9._-]{16,512})/.exec(cookieHeader);
  if (authCookieMatch && authCookieMatch[1]) {
    const payload = store.verifyAuthToken(authCookieMatch[1]);
    if (payload && payload.type === 'access') {
      const user = store.state.users.find((u) => u.id === payload.sub) || null;
      if (user) {
        return { sessionId: `user_${user.id}`, user };
      }
    }
  }

  const headerSid = String(req.headers['x-workspace-session'] || '').trim();
  if (headerSid && /^[a-zA-Z0-9_-]{8,80}$/.test(headerSid)) {
    return { sessionId: headerSid, user: null };
  }

  const match = /(?:^|;\s*)excelflow_sid=([a-zA-Z0-9_-]{8,80})/.exec(cookieHeader);
  if (match && match[1]) {
    return { sessionId: match[1], user: null };
  }

  const freshSid = `ws_${Date.now().toString(36)}_${crypto.randomBytes(6).toString('hex')}`;
  if (res) {
    res.setHeader(
      'Set-Cookie',
      `excelflow_sid=${freshSid}; Path=/; HttpOnly; SameSite=None; Secure; Partitioned; Max-Age=2592000`
    );
  }
  return { sessionId: freshSid, user: null };
}
