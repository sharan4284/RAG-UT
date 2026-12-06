import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import type {
  ExtractedDataRecord,
  PersistentStore,
  PipelineStageTimings,
  ProcessingJobRecord,
  RailwaySignalRecord,
  UnifiedSyncStatusRecord,
} from './store.ts';
import { parseUploadedDocument } from './documentParser.ts';
import {
  buildStructureAwareChunks,
  classifyDocumentDomain,
  extractDocumentMetadata,
  extractStructuredRecordsWithTelemetry,
  invalidateBm25Cache,
  mapSignalAspectAndStatus,
  runHybridRagQuery,
  validateExtractedDataset,
} from './ragEngine.ts';
import {
  cleanExtractedTables,
  enforceStrictPostExtractionCleaning,
  getCategoryDisplayLabel,
  sanitizeDocumentMetadata,
  sanitizeWideDatasetForExcel,
  sanitizeWorksheetTitleBanner,
} from './dataCleaner.ts';
import {
  buildUniqueWorksheetName,
  createOrEnsureWorkbook,
  type ExcelSkillStylingConfig,
  inspectWorkbook,
  MicrosoftGraphExcelClient,
  recordsToWideRows,
  type WorksheetTitleBanner,
  writeRowsToWorkbook,
} from './excelEngine.ts';
import { searchApprovedReferenceDatasets } from './datasetEngine.ts';
import {
  getApprovedColumnAliases,
  matchApprovedSkillsForDomain,
  selectSkillsForDocument,
} from './skillsEngine.ts';

export const CANONICAL_PROCESSING_STAGES = [
  'UPLOADED',
  'VALIDATING',
  'PROCESSING',
  'EXTRACTING',
  'VALIDATING DATA',
  'SYNCING TO EXCEL',
  'VERIFYING EXCEL',
  'COMPLETED',
] as const;

export function mapStageToCanonicalStage(stage: string): string {
  switch (stage) {
    case 'uploaded':
      return 'UPLOADED';
    case 'validating':
      return 'VALIDATING';
    case 'preprocessing':
    case 'reading':
    case 'ocr':
    case 'vision_analysis':
    case 'chunking':
    case 'embeddings':
    case 'vector_storage':
    case 'retrieval':
    case 'recovered_after_restart':
    case 'retrying':
      return 'PROCESSING';
    case 'table_extraction':
    case 'structured_extraction':
      return 'EXTRACTING';
    case 'validation':
      return 'VALIDATING DATA';
    case 'excel_mapping':
    case 'excel_writing':
    case 'workbook_saving':
      return 'SYNCING TO EXCEL';
    case 'cell_verification':
      return 'VERIFYING EXCEL';
    case 'completed':
      return 'COMPLETED';
    case 'error':
      return 'FAILED';
    default:
      return stage.toUpperCase();
  }
}

export type StageBroadcastFn = (event: {
  document_id: number;
  job_id: string;
  stage: string;
  canonical_stage: string;
  status: 'running' | 'completed' | 'failed' | 'needs_review';
  message: string;
  timestamp: string;
  data?: Record<string, unknown>;
}) => void;

export class BackgroundJobWorker {
  private readonly store: PersistentStore;
  private readonly graphClient: MicrosoftGraphExcelClient;
  private readonly broadcast: StageBroadcastFn;
  private running = false;
  private shuttingDown = false;
  private activeCount = 0;
  private readonly maxConcurrency: number;
  private pollTimer: NodeJS.Timeout | null = null;
  private recoveredJobsCount = 0;
  private startedAt = Date.now();
  private customStepHook?: (job: ProcessingJobRecord) => Promise<void>;

  constructor(params: {
    store: PersistentStore;
    graphClient: MicrosoftGraphExcelClient;
    broadcast?: StageBroadcastFn;
    maxConcurrency?: number;
    customStepHook?: (job: ProcessingJobRecord) => Promise<void>;
  }) {
    this.store = params.store;
    this.graphClient = params.graphClient;
    this.broadcast = params.broadcast || (() => {});
    this.maxConcurrency = params.maxConcurrency || 2;
    this.customStepHook = params.customStepHook;
  }

  public start(): void {
    if (this.running) return;
    this.running = true;
    this.shuttingDown = false;
    this.startedAt = Date.now();
    this.recoveredJobsCount = this.store.recoverInterruptedJobs();
    this.pollTimer = setInterval(() => {
      this.drainQueue();
    }, 150);
    this.drainQueue();
  }

  public async stop(timeoutMs = 5000): Promise<void> {
    this.shuttingDown = true;
    this.running = false;
    if (this.pollTimer) {
      clearInterval(this.pollTimer);
      this.pollTimer = null;
    }
    const deadline = Date.now() + timeoutMs;
    while (this.activeCount > 0 && Date.now() < deadline) {
      await new Promise((r) => setTimeout(r, 50));
    }
    this.store.saveNow();
  }

  public getTelemetry() {
    const mem = process.memoryUsage();
    const queued = this.store.state.jobs.filter((j) => j.status === 'queued').length;
    const processing = this.store.state.jobs.filter((j) => j.status === 'processing').length;
    return {
      status: this.running ? 'RUNNING' : 'STOPPED',
      queue_backend: 'persistent_disk_queue',
      concurrency: this.maxConcurrency,
      active_jobs: this.activeCount,
      queued_jobs: queued,
      processing_jobs: processing,
      recovered_jobs: this.recoveredJobsCount,
      uptime_seconds: Math.floor((Date.now() - this.startedAt) / 1000),
      memory_mb: Number((mem.rss / (1024 * 1024)).toFixed(1)),
    };
  }

  public enqueueDocumentJob(params: {
    documentId: number;
    sessionId: string;
    options?: ProcessingJobRecord['options'];
    idempotencyKey?: string;
  }): ProcessingJobRecord {
    const { documentId, sessionId, options = {} } = params;
    const idemKey =
      params.idempotencyKey ||
      crypto.createHash('sha1').update(`${sessionId}:${documentId}:${JSON.stringify(options)}`).digest('hex');

    const existingActive = this.store.state.jobs.find(
      (j) =>
        j.document_id === documentId &&
        j.session_id === sessionId &&
        (j.status === 'queued' || j.status === 'processing')
    );
    if (existingActive) return existingActive;

    const nowIso = new Date().toISOString();
    const job: ProcessingJobRecord = {
      id: `job_${Date.now().toString(36)}_${crypto.randomBytes(4).toString('hex')}`,
      document_id: documentId,
      session_id: sessionId,
      status: 'queued',
      current_stage: 'uploaded',
      canonical_stage: 'UPLOADED',
      sync_status: 'queued',
      progress_percent: 5,
      attempts: 0,
      max_attempts: 3,
      idempotency_key: idemKey,
      options,
      stages: [
        {
          stage: 'uploaded',
          canonical_stage: 'UPLOADED',
          status: 'completed',
          message: 'Document persisted to storage and queued for background RAG + Excel pipeline.',
          job_id: '',
          timestamp: nowIso,
        },
      ],
      error_message: '',
      created_at: nowIso,
      started_at: null,
      heartbeat_at: nowIso,
      completed_at: null,
    };
    job.stages[0].job_id = job.id;

    const doc = this.store.state.documents.find((d) => d.id === documentId);
    if (doc) {
      doc.status = 'queued';
      doc.sync_status = 'queued';
    }
    this.store.state.jobs.unshift(job);
    this.store.saveNow();
    this.broadcast({
      document_id: job.document_id,
      job_id: job.id,
      stage: 'uploaded',
      canonical_stage: 'UPLOADED',
      status: 'running',
      message: 'Document persisted to storage and queued for background RAG + Excel pipeline.',
      timestamp: nowIso,
      data: {
        progress_percent: job.progress_percent,
        sync_status: job.sync_status,
        canonical_stage: 'UPLOADED',
        job_status: 'queued',
      },
    });
    this.drainQueue();
    return job;
  }

  public async waitForJob(jobId: string, timeoutMs = 30000): Promise<ProcessingJobRecord | undefined> {
    const deadline = Date.now() + timeoutMs;
    while (Date.now() < deadline) {
      const job = this.store.state.jobs.find((j) => j.id === jobId);
      if (!job) return undefined;
      if (job.status === 'completed' || job.status === 'failed' || job.status === 'cancelled') {
        return job;
      }
      await new Promise((r) => setTimeout(r, 40));
    }
    return this.store.state.jobs.find((j) => j.id === jobId);
  }

  private drainQueue(): void {
    if (this.shuttingDown) return;
    while (this.activeCount < this.maxConcurrency) {
      const next = [...this.store.state.jobs]
        .reverse()
        .find((j) => j.status === 'queued');
      if (!next) break;
      next.status = 'processing';
      next.attempts += 1;
      next.started_at = next.started_at || new Date().toISOString();
      next.heartbeat_at = new Date().toISOString();
      this.store.saveNow();
      this.activeCount += 1;

      this.executeJob(next)
        .catch(() => {})
        .finally(() => {
          this.activeCount -= 1;
          this.drainQueue();
        });
    }
  }

  private recordStage(
    job: ProcessingJobRecord,
    stage: string,
    status: 'running' | 'completed' | 'failed' | 'needs_review',
    message: string,
    progressPercent: number,
    syncStatus?: string,
    extraData?: Record<string, unknown>
  ): void {
    const ts = new Date().toISOString();
    const canonicalStage = mapStageToCanonicalStage(stage);
    job.current_stage = stage;
    job.canonical_stage = canonicalStage;
    job.progress_percent = progressPercent;
    job.heartbeat_at = ts;
    if (syncStatus) job.sync_status = syncStatus;
    job.stages.push({ stage, canonical_stage: canonicalStage, status, message, job_id: job.id, timestamp: ts });
    this.store.scheduleSave();
    this.broadcast({
      document_id: job.document_id,
      job_id: job.id,
      stage,
      canonical_stage: canonicalStage,
      status,
      message,
      timestamp: ts,
      data: {
        progress_percent: progressPercent,
        sync_status: job.sync_status,
        canonical_stage: canonicalStage,
        ...(extraData || {}),
      },
    });
  }

  private upsertSyncStatus(rec: Omit<UnifiedSyncStatusRecord, 'id' | 'updated_at'>): UnifiedSyncStatusRecord {
    const nowIso = new Date().toISOString();
    const existing = this.store.state.syncStatuses.find(
      (s) => s.document_id === rec.document_id && s.destination === rec.destination && s.session_id === rec.session_id
    );
    if (existing) {
      Object.assign(existing, rec, { updated_at: nowIso });
      this.store.scheduleSave();
      return existing;
    }
    const created: UnifiedSyncStatusRecord = {
      id: this.store.nextId('syncStatus'),
      ...rec,
      updated_at: nowIso,
    };
    this.store.state.syncStatuses.unshift(created);
    this.store.scheduleSave();
    return created;
  }

  private async executeJob(job: ProcessingJobRecord): Promise<void> {
    const t0 = performance.now();
    const doc = this.store.state.documents.find((d) => d.id === job.document_id);
    if (!doc) {
      job.status = 'failed';
      job.error_message = 'Document record not found.';
      this.store.saveNow();
      return;
    }
    doc.status = 'processing';
    doc.sync_status = 'processing';
    doc.error_message = '';

    try {
      if (this.customStepHook) {
        await this.customStepHook(job);
      }

      this.recordStage(job, 'validating', 'completed', `Validated ${doc.filename} (${(doc.file_size / 1024).toFixed(1)} KB).`, 10);
      this.recordStage(job, 'reading', 'running', `Parsing ${doc.file_type.toUpperCase()} structure with multimodal & OCR extractors...`, 18);

      let parseTimer: ReturnType<typeof setTimeout> | undefined;
      const parsed = await Promise.race([
        parseUploadedDocument({
          documentId: doc.id,
          filePath: doc.stored_path,
          filename: doc.filename,
          outputsDir: this.store.outputsDir,
          pdfPassword: job.options.pdf_password,
        }),
        new Promise<never>((_, reject) => {
          parseTimer = setTimeout(() => {
            reject(new Error(`Document parsing timed out after 120s for ${doc.filename}`));
          }, 120000);
        }),
      ]).finally(() => {
        if (parseTimer) clearTimeout(parseTimer);
      });

      if (job.status === 'cancelled') return;

      // Clean previous extraction artifacts for idempotent reprocessing
      this.store.state.tables = this.store.state.tables.filter((t) => t.document_id !== doc.id);
      this.store.state.records = this.store.state.records.filter((r) => r.document_id !== doc.id);
      this.store.state.signals = this.store.state.signals.filter((s) => s.document_id !== doc.id);
      this.store.state.diagrams = this.store.state.diagrams.filter((d) => d.document_id !== doc.id);
      this.store.state.ragChunks = this.store.state.ragChunks.filter((c) => c.document_id !== doc.id);

      doc.content_hash = parsed.contentHash;
      const dupDoc = this.store.state.documents.find(
        (d) => d.id !== doc.id && d.session_id === doc.session_id && d.content_hash === parsed.contentHash
      );
      doc.duplicate_of_document_id = dupDoc ? dupDoc.id : null;
      doc.page_count = Math.max(1, parsed.pages.length);
      doc.failed_pages = parsed.failedPages;
      this.store.state.documentPages[String(doc.id)] = parsed.pages;

      if (parsed.imageQuality) {
        doc.image_quality = {
          is_low_resolution: parsed.imageQuality.is_low_resolution,
          is_blurry: parsed.imageQuality.is_blurry,
          warnings: parsed.imageQuality.warnings,
        };
      }
      const timings: PipelineStageTimings = {
        preprocessing_ms: parsed.timings.preprocessing_ms,
        ocr_ms: parsed.timings.ocr_ms,
        vision_ms: parsed.timings.vision_ms,
        table_reconstruction_ms: parsed.timings.table_reconstruction_ms,
      };
      doc.stage_timings_ms = timings;
      job.stage_timings_ms = timings;

      this.recordStage(
        job,
        'preprocessing',
        parsed.imageQuality?.warnings.length ? 'needs_review' : 'completed',
        parsed.imageQuality?.warnings.length
          ? `Image preprocessed (${timings.preprocessing_ms}ms): ${parsed.imageQuality.warnings[0]}`
          : `Document preprocessed cleanly (${timings.preprocessing_ms}ms).`,
        22,
        undefined,
        { stage_timings_ms: timings, image_quality: doc.image_quality }
      );
      this.recordStage(job, 'reading', 'completed', `Read ${doc.page_count} page(s) cleanly.`, 26);
      const usedLocalOcr = parsed.pages.some((p) => /tesseract/i.test(p.ocr_engine || ''));
      this.recordStage(
        job,
        'ocr',
        'completed',
        `${usedLocalOcr ? 'Local Tesseract OCR' : 'Text extractor'} completed (${parsed.pages.reduce((s, p) => s + p.word_count, 0)} words in ${timings.ocr_ms}ms).`,
        34,
        undefined,
        { stage_timings_ms: timings }
      );

      const rawTables = parsed.tables.map((t) => ({
        id: this.store.nextId('table'),
        document_id: doc.id,
        ...t,
      }));
      const cleanedTblRes = cleanExtractedTables(rawTables);
      const storedTables = cleanedTblRes.tables;
      this.store.state.tables.push(...storedTables);
      doc.tables_detected = storedTables.length;
      this.recordStage(
        job,
        'table_extraction',
        'completed',
        `Detected ${storedTables.length} structured table(s) (${timings.table_reconstruction_ms}ms).`,
        42,
        undefined,
        { stage_timings_ms: timings }
      );

      const storedDiagrams = parsed.diagrams.map((d) => ({
        id: this.store.nextId('diagram'),
        document_id: doc.id,
        ...d,
      }));
      this.store.state.diagrams.push(...storedDiagrams);

      const storedSignals: RailwaySignalRecord[] = [];
      const nowIso = new Date().toISOString();
      for (const sa of parsed.signalAnalyses) {
        for (const h of sa.result.heads) {
          const mapped = mapSignalAspectAndStatus(h.visible_light_color, h.illumination_status);
          storedSignals.push({
            id: this.store.nextId('signal'),
            document_id: doc.id,
            session_id: doc.session_id,
            signal_head_number: h.signal_head_number,
            signal_id: h.signal_id,
            signal_type: h.signal_type,
            signal_aspect: h.signal_aspect || mapped.signal_aspect,
            signal_status: h.signal_status || mapped.signal_status,
            indicators: h.indicators || '',
            annotations: h.annotations || '',
            ...(h.route_indication ? { route_indication: h.route_indication } : {}),
            ...(h.subsidiary_signal ? { subsidiary_signal: h.subsidiary_signal } : {}),
            ...(h.recommended_speed_kmh !== undefined ? { recommended_speed_kmh: h.recommended_speed_kmh } : {}),
            ...(h.alert_level ? { alert_level: h.alert_level } : {}),
            ...(h.marker_plates?.length ? { marker_plates: h.marker_plates } : {}),
            ...(h.location ? { location: h.location } : {}),
            ...(h.direction ? { direction: h.direction } : {}),
            ...(h.remarks ? { remarks: h.remarks } : {}),
            visible_light_color: h.visible_light_color,
            illumination_status: h.illumination_status,
            light_position: h.light_position,
            number_of_visible_aspects: h.number_of_visible_aspects,
            confidence_score: h.confidence_score,
            verification_status: 'REVIEW_REQUIRED',
            extracted_text: h.extracted_text,
            image_url: sa.imageUrl,
            image_width: sa.result.image_width,
            image_height: sa.result.image_height,
            bbox: h.bbox,
            detected_lenses: h.detected_lenses,
            detected_boards: h.detected_boards,
            safety_notice: h.safety_notice,
            created_at: nowIso,
          });
        }
      }
      this.store.state.signals.push(...storedSignals);
      doc.signals_detected = storedSignals.length;
      this.recordStage(
        job,
        'vision_analysis',
        storedSignals.length > 0 ? 'needs_review' : 'completed',
        storedSignals.length > 0
          ? `Vision detected ${storedSignals.length} railway signal head(s) (${storedSignals.map((s) => s.visible_light_color).join(', ')}) in ${timings.vision_ms}ms.`
          : `Vision inspected ${storedDiagrams.length} diagram(s) (${timings.vision_ms}ms).`,
        52,
        undefined,
        { stage_timings_ms: timings }
      );

      // Classify domain + build structure-aware chunks + 384-d embeddings
      const fullText = parsed.pages.map((p) => p.text).join('\n');
      doc.domain = classifyDocumentDomain(doc.filename, fullText, storedSignals.length);
      const extractedDocMetadata = sanitizeDocumentMetadata(
        extractDocumentMetadata({
          domain: doc.domain,
          keyValues: parsed.keyValues,
          pages: parsed.pages,
        })
      );
      if (Object.keys(extractedDocMetadata).length > 0) {
        doc.document_metadata = extractedDocMetadata;
      }

      const chunks = buildStructureAwareChunks({
        documentId: doc.id,
        sessionId: doc.session_id,
        filename: doc.filename,
        pages: parsed.pages,
        tables: storedTables,
        signals: storedSignals,
      });
      this.recordStage(job, 'chunking', 'completed', `Created ${chunks.length} structure-aware chunk(s).`, 60);
      this.recordStage(job, 'embeddings', 'completed', `Generated ${chunks.length} local 384-d normalized embeddings.`, 66);

      this.store.state.ragChunks.push(...chunks);
      invalidateBm25Cache(doc.session_id);
      this.recordStage(job, 'vector_storage', 'completed', `Persisted ${chunks.length} vectors to local index.`, 72);

      // Grounded contextual retrieval log
      const tRag0 = performance.now();
      const seedQuery =
        storedSignals.length > 0
          ? 'railway signal visible light color aspect confidence verification'
          : job.options.target_fields || `${doc.domain.replace(/_/g, ' ')} key values tables totals`;
      const retrievalRes = runHybridRagQuery({
        sessionId: doc.session_id,
        chunks,
        query: seedQuery,
        topK: 4,
        scopeKey: `doc_${doc.id}`,
      });
      const refCategory =
        doc.domain === 'railway_signalling'
          ? 'railway_signal'
          : doc.domain === 'cost_sheet'
            ? 'cost_dataset'
            : undefined;
      const referenceHits = searchApprovedReferenceDatasets({
        store: this.store,
        sessionId: doc.session_id,
        query: seedQuery,
        category: refCategory,
        topK: 4,
      });
      timings.rag_retrieval_ms = Number((performance.now() - tRag0).toFixed(1));

      // Autonomous Multi-Skill Selection
      const skillSelection = selectSkillsForDocument({
        store: this.store,
        sessionId: doc.session_id,
        fileType: doc.file_type,
        domain: doc.domain,
        tablesCount: storedTables.length,
        signalsCount: storedSignals.length,
        usedOcr: usedLocalOcr,
        referenceHitsCount: referenceHits.length,
      });
      doc.skills_applied = skillSelection.selected_skill_ids;
      job.skills_applied = skillSelection.selected_skill_ids;

      this.store.state.ragLogs.unshift({
        id: this.store.nextId('ragLog'),
        document_id: doc.id,
        session_id: doc.session_id,
        query_text: seedQuery,
        retrieval_strategy: retrievalRes.retrieval_strategy,
        analysis_provider: retrievalRes.analysis_provider,
        retrieved_count: retrievalRes.retrieved_count + referenceHits.length,
        context_summary: `${retrievalRes.grounded_answer.slice(0, 220)}${referenceHits.length > 0 ? ` | Approved dataset refs: ${referenceHits.map((r) => r.dataset_name).join(', ')}` : ''}`,
        created_at: new Date().toISOString(),
      });
      this.recordStage(
        job,
        'retrieval',
        'completed',
        `Hybrid BM25+Cosine RRF retrieved ${retrievalRes.retrieved_count} doc chunk(s) + ${referenceHits.length} approved reference chunk(s); selected ${skillSelection.selected_skill_ids.length} skill(s).`,
        78,
        undefined,
        { skills_applied: skillSelection.selected_skill_ids, stage_timings_ms: timings }
      );

      // Structured extraction & quality control validation
      const tExt0 = performance.now();
      const columnAliasMap = getApprovedColumnAliases(this.store, doc.session_id, doc.domain);
      const { records: rawExtracted, telemetry: cleaningTelemetry } = extractStructuredRecordsWithTelemetry({
        documentId: doc.id,
        sessionId: doc.session_id,
        filename: doc.filename,
        domain: doc.domain,
        pages: parsed.pages,
        tables: storedTables,
        signals: storedSignals,
        targetFields: job.options.target_fields,
        referenceHits,
        keyValues: parsed.keyValues,
        columnAliasMap,
        nextRecordId: () => this.store.nextId('record'),
      });
      timings.extraction_ms = Number((performance.now() - tExt0).toFixed(1));
      if (
        (job.status as string) === 'cancelled' ||
        !this.store.state.documents.some((d) => d.id === doc.id && d.session_id === doc.session_id)
      ) {
        return;
      }
      const strictPostClean = enforceStrictPostExtractionCleaning({
        records: rawExtracted,
        metadata: doc.document_metadata,
      });
      const extracted = strictPostClean.records;
      if (Object.keys(strictPostClean.metadata).length > 0) {
        doc.document_metadata = strictPostClean.metadata;
      }
      this.store.state.records.push(...extracted);
      doc.records_extracted = extracted.length;
      doc.cleaning_report = {
        ...cleaningTelemetry,
        artifacts_removed_count:
          cleaningTelemetry.artifacts_removed_count +
          cleanedTblRes.artifactsRemoved +
          strictPostClean.report.artifacts_removed_count,
        repeated_headers_removed_count:
          cleaningTelemetry.repeated_headers_removed_count + cleanedTblRes.repeatedHeadersRemoved,
        noise_rows_removed_count:
          cleaningTelemetry.noise_rows_removed_count +
          cleanedTblRes.noiseRowsRemoved +
          strictPostClean.report.rows_removed,
        duplicates_removed_count:
          cleaningTelemetry.duplicates_removed_count + strictPostClean.report.duplicates_removed_count,
      };
      this.recordStage(
        job,
        'structured_extraction',
        'completed',
        `Cleaned & structured ${extracted.length} field record(s) [${cleaningTelemetry.category_label}; ${doc.cleaning_report.artifacts_removed_count} noise artifact(s) removed, ${doc.cleaning_report.duplicates_removed_count} duplicate(s) stripped] in ${timings.extraction_ms}ms.`,
        83
      );

      const tVal0 = performance.now();
      const qualityReport = validateExtractedDataset({
        records: extracted,
        tables: storedTables,
        keyValues: parsed.keyValues,
        imageWarnings: parsed.imageQuality?.warnings || [],
      });
      timings.validation_ms = Number((performance.now() - tVal0).toFixed(1));
      doc.quality_report = qualityReport;

      const reviewCount = extracted.filter((r) => r.validation_status === 'needs_review').length;
      this.recordStage(
        job,
        'validation',
        reviewCount > 0 || qualityReport.warnings.length > 0 ? 'needs_review' : 'completed',
        reviewCount > 0 || qualityReport.warnings.length > 0
          ? `Quality control flagged ${reviewCount} review item(s) across ${extracted.length} records (Confidence ${Math.round(qualityReport.overall_confidence * 100)}%).`
          : `All ${extracted.length} extracted record(s) passed quality checks (${Math.round(qualityReport.overall_confidence * 100)}% confidence).`,
        87,
        undefined,
        { quality_report: qualityReport, stage_timings_ms: timings }
      );

      // Automatic Excel Sync (Local/Desktop Workbook + Optional Microsoft Excel Online)
      const cfg = this.store.getOrCreateSettings(doc.session_id);
      const effectiveMode = (job.options.operating_mode || cfg.operating_mode || 'auto') as 'auto' | 'review';

      if (effectiveMode === 'review') {
        doc.sync_status = 'awaiting_review';
        this.recordStage(job, 'excel_mapping', 'completed', 'Review mode active — awaiting user approval before Excel sync.', 95, 'awaiting_review');
      } else {
        const tMap0 = performance.now();
        const { headers: rawWideHeaders, rows: rawWideRows } = recordsToWideRows(extracted);
        // Build cell warning notes keyed by rowIdx:fieldName matching recordsToWideRows row order
        const rowGroupOrder: string[] = [];
        const seenGroups = new Set<string>();
        for (const rec of extracted) {
          if (rec.validation_status === 'rejected') continue;
          const gid = rec.row_group_id || `rec_${rec.id}`;
          if (!seenGroups.has(gid)) {
            seenGroups.add(gid);
            rowGroupOrder.push(gid);
          }
        }
        const rawCellWarnings: Record<string, string> = {};
        for (const rec of extracted) {
          if (rec.validation_note && rec.validation_status === 'needs_review') {
            const gid = rec.row_group_id || `rec_${rec.id}`;
            const rowIdx = rowGroupOrder.indexOf(gid);
            if (rowIdx >= 0) {
              rawCellWarnings[`${rowIdx}:${rec.field_name.trim() || 'Field'}`] = rec.validation_note;
            }
          }
        }
        const catLabel = getCategoryDisplayLabel(doc.domain);
        const stemTitle = path
          .basename(doc.filename, path.extname(doc.filename))
          .replace(/[_-]+/g, ' ')
          .trim()
          .toUpperCase()
          .slice(0, 48);
        const cleanMetaForBanner = sanitizeDocumentMetadata(doc.document_metadata);
        const rawTitleBanner: WorksheetTitleBanner = {
          title: `${catLabel.toUpperCase()} — ${stemTitle || 'EXTRACTED REPORT'}`,
          documentName: doc.filename,
          category: catLabel,
          subtitle:
            cleanMetaForBanner['Invoice Number']
              ? `Invoice: ${cleanMetaForBanner['Invoice Number']}`
              : cleanMetaForBanner['Reference Number']
                ? `Ref: ${cleanMetaForBanner['Reference Number']}`
                : undefined,
        };
        const sanitizedExcel = sanitizeWideDatasetForExcel({
          headers: rawWideHeaders,
          rows: rawWideRows,
          cellWarnings: rawCellWarnings,
          titleBanner: rawTitleBanner,
        });
        const wideRows = sanitizedExcel.rows;
        const cellWarnings = sanitizedExcel.cellWarnings;
        const titleBanner = sanitizeWorksheetTitleBanner(sanitizedExcel.titleBanner);

        const approvedSkills = matchApprovedSkillsForDomain(this.store, doc.session_id, doc.domain);
        const matchedSkill = skillSelection.matched_template_skill || approvedSkills[0];
        let sourceHeaders = sanitizedExcel.headers;
        let skillStyling: ExcelSkillStylingConfig | undefined;
        if (matchedSkill) {
          const preferredOrder = matchedSkill.columns.map((c) => c.header.toLowerCase());
          sourceHeaders = [...sourceHeaders].sort((a, b) => {
            const ia = preferredOrder.indexOf(a.toLowerCase());
            const ib = preferredOrder.indexOf(b.toLowerCase());
            if (ia >= 0 && ib >= 0) return ia - ib;
            if (ia >= 0) return -1;
            if (ib >= 0) return 1;
            return 0;
          });
          const numFmts: Record<string, string> = {};
          for (const col of matchedSkill.columns) {
            if (col.num_fmt) numFmts[col.header.toLowerCase()] = col.num_fmt;
          }
          skillStyling = {
            header_fill: matchedSkill.formatting_rules?.header_fill,
            freeze_row: matchedSkill.formatting_rules?.freeze_row,
            auto_filter: matchedSkill.formatting_rules?.auto_filter,
            column_num_fmts: numFmts,
          };
        }
        timings.excel_mapping_ms = Number((performance.now() - tMap0).toFixed(1));
        this.recordStage(
          job,
          'excel_mapping',
          'completed',
          matchedSkill
            ? `Mapped ${sourceHeaders.length} column(s) across ${wideRows.length} row(s) using approved Excel skill "${matchedSkill.name}" (v${matchedSkill.version}).`
            : `Mapped ${sourceHeaders.length} column(s) across ${wideRows.length} row(s).`,
          90
        );

        let anySynced = false;
        const onlineConn = this.store.state.onlineConnections[doc.session_id];
        const onlineEnabled = Boolean(cfg.auto_sync_online && onlineConn?.selected_item_id);
        let onlineAttempted = false;
        let onlineSucceeded = false;

        // Destination 1 (PRIMARY CLOUD): Microsoft Excel Online (Microsoft Graph API v1.0)
        if (onlineEnabled && onlineConn) {
          onlineAttempted = true;
          const baseOnlineSheet = job.options.worksheet_name || onlineConn.selected_worksheet_name || 'Extracted_Data';
          let targetOnlineSheet = baseOnlineSheet;
          if (cfg.separate_worksheet_per_doc) {
            const isDefaultSheet =
              !doc.destination_worksheet ||
              doc.destination_worksheet === 'Extracted_Data' ||
              doc.destination_worksheet === 'Sheet1' ||
              doc.destination_worksheet === onlineConn.selected_worksheet_name;
            if (!isDefaultSheet && doc.destination_workbook === onlineConn.selected_workbook_name) {
              targetOnlineSheet = doc.destination_worksheet;
            } else {
              const onlineSheets = await this.graphClient
                .listWorksheets(doc.session_id, onlineConn.selected_item_id, onlineConn.selected_drive_id)
                .catch(() => []);
              const existingNames = onlineSheets.map((s: any) => String(s.name || ''));
              const customPref =
                job.options.worksheet_name &&
                job.options.worksheet_name !== 'Extracted_Data' &&
                job.options.worksheet_name !== 'Sheet1' &&
                job.options.worksheet_name !== onlineConn.selected_worksheet_name
                  ? job.options.worksheet_name
                  : null;
              targetOnlineSheet = buildUniqueWorksheetName({
                existingSheets: existingNames,
                domain: doc.domain,
                filename: doc.filename,
                preferredName: customPref || matchedSkill?.worksheet_prefix || null,
              });
            }
          }

          this.recordStage(
            job,
            'excel_writing',
            'running',
            `Syncing ${wideRows.length} row(s) to Microsoft Excel Online (${onlineConn.selected_workbook_name} [${targetOnlineSheet}]) via Graph API...`,
            92
          );
          const onlineRes = await this.graphClient.syncRowsToOnlineWorkbook({
            sessionId: doc.session_id,
            sourceHeaders,
            rows: wideRows,
            worksheetNameOverride: targetOnlineSheet,
            duplicateHandling: cfg.duplicate_handling,
            createMissingColumns: cfg.create_missing_columns,
          });

          onlineSucceeded = onlineRes.status === 'SYNCED' && onlineRes.verified;
          this.recordStage(
            job,
            'excel_writing',
            onlineSucceeded ? 'completed' : 'failed',
            onlineSucceeded
              ? `Microsoft Graph wrote ${onlineRes.rows_synced} new / ${onlineRes.rows_updated} updated row(s) (${onlineRes.duplicates_skipped} duplicates skipped) to ${onlineRes.workbook_name} [${onlineRes.worksheet_name}].`
              : `Microsoft Graph sync failed: ${onlineRes.error || onlineRes.verification_details}`,
            94
          );
          this.recordStage(
            job,
            'workbook_saving',
            onlineSucceeded ? 'completed' : 'failed',
            onlineSucceeded
              ? `Persisted workbook session on OneDrive/SharePoint (${onlineRes.target_range || onlineRes.worksheet_name}).`
              : `Workbook save not confirmed: ${onlineRes.error || 'Graph API failure'}`,
            96
          );
          this.recordStage(
            job,
            'cell_verification',
            onlineSucceeded ? 'completed' : 'failed',
            onlineRes.verification_details || onlineRes.error || 'Microsoft Graph read-back verification failed.',
            98,
            onlineSucceeded ? 'synchronized' : 'failed'
          );

          this.store.state.audits.unshift({
            id: this.store.nextId('audit'),
            session_id: doc.session_id,
            document_id: doc.id,
            workbook_name: onlineRes.workbook_name || onlineConn.selected_workbook_name,
            file_path: `graph://onedrive/${onlineConn.selected_item_id}`,
            worksheet_name: onlineRes.worksheet_name,
            engine_used: 'microsoft_graph_excel_online',
            rows_added: onlineRes.rows_synced,
            rows_updated: onlineRes.rows_updated,
            duplicates_skipped: onlineRes.duplicates_skipped,
            status: onlineSucceeded ? 'synchronized' : 'failed',
            verification_details: onlineRes.verification_details || '',
            error_message: onlineRes.error || '',
            created_at: new Date().toISOString(),
          });

          this.upsertSyncStatus({
            session_id: doc.session_id,
            document_id: doc.id,
            destination: 'online',
            target_workbook: onlineRes.workbook_name || onlineConn.selected_workbook_name,
            target_worksheet: onlineRes.worksheet_name,
            target_range: onlineRes.target_range || '',
            status: onlineSucceeded ? 'SYNCED' : 'FAILED',
            rows_synced: onlineRes.rows_synced,
            rows_updated: onlineRes.rows_updated,
            duplicates_skipped: onlineRes.duplicates_skipped,
            verified: onlineRes.verified,
            verification_details: onlineRes.verification_details,
            latency_ms: onlineRes.latency_ms,
            last_error: onlineRes.error || '',
            last_synced_at: onlineSucceeded ? new Date().toISOString() : null,
          });

          doc.rows_inserted = onlineRes.rows_synced + onlineRes.rows_updated;
          doc.destination_workbook = onlineRes.workbook_name || onlineConn.selected_workbook_name;
          doc.destination_worksheet = onlineRes.worksheet_name;
          doc.destination_path = `graph://onedrive/${onlineConn.selected_item_id}`;
          doc.engine_used = 'microsoft_graph_excel_online';
          doc.sync_status = onlineSucceeded ? 'synchronized' : 'failed';
          doc.error_message = onlineSucceeded
            ? ''
            : onlineRes.error || onlineRes.verification_details || 'Microsoft Excel Online sync failed.';
          for (const rec of extracted) {
            rec.synced_to_excel = onlineSucceeded;
          }
          anySynced = onlineSucceeded;
        }

        // Destination 2 (LOCAL BACKUP .xlsx): Optional server-side backup workbook
        if (cfg.auto_sync_desktop !== false && !cfg.excel_disconnected) {
          const defaultPath = path.join(this.store.workbooksDir, `${doc.session_id}_ExcelFlow_Auto_Output.xlsx`);
          let activeWb = this.store.state.workbooks.find(
            (w) => w.session_id === doc.session_id && w.is_active
          );
          if (!activeWb) {
            const insp = await createOrEnsureWorkbook(defaultPath, cfg.default_worksheet_name || 'Extracted_Data');
            activeWb = this.store.state.workbooks.find(
              (w) => w.session_id === doc.session_id && (w.is_active || w.file_path === defaultPath)
            );
            if (!activeWb) {
              activeWb = {
                id: this.store.nextId('workbook'),
                session_id: doc.session_id,
                workbook_name: 'ExcelFlow_Auto_Output.xlsx',
                file_path: defaultPath,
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
              this.store.state.workbooks.push(activeWb);
              cfg.default_workbook_path = defaultPath;
              cfg.default_workbook_name = activeWb.workbook_name;
            }
          }

          const targetPath = job.options.workbook_path || activeWb.file_path;
          const baseSheet = job.options.worksheet_name || activeWb.default_worksheet || 'Extracted_Data';
          let targetSheet = baseSheet;
          if (cfg.separate_worksheet_per_doc) {
            const sameLocalWb =
              (doc.destination_path && path.resolve(doc.destination_path) === path.resolve(targetPath)) ||
              doc.destination_workbook === activeWb.workbook_name;
            const isDefaultSheet =
              !doc.destination_worksheet ||
              doc.destination_worksheet === 'Extracted_Data' ||
              doc.destination_worksheet === 'Sheet1' ||
              doc.destination_worksheet === activeWb.default_worksheet;
            if (!isDefaultSheet && sameLocalWb) {
              targetSheet = doc.destination_worksheet;
            } else {
              const preInsp = fs.existsSync(targetPath)
                ? await inspectWorkbook(targetPath).catch(() => null)
                : null;
              const existingNames = preInsp ? preInsp.sheets.map((s) => s.sheet_name) : [];
              const customPref =
                job.options.worksheet_name &&
                job.options.worksheet_name !== 'Extracted_Data' &&
                job.options.worksheet_name !== 'Sheet1' &&
                job.options.worksheet_name !== activeWb.default_worksheet
                  ? job.options.worksheet_name
                  : null;
              targetSheet = buildUniqueWorksheetName({
                existingSheets: existingNames,
                domain: doc.domain,
                filename: doc.filename,
                preferredName: customPref || matchedSkill?.worksheet_prefix || null,
              });
            }
          }

          if (!onlineAttempted) {
            this.recordStage(job, 'excel_writing', 'running', `Writing ${wideRows.length} row(s) to local backup workbook ${activeWb.workbook_name} [${targetSheet}]...`, 92);
          }
          const tWrite0 = performance.now();
          let writeRes = await writeRowsToWorkbook({
            filePath: targetPath,
            worksheetName: targetSheet,
            sourceHeaders,
            rows: wideRows,
            duplicateHandling: cfg.duplicate_handling,
            createMissingColumns: cfg.create_missing_columns,
            skillStyling,
            cellWarnings,
            titleBanner,
          });
          if (!writeRes.verified) {
            writeRes = await writeRowsToWorkbook({
              filePath: targetPath,
              worksheetName: targetSheet,
              sourceHeaders,
              rows: wideRows,
              duplicateHandling: cfg.duplicate_handling,
              createMissingColumns: cfg.create_missing_columns,
              skillStyling,
              cellWarnings,
              titleBanner,
            });
          }
          timings.excel_writing_ms = Number((performance.now() - tWrite0).toFixed(1));
          if (!onlineAttempted) {
            this.recordStage(
              job,
              'excel_writing',
              writeRes.verified ? 'completed' : 'failed',
              writeRes.verified
                ? `Wrote ${writeRes.rows_added} new / ${writeRes.rows_updated} updated row(s) to ${targetSheet}.`
                : `Excel write failed for ${targetSheet}: ${writeRes.error_message || writeRes.verification_details}`,
              94
            );
            this.recordStage(
              job,
              'workbook_saving',
              writeRes.verified ? 'completed' : 'failed',
              writeRes.verified
                ? `Atomically saved workbook ${activeWb.workbook_name}.`
                : `Workbook save verification failed for ${activeWb.workbook_name}.`,
              96
            );
            this.recordStage(job, 'cell_verification', writeRes.verified ? 'completed' : 'failed', writeRes.verification_details, 98);
          }

          const tVer0 = performance.now();
          const updatedInsp = await inspectWorkbook(targetPath, targetSheet);
          timings.verification_ms = Number((performance.now() - tVer0).toFixed(1));
          activeWb.sheets_json = JSON.stringify(updatedInsp.sheets);
          activeWb.total_rows_inserted += writeRes.rows_added;
          activeWb.last_saved_at = new Date().toISOString();

          // Never override Microsoft Excel Online status/failure with local backup status
          if (!onlineAttempted) {
            doc.rows_inserted = writeRes.rows_added + writeRes.rows_updated;
            doc.destination_workbook = activeWb.workbook_name;
            doc.destination_worksheet = targetSheet;
            doc.destination_path = targetPath;
            doc.engine_used = 'local_backup_xlsx';
            doc.sync_status = writeRes.verified ? 'synchronized' : 'failed';
            if (!writeRes.verified) {
              doc.error_message = writeRes.error_message || writeRes.verification_details || 'Workbook write verification failed.';
            }
            anySynced = writeRes.verified;
            for (const rec of extracted) {
              rec.synced_to_excel = writeRes.verified;
            }
          }

          this.store.state.audits.unshift({
            id: this.store.nextId('audit'),
            session_id: doc.session_id,
            document_id: doc.id,
            workbook_name: activeWb.workbook_name,
            file_path: targetPath,
            worksheet_name: targetSheet,
            engine_used: 'local_backup_xlsx',
            rows_added: writeRes.rows_added,
            rows_updated: writeRes.rows_updated,
            duplicates_skipped: writeRes.duplicates_skipped,
            status: writeRes.verified ? 'synchronized' : 'failed',
            verification_details: writeRes.verification_details,
            error_message: writeRes.error_message || '',
            created_at: new Date().toISOString(),
          });

          this.upsertSyncStatus({
            session_id: doc.session_id,
            document_id: doc.id,
            destination: 'desktop',
            target_workbook: activeWb.workbook_name,
            target_worksheet: targetSheet,
            status: writeRes.verified ? 'SYNCED' : 'FAILED',
            rows_synced: writeRes.rows_added,
            rows_updated: writeRes.rows_updated,
            duplicates_skipped: writeRes.duplicates_skipped,
            verified: writeRes.verified,
            verification_details: writeRes.verification_details,
            last_error: writeRes.error_message || '',
            last_synced_at: writeRes.verified ? new Date().toISOString() : null,
          });
        }

        if (!anySynced && doc.sync_status === 'processing') {
          doc.sync_status = onlineAttempted ? 'failed' : 'pending';
        }
      }

      if (
        (job.status as string) === 'cancelled' ||
        !this.store.state.documents.some((d) => d.id === doc.id && d.session_id === doc.session_id)
      ) {
        return;
      }
      doc.status = 'completed';
      doc.processing_time_ms = Number((performance.now() - t0).toFixed(2));
      timings.total_ms = doc.processing_time_ms;
      doc.stage_timings_ms = timings;
      job.stage_timings_ms = timings;
      doc.completed_at = new Date().toISOString();
      job.status = 'completed';
      job.completed_at = doc.completed_at;
      this.recordStage(
        job,
        'completed',
        'completed',
        `Completed in ${doc.processing_time_ms}ms (${doc.records_extracted} records, ${doc.signals_detected} signals, sync: ${doc.sync_status}).`,
        100,
        doc.sync_status,
        {
          skills_applied: doc.skills_applied,
          stage_timings_ms: doc.stage_timings_ms,
          quality_report: doc.quality_report,
          image_quality: doc.image_quality,
          destination_worksheet: doc.destination_worksheet,
          destination_workbook: doc.destination_workbook,
        }
      );
      this.store.saveNow();
    } catch (err: any) {
      const msg = String(err?.message || err);
      const isNonRetryable =
        msg.includes('PASSWORD_REQUIRED') ||
        msg.includes('Access denied') ||
        msg.includes('CORRUPT_OR_INVALID_DOCUMENT') ||
        msg.includes('InvalidPDFException') ||
        msg.includes('FormatError');

      if (!isNonRetryable && job.attempts < job.max_attempts) {
        const delayMs = 200 * 2 ** (job.attempts - 1);
        job.status = 'queued';
        job.error_message = `Transient error (attempt ${job.attempts}/${job.max_attempts}): ${msg}`;
        this.recordStage(
          job,
          'retrying',
          'running',
          `Transient failure (${msg}); retrying attempt ${job.attempts + 1}/${job.max_attempts} after ${delayMs}ms.`,
          job.progress_percent,
          'queued'
        );
        this.store.saveNow();
        await new Promise((r) => setTimeout(r, delayMs));
        return;
      }

      doc.status = 'failed';
      doc.sync_status = 'failed';
      doc.error_message = msg;
      job.status = 'failed';
      job.error_message = msg;
      job.completed_at = new Date().toISOString();
      this.recordStage(job, 'error', 'failed', msg, job.progress_percent, 'failed');
      this.store.saveNow();
    }
  }
}
