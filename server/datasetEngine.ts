import fs from 'node:fs';
import path from 'node:path';
import { computeFileSha256, parseUploadedDocument } from './documentParser.ts';
import {
  classifyDocumentDomain,
  cosineSimilarity,
  embedText384,
  tokenizeText,
} from './ragEngine.ts';
import { analyzeReferenceWorkbook } from './skillsEngine.ts';
import type {
  DatasetCategory,
  ExcelSkillCategory,
  PersistentStore,
  ReferenceChunkRecord,
  ReferenceDatasetItem,
  ReferenceDatasetRecord,
} from './store.ts';

function categoryToSkillCategory(cat: DatasetCategory): ExcelSkillCategory {
  if (cat === 'railway_signal') return 'railway_excel';
  if (cat === 'cost_dataset') return 'cost_excel';
  return 'professional_excel';
}

function buildReferenceChunks(params: {
  dataset: ReferenceDatasetRecord;
  pagesText: Array<{ page: number; text: string }>;
  tables: Array<{ page_number: number; table_index: number; title: string; headers: string[]; rows: string[][] }>;
  signals: Array<{ signal_head_number: number; signal_id: string; visible_light_color: string; signal_type: string }>;
}): ReferenceChunkRecord[] {
  const { dataset, pagesText, tables, signals } = params;
  const chunks: ReferenceChunkRecord[] = [];
  let idx = 0;

  for (const pg of pagesText) {
    const clean = (pg.text || '').trim();
    if (!clean) continue;
    for (let start = 0; start < clean.length; start += 950) {
      const slice = clean.slice(start, start + 1000).trim();
      if (!slice) continue;
      chunks.push({
        vector_id: `ds_${dataset.id}_c_${++idx}`,
        dataset_id: dataset.id,
        session_id: dataset.session_id,
        category: dataset.category,
        dataset_name: dataset.name,
        approval_status: dataset.approval_status,
        chunk_index: idx,
        page_number: pg.page,
        title: `${dataset.name} · Page ${pg.page}`,
        content: slice,
        embedding_dim: 384,
        embedding: embedText384(slice),
      });
    }
  }

  for (const tbl of tables) {
    const preview = [
      `Reference Table: ${tbl.title}`,
      `Headers: ${tbl.headers.join(' | ')}`,
      ...tbl.rows.slice(0, 15).map((r) => r.join(' | ')),
    ].join('\n');
    chunks.push({
      vector_id: `ds_${dataset.id}_c_${++idx}`,
      dataset_id: dataset.id,
      session_id: dataset.session_id,
      category: dataset.category,
      dataset_name: dataset.name,
      approval_status: dataset.approval_status,
      chunk_index: idx,
      page_number: tbl.page_number,
      title: tbl.title || `Table #${tbl.table_index}`,
      content: preview,
      embedding_dim: 384,
      embedding: embedText384(preview),
    });
  }

  for (const sig of signals) {
    const txt = `Reference Signal Head #${sig.signal_head_number}: ID=${sig.signal_id || 'UNREAD'}, Type=${sig.signal_type}, Aspect=${sig.visible_light_color}`;
    chunks.push({
      vector_id: `ds_${dataset.id}_c_${++idx}`,
      dataset_id: dataset.id,
      session_id: dataset.session_id,
      category: dataset.category,
      dataset_name: dataset.name,
      approval_status: dataset.approval_status,
      chunk_index: idx,
      page_number: 1,
      title: `Signal Ref ${sig.signal_id || `#${sig.signal_head_number}`}`,
      content: txt,
      embedding_dim: 384,
      embedding: embedText384(txt),
    });
  }

  return chunks;
}

export async function ingestReferenceDataset(params: {
  store: PersistentStore;
  sessionId: string;
  filePath: string;
  filename: string;
  name?: string;
  category: DatasetCategory;
  autoApprove?: boolean;
}): Promise<ReferenceDatasetRecord> {
  const { store, sessionId, filePath, filename, category, autoApprove = false } = params;
  const nowIso = new Date().toISOString();
  const ext = path.extname(filename).toLowerCase().replace('.', '') || 'bin';
  const safeName = (params.name || path.basename(filename, path.extname(filename))).trim() || filename;

  const contentHash = computeFileSha256(filePath);
  const existingSameHash = store.state.datasets.find(
    (d) => d.session_id === sessionId && d.content_hash === contentHash && d.status === 'ready'
  );
  const priorVersions = store.state.datasets.filter(
    (d) => d.session_id === sessionId && d.name.toLowerCase() === safeName.toLowerCase()
  );
  const nextVersion = priorVersions.length > 0 ? Math.max(...priorVersions.map((v) => v.version)) + 1 : 1;

  const dsId = store.nextId('dataset');
  const datasetOutDir = path.join(store.outputsDir, `dataset_${dsId}`);
  fs.mkdirSync(datasetOutDir, { recursive: true });

  const dataset: ReferenceDatasetRecord = {
    id: dsId,
    session_id: sessionId,
    name: safeName,
    category,
    filename,
    file_type: ext,
    file_size: fs.statSync(filePath).size,
    stored_path: filePath,
    content_hash: contentHash,
    version: nextVersion,
    duplicate_of_id: existingSameHash ? existingSameHash.id : null,
    domain: category === 'railway_signal' ? 'railway_signalling' : category === 'cost_dataset' ? 'cost_sheet' : 'general_technical',
    status: 'processing',
    approval_status: autoApprove ? 'approved' : 'pending_review',
    approved_by: autoApprove ? 'system_operator' : '',
    approved_at: autoApprove ? nowIso : null,
    records_count: 0,
    tables_count: 0,
    chunks_count: 0,
    metadata: {
      duplicate_detected: Boolean(existingSameHash),
      source_category: category,
    },
    processing_history: [
      {
        timestamp: nowIso,
        action: 'uploaded',
        details: existingSameHash
          ? `Uploaded v${nextVersion} (content matches existing dataset #${existingSameHash.id}).`
          : `Uploaded v${nextVersion} (${ext.toUpperCase()}) for ${category} ingestion.`,
      },
    ],
    error_message: '',
    created_at: nowIso,
    updated_at: nowIso,
  };
  store.state.datasets.unshift(dataset);
  store.saveNow();

  try {
    const parsed = await parseUploadedDocument({
      documentId: 900000 + dsId,
      filePath,
      filename,
      outputsDir: datasetOutDir,
    });

    const fullText = parsed.pages.map((p) => p.text).join('\n');
    const inferredDomain = classifyDocumentDomain(filename, fullText, parsed.signalAnalyses.reduce((a, b) => a + b.result.heads.length, 0));
    dataset.domain = inferredDomain;

    const items: ReferenceDatasetItem[] = [];
    // Extract reference items from tables
    for (const tbl of parsed.tables) {
      const keyCol = tbl.headers.findIndex((h) => /\b(id|code|item|signal|spec|name)\b/i.test(h));
      const unitCol = tbl.headers.findIndex((h) => /^unit$/i.test(h.trim()));
      const valCol = tbl.headers.findIndex((h) => /\b(rate|amount|aspect|indication|description|value)\b/i.test(h));
      for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
        const row = tbl.rows[rIdx];
        const attrs: Record<string, string> = {};
        tbl.headers.forEach((h, i) => {
          const val = String(row[i] ?? '').trim();
          if (val) attrs[h] = val;
        });
        const keyCode = String(row[keyCol >= 0 ? keyCol : 0] ?? '').trim();
        const title = tbl.headers[valCol >= 0 ? valCol : Math.min(1, tbl.headers.length - 1)] || 'Reference Entry';
        const val = String(row[valCol >= 0 ? valCol : Math.min(1, row.length - 1)] ?? '').trim();
        if (!keyCode && !val) continue;
        items.push({
          id: store.nextId('datasetItem'),
          dataset_id: dsId,
          session_id: sessionId,
          category,
          item_type: category === 'railway_signal' ? 'signal_rule' : category === 'cost_dataset' ? 'cost_item' : 'table_row',
          key_code: keyCode || `ROW-${rIdx + 1}`,
          title,
          value: val || keyCode,
          unit: unitCol >= 0 ? String(row[unitCol] ?? '').trim() : '',
          attributes: attrs,
          page_number: tbl.page_number,
          source_ref: `${safeName} · ${tbl.title || `Table #${tbl.table_index}`} Row ${rIdx + 1}`,
          confidence: tbl.confidence || 0.9,
          approved: dataset.approval_status === 'approved',
        });
      }
    }

    // Extract signal reference items from vision analyses
    for (const sa of parsed.signalAnalyses) {
      for (const h of sa.result.heads) {
        items.push({
          id: store.nextId('datasetItem'),
          dataset_id: dsId,
          session_id: sessionId,
          category,
          item_type: 'signal_rule',
          key_code: h.signal_id || `HEAD-${h.signal_head_number}`,
          title: h.signal_type,
          value: h.visible_light_color,
          unit: '',
          attributes: {
            signal_id: h.signal_id || 'UNREAD',
            signal_type: h.signal_type,
            visible_light_color: h.visible_light_color,
            illumination_status: h.illumination_status,
            light_position: h.light_position,
          },
          page_number: sa.page,
          source_ref: `${safeName} · Signal Head #${h.signal_head_number}`,
          confidence: h.confidence_score,
          approved: dataset.approval_status === 'approved',
        });
      }
    }

    // Extract key/terminology items from pages when tables/signals are sparse
    if (items.length === 0) {
      for (const pg of parsed.pages) {
        for (const rawLine of pg.text.split(/\r?\n/)) {
          const m = /^([A-Za-z][A-Za-z0-9\s/_()-]{1,36}?)\s*[:=\-–]\s*(.{2,160})$/.exec(rawLine.trim());
          if (!m) continue;
          items.push({
            id: store.nextId('datasetItem'),
            dataset_id: dsId,
            session_id: sessionId,
            category,
            item_type: 'terminology',
            key_code: m[1].trim(),
            title: m[1].trim(),
            value: m[2].trim(),
            unit: '',
            attributes: { term: m[1].trim(), definition: m[2].trim() },
            page_number: pg.page,
            source_ref: `${safeName} · Page ${pg.page}`,
            confidence: 0.85,
            approved: dataset.approval_status === 'approved',
          });
        }
      }
    }

    const signalsFlat = parsed.signalAnalyses.flatMap((sa) => sa.result.heads);
    const chunks = buildReferenceChunks({
      dataset,
      pagesText: parsed.pages.map((p) => ({ page: p.page, text: p.text })),
      tables: parsed.tables,
      signals: signalsFlat,
    });

    store.state.datasetItems.push(...items);
    store.state.referenceChunks.push(...chunks);

    // If reference workbook (.xlsx / .xlsm) or professional_excel category, learn Excel Skills conventions automatically!
    let learnedSkillsCount = 0;
    if ((ext === 'xlsx' || ext === 'xlsm') && (category === 'professional_excel' || category === 'cost_dataset' || category === 'railway_signal')) {
      const skills = await analyzeReferenceWorkbook({
        store,
        sessionId,
        filePath,
        workbookName: filename,
        sourceDatasetId: dsId,
        requestedCategory: categoryToSkillCategory(category),
        autoApprove,
      });
      learnedSkillsCount = skills.length;
    }

    dataset.status = 'ready';
    dataset.records_count = items.length;
    dataset.tables_count = parsed.tables.length;
    dataset.chunks_count = chunks.length;
    dataset.metadata = {
      ...dataset.metadata,
      page_count: parsed.pages.length,
      learned_skills_count: learnedSkillsCount,
      signals_detected: signalsFlat.length,
    };
    dataset.updated_at = new Date().toISOString();
    dataset.processing_history.push({
      timestamp: dataset.updated_at,
      action: 'indexed',
      details: `Extracted ${items.length} structured items, ${parsed.tables.length} table(s), ${chunks.length} reference vector(s)${learnedSkillsCount > 0 ? `, learned ${learnedSkillsCount} Excel skill convention(s)` : ''}.`,
    });
    store.saveNow();
    return dataset;
  } catch (err: any) {
    dataset.status = 'failed';
    dataset.error_message = err?.message || 'Dataset ingestion failed.';
    dataset.updated_at = new Date().toISOString();
    dataset.processing_history.push({
      timestamp: dataset.updated_at,
      action: 'failed',
      details: dataset.error_message,
    });
    store.saveNow();
    throw err;
  }
}

export function setDatasetApproval(params: {
  store: PersistentStore;
  sessionId: string;
  datasetId: number;
  approvalStatus: 'approved' | 'rejected';
  reviewer?: string;
}): ReferenceDatasetRecord | null {
  const { store, sessionId, datasetId, approvalStatus, reviewer = 'operator' } = params;
  const ds = store.state.datasets.find((d) => d.id === datasetId && d.session_id === sessionId);
  if (!ds) return null;
  const nowIso = new Date().toISOString();
  ds.approval_status = approvalStatus;
  ds.approved_by = approvalStatus === 'approved' ? reviewer : '';
  ds.approved_at = approvalStatus === 'approved' ? nowIso : null;
  ds.updated_at = nowIso;
  ds.processing_history.push({
    timestamp: nowIso,
    action: approvalStatus,
    details: `Dataset marked ${approvalStatus} by ${reviewer}.`,
  });
  for (const item of store.state.datasetItems) {
    if (item.dataset_id === datasetId) item.approved = approvalStatus === 'approved';
  }
  for (const chk of store.state.referenceChunks) {
    if (chk.dataset_id === datasetId) chk.approval_status = approvalStatus;
  }
  store.saveNow();
  return ds;
}

export async function reindexDataset(params: {
  store: PersistentStore;
  sessionId: string;
  datasetId: number;
}): Promise<ReferenceDatasetRecord | null> {
  const { store, sessionId, datasetId } = params;
  const ds = store.state.datasets.find((d) => d.id === datasetId && d.session_id === sessionId);
  if (!ds) return null;
  if (!ds.stored_path || !fs.existsSync(ds.stored_path)) {
    throw new Error('Stored reference dataset file is missing from disk.');
  }
  // Purge old vectors & items for this dataset
  store.state.datasetItems = store.state.datasetItems.filter((i) => i.dataset_id !== datasetId);
  store.state.referenceChunks = store.state.referenceChunks.filter((c) => c.dataset_id !== datasetId);

  const datasetOutDir = path.join(store.outputsDir, `dataset_${ds.id}`);
  fs.mkdirSync(datasetOutDir, { recursive: true });
  const parsed = await parseUploadedDocument({
    documentId: 900000 + ds.id,
    filePath: ds.stored_path,
    filename: ds.filename,
    outputsDir: datasetOutDir,
  });
  const signalsFlat = parsed.signalAnalyses.flatMap((sa) => sa.result.heads);
  const chunks = buildReferenceChunks({
    dataset: ds,
    pagesText: parsed.pages.map((p) => ({ page: p.page, text: p.text })),
    tables: parsed.tables,
    signals: signalsFlat,
  });
  store.state.referenceChunks.push(...chunks);
  ds.chunks_count = chunks.length;
  ds.tables_count = parsed.tables.length;
  ds.status = 'ready';
  ds.updated_at = new Date().toISOString();
  ds.processing_history.push({
    timestamp: ds.updated_at,
    action: 'reindexed',
    details: `Re-indexed ${chunks.length} reference vector chunks.`,
  });
  store.saveNow();
  return ds;
}

export function deleteDataset(params: {
  store: PersistentStore;
  sessionId: string;
  datasetId: number;
}): boolean {
  const { store, sessionId, datasetId } = params;
  const idx = store.state.datasets.findIndex((d) => d.id === datasetId && d.session_id === sessionId);
  if (idx === -1) return false;
  const [removed] = store.state.datasets.splice(idx, 1);
  if (removed.stored_path && fs.existsSync(removed.stored_path)) {
    try {
      fs.unlinkSync(removed.stored_path);
    } catch {
      // ignore
    }
  }
  const outDir = path.join(store.outputsDir, `dataset_${datasetId}`);
  if (fs.existsSync(outDir)) {
    fs.rmSync(outDir, { recursive: true, force: true });
  }
  store.state.datasetItems = store.state.datasetItems.filter((i) => i.dataset_id !== datasetId);
  store.state.referenceChunks = store.state.referenceChunks.filter((c) => c.dataset_id !== datasetId);
  store.saveNow();
  return true;
}

/**
 * Retrieves top reference hits STRICTLY from APPROVED reference datasets.
 * Unverified/pending/rejected datasets are never used as authoritative grounding.
 */
export function searchApprovedReferenceDatasets(params: {
  store: PersistentStore;
  sessionId: string;
  query: string;
  category?: DatasetCategory;
  topK?: number;
}): Array<{
  dataset_id: number;
  dataset_name: string;
  category: DatasetCategory;
  title: string;
  content: string;
  page_number: number;
  score: number;
}> {
  const { store, sessionId, query, category, topK = 5 } = params;
  const approvedDsIds = new Set(
    store.state.datasets
      .filter(
        (d) =>
          d.session_id === sessionId &&
          d.approval_status === 'approved' &&
          d.status === 'ready' &&
          (!category || d.category === category)
      )
      .map((d) => d.id)
  );
  if (approvedDsIds.size === 0) return [];

  const qVec = embedText384(query);
  const qTokens = new Set(tokenizeText(query));
  const pool = store.state.referenceChunks.filter((c) => approvedDsIds.has(c.dataset_id));

  return pool
    .map((c) => {
      const cos = cosineSimilarity(qVec, c.embedding);
      const cTokens = tokenizeText(c.content);
      let kwHits = 0;
      for (const qt of qTokens) {
        if (cTokens.includes(qt)) kwHits += 1;
      }
      const kwScore = qTokens.size > 0 ? kwHits / qTokens.size : 0;
      const score = Number((cos * 0.6 + kwScore * 0.4).toFixed(4));
      return {
        dataset_id: c.dataset_id,
        dataset_name: c.dataset_name,
        category: c.category,
        title: c.title,
        content: c.content,
        page_number: c.page_number,
        score,
      };
    })
    .filter((r) => r.score > 0.08)
    .sort((a, b) => b.score - a.score)
    .slice(0, topK);
}
