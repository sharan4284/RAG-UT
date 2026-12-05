import crypto from 'node:crypto';
import type {
  DocumentPage,
  ExtractedDataRecord,
  ExtractedTableRecord,
  QualityControlReport,
  RagChunkRecord,
  RailwaySignalRecord,
} from './store.ts';

export const EMBEDDING_DIM = 384;
export const EMBEDDING_MODEL_NAME = 'local-hash-ngram-minilm-384d';

const STOP_WORDS = new Set([
  'the', 'and', 'for', 'with', 'that', 'this', 'from', 'are', 'was', 'were',
  'have', 'has', 'had', 'not', 'but', 'into', 'onto', 'upon', 'page', 'table',
]);

export function tokenizeText(text: string): string[] {
  return (text || '')
    .toLowerCase()
    .replace(/[^a-z0-9._/-]+/g, ' ')
    .split(/\s+/)
    .filter((t) => t.length >= 2 && !STOP_WORDS.has(t));
}

function fnv1aHash(str: string, seed = 2166136261): number {
  let h = seed >>> 0;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 16777619) >>> 0;
  }
  return h;
}

/**
 * Deterministic 384-d signed dense feature embedding combining word unigrams,
 * word bigrams, and character trigrams (L2-normalized). Zero external APIs.
 */
export function embedText384(text: string): number[] {
  const vec = new Float32Array(EMBEDDING_DIM);
  const tokens = tokenizeText(text);
  if (tokens.length === 0) return Array.from(vec);

  const addFeature = (feat: string, weight: number) => {
    const h1 = fnv1aHash(feat, 2166136261);
    const h2 = fnv1aHash(feat, 374761393);
    const idx = h1 % EMBEDDING_DIM;
    const sign = (h2 & 1) === 0 ? 1 : -1;
    vec[idx] += sign * weight;
  };

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    addFeature(`w:${tok}`, 1.0);
    if (i + 1 < tokens.length) {
      addFeature(`b:${tok}_${tokens[i + 1]}`, 0.75);
    }
    if (tok.length >= 4) {
      const padded = `^${tok}$`;
      for (let j = 0; j <= padded.length - 3; j++) {
        addFeature(`c:${padded.slice(j, j + 3)}`, 0.28);
      }
    }
  }

  let normSq = 0;
  for (let i = 0; i < EMBEDDING_DIM; i++) normSq += vec[i] * vec[i];
  const norm = Math.sqrt(normSq) || 1;
  const out = new Array<number>(EMBEDDING_DIM);
  for (let i = 0; i < EMBEDDING_DIM; i++) {
    out[i] = Number((vec[i] / norm).toFixed(5));
  }
  return out;
}

export function cosineSimilarity(a: number[], b: number[]): number {
  const len = Math.min(a.length, b.length);
  let dot = 0;
  for (let i = 0; i < len; i++) dot += a[i] * b[i];
  return dot;
}

export function classifyDocumentDomain(
  filename: string,
  fullText: string,
  signalsCount: number
): string {
  const hay = `${filename} ${fullText}`.toLowerCase();
  if (
    signalsCount > 0 ||
    /\b(railway|signal|aspect|interlocking|track circuit|shunt|axle counter|colour light|double yellow|station master)\b/.test(hay)
  ) {
    return 'railway_signalling';
  }
  if (
    /\b(cost sheet|boq|bill of quantities|quotation|estimate|unit price|unit rate|grand total|item no|qty|subtotal)\b/.test(hay)
  ) {
    return 'cost_sheet';
  }
  if (/\b(account number|opening balance|closing balance|debit|credit|statement period|iban|ifsc)\b/.test(hay)) {
    return 'banking_statement';
  }
  if (
    /\b(invoice|bill to|subtotal|tax|total due|purchase order|qty|unit price)\b/.test(hay)
  ) {
    return 'financial_invoice';
  }
  if (/\b(voltage|frequency|tolerance|specification|impedance|schematic|relay|watt|ampere|khz|mhz)\b/.test(hay)) {
    return 'engineering_spec';
  }
  return 'general_technical';
}

export function buildStructureAwareChunks(params: {
  documentId: number;
  sessionId: string;
  filename: string;
  pages: DocumentPage[];
  tables: ExtractedTableRecord[];
  signals: RailwaySignalRecord[];
}): RagChunkRecord[] {
  const { documentId, sessionId, filename, pages, tables, signals } = params;
  const chunks: RagChunkRecord[] = [];
  let chunkIdx = 0;

  // 1. Section-aware text chunks per page (max ~180 words per chunk with 25-word overlap)
  for (const page of pages) {
    const rawLines = (page.text || '')
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    if (rawLines.length === 0) continue;

    let currentHeading = `Page ${page.page} — ${filename}`;
    let buffer: string[] = [];
    let wordCount = 0;

    const flush = () => {
      if (buffer.length === 0) return;
      const content = buffer.join('\n');
      const vectorId = `doc${documentId}_c${chunkIdx}_${crypto.createHash('sha1').update(content).digest('hex').slice(0, 6)}`;
      chunks.push({
        vector_id: vectorId,
        document_id: documentId,
        session_id: sessionId,
        chunk_index: chunkIdx++,
        chunk_type: 'section',
        page_number: page.page,
        section_heading: currentHeading,
        table_title: '',
        source_ref: `${filename} · Page ${page.page}`,
        content,
        token_count: content.split(/\s+/).length,
        embedding_dim: EMBEDDING_DIM,
        embedding: embedText384(`${currentHeading} ${content}`),
      });
      // Keep last 2 lines for semantic continuity
      buffer = buffer.slice(-2);
      wordCount = buffer.join(' ').split(/\s+/).filter(Boolean).length;
    };

    for (const line of rawLines) {
      const isHeading =
        line.length < 75 &&
        !line.endsWith('.') &&
        (/^(section|\d+\.|[A-Z][A-Z0-9\s/-]{3,})$/.test(line) || line.endsWith(':'));
      if (isHeading && wordCount > 30) {
        flush();
        currentHeading = line.replace(/:$/, '');
        buffer = [line];
        wordCount = line.split(/\s+/).length;
        continue;
      }
      buffer.push(line);
      wordCount += line.split(/\s+/).length;
      if (wordCount >= 160) {
        flush();
      }
    }
    flush();
  }

  // 2. Row-bound table chunks (never split a row, always repeat headers)
  for (const tbl of tables) {
    const headerLine = tbl.headers.join(' | ');
    const rowsPerChunk = 12;
    for (let start = 0; start < Math.max(1, tbl.rows.length); start += rowsPerChunk) {
      const slice = tbl.rows.slice(start, start + rowsPerChunk);
      const body = slice.map((r) => r.join(' | ')).join('\n');
      const content = `Table: ${tbl.title}\nHeaders: ${headerLine}\n${body}`;
      const vectorId = `doc${documentId}_t${tbl.table_index}_${start}`;
      chunks.push({
        vector_id: vectorId,
        document_id: documentId,
        session_id: sessionId,
        chunk_index: chunkIdx++,
        chunk_type: 'table',
        page_number: tbl.page_number,
        section_heading: tbl.title,
        table_title: tbl.title,
        source_ref: `${filename} · Page ${tbl.page_number} · ${tbl.title} (rows ${start + 1}-${start + slice.length})`,
        content,
        token_count: content.split(/\s+/).length,
        embedding_dim: EMBEDDING_DIM,
        embedding: embedText384(content),
      });
    }
  }

  // 3. Railway Signal CV chunks
  for (const sig of signals) {
    const content = [
      `Railway Signal Head #${sig.signal_head_number}`,
      `Signal ID: ${sig.signal_id || 'UNREAD'}`,
      `Type: ${sig.signal_type}`,
      `Visible Light Color: ${sig.visible_light_color}`,
      `Illumination Status: ${sig.illumination_status}`,
      `Light Position: ${sig.light_position}`,
      `Visible Aspects: ${sig.number_of_visible_aspects}`,
      `Confidence: ${Math.round(sig.confidence_score * 100)}%`,
      `Verification Status: ${sig.verification_status}`,
      sig.extracted_text ? `Label Text: ${sig.extracted_text}` : '',
    ]
      .filter(Boolean)
      .join('\n');

    chunks.push({
      vector_id: `doc${documentId}_sig${sig.signal_head_number}`,
      document_id: documentId,
      session_id: sessionId,
      chunk_index: chunkIdx++,
      chunk_type: 'signal',
      page_number: 1,
      section_heading: `Railway Signal Head #${sig.signal_head_number}`,
      table_title: 'Railway Signal Vision',
      source_ref: `${filename} · Signal Head #${sig.signal_head_number}`,
      content,
      token_count: content.split(/\s+/).length,
      embedding_dim: EMBEDDING_DIM,
      embedding: embedText384(content),
    });
  }

  return chunks;
}

export interface HybridRetrievalHit {
  vector_id: string;
  document_id: number;
  chunk_type: string;
  page_number: number;
  source_ref: string;
  content: string;
  cosine_score: number;
  bm25_score: number;
  rrf_score: number;
}

export interface HybridQueryResponse {
  query: string;
  retrieval_strategy: 'hybrid_bm25_cosine_rrf_local';
  analysis_provider: 'local_grounded_extractive_rag';
  retrieved_count: number;
  latency_ms: number;
  grounded_answer: string;
  results: HybridRetrievalHit[];
}

interface CachedBm25Index {
  signature: string;
  docFreqs: Map<string, number>;
  termFreqs: Map<string, number>[];
  docLens: number[];
  avgDocLen: number;
}

const bm25Cache = new Map<string, CachedBm25Index>();

export function invalidateBm25Cache(sessionId?: string): void {
  if (!sessionId) {
    bm25Cache.clear();
    return;
  }
  for (const key of bm25Cache.keys()) {
    if (key.startsWith(`${sessionId}:`)) bm25Cache.delete(key);
  }
}

function getOrBuildBm25(cacheKey: string, chunks: RagChunkRecord[]): CachedBm25Index {
  const sig = `${chunks.length}:${chunks[chunks.length - 1]?.vector_id || ''}`;
  const cached = bm25Cache.get(cacheKey);
  if (cached && cached.signature === sig) return cached;

  const docFreqs = new Map<string, number>();
  const termFreqs: Map<string, number>[] = [];
  const docLens: number[] = [];
  let totalLen = 0;

  for (const chk of chunks) {
    const toks = tokenizeText(chk.content);
    const tf = new Map<string, number>();
    for (const t of toks) tf.set(t, (tf.get(t) || 0) + 1);
    for (const uniqueTerm of tf.keys()) {
      docFreqs.set(uniqueTerm, (docFreqs.get(uniqueTerm) || 0) + 1);
    }
    termFreqs.push(tf);
    docLens.push(toks.length || 1);
    totalLen += toks.length || 1;
  }

  const index: CachedBm25Index = {
    signature: sig,
    docFreqs,
    termFreqs,
    docLens,
    avgDocLen: chunks.length > 0 ? totalLen / chunks.length : 1,
  };
  bm25Cache.set(cacheKey, index);
  return index;
}

export function runHybridRagQuery(params: {
  sessionId: string;
  chunks: RagChunkRecord[];
  query: string;
  topK?: number;
  scopeKey: string;
}): HybridQueryResponse {
  const t0 = performance.now();
  const { sessionId, chunks, query, topK = 6, scopeKey } = params;
  if (chunks.length === 0) {
    return {
      query,
      retrieval_strategy: 'hybrid_bm25_cosine_rrf_local',
      analysis_provider: 'local_grounded_extractive_rag',
      retrieved_count: 0,
      latency_ms: Number((performance.now() - t0).toFixed(2)),
      grounded_answer: 'No indexed chunks available for this document yet.',
      results: [],
    };
  }

  const qVec = embedText384(query);
  const qTokens = tokenizeText(query);
  const bm25Index = getOrBuildBm25(`${sessionId}:${scopeKey}`, chunks);

  const N = chunks.length;
  const k1 = 1.5;
  const b = 0.75;

  const scored = chunks.map((chk, idx) => {
    const cos = Math.max(0, cosineSimilarity(qVec, chk.embedding));
    let bm25 = 0;
    const tfMap = bm25Index.termFreqs[idx];
    const dl = bm25Index.docLens[idx];
    for (const qt of qTokens) {
      const tf = tfMap.get(qt) || 0;
      if (tf === 0) continue;
      const df = bm25Index.docFreqs.get(qt) || 0;
      const idf = Math.log(1 + (N - df + 0.5) / (df + 0.5));
      bm25 += idf * ((tf * (k1 + 1)) / (tf + k1 * (1 - b + (b * dl) / bm25Index.avgDocLen)));
    }
    return { chk, cos, bm25 };
  });

  const byCos = [...scored].sort((a, z) => z.cos - a.cos);
  const byBm25 = [...scored].sort((a, z) => z.bm25 - a.bm25);
  const cosRank = new Map<string, number>();
  const bm25Rank = new Map<string, number>();
  byCos.forEach((item, i) => cosRank.set(item.chk.vector_id, i + 1));
  byBm25.forEach((item, i) => bm25Rank.set(item.chk.vector_id, i + 1));

  const fused = scored
    .map((item) => {
      const rCos = cosRank.get(item.chk.vector_id) || N;
      const rBm = bm25Rank.get(item.chk.vector_id) || N;
      const rrf = 1 / (60 + rCos) + 1 / (60 + rBm);
      return {
        vector_id: item.chk.vector_id,
        document_id: item.chk.document_id,
        chunk_type: item.chk.chunk_type,
        page_number: item.chk.page_number,
        source_ref: item.chk.source_ref,
        content: item.chk.content,
        cosine_score: Number(item.cos.toFixed(4)),
        bm25_score: Number(item.bm25.toFixed(4)),
        rrf_score: Number(rrf.toFixed(5)),
      };
    })
    .sort((a, z) => z.rrf_score - a.rrf_score)
    .slice(0, topK);

  // Grounded extractive summary citing top matching lines directly
  const evidenceLines: string[] = [];
  for (const hit of fused.slice(0, 3)) {
    const lines = hit.content
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    const bestLine =
      lines
        .map((line) => {
          const lt = tokenizeText(line);
          const overlap = qTokens.filter((q) => lt.includes(q)).length;
          return { line, overlap };
        })
        .sort((a, z) => z.overlap - a.overlap)[0]?.line || lines[0];
    if (bestLine) {
      evidenceLines.push(`• [${hit.source_ref}] ${bestLine.slice(0, 220)}`);
    }
  }

  const groundedAnswer =
    evidenceLines.length > 0
      ? `Grounded local RAG evidence for "${query}":\n${evidenceLines.join('\n')}`
      : `Top matching chunks retrieved for "${query}".`;

  return {
    query,
    retrieval_strategy: 'hybrid_bm25_cosine_rrf_local',
    analysis_provider: 'local_grounded_extractive_rag',
    retrieved_count: fused.length,
    latency_ms: Number((performance.now() - t0).toFixed(2)),
    grounded_answer: groundedAnswer,
    results: fused,
  };
}

function splitValueAndUnit(rawVal: string): { value: string; unit: string } {
  const trimmed = String(rawVal ?? '').trim();
  const unitMatch = /^(-?\d[\d,]*(?:\.\d+)?)\s*(kV|V|mV|A|mA|kW|MW|W|Hz|kHz|MHz|km\/h|mph|km|m|mm|cm|kg|g|ms|s|%|USD|EUR|GBP|INR|Ω|Ohm|Nos|Meter|Meters|Lot|Set|Sets|Pcs|Units)$/i.exec(
    trimmed
  );
  if (unitMatch) {
    return { value: unitMatch[1], unit: unitMatch[2] };
  }
  return { value: trimmed, unit: '' };
}

export function isForbiddenCellArtifact(val: string): boolean {
  const s = String(val ?? '').trim();
  if (!s) return false;
  if (/^https?:\/\/\S+/i.test(s) || /^file:\/\/\S+/i.test(s)) return true;
  if (/^\/(?:tmp|app|var|home|outputs|uploads)\//i.test(s)) return true;
  if (/^[A-Za-z]:\\(?:Users|Windows|Temp|app)/i.test(s)) return true;
  if ((s.startsWith('{') && s.endsWith('}')) || (s.startsWith('[') && s.endsWith(']'))) {
    try {
      JSON.parse(s);
      return true;
    } catch {
      return false;
    }
  }
  return false;
}

export function mapSignalAspectAndStatus(
  visibleLightColor: string,
  illuminationStatus: string
): { signal_aspect: string; signal_status: string } {
  const col = String(visibleLightColor || '').trim().toUpperCase();
  const illum = String(illuminationStatus || '').trim().toUpperCase();
  if (illum === 'UNLIT' || col === 'OFF' || col === 'UNLIT') {
    return { signal_aspect: 'Unlit', signal_status: 'Verify Required' };
  }
  if (col.includes('DOUBLE') && col.includes('YELLOW')) {
    return { signal_aspect: 'Double Yellow', signal_status: 'Preliminary Caution' };
  }
  if (col.includes('RED')) {
    return { signal_aspect: 'Red', signal_status: 'Stop' };
  }
  if (col.includes('GREEN')) {
    return { signal_aspect: 'Green', signal_status: 'Proceed' };
  }
  if (col.includes('YELLOW')) {
    return { signal_aspect: 'Yellow', signal_status: 'Caution' };
  }
  return { signal_aspect: col || 'Unknown', signal_status: 'Verify Required' };
}

function parseNumericAmount(val: string): number | null {
  const cleaned = String(val ?? '')
    .replace(/[$€£₹,\s]/g, '')
    .replace(/%$/, '')
    .trim();
  if (!cleaned || !/^-?\d+(?:\.\d+)?$/.test(cleaned)) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

function findHeaderCol(headers: string[], patterns: RegExp[]): number {
  for (const pat of patterns) {
    const idx = headers.findIndex((h) => pat.test(h.trim()));
    if (idx >= 0) return idx;
  }
  return -1;
}

export function isCostSheetHeaders(headers: string[]): boolean {
  const qtyCol = findHeaderCol(headers, [/^qty$/i, /\bquantity\b/i]);
  const rateCol = findHeaderCol(headers, [/\brate\b/i, /\bunit\s*(price|cost|rate)\b/i]);
  const amtCol = findHeaderCol(headers, [/\bamount\b/i, /\btotal(\s*cost)?\b/i, /\bprice\b/i]);
  return (qtyCol >= 0 && rateCol >= 0) || (qtyCol >= 0 && amtCol >= 0) || (rateCol >= 0 && amtCol >= 0);
}

export function extractStructuredRecords(params: {
  documentId: number;
  sessionId: string;
  filename: string;
  domain: string;
  pages: DocumentPage[];
  tables: ExtractedTableRecord[];
  signals: RailwaySignalRecord[];
  targetFields?: string | null;
  referenceHits?: Array<{ dataset_id: number; dataset_name: string; title: string; content: string; score: number }>;
  keyValues?: Array<{ key: string; value: string; page: number; bbox?: { x0: number; y0: number; x1: number; y1: number }; confidence?: number }>;
  columnAliasMap?: Record<string, string>;
  nextRecordId: () => number;
}): ExtractedDataRecord[] {
  const {
    documentId,
    sessionId,
    filename,
    domain,
    pages,
    tables,
    signals,
    targetFields,
    referenceHits = [],
    keyValues = [],
    columnAliasMap = {},
    nextRecordId,
  } = params;
  const resolveAlias = (rawHeader: string): string => {
    const trimmed = rawHeader.trim();
    const mapped = columnAliasMap[trimmed] || columnAliasMap[trimmed.toLowerCase()];
    return mapped || trimmed;
  };
  const nowIso = new Date().toISOString();
  const records: ExtractedDataRecord[] = [];
  const requestedSet = new Set(
    (targetFields || '')
      .split(',')
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean)
  );

  // 1. Railway Signal records (one row_group per detected head)
  for (const sig of signals) {
    const mapped = mapSignalAspectAndStatus(sig.visible_light_color, sig.illumination_status);
    const aspectLabel = sig.signal_aspect || mapped.signal_aspect;
    const statusLabel = sig.signal_status || mapped.signal_status;
    const groupId = `doc${documentId}_signal_${sig.signal_head_number}`;
    const pairs: Array<[string, string, number, 'valid' | 'needs_review', string]> = [
      ['Source Document', filename, 0.99, 'valid', ''],
      ['Signal Head', `Head #${sig.signal_head_number}`, 0.98, 'valid', ''],
      ['Signal ID', sig.signal_id || 'UNREAD', sig.signal_id && sig.signal_id !== 'UNREAD' ? 0.9 : 0.55, sig.signal_id && sig.signal_id !== 'UNREAD' ? 'valid' : 'needs_review', sig.signal_id && sig.signal_id !== 'UNREAD' ? '' : 'Signal mast ID not detected; operator verification advised'],
      ['Signal Type', sig.signal_type, sig.confidence_score, sig.verification_status === 'VERIFIED' ? 'valid' : 'needs_review', sig.verification_status === 'VERIFIED' ? '' : 'Railway signal observation requires human verification'],
      ['Signal Aspect', aspectLabel, sig.confidence_score, sig.verification_status === 'VERIFIED' ? 'valid' : 'needs_review', sig.safety_notice],
      ['Signal Status', statusLabel, sig.confidence_score, sig.verification_status === 'VERIFIED' ? 'valid' : 'needs_review', 'Aspect meaning mapped from detected signal light'],
      ['Visible Light Color', sig.visible_light_color, sig.confidence_score, sig.verification_status === 'VERIFIED' ? 'valid' : 'needs_review', sig.safety_notice],
      ['Illumination Status', sig.illumination_status, sig.confidence_score, sig.verification_status === 'VERIFIED' ? 'valid' : 'needs_review', 'Verify illumination under ambient lighting'],
      ['Light Position', sig.light_position, sig.confidence_score, 'valid', ''],
      ['Visible Aspects', String(sig.number_of_visible_aspects), sig.confidence_score, 'valid', ''],
      ['Confidence Score', `${Math.round(sig.confidence_score * 100)}%`, sig.confidence_score, 'valid', ''],
      ['Verification Status', sig.verification_status, 1.0, sig.verification_status === 'VERIFIED' ? 'valid' : 'needs_review', sig.verification_status === 'VERIFIED' ? '' : 'Human operator review required'],
    ];
    if (sig.indicators || sig.annotations || sig.extracted_text) {
      pairs.push([
        'Technical Annotations',
        [sig.indicators, sig.annotations, sig.extracted_text].filter(Boolean).join(' | '),
        sig.confidence_score,
        'valid',
        '',
      ]);
    }
    for (const [field, val, conf, vStatus, vNote] of pairs) {
      const origin: ExtractedDataRecord['source_origin'] =
        vStatus === 'needs_review'
          ? 'uncertain'
          : field === 'Signal Status' || field === 'Signal Aspect'
            ? 'ai_inferred'
            : 'document_extracted';
      records.push({
        id: nextRecordId(),
        document_id: documentId,
        session_id: sessionId,
        row_group_id: groupId,
        field_name: field,
        value: val,
        unit: '',
        category: 'railway_signal',
        page_number: 1,
        confidence: Number(conf.toFixed(3)),
        validation_status: vStatus,
        validation_note: vNote,
        is_approved: vStatus === 'valid',
        source_ref: `${filename} · Signal Head #${sig.signal_head_number}`,
        source_origin: origin,
        bbox: {
          x0: sig.bbox.x,
          y0: sig.bbox.y,
          x1: sig.bbox.x + sig.bbox.w,
          y1: sig.bbox.y + sig.bbox.h,
        },
        reference_dataset_id: null,
        synced_to_excel: false,
        updated_at: nowIso,
      });
    }
  }

  // 2. Table records (each row becomes a row_group so Excel builds clean wide tabular rows + arithmetic checks!)
  const workingTables: ExtractedTableRecord[] = [...tables];
  for (const tbl of workingTables) {
    const isCost = isCostSheetHeaders(tbl.headers);
    const qtyIdx = isCost ? findHeaderCol(tbl.headers, [/^qty$/i, /\bquantity\b/i]) : -1;
    const rateIdx = isCost ? findHeaderCol(tbl.headers, [/\brate\b/i, /\bunit\s*(price|cost|rate)\b/i]) : -1;
    const amtIdx = isCost ? findHeaderCol(tbl.headers, [/\bamount\b/i, /\bline\s*total\b/i, /\bsubtotal\b/i]) : -1;
    const taxIdx = isCost ? findHeaderCol(tbl.headers, [/^tax(\s*amount)?$/i, /\bgst\s*amount\b/i, /\bvat\b/i]) : -1;
    const totalIdx = isCost ? findHeaderCol(tbl.headers, [/\bgrand\s*total\b/i, /^total$/i]) : -1;

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const row = tbl.rows[rIdx];
      const groupId = `doc${documentId}_t${tbl.table_index}_r${rIdx + 1}`;
      let rowArithmeticMismatchNote = '';
      let rowTotalMismatchNote = '';

      if (isCost && qtyIdx >= 0 && rateIdx >= 0 && amtIdx >= 0) {
        const qNum = parseNumericAmount(row[qtyIdx] ?? '');
        const rNum = parseNumericAmount(row[rateIdx] ?? '');
        const aNum = parseNumericAmount(row[amtIdx] ?? '');
        if (qNum !== null && rNum !== null && aNum !== null) {
          const expected = Number((qNum * rNum).toFixed(2));
          const tol = Math.max(0.05, Math.abs(expected) * 0.005);
          if (Math.abs(expected - aNum) > tol) {
            rowArithmeticMismatchNote = `Arithmetic check failed: ${qNum} × ${rNum} = ${expected}, extracted Amount is ${aNum}`;
          }
        }
      }

      if (isCost && amtIdx >= 0 && taxIdx >= 0 && totalIdx >= 0) {
        const aNum = parseNumericAmount(row[amtIdx] ?? '');
        const tNum = parseNumericAmount(row[taxIdx] ?? '');
        const totNum = parseNumericAmount(row[totalIdx] ?? '');
        if (aNum !== null && tNum !== null && totNum !== null) {
          const expectedTot = Number((aNum + tNum).toFixed(2));
          const tol = Math.max(0.05, Math.abs(expectedTot) * 0.005);
          if (Math.abs(expectedTot - totNum) > tol) {
            rowTotalMismatchNote = `Total check failed: ${aNum} + ${tNum} = ${expectedTot}, extracted Total is ${totNum}`;
          }
        }
      }

      for (let cIdx = 0; cIdx < tbl.headers.length; cIdx++) {
        const header = resolveAlias((tbl.headers[cIdx] || `Column_${cIdx + 1}`).trim());
        const rawCell = String(row[cIdx] ?? '').trim();
        if (isForbiddenCellArtifact(rawCell)) continue;
        // Preserve unit column intact when a dedicated Unit column exists on a cost sheet
        const hasDedicatedUnitCol = tbl.headers.some((h) => /^unit$/i.test(h.trim()));
        const { value, unit } = hasDedicatedUnitCol ? { value: rawCell, unit: '' } : splitValueAndUnit(rawCell);
        const isEmpty = !value;
        const isAmtMismatch = Boolean(rowArithmeticMismatchNote && cIdx === amtIdx);
        const isTotMismatch = Boolean(rowTotalMismatchNote && cIdx === totalIdx);
        const isMismatchCell = isAmtMismatch || isTotMismatch;
        const vStatus: 'valid' | 'needs_review' = isMismatchCell || isEmpty ? 'needs_review' : 'valid';
        const vNote = isAmtMismatch
          ? rowArithmeticMismatchNote
          : isTotMismatch
            ? rowTotalMismatchNote
            : isEmpty
              ? 'Empty cell detected in table row'
              : '';

        records.push({
          id: nextRecordId(),
          document_id: documentId,
          session_id: sessionId,
          row_group_id: groupId,
          field_name: header,
          value,
          unit,
          category: isCost ? 'cost_sheet' : domain,
          page_number: tbl.page_number,
          confidence: isMismatchCell ? 0.62 : isEmpty ? 0.55 : Number((tbl.confidence || 0.92).toFixed(3)),
          validation_status: vStatus,
          validation_note: vNote,
          is_approved: vStatus === 'valid',
          source_ref: `${filename} · Page ${tbl.page_number} · ${tbl.title} Row ${rIdx + 1}`,
          source_origin: vStatus === 'needs_review' ? 'uncertain' : 'document_extracted',
          reference_dataset_id: null,
          synced_to_excel: false,
          updated_at: nowIso,
        });
      }
    }
  }

  // 3. Key-Value extraction from spatial OCR key-values + local page text
  const seenKeys = new Set<string>();
  const kvPairs: Array<{ key: string; value: string; unit: string; page: number; bbox?: { x0: number; y0: number; x1: number; y1: number }; conf?: number }> = [];

  if (signals.length === 0) {
    for (const kv of keyValues) {
      const key = kv.key.trim().replace(/\s+/g, ' ');
      const valRaw = kv.value.trim();
      if (!key || !valRaw || isForbiddenCellArtifact(valRaw)) continue;
      const normKey = key.toLowerCase();
      if (seenKeys.has(normKey)) continue;
      if (requestedSet.size > 0 && !requestedSet.has(normKey) && ![...requestedSet].some((rf) => normKey.includes(rf))) {
        continue;
      }
      seenKeys.add(normKey);
      const { value, unit } = splitValueAndUnit(valRaw);
      kvPairs.push({ key, value, unit, page: kv.page || 1, bbox: kv.bbox, conf: kv.confidence });
    }
    for (const page of pages) {
      const lines = (page.text || '').split(/\r?\n/);
      for (const rawLine of lines) {
        const line = rawLine.trim();
        if (!line || line.length < 4 || line.length > 220) continue;
        const segments = line.includes(' | ') ? line.split(' | ') : [line];
        for (const seg of segments) {
          const match = /^([A-Za-z][A-Za-z0-9\s/_#()-]{1,42}?)\s*[:=]+\s*(.+)$/.exec(seg.trim());
          if (!match) continue;
          const key = match[1].trim().replace(/\s+/g, ' ');
          const valRaw = match[2].replace(/^[=]+/, '').trim();
          if (!valRaw || valRaw.length > 140 || isForbiddenCellArtifact(valRaw)) continue;
          if (/^(http|https|mailto|note|warning|image file|dimensions|vision engine)$/i.test(key)) continue;
          const normKey = key.toLowerCase();
          if (seenKeys.has(normKey)) continue;
          if (requestedSet.size > 0 && !requestedSet.has(normKey) && ![...requestedSet].some((rf) => normKey.includes(rf))) {
            continue;
          }
          seenKeys.add(normKey);
          const { value, unit } = splitValueAndUnit(valRaw);
          kvPairs.push({ key, value, unit, page: page.page });
        }
      }
    }
  }

  if (kvPairs.length > 0 && workingTables.length === 0) {
    const kvGroupId = `doc${documentId}_summary_kv`;
    if (!seenKeys.has('source document') && !seenKeys.has('document')) {
      records.push({
        id: nextRecordId(),
        document_id: documentId,
        session_id: sessionId,
        row_group_id: kvGroupId,
        field_name: 'Source Document',
        value: filename,
        unit: '',
        category: domain,
        page_number: 1,
        confidence: 0.99,
        validation_status: 'valid',
        validation_note: '',
        is_approved: true,
        source_ref: `${filename} · Page 1`,
        source_origin: 'document_extracted',
        reference_dataset_id: null,
        synced_to_excel: false,
        updated_at: nowIso,
      });
    }
    for (const kv of kvPairs.slice(0, 30)) {
      records.push({
        id: nextRecordId(),
        document_id: documentId,
        session_id: sessionId,
        row_group_id: kvGroupId,
        field_name: resolveAlias(kv.key),
        value: kv.value,
        unit: kv.unit,
        category: domain,
        page_number: kv.page,
        confidence: Number((kv.conf ?? 0.91).toFixed(3)),
        validation_status: 'valid',
        validation_note: '',
        is_approved: true,
        source_ref: `${filename} · Page ${kv.page}`,
        source_origin: 'document_extracted',
        ...(kv.bbox ? { bbox: kv.bbox } : {}),
        reference_dataset_id: null,
        synced_to_excel: false,
        updated_at: nowIso,
      });
    }
  }

  // Fallback if document had plain prose text without tables/KV/signals
  if (records.length === 0) {
    const firstText =
      pages.map((p) => p.text).join(' ').trim().slice(0, 260) ||
      'No machine-readable text found';
    const groupId = `doc${documentId}_summary_1`;
    const fallbackPairs: Array<[string, string, number, 'valid' | 'needs_review']> = [
      ['Source Document', filename, 0.99, 'valid'],
      ['Document Domain', domain, 0.85, 'valid'],
      ['Extracted Summary', firstText, firstText.includes('No machine-readable') ? 0.5 : 0.82, firstText.includes('No machine-readable') ? 'needs_review' : 'valid'],
    ];
    for (const [f, v, c, st] of fallbackPairs) {
      records.push({
        id: nextRecordId(),
        document_id: documentId,
        session_id: sessionId,
        row_group_id: groupId,
        field_name: f,
        value: v,
        unit: '',
        category: domain,
        page_number: 1,
        confidence: c,
        validation_status: st,
        validation_note: st === 'needs_review' ? 'Verify scanned or sparse document content' : '',
        is_approved: st === 'valid',
        source_ref: `${filename} · Page 1`,
        source_origin: st === 'needs_review' ? 'uncertain' : 'document_extracted',
        reference_dataset_id: null,
        synced_to_excel: false,
        updated_at: nowIso,
      });
    }
  }

  // Attach approved reference dataset grounding hints separately (marked 'reference_retrieved' — never mixed with extracted source values)
  if (referenceHits.length > 0 && records.length > 0) {
    const firstGroup = records[0].row_group_id;
    const topRef = referenceHits[0];
    if (topRef && !records.some((r) => r.field_name === 'Reference Match')) {
      records.push({
        id: nextRecordId(),
        document_id: documentId,
        session_id: sessionId,
        row_group_id: firstGroup,
        field_name: 'Reference Match',
        value: `${topRef.dataset_name}: ${topRef.title}`.slice(0, 120),
        unit: '',
        category: domain,
        page_number: 1,
        confidence: Number(Math.min(0.95, Math.max(0.65, topRef.score)).toFixed(3)),
        validation_status: 'valid',
        validation_note: `Grounded from approved reference dataset #${topRef.dataset_id}`,
        is_approved: true,
        source_ref: `Approved Dataset: ${topRef.dataset_name}`,
        source_origin: 'reference_retrieved',
        reference_dataset_id: topRef.dataset_id,
        synced_to_excel: false,
        updated_at: nowIso,
      });
    }
  }

  return records;
}

/**
 * Step 6 & F: Data Validation and Quality Control
 * Detects duplicates (without auto-deleting), missing values, numeric outliers,
 * unit inconsistencies, arithmetic mismatches, and subtotal/grand-total reconciliation.
 */
export function validateExtractedDataset(params: {
  records: ExtractedDataRecord[];
  tables: ExtractedTableRecord[];
  keyValues?: Array<{ key: string; value: string }>;
  imageWarnings?: string[];
}): QualityControlReport {
  const { records, tables, keyValues = [], imageWarnings = [] } = params;
  const warnings: string[] = [...imageWarnings];

  const byGroup = new Map<string, ExtractedDataRecord[]>();
  for (const r of records) {
    const grp = byGroup.get(r.row_group_id) || [];
    grp.push(r);
    byGroup.set(r.row_group_id, grp);
  }

  // 1. Duplicate row-group detection (flagged as warning only — never auto-deleted)
  const seenFingerprints = new Set<string>();
  let duplicateRowsCount = 0;
  for (const grp of byGroup.values()) {
    const fp = grp
      .map((g) => `${g.field_name.toLowerCase()}=${g.value.trim().toLowerCase()}`)
      .sort()
      .join('|');
    if (seenFingerprints.has(fp)) {
      duplicateRowsCount += 1;
    } else {
      seenFingerprints.add(fp);
    }
  }
  if (duplicateRowsCount > 0) {
    warnings.push(`${duplicateRowsCount} repeated/duplicate row(s) preserved (review advised before consolidation).`);
  }

  // 2. Missing values & arithmetic discrepancies already flagged on records
  const missingValuesCount = records.filter(
    (r) => !String(r.value || '').trim() || /empty cell detected/i.test(r.validation_note || '')
  ).length;
  const arithmeticDiscrepanciesCount = records.filter(
    (r) => /arithmetic check failed|total check failed/i.test(r.validation_note || '')
  ).length;
  if (missingValuesCount > 0) {
    warnings.push(`${missingValuesCount} cell(s) have missing/empty values.`);
  }
  if (arithmeticDiscrepanciesCount > 0) {
    warnings.push(`${arithmeticDiscrepanciesCount} row(s) have Quantity × Rate or Total arithmetic discrepancies.`);
  }

  // 3. Outlier detection (IQR fence on numeric columns with >= 4 rows)
  const numsByField = new Map<string, Array<{ rec: ExtractedDataRecord; num: number }>>();
  const unitsByField = new Map<string, Set<string>>();
  for (const r of records) {
    if (r.unit && r.unit.trim()) {
      const key = r.field_name.trim().toLowerCase();
      const set = unitsByField.get(key) || new Set<string>();
      set.add(r.unit.trim().toLowerCase());
      unitsByField.set(key, set);
    }
    const n = parseNumericAmount(r.value);
    if (n !== null && !/\b(id|code|no|serial|item)\b/i.test(r.field_name)) {
      const key = r.field_name.trim().toLowerCase();
      const arr = numsByField.get(key) || [];
      arr.push({ rec: r, num: n });
      numsByField.set(key, arr);
    }
  }

  let outliersCount = 0;
  for (const [field, entries] of numsByField.entries()) {
    if (entries.length < 4) continue;
    const sorted = entries.map((e) => e.num).sort((a, b) => a - b);
    const q1 = sorted[Math.floor(sorted.length * 0.25)];
    const q3 = sorted[Math.floor(sorted.length * 0.75)];
    const iqr = q3 - q1;
    if (iqr <= 0) continue;
    const upper = q3 + iqr * 3.0;
    const lower = q1 - iqr * 3.0;
    for (const e of entries) {
      if (e.num > upper || e.num < lower) {
        outliersCount += 1;
        if (!e.rec.validation_note) {
          e.rec.validation_note = `Numeric outlier detected in "${e.rec.field_name}" (${e.num} outside typical range [${lower.toFixed(1)}, ${upper.toFixed(1)}])`;
        }
      }
    }
    if (outliersCount > 0) {
      warnings.push(`Detected ${outliersCount} numeric outlier value(s) in column "${field}".`);
    }
  }

  // 4. Unit consistency check
  let unitInconsistenciesCount = 0;
  for (const [field, unitSet] of unitsByField.entries()) {
    if (unitSet.size > 1) {
      unitInconsistenciesCount += 1;
      warnings.push(`Mixed units (${Array.from(unitSet).join(', ')}) detected in "${field}".`);
    }
  }

  // 5. Subtotal / Total reconciliation across extracted cost tables & footer key-values
  let totalStatus: QualityControlReport['total_reconciliation_status'] = 'not_applicable';
  let totalNote = 'No document subtotal/total footer to reconcile.';
  for (const tbl of tables) {
    if (!isCostSheetHeaders(tbl.headers)) continue;
    const amtIdx = findHeaderCol(tbl.headers, [/\bamount\b/i, /\bline\s*total\b/i]);
    if (amtIdx < 0) continue;
    let sumAmt = 0;
    let countAmt = 0;
    for (const row of tbl.rows) {
      const n = parseNumericAmount(row[amtIdx] ?? '');
      if (n !== null) {
        sumAmt += n;
        countAmt += 1;
      }
    }
    const subtotalKv = keyValues.find((kv) => /^sub\s*total|subtotal$/i.test(kv.key.trim()));
    const statedSub = subtotalKv ? parseNumericAmount(subtotalKv.value) : null;
    if (countAmt > 0 && statedSub !== null) {
      const diff = Math.abs(sumAmt - statedSub);
      if (diff <= Math.max(0.05, statedSub * 0.005)) {
        totalStatus = 'reconciled';
        totalNote = `Sum of ${countAmt} line-item amount(s) (${sumAmt.toFixed(2)}) matches document Subtotal (${statedSub.toFixed(2)}).`;
      } else {
        totalStatus = 'mismatch';
        totalNote = `Line-item sum (${sumAmt.toFixed(2)}) differs from stated Subtotal (${statedSub.toFixed(2)}) by ${diff.toFixed(2)}.`;
        warnings.push(totalNote);
      }
    } else if (countAmt > 0) {
      totalStatus = 'reconciled';
      totalNote = `Computed sum across ${countAmt} line-item amount(s): ${sumAmt.toFixed(2)}.`;
    }
  }

  const avgConf = records.length
    ? records.reduce((s, r) => s + Number(r.confidence || 0), 0) / records.length
    : 0;

  return {
    overall_confidence: Number(avgConf.toFixed(3)),
    total_records: records.length,
    duplicate_rows_count: duplicateRowsCount,
    missing_values_count: missingValuesCount,
    outliers_count: outliersCount,
    unit_inconsistencies_count: unitInconsistenciesCount,
    arithmetic_discrepancies_count: arithmeticDiscrepanciesCount,
    total_reconciliation_status: totalStatus,
    total_reconciliation_note: totalNote,
    warnings,
  };
}
