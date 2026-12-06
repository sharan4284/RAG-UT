import type {
  DocumentPage,
  ExtractedDataRecord,
  ExtractedTableRecord,
  RailwaySignalRecord,
} from './store.ts';

export type BusinessValidationStatus = 'VERIFIED' | 'NEEDS_REVIEW' | 'UNCERTAIN' | 'NOT_DETECTED';

export interface DataCleaningTelemetry {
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
}

const URL_ANY_RX = /(?:https?:\/\/|file:\/\/|blob:|data:[a-z]+\/[a-z0-9.+-]+;base64,)\S+/gi;
const UNIX_PATH_RX = /(?:^|[\s(,;])(?:\/(?:tmp|app|var|home|outputs|uploads|usr|etc)\/|(?:uploads|outputs|tmp)\/)[^\s),;]+/gi;
const WIN_PATH_RX = /(?:^|[\s(,;])[A-Za-z]:\\(?:Users|Windows|Temp|app|ProgramData|Documents)[^\s),;]+/gi;
const IMAGE_FILENAME_RX = /\b[\w.-]+\.(?:png|jpe?g|webp|bmp|tiff?|svg|gif)\b/gi;
const TECH_LOG_KV_RX =
  /\b(?:ocr_engine|stored_path|file_path|image_url|original_image_path|image_width|image_height|vision_provider|tesseract|detection_meta|bbox|bounding_box|row_group_id|session_id|vector_id|chunk_index)\s*[:=]\s*[^\n|,;]+/gi;
const SYNTHETIC_SIGNAL_LOG_RX = /^Signal Head #\d+\s*:\s*ID=.*$/i;
const HEADER_COL_TECH_BLOCKLIST = new Set([
  'source document',
  'document path',
  'file path',
  'file location',
  'temp path',
  'stored path',
  'image url',
  'image path',
  'image file',
  'image dimensions',
  'ocr engine',
  'ocr confidence',
  'vision engine',
  'bbox',
  'bbox coords',
  'bbox coordinates',
  'bounding box',
  'light position',
  'reference match',
  'internal id',
  'debug log',
  'processing log',
]);

function isTechnicalMetadataHeader(header: string): boolean {
  const lower = header.trim().toLowerCase();
  if (HEADER_COL_TECH_BLOCKLIST.has(lower)) return true;
  return /^(?:bbox(?:\s*coord(?:s|inates)?)?|bounding\s*box|ocr\s*(?:engine|log|metadata|confidence)|(?:file|stored|temp|image)\s*(?:path|url|location)|debug\s*log)$/i.test(
    lower
  );
}

export function isForbiddenCellArtifact(val: string): boolean {
  const s = String(val ?? '').trim();
  if (!s) return false;
  if (/^(?:https?:\/\/|file:\/\/|blob:|data:)\S+/i.test(s)) return true;
  if (/^(?:\/)?(?:tmp|app|var|home|outputs|uploads|usr|etc)\//i.test(s)) return true;
  if (/^[A-Za-z]:\\(?:Users|Windows|Temp|app)/i.test(s)) return true;
  if (/^[\w.-]+\.(?:png|jpe?g|webp|bmp|tiff?|svg)$/i.test(s)) return true;
  if (SYNTHETIC_SIGNAL_LOG_RX.test(s)) return true;
  if (
    /^(?:\[(?:DEBUG|OCR|LOG|TRACE|INFO)\]|ocr_engine\s*[:=]|stored_path\s*[:=]|image_url\s*[:=]|bbox\s*[:=])/i.test(s)
  ) {
    return true;
  }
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

export function cleanBusinessText(raw: unknown): { text: string; strippedCount: number } {
  let s = String(raw ?? '');
  if (!s.trim()) return { text: '', strippedCount: 0 };

  let strippedCount = 0;

  if (isForbiddenCellArtifact(s)) {
    return { text: '', strippedCount: 1 };
  }

  // Remove broken replacement/control Unicode glyphs
  const beforeCtrl = s;
  s = s.replace(/[\uFFFD\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, ' ');
  if (s !== beforeCtrl) strippedCount++;

  // Strip embedded URLs & local/temp file paths & image filenames & OCR debug logs
  const replacers: RegExp[] = [URL_ANY_RX, UNIX_PATH_RX, WIN_PATH_RX, IMAGE_FILENAME_RX, TECH_LOG_KV_RX];
  for (const rx of replacers) {
    const next = s.replace(rx, ' ');
    if (next !== s) {
      strippedCount++;
      s = next;
    }
  }

  // Strip bracketed debug markers e.g. [OCR 82%] or [bbox: 10,20,30,40]
  const nextBracket = s.replace(/\[(?:OCR|CV|DEBUG|LOG|BBOX|PATH|FILE)[^\]]*\]/gi, ' ');
  if (nextBracket !== s) {
    strippedCount++;
    s = nextBracket;
  }

  // Normalize stray pipe/box-drawing OCR debris and excessive whitespace
  s = s
    .replace(/[│┃┆┇┊┋]/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/^[\s|;:,.-]+(?=[A-Za-z0-9$€£₹(])/, (m) => (m.includes('-') && /^\s*-\d/.test(s) ? '-' : ''))
    .trim();

  // Avoid leaving orphan empty punctuation after stripping
  if (/^[|/_.,:;()[\]-]+$/.test(s)) {
    return { text: '', strippedCount: strippedCount + 1 };
  }

  return { text: s, strippedCount };
}

export function isNoiseOrBannerLine(line: string): boolean {
  const s = line.trim();
  if (!s) return true;
  if (SYNTHETIC_SIGNAL_LOG_RX.test(s)) return true;
  if (/^page\s+\d+(?:\s*(?:of|\/)\s*\d+)?$/i.test(s)) return true;
  if (/^(?:confidential|internal\s+use\s+only|generated\s+(?:by|on|at)|printed\s+on|exported\s+from)\b/i.test(s)) {
    return true;
  }
  if (/^[-=_*.\s|+]{3,}$/.test(s)) return true;
  if (isForbiddenCellArtifact(s)) return true;
  return false;
}

export function cleanExtractedTables(tables: ExtractedTableRecord[]): {
  tables: ExtractedTableRecord[];
  artifactsRemoved: number;
  repeatedHeadersRemoved: number;
  noiseRowsRemoved: number;
} {
  let artifactsRemoved = 0;
  let repeatedHeadersRemoved = 0;
  let noiseRowsRemoved = 0;
  const cleanedTables: ExtractedTableRecord[] = [];

  for (const tbl of tables) {
    // Identify columns that strictly represent forbidden technical metadata
    const keepIndices: number[] = [];
    const cleanedHeaders: string[] = [];
    for (let c = 0; c < tbl.headers.length; c++) {
      const hClean = cleanBusinessText(tbl.headers[c] || `Column_${c + 1}`).text;
      if (!hClean || isTechnicalMetadataHeader(hClean)) {
        artifactsRemoved += 1;
        continue;
      }
      keepIndices.push(c);
      cleanedHeaders.push(hClean);
    }

    if (cleanedHeaders.length === 0) continue;
    const normHeaders = cleanedHeaders.map((h) => h.toLowerCase().replace(/[^a-z0-9]/g, ''));

    const cleanedRows: string[][] = [];
    for (const rawRow of tbl.rows) {
      const rowSlice = keepIndices.map((idx) => {
        const res = cleanBusinessText(rawRow[idx] ?? '');
        artifactsRemoved += res.strippedCount;
        return res.text;
      });

      const nonEmpty = rowSlice.filter((c) => c.length > 0);
      if (nonEmpty.length === 0) {
        noiseRowsRemoved += 1;
        continue;
      }

      // Detect repeated mid-table column header rows from multi-page PDF merges
      const matchHeaderCells = rowSlice.filter((cell, i) => {
        const nc = cell.toLowerCase().replace(/[^a-z0-9]/g, '');
        return nc && nc === normHeaders[i];
      }).length;
      if (matchHeaderCells >= Math.max(2, Math.ceil(cleanedHeaders.length * 0.65))) {
        repeatedHeadersRemoved += 1;
        continue;
      }

      const joinedLine = nonEmpty.join(' ');
      if (nonEmpty.length <= 2 && isNoiseOrBannerLine(joinedLine)) {
        noiseRowsRemoved += 1;
        continue;
      }

      cleanedRows.push(rowSlice);
    }

    if (cleanedRows.length > 0) {
      cleanedTables.push({
        ...tbl,
        headers: cleanedHeaders,
        rows: cleanedRows,
      });
    }
  }

  return {
    tables: cleanedTables,
    artifactsRemoved,
    repeatedHeadersRemoved,
    noiseRowsRemoved,
  };
}

export function classifyEnterpriseCategory(
  filename: string,
  fullText: string,
  signalsCount: number
): string {
  const hay = `${filename.replace(/[_.-]+/g, ' ')} ${fullText}`.toLowerCase();
  if (signalsCount > 0) {
    return 'railway_signalling';
  }
  if (
    /\b(expense\s*report|expense\s*claim|reimbursement|travel\s*expense|employee\s*(?:name|id)|per\s*diem|receipt\s*log)\b/.test(
      hay
    )
  ) {
    return 'expense_report';
  }
  if (
    /\b(account\s*number|opening\s*balance|closing\s*balance|bank\s*statement|transaction\s*id|statement\s*period|iban|ifsc)\b/.test(
      hay
    ) ||
    (/\bdebit\b/.test(hay) && /\bcredit\b/.test(hay) && /\bbalance\b/.test(hay))
  ) {
    return 'banking_statement';
  }
  if (/\b(tax\s+invoice|invoice\s*(?:no|number|#)|gstin|bill\s+to)\b/.test(hay)) {
    return 'financial_invoice';
  }
  if (
    /\b(signal\s+(?:id|identifier|aspect|head)|interlocking|colour\s+light|double\s+yellow|station\s+master|railway\s+signal)\b/.test(
      hay
    ) &&
    !/\b(cost\s+sheet|boq|invoice|purchase\s+order|quotation)\b/.test(hay)
  ) {
    return 'railway_signalling';
  }
  if (
    /\b(cost sheet|boq|bill of quantities|rate analysis|project cost estimate|material cost sheet|labour cost)\b/.test(
      hay
    )
  ) {
    return 'cost_sheet';
  }
  if (/\b(purchase\s+order|p\.?o\.?\s*(?:no|number|#)|ship\s+to|delivery\s+challan)\b/.test(hay) && !/\btax\s+invoice\b/.test(hay)) {
    return 'purchase_order';
  }
  if (/\b(quotation|quote\s*(?:no|number|#)|proforma|comparative\s+quote|valid\s+until)\b/.test(hay) && !/\btax\s+invoice\b/.test(hay)) {
    return 'quotation';
  }
  if (
    /\b(invoice|gstin|tax\s+invoice|cgst|sgst|igst|bill\s+to|subtotal|total\s+due|amount\s+paid|balance\s+due|unit\s+price)\b/.test(
      hay
    )
  ) {
    return /\b(estimate|unit rate|item no|qty)\b/.test(hay) && !/\b(invoice|gstin|cgst|sgst|igst|bill to|total due)\b/.test(hay)
      ? 'cost_sheet'
      : 'financial_invoice';
  }
  if (/\b(estimate|unit rate|grand total|item no|qty)\b/.test(hay)) {
    return 'cost_sheet';
  }
  if (/\b(voltage|frequency|tolerance|specification|impedance|schematic|relay|watt|ampere|khz|mhz)\b/.test(hay)) {
    return 'engineering_spec';
  }
  return 'general_technical';
}

export function getCategoryDisplayLabel(domain: string): string {
  const labels: Record<string, string> = {
    financial_invoice: 'Invoice Report',
    banking_statement: 'Financial Statement',
    expense_report: 'Expense Report',
    railway_signalling: 'Railway Signal Inspection',
    cost_sheet: 'Cost Estimation / BOQ',
    purchase_order: 'Purchase Order',
    quotation: 'Quotation / Proposal',
    engineering_spec: 'Technical Specification',
    general_technical: 'Business Operations Report',
  };
  return labels[domain] || 'Business Operations Report';
}

function parseNum(val: string): { num: number | null; currency: string; isPercent: boolean } {
  const s = String(val ?? '').trim();
  if (!s) return { num: null, currency: '', isPercent: false };
  const currMatch = /([$€£₹])/.exec(s);
  const currency = currMatch ? currMatch[1] : '';
  const isPercent = /%$/.test(s);
  const cleaned = s.replace(/[$€£₹,\s%]/g, '');
  if (!/^-?\d+(?:\.\d+)?$/.test(cleaned)) return { num: null, currency, isPercent };
  const n = Number(cleaned);
  return { num: Number.isFinite(n) ? n : null, currency, isPercent };
}

export function normalizeDateString(raw: string): { value: string; valid: boolean } {
  const s = cleanBusinessText(raw).text;
  if (!s) return { value: '', valid: false };
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    const d = new Date(`${s}T00:00:00Z`);
    return { value: s, valid: !Number.isNaN(d.getTime()) };
  }
  const dmy = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/.exec(s);
  if (dmy) {
    const a = Number(dmy[1]);
    const b = Number(dmy[2]);
    const y = Number(dmy[3]);
    // Support DD/MM/YYYY and MM/DD/YYYY safely
    const month = b <= 12 ? b : a <= 12 ? a : -1;
    const day = b <= 12 ? a : b;
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      const iso = `${y}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      return { value: iso, valid: true };
    }
  }
  const dMmmY = /^(\d{1,2})[-\s](Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\s](\d{4})$/i.exec(s);
  if (dMmmY) {
    const d = new Date(`${dMmmY[1]} ${dMmmY[2]} ${dMmmY[3]} UTC`);
    if (!Number.isNaN(d.getTime())) {
      return { value: d.toISOString().slice(0, 10), valid: true };
    }
  }
  const monDY = /^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+(\d{1,2}),?\s+(\d{4})$/i.exec(s);
  if (monDY) {
    const d = new Date(`${monDY[1]} ${monDY[2]} ${monDY[3]} UTC`);
    if (!Number.isNaN(d.getTime())) {
      return { value: d.toISOString().slice(0, 10), valid: true };
    }
  }
  return { value: s, valid: false };
}

function findCol(headers: string[], patterns: RegExp[]): number {
  for (const pat of patterns) {
    const idx = headers.findIndex((h) => pat.test(h.trim()));
    if (idx >= 0) return idx;
  }
  return -1;
}

function isInvoiceSummaryRow(row: string[]): boolean {
  const nonEmpty = row.map((c) => c.trim()).filter(Boolean);
  if (nonEmpty.length === 0) return true;
  const firstTwo = `${row[0] || ''} ${row[1] || ''}`.trim();
  return /^(sub\s*total|subtotal|taxable\s*amount|cgst|sgst|igst|tax|vat|gst|discount|round\s*off|grand\s*total|total\s*due|balance\s*due|amount\s*paid|total\s*amount|total)$/i.test(
    firstTwo
  );
}

function formatMoneyPreserveCurrency(num: number, currencyHint: string): string {
  const fixed = num.toFixed(2);
  return currencyHint ? `${currencyHint}${fixed}` : fixed;
}

function extractCleanKeyValueMap(
  keyValues: Array<{ key: string; value: string; page: number; confidence?: number }>,
  pages: DocumentPage[]
): Map<string, { key: string; value: string; page: number; confidence: number }> {
  const kvMap = new Map<string, { key: string; value: string; page: number; confidence: number }>();

  const ingest = (rawKey: string, rawVal: string, page: number, confidence: number) => {
    const kClean = cleanBusinessText(rawKey).text;
    const vClean = cleanBusinessText(rawVal).text;
    if (!kClean || !vClean) return;
    if (isTechnicalMetadataHeader(kClean)) return;
    if (/^(http|https|mailto|warning|note|dimensions|ocr|debug|file|path|url)$/i.test(kClean)) return;
    const norm = kClean.toLowerCase();
    if (!kvMap.has(norm)) {
      kvMap.set(norm, { key: kClean, value: vClean, page, confidence });
    }
  };

  for (const kv of keyValues) {
    ingest(kv.key, kv.value, kv.page || 1, kv.confidence ?? 0.92);
  }
  for (const pg of pages) {
    for (const rawLine of (pg.text || '').split(/\r?\n/)) {
      if (isNoiseOrBannerLine(rawLine)) continue;
      const segs = rawLine.includes(' | ') ? rawLine.split(' | ') : [rawLine];
      for (const seg of segs) {
        const trimmedSeg = seg.trim();
        const m = /^([A-Za-z][A-Za-z0-9\s/_#()-]{1,42}?)\s*[:=]+\s*(.+)$/.exec(trimmedSeg);
        if (m) {
          if (m[2].length <= 140) ingest(m[1], m[2], pg.page, pg.confidence ?? 0.9);
          continue;
        }
        const hashDocMatch =
          /^((?:invoice|inv|purchase\s+order|p\.?o\.?|quote|quotation|receipt|reference|ref)\s*(?:no\.?|number|#))\s+([A-Z0-9][A-Z0-9/_-]{2,})$/i.exec(
            trimmedSeg
          );
        if (hashDocMatch) {
          ingest(hashDocMatch[1], hashDocMatch[2], pg.page, pg.confidence ?? 0.88);
        }
      }
    }
  }
  return kvMap;
}

function lookupKv(
  kvMap: Map<string, { key: string; value: string; page: number; confidence: number }>,
  patterns: RegExp[]
): string {
  for (const pat of patterns) {
    for (const entry of kvMap.values()) {
      if (pat.test(entry.key)) return entry.value;
    }
  }
  return '';
}

function inferTransactionCategory(desc: string): string {
  const d = desc.toLowerCase();
  if (/\b(salary|payroll|wages|stipend|staff)\b/.test(d)) return 'Payroll';
  if (/\b(electric|power|water|internet|telecom|utility|utilities|gas)\b/.test(d)) return 'Utilities';
  if (/\b(flight|hotel|uber|taxi|rail|train|fuel|mileage|travel|lodging)\b/.test(d)) return 'Travel & Lodging';
  if (/\b(gst|tax|vat|irs|td[sx]|duty)\b/.test(d)) return 'Tax Payment';
  if (/\b(fee|charge|commission|interest|bank)\b/.test(d)) return 'Bank & Finance';
  if (/\b(neft|rtgs|ach|wire|transfer|upi|imps)\b/.test(d)) return 'Transfer';
  if (/\b(deposit|receipt|settlement|refund|payment\s+received|invoice)\b/.test(d)) return 'Receipts & Settlements';
  if (/\b(software|cloud|saas|license|subscription|hosting)\b/.test(d)) return 'Software & IT';
  return 'Operations';
}

function humanizeSignalColor(visibleColor: string, aspect?: string): string {
  if (aspect && aspect.trim() && aspect !== 'UNKNOWN') return aspect.trim();
  const c = String(visibleColor || '').trim().toUpperCase();
  if (!c || c === 'UNKNOWN') return 'NOT_DETECTED';
  if (c === 'OFF' || c === 'UNLIT') return 'Unlit';
  if (c.includes('DOUBLE') && c.includes('YELLOW')) return 'Double Yellow';
  if (c.includes('RED')) return 'Red';
  if (c.includes('GREEN')) return 'Green';
  if (c.includes('YELLOW')) return 'Yellow';
  if (c.includes('WHITE')) return 'White';
  return c.charAt(0) + c.slice(1).toLowerCase();
}

export function buildEnterpriseRecords(params: {
  documentId: number;
  sessionId: string;
  filename: string;
  domain: string;
  pages: DocumentPage[];
  tables: ExtractedTableRecord[];
  signals: RailwaySignalRecord[];
  targetFields?: string | null;
  keyValues?: Array<{ key: string; value: string; page: number; bbox?: { x0: number; y0: number; x1: number; y1: number }; confidence?: number }>;
  columnAliasMap?: Record<string, string>;
  nextRecordId: () => number;
}): {
  records: ExtractedDataRecord[];
  telemetry: DataCleaningTelemetry;
} {
  const {
    documentId,
    sessionId,
    filename,
    domain,
    pages,
    signals,
    keyValues = [],
    columnAliasMap = {},
    nextRecordId,
  } = params;

  const nowIso = new Date().toISOString();
  const resolveAlias = (rawHeader: string): string => {
    const trimmed = rawHeader.trim();
    return columnAliasMap[trimmed] || columnAliasMap[trimmed.toLowerCase()] || trimmed;
  };

  // Step 4 & 5: Clean extracted tables (remove artifacts, repeated headers, noise rows)
  const cleanedTblRes = cleanExtractedTables(params.tables);
  const workingTables = cleanedTblRes.tables;
  const kvMap = extractCleanKeyValueMap(keyValues, pages);

  const records: ExtractedDataRecord[] = [];
  const cleaningNotes: string[] = [];
  let artifactsRemoved = cleanedTblRes.artifactsRemoved;
  const currencySet = new Set<string>();

  const pushRowGroup = (
    groupId: string,
    pageNum: number,
    categoryTag: string,
    sourceLabel: string,
    cells: Array<{
      field: string;
      value: string;
      unit?: string;
      confidence?: number;
      vStatus?: ExtractedDataRecord['validation_status'];
      note?: string;
      origin?: ExtractedDataRecord['source_origin'];
    }>,
    overallBizStatus: BusinessValidationStatus
  ) => {
    const withStatus = [...cells];
    if (!withStatus.some((c) => /^validation\s*status$/i.test(c.field))) {
      withStatus.push({
        field: 'Validation Status',
        value: overallBizStatus,
        confidence: overallBizStatus === 'VERIFIED' ? 0.99 : 0.72,
        vStatus: overallBizStatus === 'VERIFIED' ? 'valid' : 'needs_review',
        note: overallBizStatus === 'VERIFIED' ? '' : `Row validation status: ${overallBizStatus}`,
        origin: 'ai_inferred',
      });
    }

    for (const c of withStatus) {
      const cleanedValRes = cleanBusinessText(c.value);
      artifactsRemoved += cleanedValRes.strippedCount;
      const valOut = cleanedValRes.text || (c.field === 'Validation Status' ? overallBizStatus : '');
      const vs: ExtractedDataRecord['validation_status'] =
        c.vStatus || (overallBizStatus === 'VERIFIED' ? 'valid' : 'needs_review');
      records.push({
        id: nextRecordId(),
        document_id: documentId,
        session_id: sessionId,
        row_group_id: groupId,
        field_name: resolveAlias(c.field),
        value: valOut,
        unit: c.unit || '',
        category: categoryTag,
        page_number: pageNum,
        confidence: Number((c.confidence ?? 0.91).toFixed(3)),
        validation_status: vs,
        validation_note: c.note || '',
        is_approved: vs === 'valid',
        source_ref: sourceLabel,
        source_origin: c.origin || (vs === 'needs_review' ? 'uncertain' : 'document_extracted'),
        reference_dataset_id: null,
        synced_to_excel: false,
        updated_at: nowIso,
      });
    }
  };

  let schemaColumns: string[] = [];

  // ── 1. RAILWAY SIGNAL IMAGE SCHEMA ───────────────────────────────────────
  if (signals.length > 0) {
    schemaColumns = [
      'Signal Identifier',
      'Signal Type',
      'Detected Signal Colour',
      'Observed Visual Status',
      'Location',
      'Visible Label',
      'Detection Confidence',
      'Validation Status',
    ];
    for (const sig of signals) {
      const groupId = `doc${documentId}_signal_${sig.signal_head_number}`;
      const idClean =
        sig.signal_id && sig.signal_id !== 'UNREAD'
          ? cleanBusinessText(sig.signal_id).text || 'NOT_DETECTED'
          : 'NOT_DETECTED';
      const colourLabel = humanizeSignalColor(sig.visible_light_color, sig.signal_aspect);
      const visualStatus = cleanBusinessText(sig.signal_status || 'Verify Required').text || 'Verify Required';
      const locClean = cleanBusinessText(sig.location || '').text || 'NOT_DETECTED';
      const labelClean =
        cleanBusinessText(sig.extracted_text || sig.marker_plates?.join(', ') || sig.indicators || '').text ||
        'NOT_DETECTED';
      const confPct = `${Math.round(Number(sig.confidence_score || 0) * 100)}%`;

      let bizStatus: BusinessValidationStatus = 'NEEDS_REVIEW';
      if (sig.verification_status === 'VERIFIED') bizStatus = 'VERIFIED';
      else if (sig.confidence_score < 0.6 || colourLabel === 'NOT_DETECTED') bizStatus = 'UNCERTAIN';

      pushRowGroup(
        groupId,
        1,
        'railway_signal',
        `Signal Head #${sig.signal_head_number}`,
        [
          {
            field: 'Signal Identifier',
            value: idClean,
            confidence: idClean === 'NOT_DETECTED' ? 0.55 : 0.92,
            vStatus: idClean === 'NOT_DETECTED' ? 'needs_review' : 'valid',
            note: idClean === 'NOT_DETECTED' ? 'Signal mast identifier not detected cleanly' : '',
          },
          { field: 'Signal Type', value: cleanBusinessText(sig.signal_type).text || 'Railway Signal', confidence: sig.confidence_score },
          {
            field: 'Detected Signal Colour',
            value: colourLabel,
            confidence: sig.confidence_score,
            vStatus: bizStatus === 'VERIFIED' ? 'valid' : 'needs_review',
            note: bizStatus === 'VERIFIED' ? '' : sig.safety_notice,
          },
          {
            field: 'Observed Visual Status',
            value: visualStatus,
            confidence: sig.confidence_score,
            vStatus: bizStatus === 'VERIFIED' ? 'valid' : 'needs_review',
            origin: 'ai_inferred',
          },
          { field: 'Location', value: locClean, confidence: locClean === 'NOT_DETECTED' ? 0.6 : 0.9 },
          { field: 'Visible Label', value: labelClean, confidence: labelClean === 'NOT_DETECTED' ? 0.6 : 0.88 },
          { field: 'Detection Confidence', value: confPct, confidence: sig.confidence_score },
        ],
        bizStatus
      );
    }
  }

  // ── 2. INVOICE SCHEMA ────────────────────────────────────────────────────
  else if (domain === 'financial_invoice') {
    schemaColumns = [
      'Invoice Number',
      'Invoice Date',
      'Vendor Name',
      'Customer Name',
      'Item Description',
      'Quantity',
      'Unit Price',
      'Tax Rate',
      'Tax Amount',
      'Subtotal',
      'Total Amount',
      'Payment Status',
      'Validation Status',
    ];
    const invNo = lookupKv(kvMap, [/^(?:invoice|inv)\s*(?:no|number|#)$/i]) || 'NOT_DETECTED';
    const rawInvDate = lookupKv(kvMap, [/^(?:invoice|bill)\s*date$/i, /^date$/i]);
    const invDateNorm = rawInvDate ? normalizeDateString(rawInvDate) : { value: 'NOT_DETECTED', valid: false };
    const vendor = lookupKv(kvMap, [/^(?:vendor|supplier|seller|from)(?:\s*name)?$/i]) || 'NOT_DETECTED';
    const customer = lookupKv(kvMap, [/^(?:customer|buyer|client|bill\s*to)(?:\s*name)?$/i]) || 'NOT_DETECTED';
    const payStatus = lookupKv(kvMap, [/^(?:payment\s*status|status)$/i]) || 'Pending Review';
    const docTaxRate = lookupKv(kvMap, [/^(?:tax|gst|vat)\s*rate$/i]);

    const itemTables = workingTables.filter((t) => t.rows.some((r) => !isInvoiceSummaryRow(r)));
    let rowSerial = 0;

    for (const tbl of itemTables) {
      const descIdx = findCol(tbl.headers, [/\b(description|item|particulars|service|product|goods)\b/i]);
      const qtyIdx = findCol(tbl.headers, [/^qty$/i, /\bquantity\b/i]);
      const priceIdx = findCol(tbl.headers, [/\bunit\s*(price|rate|cost)\b/i, /\brate\b/i, /\bprice\b/i]);
      const taxRateIdx = findCol(tbl.headers, [/\b(tax|gst|vat)\s*rate\b/i, /\btax\s*%/i]);
      const taxAmtIdx = findCol(tbl.headers, [/^tax(\s*amount)?$/i, /\b(gst|vat|cgst|sgst|igst)\s*amount\b/i]);
      let subIdx = findCol(tbl.headers, [/\bsubtotal\b/i, /\btaxable(?:\s*amount)?\b/i, /\bline\s*total\b/i, /^(?:item\s*)?amount$/i]);
      const totIdx = findCol(tbl.headers, [/\btotal\s*amount\b/i, /\btotal\b/i, /\bnet\s*amount\b/i]);
      if (subIdx === taxAmtIdx || subIdx === totIdx) subIdx = -1;

      for (const row of tbl.rows) {
        if (isInvoiceSummaryRow(row)) continue;
        rowSerial += 1;
        const groupId = `doc${documentId}_inv_${rowSerial}`;
        const isFirstRow = rowSerial === 1;

        const descVal =
          (descIdx >= 0 ? row[descIdx] : row.find((c) => c && !/^-?[$€£₹]?\d[\d.,%]*$/.test(c))) || 'NOT_DETECTED';
        const qtyRaw = qtyIdx >= 0 ? row[qtyIdx] : '';
        const priceRaw = priceIdx >= 0 ? row[priceIdx] : '';
        const taxRateVal = (taxRateIdx >= 0 ? row[taxRateIdx] : docTaxRate) || '';
        const taxAmtRaw = taxAmtIdx >= 0 ? row[taxAmtIdx] : '';
        let subRaw = subIdx >= 0 ? row[subIdx] : '';
        const totRaw = totIdx >= 0 ? row[totIdx] : subRaw;

        const qP = parseNum(qtyRaw);
        const pP = parseNum(priceRaw);
        const tP = parseNum(taxAmtRaw);
        let sP = parseNum(subRaw);
        const totP = parseNum(totRaw);
        if (subIdx < 0 && qP.num !== null && pP.num !== null && totP.num !== null) {
          const lineProd = Number((qP.num * pP.num).toFixed(2));
          if (
            (tP.num !== null && Math.abs(lineProd + tP.num - totP.num) <= 0.1) ||
            (tP.num === null && Math.abs(lineProd - totP.num) <= 0.1)
          ) {
            subRaw = formatMoneyPreserveCurrency(lineProd, pP.currency || totP.currency || '');
            sP = parseNum(subRaw);
          }
        }
        for (const cur of [pP.currency, tP.currency, sP.currency, totP.currency]) {
          if (cur) currencySet.add(cur);
        }

        let mathNote = '';
        let bizStatus: BusinessValidationStatus = 'VERIFIED';
        if (qP.num !== null && pP.num !== null && sP.num !== null) {
          const expectedSub = Number((qP.num * pP.num).toFixed(2));
          if (Math.abs(expectedSub - sP.num) > Math.max(0.05, Math.abs(expectedSub) * 0.005)) {
            mathNote = `Arithmetic check failed: ${qP.num} × ${pP.num} = ${expectedSub}, extracted Subtotal is ${sP.num}`;
            bizStatus = 'NEEDS_REVIEW';
          }
        }
        if (sP.num !== null && tP.num !== null && totP.num !== null && totIdx >= 0 && subIdx !== totIdx) {
          const expectedTot = Number((sP.num + tP.num).toFixed(2));
          if (Math.abs(expectedTot - totP.num) > Math.max(0.05, Math.abs(expectedTot) * 0.005)) {
            mathNote = mathNote
              ? `${mathNote}; Total check failed: ${sP.num} + ${tP.num} != ${totP.num}`
              : `Total check failed: ${sP.num} + ${tP.num} = ${expectedTot}, extracted Total is ${totP.num}`;
            bizStatus = 'NEEDS_REVIEW';
          }
        }
        if (rawInvDate && !invDateNorm.valid) bizStatus = 'UNCERTAIN';
        if (descVal === 'NOT_DETECTED' || (!sP.num && !totP.num)) bizStatus = 'NEEDS_REVIEW';

        // Compute clean display values only if already present — never invent numbers!
        const currHint = pP.currency || sP.currency || totP.currency || '';
        const formattedPrice = pP.num !== null ? formatMoneyPreserveCurrency(pP.num, pP.currency || currHint) : priceRaw;
        const formattedSub = sP.num !== null ? formatMoneyPreserveCurrency(sP.num, sP.currency || currHint) : subRaw;
        const formattedTax = tP.num !== null ? formatMoneyPreserveCurrency(tP.num, tP.currency || currHint) : taxAmtRaw;
        const formattedTot = totP.num !== null ? formatMoneyPreserveCurrency(totP.num, totP.currency || currHint) : totRaw;

        pushRowGroup(
          groupId,
          tbl.page_number,
          'financial_invoice',
          `${tbl.title} Line ${rowSerial}`,
          [
            { field: 'Invoice Number', value: isFirstRow ? invNo : '' },
            {
              field: 'Invoice Date',
              value: isFirstRow ? invDateNorm.value : '',
              vStatus: isFirstRow && rawInvDate && !invDateNorm.valid ? 'needs_review' : 'valid',
            },
            { field: 'Vendor Name', value: isFirstRow ? vendor : '' },
            { field: 'Customer Name', value: isFirstRow ? customer : '' },
            {
              field: 'Item Description',
              value: descVal,
              vStatus: descVal === 'NOT_DETECTED' ? 'needs_review' : 'valid',
            },
            { field: 'Quantity', value: qtyRaw },
            { field: 'Unit Price', value: formattedPrice },
            { field: 'Tax Rate', value: taxRateVal },
            { field: 'Tax Amount', value: formattedTax },
            {
              field: 'Subtotal',
              value: formattedSub,
              vStatus: mathNote.includes('Arithmetic check failed') ? 'needs_review' : 'valid',
              note: mathNote.includes('Arithmetic check failed') ? mathNote : '',
            },
            {
              field: 'Total Amount',
              value: formattedTot,
              vStatus: mathNote.includes('Total check failed') ? 'needs_review' : 'valid',
              note: mathNote.includes('Total check failed') ? mathNote : '',
            },
            { field: 'Payment Status', value: isFirstRow ? payStatus : '' },
          ],
          bizStatus
        );
      }
    }

    // Fallback if invoice had KV header totals without an item table
    if (records.length === 0 && kvMap.size > 0) {
      const subKv = lookupKv(kvMap, [/^sub\s*total$/i, /^subtotal$/i, /^taxable/i]);
      const taxKv = lookupKv(kvMap, [/^(?:total\s*)?(?:tax|gst|vat)(?:\s*amount)?$/i]);
      const totKv = lookupKv(kvMap, [/^(?:grand\s*total|total\s*due|invoice\s*total|total\s*amount)$/i]);
      const descKv = lookupKv(kvMap, [/^(?:description|particulars|service|item)$/i]) || 'Invoice Summary';
      pushRowGroup(
        `doc${documentId}_inv_1`,
        1,
        'financial_invoice',
        'Invoice Summary',
        [
          { field: 'Invoice Number', value: invNo },
          { field: 'Invoice Date', value: invDateNorm.value },
          { field: 'Vendor Name', value: vendor },
          { field: 'Customer Name', value: customer },
          { field: 'Item Description', value: descKv },
          { field: 'Quantity', value: lookupKv(kvMap, [/^qty$/i, /^quantity$/i]) },
          { field: 'Unit Price', value: lookupKv(kvMap, [/^unit\s*price$/i, /^rate$/i]) },
          { field: 'Tax Rate', value: docTaxRate },
          { field: 'Tax Amount', value: taxKv },
          { field: 'Subtotal', value: subKv },
          { field: 'Total Amount', value: totKv },
          { field: 'Payment Status', value: payStatus },
        ],
        invNo === 'NOT_DETECTED' || (!subKv && !totKv) ? 'NEEDS_REVIEW' : 'VERIFIED'
      );
    }
  }

  // ── 3. FINANCIAL DOCUMENT / BANK STATEMENT SCHEMA ────────────────────────
  else if (domain === 'banking_statement') {
    schemaColumns = [
      'Transaction Date',
      'Transaction ID',
      'Description',
      'Debit',
      'Credit',
      'Balance',
      'Reference Number',
      'Transaction Category',
      'Validation Status',
    ];
    let txSerial = 0;
    let prevBal: number | null = null;

    for (const tbl of workingTables) {
      const dateIdx = findCol(tbl.headers, [/\b(transaction\s*date|date|posted|value\s*date)\b/i]);
      const idIdx = findCol(tbl.headers, [/\b(transaction\s*id|tx\s*id|txn\s*id|entry\s*id)\b/i]);
      const descIdx = findCol(tbl.headers, [/\b(description|narration|particulars|details|memo)\b/i]);
      const debitIdx = findCol(tbl.headers, [/\b(debit|withdrawal|dr|paid\s*out)\b/i]);
      const creditIdx = findCol(tbl.headers, [/\b(credit|deposit|cr|paid\s*in)\b/i]);
      const balIdx = findCol(tbl.headers, [/\b(balance|closing|running\s*balance)\b/i]);
      const refIdx = findCol(tbl.headers, [/\b(reference|ref\s*(?:no|number|#)|cheque|utr)\b/i]);
      const catIdx = findCol(tbl.headers, [/\b(category|type)\b/i]);

      for (const row of tbl.rows) {
        txSerial += 1;
        const groupId = `doc${documentId}_tx_${txSerial}`;
        const rawDate = dateIdx >= 0 ? row[dateIdx] : '';
        const normDate = rawDate ? normalizeDateString(rawDate) : { value: '', valid: false };
        const txId = (idIdx >= 0 ? row[idIdx] : '') || `TX-${String(txSerial).padStart(4, '0')}`;
        const desc = (descIdx >= 0 ? row[descIdx] : '') || 'NOT_DETECTED';
        const debitRaw = debitIdx >= 0 ? row[debitIdx] : '';
        const creditRaw = creditIdx >= 0 ? row[creditIdx] : '';
        const balRaw = balIdx >= 0 ? row[balIdx] : '';
        const refNo = refIdx >= 0 ? row[refIdx] : '';
        const catVal = (catIdx >= 0 ? row[catIdx] : '') || inferTransactionCategory(desc);

        const dP = parseNum(debitRaw);
        const cP = parseNum(creditRaw);
        const bP = parseNum(balRaw);
        for (const cur of [dP.currency, cP.currency, bP.currency]) {
          if (cur) currencySet.add(cur);
        }

        let bizStatus: BusinessValidationStatus = 'VERIFIED';
        let balNote = '';
        if (prevBal !== null && bP.num !== null) {
          const expectedBal = Number((prevBal + (cP.num ?? 0) - (dP.num ?? 0)).toFixed(2));
          if (Math.abs(expectedBal - bP.num) > 0.05) {
            bizStatus = 'NEEDS_REVIEW';
            balNote = `Balance reconciliation check: prev ${prevBal} + credit ${cP.num ?? 0} - debit ${dP.num ?? 0} = ${expectedBal}, extracted ${bP.num}`;
          }
        }
        if (bP.num !== null) prevBal = bP.num;
        if (rawDate && !normDate.valid) bizStatus = 'UNCERTAIN';
        if (desc === 'NOT_DETECTED') bizStatus = 'NEEDS_REVIEW';

        pushRowGroup(
          groupId,
          tbl.page_number,
          'banking_statement',
          `${tbl.title} Tx ${txSerial}`,
          [
            {
              field: 'Transaction Date',
              value: normDate.value || rawDate || 'NOT_DETECTED',
              vStatus: rawDate && normDate.valid ? 'valid' : 'needs_review',
            },
            { field: 'Transaction ID', value: txId },
            { field: 'Description', value: desc },
            { field: 'Debit', value: dP.num !== null ? formatMoneyPreserveCurrency(dP.num, dP.currency) : '' },
            { field: 'Credit', value: cP.num !== null ? formatMoneyPreserveCurrency(cP.num, cP.currency) : '' },
            {
              field: 'Balance',
              value: bP.num !== null ? formatMoneyPreserveCurrency(bP.num, bP.currency) : balRaw,
              vStatus: balNote ? 'needs_review' : 'valid',
              note: balNote,
            },
            { field: 'Reference Number', value: refNo },
            { field: 'Transaction Category', value: catVal, origin: catIdx >= 0 ? 'document_extracted' : 'ai_inferred' },
          ],
          bizStatus
        );
      }
    }
  }

  // ── 4. EXPENSE REPORT SCHEMA ─────────────────────────────────────────────
  else if (domain === 'expense_report') {
    schemaColumns = [
      'Date',
      'Employee Name',
      'Expense Category',
      'Description',
      'Amount',
      'Tax',
      'Payment Method',
      'Approval Status',
      'Validation Status',
    ];
    const defaultEmp = lookupKv(kvMap, [/^(?:employee|claimant|staff|submitted\s*by)(?:\s*name)?$/i]) || 'NOT_DETECTED';
    const defaultMethod = lookupKv(kvMap, [/^(?:payment\s*method|card|paid\s*via)$/i]) || 'Corporate Card';
    const defaultApproval = lookupKv(kvMap, [/^(?:approval\s*status|approved|status)$/i]) || 'Pending Review';
    let expSerial = 0;

    for (const tbl of workingTables) {
      const dateIdx = findCol(tbl.headers, [/\b(date|expense\s*date)\b/i]);
      const empIdx = findCol(tbl.headers, [/\b(employee|name|claimant|staff)\b/i]);
      const catIdx = findCol(tbl.headers, [/\b(category|expense\s*type|type)\b/i]);
      const descIdx = findCol(tbl.headers, [/\b(description|particulars|merchant|details|item)\b/i]);
      const amtIdx = findCol(tbl.headers, [/\b(amount|total|cost|expense)\b/i]);
      const taxIdx = findCol(tbl.headers, [/\b(tax|gst|vat)\b/i]);
      const payIdx = findCol(tbl.headers, [/\b(payment\s*method|method|mode|card)\b/i]);
      const appIdx = findCol(tbl.headers, [/\b(approval|status)\b/i]);

      for (const row of tbl.rows) {
        if (isInvoiceSummaryRow(row)) continue;
        expSerial += 1;
        const groupId = `doc${documentId}_exp_${expSerial}`;
        const rawDate = dateIdx >= 0 ? row[dateIdx] : '';
        const normDate = rawDate ? normalizeDateString(rawDate) : { value: 'NOT_DETECTED', valid: false };
        const emp = (empIdx >= 0 ? row[empIdx] : '') || defaultEmp;
        const desc = (descIdx >= 0 ? row[descIdx] : '') || 'NOT_DETECTED';
        const cat = (catIdx >= 0 ? row[catIdx] : '') || inferTransactionCategory(desc);
        const amtRaw = amtIdx >= 0 ? row[amtIdx] : '';
        const taxRaw = taxIdx >= 0 ? row[taxIdx] : '';
        const method = (payIdx >= 0 ? row[payIdx] : '') || defaultMethod;
        const approval = (appIdx >= 0 ? row[appIdx] : '') || defaultApproval;

        const aP = parseNum(amtRaw);
        const tP = parseNum(taxRaw);
        if (aP.currency) currencySet.add(aP.currency);
        if (tP.currency) currencySet.add(tP.currency);

        let bizStatus: BusinessValidationStatus = 'VERIFIED';
        if ((rawDate && !normDate.valid) || aP.num === null || desc === 'NOT_DETECTED') {
          bizStatus = aP.num === null ? 'NEEDS_REVIEW' : 'UNCERTAIN';
        }

        pushRowGroup(
          groupId,
          tbl.page_number,
          'expense_report',
          `${tbl.title} Expense ${expSerial}`,
          [
            { field: 'Date', value: normDate.value || rawDate },
            { field: 'Employee Name', value: emp },
            { field: 'Expense Category', value: cat, origin: catIdx >= 0 ? 'document_extracted' : 'ai_inferred' },
            { field: 'Description', value: desc },
            {
              field: 'Amount',
              value: aP.num !== null ? formatMoneyPreserveCurrency(aP.num, aP.currency) : amtRaw,
              vStatus: aP.num === null ? 'needs_review' : 'valid',
              note: aP.num === null ? 'Expense amount could not be parsed cleanly as numeric' : '',
            },
            { field: 'Tax', value: tP.num !== null ? formatMoneyPreserveCurrency(tP.num, tP.currency) : taxRaw },
            { field: 'Payment Method', value: method },
            { field: 'Approval Status', value: approval },
          ],
          bizStatus
        );
      }
    }
  }

  // ── 5. CLEAN BUSINESS TABLES (Cost Sheets / BOQs / POs / General Clean Tables) ─
  if (records.length === 0 && workingTables.length > 0) {
    for (const tbl of workingTables) {
      const qtyIdx = findCol(tbl.headers, [/^qty$/i, /\bquantity\b/i]);
      const rateIdx = findCol(tbl.headers, [/\brate\b/i, /\bunit\s*(price|cost|rate)\b/i]);
      const amtIdx = findCol(tbl.headers, [/\bamount\b/i, /\bline\s*total\b/i, /\bsubtotal\b/i]);
      const taxIdx = findCol(tbl.headers, [/^tax(\s*amount)?$/i, /\bgst\s*amount\b/i, /\bvat\b/i]);
      const totalIdx = findCol(tbl.headers, [/\bgrand\s*total\b/i, /^total$/i]);
      const hasUnitCol = tbl.headers.some((h) => /^unit$/i.test(h.trim()));
      const isCost = (qtyIdx >= 0 && rateIdx >= 0) || (qtyIdx >= 0 && amtIdx >= 0) || (rateIdx >= 0 && amtIdx >= 0);

      if (schemaColumns.length === 0) {
        schemaColumns = [...tbl.headers, 'Validation Status'];
      }

      for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
        const row = tbl.rows[rIdx];
        const groupId = `doc${documentId}_t${tbl.table_index}_r${rIdx + 1}`;
        let rowArithmeticNote = '';
        let rowTotalNote = '';

        if (isCost && qtyIdx >= 0 && rateIdx >= 0 && amtIdx >= 0) {
          const q = parseNum(row[qtyIdx] ?? '').num;
          const rt = parseNum(row[rateIdx] ?? '').num;
          const am = parseNum(row[amtIdx] ?? '').num;
          if (q !== null && rt !== null && am !== null) {
            const expected = Number((q * rt).toFixed(2));
            if (Math.abs(expected - am) > Math.max(0.05, Math.abs(expected) * 0.005)) {
              rowArithmeticNote = `Arithmetic check failed: ${q} × ${rt} = ${expected}, extracted Amount is ${am}`;
            }
          }
        }
        if (isCost && amtIdx >= 0 && taxIdx >= 0 && totalIdx >= 0) {
          const am = parseNum(row[amtIdx] ?? '').num;
          const tx = parseNum(row[taxIdx] ?? '').num;
          const tot = parseNum(row[totalIdx] ?? '').num;
          if (am !== null && tx !== null && tot !== null) {
            const expectedTot = Number((am + tx).toFixed(2));
            if (Math.abs(expectedTot - tot) > Math.max(0.05, Math.abs(expectedTot) * 0.005)) {
              rowTotalNote = `Total check failed: ${am} + ${tx} = ${expectedTot}, extracted Total is ${tot}`;
            }
          }
        }

        let hasEmpty = false;
        const cells: Array<{
          field: string;
          value: string;
          unit?: string;
          confidence?: number;
          vStatus?: ExtractedDataRecord['validation_status'];
          note?: string;
          origin?: ExtractedDataRecord['source_origin'];
        }> = [];

        for (let cIdx = 0; cIdx < tbl.headers.length; cIdx++) {
          const hdr = resolveAlias(tbl.headers[cIdx]);
          const val = String(row[cIdx] ?? '').trim();
          const p = parseNum(val);
          if (p.currency) currencySet.add(p.currency);
          if (!val) hasEmpty = true;

          const isAmtMismatch = Boolean(rowArithmeticNote && cIdx === amtIdx);
          const isTotMismatch = Boolean(rowTotalNote && cIdx === totalIdx);
          const isMismatch = isAmtMismatch || isTotMismatch;

          let finalVal = val;
          let finalUnit = '';
          if (!hasUnitCol && val) {
            const unitMatch = /^(-?\d[\d,]*(?:\.\d+)?)\s*(kV|V|mV|A|mA|kW|MW|W|Hz|kHz|MHz|km\/h|mph|km|m|mm|cm|kg|g|ms|s|%|USD|EUR|GBP|INR|Ω|Ohm|Nos|Meter|Meters|Lot|Set|Sets|Pcs|Units)$/i.exec(
              val
            );
            if (unitMatch) {
              finalVal = unitMatch[1];
              finalUnit = unitMatch[2];
            }
          }

          cells.push({
            field: hdr,
            value: finalVal,
            unit: finalUnit,
            confidence: isMismatch ? 0.62 : !val ? 0.55 : tbl.confidence || 0.92,
            vStatus: isMismatch || !val ? 'needs_review' : 'valid',
            note: isAmtMismatch ? rowArithmeticNote : isTotMismatch ? rowTotalNote : !val ? 'Empty cell detected in table row' : '',
            origin: isMismatch || !val ? 'uncertain' : 'document_extracted',
          });
        }

        const bizStatus: BusinessValidationStatus =
          rowArithmeticNote || rowTotalNote || hasEmpty ? 'NEEDS_REVIEW' : 'VERIFIED';

        pushRowGroup(groupId, tbl.page_number, isCost ? 'cost_sheet' : domain, `${tbl.title} Row ${rIdx + 1}`, cells, bizStatus);
      }
    }
  }

  // ── 6. GENERAL BUSINESS DOCUMENT SCHEMA (No Tables / Key-Value / Prose) ──
  if (records.length === 0) {
    schemaColumns = [
      'Record Number',
      'Category',
      'Date',
      'Name',
      'Description',
      'Amount',
      'Reference Number',
      'Status',
      'Validation Status',
    ];

    const categoryLabel = getCategoryDisplayLabel(domain);
    const defaultDateRaw = lookupKv(kvMap, [/(?:date|issued|period|timestamp)/i]);
    const defaultDateNorm = defaultDateRaw ? normalizeDateString(defaultDateRaw) : { value: '', valid: false };
    const defaultName =
      lookupKv(kvMap, [/^(?:vendor|supplier|customer|client|employee|company|entity|party|station|name)$/i]) || '';
    const defaultRef =
      lookupKv(kvMap, [/^(?:ref|reference|invoice|po|order|contract|ticket|signal|document)\s*(?:no|number|id|#)?$/i]) || '';
    const defaultStatus = lookupKv(kvMap, [/^(?:status|payment\s*status|approval\s*status|state)$/i]) || 'Extracted';
    const defaultAmt =
      lookupKv(kvMap, [/^(?:grand\s*total|total\s*amount|total|amount|net\s*amount|balance|value)$/i]) || '';

    // Build clean business rows from unstructured lines + KV if available
    const candidateLines: Array<{ page: number; line: string }> = [];
    const seenLineNorm = new Set<string>();
    for (const pg of pages) {
      for (const rawLine of (pg.text || '').split(/\r?\n/)) {
        const cleanedLine = cleanBusinessText(rawLine).text;
        if (!cleanedLine || cleanedLine.length < 6) continue;
        if (isNoiseOrBannerLine(cleanedLine)) continue;
        const normL = cleanedLine.toLowerCase();
        if (seenLineNorm.has(normL)) continue;
        seenLineNorm.add(normL);
        candidateLines.push({ page: pg.page, line: cleanedLine });
      }
    }

    // If clean KV pairs exist, emit structured business record(s) without internal metadata
    if (kvMap.size >= 2) {
      const bizPairs = Array.from(kvMap.values()).filter((e) => !isTechnicalMetadataHeader(e.key));
      const summaryDesc = bizPairs
        .slice(0, 6)
        .map((e) => `${e.key}: ${e.value}`)
        .join(' | ');
      const amtParsed = parseNum(defaultAmt);
      if (amtParsed.currency) currencySet.add(amtParsed.currency);
      const bizStatus: BusinessValidationStatus =
        defaultDateRaw && !defaultDateNorm.valid ? 'UNCERTAIN' : summaryDesc ? 'VERIFIED' : 'NEEDS_REVIEW';

      pushRowGroup(
        `doc${documentId}_biz_1`,
        1,
        domain,
        'Business Key-Value Record',
        [
          { field: 'Record Number', value: 'REC-001' },
          { field: 'Category', value: categoryLabel },
          { field: 'Date', value: defaultDateNorm.value || defaultDateRaw || 'NOT_DETECTED' },
          { field: 'Name', value: defaultName || 'NOT_DETECTED' },
          { field: 'Description', value: summaryDesc },
          { field: 'Amount', value: amtParsed.num !== null ? formatMoneyPreserveCurrency(amtParsed.num, amtParsed.currency) : defaultAmt },
          { field: 'Reference Number', value: defaultRef || 'NOT_DETECTED' },
          { field: 'Status', value: defaultStatus },
        ],
        bizStatus
      );
    } else if (candidateLines.length > 0) {
      // Extract meaningful business sentences/items from prose without dumping raw OCR logs
      let recIdx = 0;
      for (const item of candidateLines.slice(0, 40)) {
        const amtMatch = /([$€£₹]\s?-?\d[\d,]*(?:\.\d+)?|\b\d[\d,]*\.\d{2}\b)/.exec(item.line);
        const dateMatch = /(\b\d{4}-\d{2}-\d{2}\b|\b\d{1,2}[\/-]\d{1,2}[\/-]\d{4}\b)/.exec(item.line);
        const refMatch = /\b([A-Z]{2,6}-\d{2,8}|INV-\w+|PO-\w+|REF-\w+|SIG-\w+)\b/.exec(item.line);
        const hasSignalData = Boolean(amtMatch || dateMatch || refMatch || item.line.includes(':'));
        if (!hasSignalData && candidateLines.length > 5) continue;

        recIdx += 1;
        const parsedDate = dateMatch ? normalizeDateString(dateMatch[1]) : { value: defaultDateNorm.value || 'NOT_DETECTED', valid: Boolean(defaultDateNorm.valid) };
        const amtStr = amtMatch ? amtMatch[1] : '';
        const aP = parseNum(amtStr);
        if (aP.currency) currencySet.add(aP.currency);

        pushRowGroup(
          `doc${documentId}_biz_${recIdx}`,
          item.page,
          domain,
          `Page ${item.page} Item ${recIdx}`,
          [
            { field: 'Record Number', value: `REC-${String(recIdx).padStart(3, '0')}` },
            { field: 'Category', value: categoryLabel },
            { field: 'Date', value: parsedDate.value || 'NOT_DETECTED' },
            { field: 'Name', value: defaultName || 'NOT_DETECTED' },
            { field: 'Description', value: item.line.slice(0, 220) },
            { field: 'Amount', value: aP.num !== null ? formatMoneyPreserveCurrency(aP.num, aP.currency) : '' },
            { field: 'Reference Number', value: (refMatch ? refMatch[1] : defaultRef) || 'NOT_DETECTED' },
            { field: 'Status', value: defaultStatus },
          ],
          hasSignalData ? 'VERIFIED' : 'UNCERTAIN'
        );
      }
      if (records.length === 0) {
        // Structured single concise business summary without raw OCR garbage
        const firstClean = candidateLines.slice(0, 3).map((c) => c.line).join('; ').slice(0, 220);
        pushRowGroup(
          `doc${documentId}_biz_1`,
          1,
          domain,
          'Document Summary',
          [
            { field: 'Record Number', value: 'REC-001' },
            { field: 'Category', value: categoryLabel },
            { field: 'Date', value: defaultDateNorm.value || 'NOT_DETECTED' },
            { field: 'Name', value: defaultName || 'NOT_DETECTED' },
            { field: 'Description', value: firstClean },
            { field: 'Amount', value: defaultAmt },
            { field: 'Reference Number', value: defaultRef || 'NOT_DETECTED' },
            { field: 'Status', value: defaultStatus },
          ],
          'UNCERTAIN'
        );
      }
    } else {
      pushRowGroup(
        `doc${documentId}_biz_1`,
        1,
        domain,
        'Empty Document Notice',
        [
          { field: 'Record Number', value: 'REC-001' },
          { field: 'Category', value: categoryLabel },
          { field: 'Date', value: 'NOT_DETECTED' },
          { field: 'Name', value: 'NOT_DETECTED' },
          { field: 'Description', value: 'No structured business records detected in uploaded document' },
          { field: 'Amount', value: '' },
          { field: 'Reference Number', value: 'NOT_DETECTED' },
          { field: 'Status', value: 'NOT_DETECTED' },
        ],
        'NOT_DETECTED'
      );
    }
  }

  // Step 6: Automatic Business Row Deduplication (preserve first occurrence, count removed duplicates)
  const deduped = deduplicateBusinessRowGroups(records);

  if (currencySet.size > 1) {
    cleaningNotes.push(`Mixed currencies detected (${Array.from(currencySet).join(', ')}) — human review advised.`);
  }
  if (artifactsRemoved > 0) {
    cleaningNotes.push(`Removed ${artifactsRemoved} technical/OCR/path/URL artifact(s).`);
  }
  if (cleanedTblRes.repeatedHeadersRemoved > 0) {
    cleaningNotes.push(`Stripped ${cleanedTblRes.repeatedHeadersRemoved} repeated mid-table header row(s).`);
  }
  if (deduped.duplicatesRemoved > 0) {
    cleaningNotes.push(`Deduplicated ${deduped.duplicatesRemoved} repeated business row(s).`);
  }

  // Summarize canonical statuses across row groups
  const groupStatuses = new Map<string, BusinessValidationStatus>();
  for (const r of deduped.records) {
    if (r.field_name === 'Validation Status') {
      const s = r.value as BusinessValidationStatus;
      groupStatuses.set(r.row_group_id, s);
    }
  }
  let verifiedCount = 0;
  let reviewCount = 0;
  let uncertainCount = 0;
  let notDetectedCount = 0;
  for (const st of groupStatuses.values()) {
    if (st === 'VERIFIED') verifiedCount++;
    else if (st === 'UNCERTAIN') uncertainCount++;
    else if (st === 'NOT_DETECTED') notDetectedCount++;
    else reviewCount++;
  }

  return {
    records: deduped.records,
    telemetry: {
      category_detected: domain,
      category_label: getCategoryDisplayLabel(domain),
      schema_columns: schemaColumns,
      artifacts_removed_count: artifactsRemoved,
      repeated_headers_removed_count: cleanedTblRes.repeatedHeadersRemoved,
      noise_rows_removed_count: cleanedTblRes.noiseRowsRemoved,
      duplicates_removed_count: deduped.duplicatesRemoved,
      records_verified_count: verifiedCount,
      records_needs_review_count: reviewCount,
      records_uncertain_count: uncertainCount,
      records_not_detected_count: notDetectedCount,
      cleaning_notes: cleaningNotes,
    },
  };
}

export function deduplicateBusinessRowGroups(records: ExtractedDataRecord[]): {
  records: ExtractedDataRecord[];
  duplicatesRemoved: number;
} {
  const byGroup = new Map<string, ExtractedDataRecord[]>();
  const groupOrder: string[] = [];
  for (const rec of records) {
    if (!byGroup.has(rec.row_group_id)) {
      byGroup.set(rec.row_group_id, []);
      groupOrder.push(rec.row_group_id);
    }
    byGroup.get(rec.row_group_id)!.push(rec);
  }

  const seenFingerprints = new Set<string>();
  const kept: ExtractedDataRecord[] = [];
  let duplicatesRemoved = 0;

  for (const gid of groupOrder) {
    const grp = byGroup.get(gid)!;
    // Build business fingerprint excluding transient synthetic Record Number & Validation Status
    const fpParts = grp
      .filter((r) => r.field_name !== 'Record Number' && r.field_name !== 'Validation Status')
      .map((r) => `${r.field_name.toLowerCase()}=${r.value.trim().toLowerCase()}|${r.unit.trim().toLowerCase()}`)
      .sort();
    const fp = fpParts.join('\u001f');
    if (fp && seenFingerprints.has(fp)) {
      duplicatesRemoved += 1;
      continue;
    }
    if (fp) seenFingerprints.add(fp);
    kept.push(...grp);
  }

  return { records: kept, duplicatesRemoved };
}
