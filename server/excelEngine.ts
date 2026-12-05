import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import type { ExtractedDataRecord, PersistentStore } from './store.ts';

export interface SheetInspection {
  sheet_name: string;
  headers: string[];
  row_count: number;
  column_types: Record<string, string>;
  has_formulas: boolean;
}

export interface WorkbookInspection {
  workbook_name: string;
  file_path: string;
  active_worksheet: string;
  sheets: SheetInspection[];
}

export interface ExcelWriteResult {
  workbook_name: string;
  file_path: string;
  worksheet_name: string;
  engine_used: string;
  rows_added: number;
  rows_updated: number;
  duplicates_skipped: number;
  verified: boolean;
  verification_details: string;
  status: 'synchronized' | 'awaiting_approval' | 'failed';
  error_message?: string;
}

const SYNONYM_GROUPS: string[][] = [
  ['source document', 'document', 'filename', 'file', 'source'],
  ['signal id', 'signal no', 'signal number', 'mast id', 'signal_id'],
  ['visible light color', 'aspect', 'signal color', 'light color', 'colour', 'color'],
  ['illumination status', 'illumination', 'lamp status', 'lit status'],
  ['confidence score', 'confidence', 'score', 'accuracy'],
  ['verification status', 'review status', 'status', 'validation'],
  ['date', 'transaction date', 'invoice date', 'timestamp', 'recorded at'],
  ['amount', 'total', 'total due', 'value', 'price', 'balance'],
  ['description', 'details', 'particulars', 'item', 'notes', 'remarks'],
  ['reference', 'reference number', 'ref no', 'invoice no', 'id', 'code'],
];

function normHeader(h: string): string {
  return String(h || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function headerSimilarity(a: string, b: string): number {
  const na = normHeader(a);
  const nb = normHeader(b);
  if (!na || !nb) return 0;
  if (na === nb) return 1.0;

  for (const grp of SYNONYM_GROUPS) {
    const aIn = grp.some((g) => na === g || na.includes(g));
    const bIn = grp.some((g) => nb === g || nb.includes(g));
    if (aIn && bIn) return 0.9;
  }

  if (na.includes(nb) || nb.includes(na)) return 0.78;
  const tokA = new Set(na.split(' '));
  const tokB = new Set(nb.split(' '));
  let inter = 0;
  for (const t of tokA) if (tokB.has(t)) inter++;
  const union = tokA.size + tokB.size - inter;
  return union > 0 ? inter / union : 0;
}

export function suggestDynamicColumnMapping(
  targetHeaders: string[],
  sourceFields: string[]
): Record<string, string> {
  const mapping: Record<string, string> = {};
  const usedSources = new Set<string>();

  for (const hdr of targetHeaders) {
    let bestField = '';
    let bestScore = 0;
    for (const sf of sourceFields) {
      if (usedSources.has(sf)) continue;
      const sc = headerSimilarity(hdr, sf);
      if (sc > bestScore) {
        bestScore = sc;
        bestField = sf;
      }
    }
    if (bestField && bestScore >= 0.45) {
      mapping[hdr] = bestField;
      usedSources.add(bestField);
    }
  }
  return mapping;
}

export function recordsToWideRows(records: ExtractedDataRecord[]): {
  headers: string[];
  rows: Array<Record<string, string>>;
} {
  const groups = new Map<string, Record<string, string>>();
  const headerOrder: string[] = [];
  const headerSet = new Set<string>();

  for (const rec of records) {
    if (rec.validation_status === 'rejected') continue;
    const gid = rec.row_group_id || `rec_${rec.id}`;
    let rowObj = groups.get(gid);
    if (!rowObj) {
      rowObj = {};
      groups.set(gid, rowObj);
    }
    const colName = rec.field_name.trim() || 'Field';
    if (!headerSet.has(colName)) {
      headerSet.add(colName);
      headerOrder.push(colName);
    }
    const formattedVal = rec.unit ? `${rec.value} ${rec.unit}`.trim() : rec.value;
    rowObj[colName] = formattedVal;
  }

  return {
    headers: headerOrder,
    rows: Array.from(groups.values()),
  };
}

function cellToString(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if ('result' in val && (val as any).result !== undefined) return String((val as any).result ?? '');
    if ('richText' in val && Array.isArray((val as any).richText)) {
      return (val as any).richText.map((r: any) => r.text || '').join('');
    }
    if ('text' in val) return String((val as any).text ?? '');
    if (val instanceof Date) return val.toISOString().slice(0, 10);
  }
  return String(val);
}

function inferColumnType(samples: string[]): string {
  const nonEmpty = samples.filter((s) => s.trim().length > 0);
  if (nonEmpty.length === 0) return 'text';
  if (nonEmpty.every((s) => /^-?[$€£₹]?\s?\d[\d,]*(?:\.\d+)?%?$/.test(s.trim()))) return 'number';
  if (nonEmpty.every((s) => /^\d{4}-\d{2}-\d{2}/.test(s.trim()) || /^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(s.trim()))) {
    return 'date';
  }
  return 'text';
}

export async function createOrEnsureWorkbook(
  filePath: string,
  worksheetName = 'Extracted_Data',
  headers?: string[] | null
): Promise<WorkbookInspection> {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  const wb = new ExcelJS.Workbook();
  if (fs.existsSync(filePath)) {
    await wb.xlsx.readFile(filePath);
  }
  let ws = wb.getWorksheet(worksheetName);
  if (!ws) {
    ws = wb.addWorksheet(worksheetName);
  }
  if (headers && headers.length > 0 && ws.rowCount === 0) {
    const headerRow = ws.addRow(headers);
    headerRow.font = { bold: true };
  }
  const tmp = `${filePath}.tmp.${Date.now()}`;
  await wb.xlsx.writeFile(tmp);
  fs.renameSync(tmp, filePath);
  return inspectWorkbook(filePath, worksheetName);
}

export async function inspectWorkbook(
  filePath: string,
  preferredSheet?: string | null
): Promise<WorkbookInspection> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  const sheets: SheetInspection[] = [];

  wb.eachSheet((ws) => {
    const headers: string[] = [];
    const headerRow = ws.getRow(1);
    const colCount = Math.max(headerRow.cellCount, ws.columnCount || 0);
    for (let c = 1; c <= colCount; c++) {
      const h = cellToString(headerRow.getCell(c)).trim();
      if (h) headers.push(h);
    }

    let hasFormulas = false;
    const samplesByCol: Record<string, string[]> = {};
    for (const h of headers) samplesByCol[h] = [];

    const maxScan = Math.min(ws.rowCount, 40);
    for (let r = 2; r <= maxScan; r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= headers.length; c++) {
        const cell = row.getCell(c);
        if (cell.value && typeof cell.value === 'object' && 'formula' in cell.value) {
          hasFormulas = true;
        }
        samplesByCol[headers[c - 1]]?.push(cellToString(cell));
      }
    }

    const column_types: Record<string, string> = {};
    for (const h of headers) {
      column_types[h] = inferColumnType(samplesByCol[h] || []);
    }

    sheets.push({
      sheet_name: ws.name,
      headers,
      row_count: Math.max(0, ws.rowCount - (headers.length > 0 ? 1 : 0)),
      column_types,
      has_formulas: hasFormulas,
    });
  });

  const activeSheet =
    (preferredSheet && sheets.find((s) => s.sheet_name === preferredSheet)?.sheet_name) ||
    sheets[0]?.sheet_name ||
    'Extracted_Data';

  return {
    workbook_name: path.basename(filePath),
    file_path: filePath,
    active_worksheet: activeSheet,
    sheets,
  };
}

export async function previewWorkbook(
  filePath: string,
  worksheetName?: string | null,
  limit = 500
): Promise<{
  workbook_name: string;
  file_path: string;
  sheet_names: string[];
  active_sheet: string;
  headers: string[];
  rows: string[][];
  total_rows: number;
  is_open_in_excel: boolean;
}> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  const sheetNames = wb.worksheets.map((w) => w.name);
  const ws =
    (worksheetName ? wb.getWorksheet(worksheetName) : undefined) || wb.worksheets[0];

  if (!ws) {
    return {
      workbook_name: path.basename(filePath),
      file_path: filePath,
      sheet_names: sheetNames,
      active_sheet: worksheetName || 'Extracted_Data',
      headers: [],
      rows: [],
      total_rows: 0,
      is_open_in_excel: false,
    };
  }

  const headerRow = ws.getRow(1);
  const headers: string[] = [];
  const colCount = Math.max(headerRow.cellCount, ws.columnCount || 0);
  for (let c = 1; c <= colCount; c++) {
    const text = cellToString(headerRow.getCell(c)).trim();
    if (text) headers.push(text);
  }

  const rows: string[][] = [];
  const totalRows = Math.max(0, ws.rowCount - (headers.length > 0 ? 1 : 0));
  const maxRow = Math.min(ws.rowCount, 1 + limit);
  for (let r = 2; r <= maxRow; r++) {
    const row = ws.getRow(r);
    const arr: string[] = [];
    let anyVal = false;
    for (let c = 1; c <= headers.length; c++) {
      const s = cellToString(row.getCell(c));
      if (s.trim()) anyVal = true;
      arr.push(s);
    }
    if (anyVal) rows.push(arr);
  }

  return {
    workbook_name: path.basename(filePath),
    file_path: filePath,
    sheet_names: sheetNames,
    active_sheet: ws.name,
    headers,
    rows,
    total_rows: totalRows,
    is_open_in_excel: false,
  };
}

function rowFingerprint(values: string[]): string {
  return values.map((v) => String(v ?? '').trim().toLowerCase()).join('\u001f');
}

function pickPrimaryKeyIndex(headers: string[]): number {
  const pkHints = ['signal id', 'reference', 'invoice', 'id', 'code', 'signal head', 'date'];
  for (const hint of pkHints) {
    const idx = headers.findIndex((h) => normHeader(h).includes(hint));
    if (idx >= 0) return idx;
  }
  return 0;
}

export async function writeRowsToWorkbook(params: {
  filePath: string;
  worksheetName: string;
  sourceHeaders: string[];
  rows: Array<Record<string, string>>;
  columnMapping?: Record<string, string> | null;
  duplicateHandling?: 'update_existing' | 'skip' | 'append_all';
  createMissingColumns?: boolean;
}): Promise<ExcelWriteResult> {
  const {
    filePath,
    worksheetName,
    sourceHeaders,
    rows,
    columnMapping,
    duplicateHandling = 'update_existing',
    createMissingColumns = true,
  } = params;

  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  const wb = new ExcelJS.Workbook();
  if (fs.existsSync(filePath)) {
    await wb.xlsx.readFile(filePath);
  }

  let ws = wb.getWorksheet(worksheetName);
  if (!ws) {
    ws = wb.addWorksheet(worksheetName);
  }

  // Read existing headers from Row 1
  const existingHeaders: string[] = [];
  if (ws.rowCount >= 1) {
    const hRow = ws.getRow(1);
    for (let c = 1; c <= Math.max(hRow.cellCount, ws.columnCount || 0); c++) {
      const h = cellToString(hRow.getCell(c)).trim();
      if (h) existingHeaders.push(h);
    }
  }

  let effectiveHeaders = [...existingHeaders];
  let effectiveMapping: Record<string, string> = {};

  if (effectiveHeaders.length === 0) {
    effectiveHeaders = [...sourceHeaders];
    for (const h of effectiveHeaders) effectiveMapping[h] = h;
    const hr = ws.getRow(1);
    effectiveHeaders.forEach((h, idx) => {
      hr.getCell(idx + 1).value = h;
      hr.getCell(idx + 1).font = { bold: true };
    });
    hr.commit();
  } else {
    const autoMap = suggestDynamicColumnMapping(effectiveHeaders, sourceHeaders);
    effectiveMapping = { ...autoMap, ...(columnMapping || {}) };
    if (createMissingColumns) {
      const mappedSources = new Set(Object.values(effectiveMapping).filter(Boolean));
      const hRow = ws.getRow(1);
      for (const sf of sourceHeaders) {
        if (!mappedSources.has(sf)) {
          effectiveHeaders.push(sf);
          effectiveMapping[sf] = sf;
          const cell = hRow.getCell(effectiveHeaders.length);
          cell.value = sf;
          cell.font = { bold: true };
        }
      }
      hRow.commit();
    }
  }

  // Index existing rows for duplicate prevention & PK update
  const pkIdx = pickPrimaryKeyIndex(effectiveHeaders);
  const existingFingerprints = new Set<string>();
  const existingPkToRowNum = new Map<string, number>();

  for (let r = 2; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const vals: string[] = [];
    for (let c = 1; c <= effectiveHeaders.length; c++) {
      vals.push(cellToString(row.getCell(c)));
    }
    if (!vals.some((v) => v.trim())) continue;
    existingFingerprints.add(rowFingerprint(vals));
    const pkVal = (vals[pkIdx] || '').trim().toLowerCase();
    if (pkVal && pkVal !== 'unread') {
      existingPkToRowNum.set(pkVal, r);
    }
  }

  let rowsAdded = 0;
  let rowsUpdated = 0;
  let duplicatesSkipped = 0;
  const writtenCheckTargets: Array<{ rowNum: number; expected: string[] }> = [];

  for (const rowObj of rows) {
    const mappedVals = effectiveHeaders.map((hdr) => {
      const srcField = effectiveMapping[hdr];
      return srcField ? String(rowObj[srcField] ?? '') : '';
    });
    const fp = rowFingerprint(mappedVals);
    const pkVal = (mappedVals[pkIdx] || '').trim().toLowerCase();

    if (duplicateHandling !== 'append_all' && existingFingerprints.has(fp)) {
      duplicatesSkipped += 1;
      continue;
    }

    if (duplicateHandling === 'update_existing' && pkVal && pkVal !== 'unread' && existingPkToRowNum.has(pkVal)) {
      const targetRowNum = existingPkToRowNum.get(pkVal)!;
      const targetRow = ws.getRow(targetRowNum);
      mappedVals.forEach((v, idx) => {
        const cell = targetRow.getCell(idx + 1);
        // Never overwrite existing formulas
        if (cell.value && typeof cell.value === 'object' && 'formula' in cell.value) return;
        cell.value = v;
      });
      targetRow.commit();
      existingFingerprints.add(fp);
      rowsUpdated += 1;
      writtenCheckTargets.push({ rowNum: targetRowNum, expected: mappedVals });
      continue;
    }

    const nextRowNum = Math.max(2, ws.rowCount + 1);
    const addedRow = ws.getRow(nextRowNum);
    mappedVals.forEach((v, idx) => {
      addedRow.getCell(idx + 1).value = v;
    });
    addedRow.commit();
    existingFingerprints.add(fp);
    if (pkVal && pkVal !== 'unread') existingPkToRowNum.set(pkVal, nextRowNum);
    rowsAdded += 1;
    writtenCheckTargets.push({ rowNum: nextRowNum, expected: mappedVals });
  }

  // Atomic file write so workbook is never corrupted mid-save
  const tmpPath = `${filePath}.tmp.${process.pid}.${Date.now()}`;
  await wb.xlsx.writeFile(tmpPath);
  fs.renameSync(tmpPath, filePath);

  // Independent readback verification using a brand-new ExcelJS instance
  const verifyWb = new ExcelJS.Workbook();
  await verifyWb.xlsx.readFile(filePath);
  const verifyWs = verifyWb.getWorksheet(worksheetName);
  let verifiedCells = 0;
  let checkedCells = 0;

  if (verifyWs) {
    for (const target of writtenCheckTargets.slice(-10)) {
      const r = verifyWs.getRow(target.rowNum);
      for (let c = 0; c < target.expected.length; c++) {
        checkedCells += 1;
        const actual = cellToString(r.getCell(c + 1)).trim();
        const exp = String(target.expected[c] ?? '').trim();
        if (actual === exp) verifiedCells += 1;
      }
    }
  }

  const verified = checkedCells === 0 ? Boolean(verifyWs) : verifiedCells === checkedCells;
  const verificationDetails =
    writtenCheckTargets.length > 0
      ? `Verified ${verifiedCells}/${checkedCells} cells via independent .xlsx readback (${rowsAdded} added, ${rowsUpdated} updated, ${duplicatesSkipped} skipped).`
      : `Workbook intact (${duplicatesSkipped} duplicate row(s) skipped; no redundant writes).`;

  return {
    workbook_name: path.basename(filePath),
    file_path: filePath,
    worksheet_name: worksheetName,
    engine_used: 'exceljs_atomic_verified',
    rows_added: rowsAdded,
    rows_updated: rowsUpdated,
    duplicates_skipped: duplicatesSkipped,
    verified,
    verification_details: verificationDetails,
    status: 'synchronized',
  };
}

export async function updateWorkbookBuffer(params: {
  inputBuffer: Buffer;
  worksheetName: string;
  sourceHeaders: string[];
  rows: Array<Record<string, string>>;
  duplicateHandling?: 'update_existing' | 'skip' | 'append_all';
}): Promise<{ buffer: Buffer; stats: { rows_added: number; rows_updated: number; duplicates_skipped: number } }> {
  const tmpFile = path.join('/tmp', `excelflow_bytes_${Date.now()}_${Math.random().toString(36).slice(2)}.xlsx`);
  try {
    fs.writeFileSync(tmpFile, params.inputBuffer);
    const res = await writeRowsToWorkbook({
      filePath: tmpFile,
      worksheetName: params.worksheetName || 'Extracted_Data',
      sourceHeaders: params.sourceHeaders,
      rows: params.rows,
      duplicateHandling: params.duplicateHandling || 'update_existing',
      createMissingColumns: true,
    });
    const outBuf = fs.readFileSync(tmpFile);
    return {
      buffer: outBuf,
      stats: {
        rows_added: res.rows_added,
        rows_updated: res.rows_updated,
        duplicates_skipped: res.duplicates_skipped,
      },
    };
  } finally {
    if (fs.existsSync(tmpFile)) fs.unlinkSync(tmpFile);
  }
}

export async function buildXlsxBufferFromRecords(
  sheetName: string,
  records: ExtractedDataRecord[]
): Promise<Buffer> {
  const { headers, rows } = recordsToWideRows(records);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(sheetName.slice(0, 31) || 'Extracted_Data');
  if (headers.length > 0) {
    const hRow = ws.addRow(headers);
    hRow.font = { bold: true };
    for (const r of rows) {
      ws.addRow(headers.map((h) => r[h] ?? ''));
    }
  }
  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

export function buildCsvFromHeadersAndRows(headers: string[], rows: string[][]): string {
  const esc = (v: string) => {
    const s = String(v ?? '');
    if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
    return s;
  };
  const lines = [headers.map(esc).join(',')];
  for (const r of rows) {
    lines.push(headers.map((_, idx) => esc(r[idx] ?? '')).join(','));
  }
  return lines.join('\r\n');
}

// ════════════════════════════════════════════════════════════════════════════
// Real Microsoft Graph API v1.0 OAuth 2.0 + OneDrive / SharePoint Excel Client
// ════════════════════════════════════════════════════════════════════════════

export interface GraphSyncResult {
  status: 'SYNCED' | 'FAILED';
  workbook_name: string;
  worksheet_name: string;
  rows_synced: number;
  rows_updated: number;
  duplicates_skipped: number;
  verified: boolean;
  verification_details: string;
  error?: string;
}

export class MicrosoftGraphExcelClient {
  private readonly fetchFn: typeof fetch;
  private readonly store: PersistentStore;

  constructor(store: PersistentStore, fetchFn: typeof fetch = globalThis.fetch.bind(globalThis)) {
    this.store = store;
    this.fetchFn = fetchFn;
  }

  public getConfig() {
    const clientId = (process.env.MICROSOFT_CLIENT_ID || '').trim();
    const clientSecret = (process.env.MICROSOFT_CLIENT_SECRET || '').trim();
    const tenantId = (process.env.MICROSOFT_TENANT_ID || 'common').trim() || 'common';
    const redirectUri = (process.env.MICROSOFT_REDIRECT_URI || '').trim();
    return {
      configured: Boolean(clientId && clientSecret),
      clientId,
      clientSecret,
      tenantId,
      redirectUri,
    };
  }

  public buildAuthorizeUrl(state: string, redirectUri: string): string {
    const cfg = this.getConfig();
    if (!cfg.configured) {
      throw new Error('MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET are not configured on the server.');
    }
    const qs = new URLSearchParams({
      client_id: cfg.clientId,
      response_type: 'code',
      redirect_uri: redirectUri,
      response_mode: 'query',
      scope: 'openid profile email offline_access User.Read Files.ReadWrite',
      state,
      prompt: 'select_account',
    });
    return `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}/oauth2/v2.0/authorize?${qs.toString()}`;
  }

  private async fetchWithRetry(url: string, init: RequestInit, maxAttempts = 3): Promise<Response> {
    let lastErr: unknown;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      try {
        const resp = await this.fetchFn(url, init);
        if (resp.status === 429 || (resp.status >= 500 && resp.status < 600)) {
          if (attempt < maxAttempts) {
            const retryAfter = Number(resp.headers.get('retry-after') || '0');
            const delayMs = retryAfter > 0 ? Math.min(retryAfter * 1000, 4000) : 250 * 2 ** (attempt - 1);
            await new Promise((r) => setTimeout(r, delayMs));
            continue;
          }
        }
        return resp;
      } catch (err) {
        lastErr = err;
        if (attempt < maxAttempts) {
          await new Promise((r) => setTimeout(r, 250 * 2 ** (attempt - 1)));
          continue;
        }
      }
    }
    throw lastErr || new Error('Microsoft Graph network request failed after retries.');
  }

  public async exchangeCodeForTokens(code: string, redirectUri: string): Promise<{
    access_token: string;
    refresh_token: string;
    expires_in: number;
  }> {
    const cfg = this.getConfig();
    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: cfg.clientId,
      client_secret: cfg.clientSecret,
      grant_type: 'authorization_code',
      code,
      redirect_uri: redirectUri,
      scope: 'openid profile email offline_access User.Read Files.ReadWrite',
    });
    const resp = await this.fetchWithRetry(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: body.toString(),
    });
    const data = (await resp.json()) as any;
    if (!resp.ok || !data.access_token) {
      throw new Error(data.error_description || data.error || `Microsoft OAuth token exchange failed (${resp.status}).`);
    }
    return {
      access_token: data.access_token,
      refresh_token: data.refresh_token || '',
      expires_in: Number(data.expires_in || 3600),
    };
  }

  public async getValidAccessToken(sessionId: string): Promise<string> {
    const conn = this.store.state.onlineConnections[sessionId];
    if (!conn) throw new Error('Microsoft Excel Online account is not connected.');

    const accessToken = this.store.decryptSecret(conn.access_token_enc);
    const refreshToken = this.store.decryptSecret(conn.refresh_token_enc);
    const expiresAtMs = new Date(conn.expires_at).getTime();

    if (accessToken && expiresAtMs - Date.now() > 5 * 60 * 1000) {
      return accessToken;
    }

    if (!refreshToken) {
      throw new Error('Microsoft OAuth token expired and no refresh token is available. Please reconnect.');
    }

    const cfg = this.getConfig();
    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: cfg.clientId,
      client_secret: cfg.clientSecret,
      grant_type: 'refresh_token',
      refresh_token: refreshToken,
      scope: 'openid profile email offline_access User.Read Files.ReadWrite',
    });

    const resp = await this.fetchWithRetry(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: body.toString(),
    });
    const data = (await resp.json()) as any;
    if (!resp.ok || !data.access_token) {
      conn.last_error = data.error_description || 'Token refresh failed; please reconnect Microsoft account.';
      this.store.saveNow();
      throw new Error(conn.last_error);
    }

    conn.access_token_enc = this.store.encryptSecret(data.access_token);
    if (data.refresh_token) {
      conn.refresh_token_enc = this.store.encryptSecret(data.refresh_token);
    }
    conn.expires_at = new Date(Date.now() + Number(data.expires_in || 3600) * 1000).toISOString();
    conn.last_error = '';
    conn.updated_at = new Date().toISOString();
    this.store.saveNow();
    return data.access_token;
  }

  public async getUserProfile(accessToken: string): Promise<{ displayName: string; email: string }> {
    const resp = await this.fetchWithRetry('https://graph.microsoft.com/v1.0/me', {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    if (!resp.ok) return { displayName: 'Microsoft User', email: '' };
    const data = (await resp.json()) as any;
    return {
      displayName: data.displayName || 'Microsoft User',
      email: data.mail || data.userPrincipalName || '',
    };
  }

  private itemBase(itemId: string, driveId?: string | null): string {
    if (driveId) {
      return `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`;
    }
    return `https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(itemId)}`;
  }

  private escapeSheet(name: string): string {
    return encodeURIComponent(name.replace(/'/g, "''"));
  }

  private colIndexToLetter(colIdx1Based: number): string {
    let n = colIdx1Based;
    let letters = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      letters = String.fromCharCode(65 + rem) + letters;
      n = Math.floor((n - 1) / 26);
    }
    return letters || 'A';
  }

  public async listWorkbooks(sessionId: string): Promise<Array<{
    item_id: string;
    drive_id: string;
    name: string;
    web_url: string;
    source: 'onedrive' | 'sharepoint_shared';
  }>> {
    const token = await this.getValidAccessToken(sessionId);
    const out: Array<{ item_id: string; drive_id: string; name: string; web_url: string; source: 'onedrive' | 'sharepoint_shared' }> = [];
    const seen = new Set<string>();

    const ownResp = await this.fetchWithRetry(
      `https://graph.microsoft.com/v1.0/me/drive/root/search(q='.xlsx')?$top=40`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (ownResp.ok) {
      const data = (await ownResp.json()) as any;
      for (const item of data.value || []) {
        if (!String(item.name || '').toLowerCase().endsWith('.xlsx')) continue;
        const driveId = item.parentReference?.driveId || '';
        const key = `${driveId}:${item.id}`;
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({
          item_id: item.id,
          drive_id: driveId,
          name: item.name,
          web_url: item.webUrl || '',
          source: 'onedrive',
        });
      }
    }

    const sharedResp = await this.fetchWithRetry(
      `https://graph.microsoft.com/v1.0/me/drive/sharedWithMe?$top=30`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (sharedResp.ok) {
      const data = (await sharedResp.json()) as any;
      for (const item of data.value || []) {
        const remote = item.remoteItem || item;
        if (!String(remote.name || '').toLowerCase().endsWith('.xlsx')) continue;
        const driveId = remote.parentReference?.driveId || '';
        const itemId = remote.id || item.id;
        const key = `${driveId}:${itemId}`;
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({
          item_id: itemId,
          drive_id: driveId,
          name: remote.name,
          web_url: remote.webUrl || '',
          source: 'sharepoint_shared',
        });
      }
    }
    return out;
  }

  public async createOnlineWorkbook(sessionId: string, filename: string, worksheetName = 'Extracted_Data') {
    const token = await this.getValidAccessToken(sessionId);
    const cleanName = filename.toLowerCase().endsWith('.xlsx') ? filename : `${filename}.xlsx`;
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet(worksheetName.slice(0, 31) || 'Extracted_Data');
    const buf = Buffer.from(await wb.xlsx.writeBuffer());

    const resp = await this.fetchWithRetry(
      `https://graph.microsoft.com/v1.0/me/drive/root:/${encodeURIComponent(cleanName)}:/content`,
      {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        },
        body: buf,
      }
    );
    const data = (await resp.json()) as any;
    if (!resp.ok || !data.id) {
      throw new Error(data.error?.message || `Failed to create OneDrive workbook (${resp.status}).`);
    }
    const conn = this.store.state.onlineConnections[sessionId];
    if (conn) {
      conn.selected_item_id = data.id;
      conn.selected_drive_id = data.parentReference?.driveId || '';
      conn.selected_workbook_name = data.name || cleanName;
      conn.selected_worksheet_name = worksheetName;
      this.store.saveNow();
    }
    return {
      item_id: data.id,
      drive_id: data.parentReference?.driveId || '',
      name: data.name || cleanName,
      web_url: data.webUrl || '',
    };
  }

  public async listWorksheets(sessionId: string, itemId: string, driveId?: string | null) {
    const token = await this.getValidAccessToken(sessionId);
    const base = this.itemBase(itemId, driveId);
    const resp = await this.fetchWithRetry(`${base}/workbook/worksheets`, {
      headers: { Authorization: `Bearer ${token}` },
    });
    const data = (await resp.json()) as any;
    if (!resp.ok) {
      throw new Error(data.error?.message || `Failed to list Excel Online worksheets (${resp.status}).`);
    }
    return (data.value || []).map((w: any) => ({
      id: w.id,
      name: w.name,
      position: w.position,
      visibility: w.visibility,
    }));
  }

  public async createWorksheet(sessionId: string, itemId: string, worksheetName: string, driveId?: string | null) {
    const token = await this.getValidAccessToken(sessionId);
    const base = this.itemBase(itemId, driveId);
    const resp = await this.fetchWithRetry(`${base}/workbook/worksheets/add`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ name: worksheetName.slice(0, 31) }),
    });
    const data = (await resp.json()) as any;
    if (!resp.ok) {
      throw new Error(data.error?.message || `Failed to add Excel Online worksheet (${resp.status}).`);
    }
    return data;
  }

  public async discoverWorksheetHeaders(
    sessionId: string,
    itemId: string,
    worksheetName: string,
    driveId?: string | null
  ): Promise<{ worksheet_name: string; headers: string[]; row_count: number; existing_rows: string[][] }> {
    const token = await this.getValidAccessToken(sessionId);
    const base = this.itemBase(itemId, driveId);
    const sheetEnc = this.escapeSheet(worksheetName);
    const resp = await this.fetchWithRetry(
      `${base}/workbook/worksheets('${sheetEnc}')/usedRange(valuesOnly=true)`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    if (resp.status === 404) {
      return { worksheet_name: worksheetName, headers: [], row_count: 0, existing_rows: [] };
    }
    const data = (await resp.json()) as any;
    if (!resp.ok) {
      return { worksheet_name: worksheetName, headers: [], row_count: 0, existing_rows: [] };
    }
    const matrix: any[][] = Array.isArray(data.values) ? data.values : [];
    const nonEmpty = matrix.filter((r) => Array.isArray(r) && r.some((c) => String(c ?? '').trim() !== ''));
    if (nonEmpty.length === 0) {
      return { worksheet_name: worksheetName, headers: [], row_count: 0, existing_rows: [] };
    }
    const headers = nonEmpty[0].map((c) => String(c ?? '').trim());
    const existingRows = nonEmpty.slice(1).map((r) => headers.map((_, i) => String(r[i] ?? '')));
    return {
      worksheet_name: worksheetName,
      headers,
      row_count: existingRows.length,
      existing_rows: existingRows,
    };
  }

  public async syncRowsToOnlineWorkbook(params: {
    sessionId: string;
    sourceHeaders: string[];
    rows: Array<Record<string, string>>;
    duplicateHandling?: 'update_existing' | 'skip' | 'append_all';
  }): Promise<GraphSyncResult> {
    const { sessionId, sourceHeaders, rows, duplicateHandling = 'update_existing' } = params;
    const conn = this.store.state.onlineConnections[sessionId];
    if (!conn || !conn.selected_item_id) {
      return {
        status: 'FAILED',
        workbook_name: conn?.selected_workbook_name || '',
        worksheet_name: conn?.selected_worksheet_name || 'Extracted_Data',
        rows_synced: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: false,
        verification_details: '',
        error: 'No Microsoft Excel Online workbook selected.',
      };
    }

    const token = await this.getValidAccessToken(sessionId);
    const base = this.itemBase(conn.selected_item_id, conn.selected_drive_id);
    const sheetName = conn.selected_worksheet_name || 'Extracted_Data';
    const sheetEnc = this.escapeSheet(sheetName);

    // 1. Open persistent workbook session
    let wbSessionId = '';
    const sessResp = await this.fetchWithRetry(`${base}/workbook/createSession`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ persistChanges: true }),
    });
    if (sessResp.ok) {
      const sData = (await sessResp.json()) as any;
      wbSessionId = sData.id || '';
    }

    const graphHeaders: Record<string, string> = {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      ...(wbSessionId ? { 'workbook-session-id': wbSessionId } : {}),
    };

    try {
      // 2. Discover worksheet headers & existing rows
      const discovered = await this.discoverWorksheetHeaders(
        sessionId,
        conn.selected_item_id,
        sheetName,
        conn.selected_drive_id
      );

      let headers = discovered.headers.filter(Boolean);
      let mapping: Record<string, string> = {};
      let headerNeedsWrite = false;

      if (headers.length === 0) {
        headers = [...sourceHeaders];
        for (const h of headers) mapping[h] = h;
        headerNeedsWrite = true;
      } else {
        mapping = suggestDynamicColumnMapping(headers, sourceHeaders);
        const mappedSources = new Set(Object.values(mapping));
        for (const sf of sourceHeaders) {
          if (!mappedSources.has(sf)) {
            headers.push(sf);
            mapping[sf] = sf;
            headerNeedsWrite = true;
          }
        }
      }

      const endColLetter = this.colIndexToLetter(headers.length);
      if (headerNeedsWrite && headers.length > 0) {
        const hdrResp = await this.fetchWithRetry(
          `${base}/workbook/worksheets('${sheetEnc}')/range(address='A1:${endColLetter}1')`,
          {
            method: 'PATCH',
            headers: graphHeaders,
            body: JSON.stringify({ values: [headers] }),
          }
        );
        if (!hdrResp.ok) {
          throw new Error(`Failed to write Excel Online headers (${hdrResp.status}).`);
        }
      }

      // 3. Duplicate prevention + PK in-place updates
      const pkIdx = pickPrimaryKeyIndex(headers);
      const existingFps = new Set<string>();
      const pkToRowNum = new Map<string, number>();

      discovered.existing_rows.forEach((r, idx) => {
        const padded = headers.map((_, c) => String(r[c] ?? ''));
        existingFps.add(rowFingerprint(padded));
        const pk = (padded[pkIdx] || '').trim().toLowerCase();
        if (pk && pk !== 'unread') pkToRowNum.set(pk, idx + 2);
      });

      const rowsToAppend: string[][] = [];
      let rowsUpdated = 0;
      let duplicatesSkipped = 0;
      let lastWrittenRange = '';
      let lastExpectedMatrix: string[][] = [];

      for (const rowObj of rows) {
        const mapped = headers.map((h) => {
          const sf = mapping[h];
          return sf ? String(rowObj[sf] ?? '') : '';
        });
        const fp = rowFingerprint(mapped);
        const pk = (mapped[pkIdx] || '').trim().toLowerCase();

        if (duplicateHandling !== 'append_all' && existingFps.has(fp)) {
          duplicatesSkipped += 1;
          continue;
        }

        if (duplicateHandling === 'update_existing' && pk && pk !== 'unread' && pkToRowNum.has(pk)) {
          const rowNum = pkToRowNum.get(pk)!;
          const rangeAddr = `A${rowNum}:${endColLetter}${rowNum}`;
          const updResp = await this.fetchWithRetry(
            `${base}/workbook/worksheets('${sheetEnc}')/range(address='${rangeAddr}')`,
            {
              method: 'PATCH',
              headers: graphHeaders,
              body: JSON.stringify({ values: [mapped] }),
            }
          );
          if (!updResp.ok) {
            throw new Error(`Failed to update row ${rowNum} in Excel Online (${updResp.status}).`);
          }
          existingFps.add(fp);
          rowsUpdated += 1;
          lastWrittenRange = rangeAddr;
          lastExpectedMatrix = [mapped];
          continue;
        }

        rowsToAppend.push(mapped);
        existingFps.add(fp);
      }

      if (rowsToAppend.length > 0) {
        const startRow = discovered.existing_rows.length + 2;
        const endRow = startRow + rowsToAppend.length - 1;
        const rangeAddr = `A${startRow}:${endColLetter}${endRow}`;
        const addResp = await this.fetchWithRetry(
          `${base}/workbook/worksheets('${sheetEnc}')/range(address='${rangeAddr}')`,
          {
            method: 'PATCH',
            headers: graphHeaders,
            body: JSON.stringify({ values: rowsToAppend }),
          }
        );
        if (!addResp.ok) {
          throw new Error(`Failed to append rows ${rangeAddr} to Excel Online (${addResp.status}).`);
        }
        lastWrittenRange = rangeAddr;
        lastExpectedMatrix = rowsToAppend;
      }

      // 4. Actual Microsoft Graph readback verification
      let verified = true;
      let verificationDetails = 'No new rows required writing (duplicates skipped).';
      if (lastWrittenRange) {
        const readResp = await this.fetchWithRetry(
          `${base}/workbook/worksheets('${sheetEnc}')/range(address='${lastWrittenRange}')`,
          { headers: graphHeaders }
        );
        if (!readResp.ok) {
          verified = false;
          verificationDetails = `Graph readback verification failed (${readResp.status}).`;
        } else {
          const readData = (await readResp.json()) as any;
          const actual: any[][] = Array.isArray(readData.values) ? readData.values : [];
          let matched = 0;
          let total = 0;
          for (let r = 0; r < lastExpectedMatrix.length; r++) {
            for (let c = 0; c < lastExpectedMatrix[r].length; c++) {
              total += 1;
              const actVal = String(actual[r]?.[c] ?? '').trim();
              const expVal = String(lastExpectedMatrix[r][c] ?? '').trim();
              if (actVal === expVal) matched += 1;
            }
          }
          verified = total > 0 && matched === total;
          verificationDetails = `Microsoft Graph readback verified ${matched}/${total} cells in ${lastWrittenRange}.`;
        }
      }

      conn.last_synced_at = new Date().toISOString();
      conn.last_error = verified ? '' : verificationDetails;
      this.store.saveNow();

      return {
        status: verified ? 'SYNCED' : 'FAILED',
        workbook_name: conn.selected_workbook_name,
        worksheet_name: sheetName,
        rows_synced: rowsToAppend.length,
        rows_updated: rowsUpdated,
        duplicates_skipped: duplicatesSkipped,
        verified,
        verification_details: verificationDetails,
        error: verified ? undefined : verificationDetails,
      };
    } catch (err: any) {
      const msg = String(err?.message || err);
      conn.last_error = msg;
      this.store.saveNow();
      return {
        status: 'FAILED',
        workbook_name: conn.selected_workbook_name,
        worksheet_name: sheetName,
        rows_synced: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: false,
        verification_details: '',
        error: msg,
      };
    } finally {
      if (wbSessionId) {
        await this.fetchWithRetry(`${base}/workbook/closeSession`, {
          method: 'POST',
          headers: graphHeaders,
          body: '{}',
        }).catch(() => {});
      }
    }
  }
}
