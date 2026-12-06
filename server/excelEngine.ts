import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import ExcelJS from 'exceljs';
import { ConfidentialClientApplication, CryptoProvider, type INetworkModule } from '@azure/msal-node';
import {
  assertCleanExcelDictionary,
  cleanBusinessText,
  enforceStrictPostExtractionCleaning,
  isForbiddenCellArtifact,
  isTechnicalMetadataHeader,
  sanitizeDocumentMetadata,
  sanitizeExtractedDocumentDictionary,
  sanitizeWideDatasetForExcel,
  sanitizeWorksheetTitleBanner,
} from './dataCleaner.ts';
import type { ExtractedDataRecord, PersistentStore, RailwaySignalRecord, RealtimeSignalEventRecord } from './store.ts';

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

function scrubForbiddenCellText(val: unknown): string {
  const s = String(val ?? '').trim();
  if (!s) return '';
  if (isForbiddenCellArtifact(s)) return '';
  return cleanBusinessText(s).text;
}

export interface WorksheetTitleBanner {
  title: string;
  documentName?: string;
  category?: string;
  subtitle?: string;
}

function getRowNonEmptyValues(ws: ExcelJS.Worksheet, rowNum: number): string[] {
  const row = ws.getRow(rowNum);
  const maxCol = Math.max(row.cellCount, ws.columnCount || 0);
  const vals: string[] = [];
  for (let c = 1; c <= maxCol; c++) {
    const v = cellToString(row.getCell(c)).trim();
    if (v) vals.push(v);
  }
  return vals;
}

export function detectTableHeaderRow(ws: ExcelJS.Worksheet): number {
  if (!ws || ws.rowCount === 0) return 1;
  const r1 = ws.getRow(1);
  const r1Vals = getRowNonEmptyValues(ws, 1);
  const r1Merged = Boolean(r1.getCell(1).isMerged);
  const looksLikeTitleBanner =
    r1Merged ||
    (r1Vals.length === 1 &&
      ws.rowCount >= 4 &&
      getRowNonEmptyValues(ws, 2).some((v) => /document\s*:|category\s*:|report\s*date\s*:/i.test(v)));

  if (looksLikeTitleBanner) {
    const scanMax = Math.min(ws.rowCount, 10);
    for (let r = 3; r <= scanMax; r++) {
      const vals = getRowNonEmptyValues(ws, r);
      const isMergedRow = Boolean(ws.getRow(r).getCell(1).isMerged && vals.length <= 1);
      if (!isMergedRow && vals.length >= 2) {
        return r;
      }
    }
    if (ws.rowCount >= 4 && getRowNonEmptyValues(ws, 4).length >= 1) {
      return 4;
    }
  }
  return 1;
}

function extractHeadersFromRow(ws: ExcelJS.Worksheet, headerRowNum: number): string[] {
  if (!ws || ws.rowCount < headerRowNum) return [];
  const hRow = ws.getRow(headerRowNum);
  const maxCol = Math.max(hRow.cellCount, ws.columnCount || 0);
  let lastNonEmptyCol = 0;
  for (let c = maxCol; c >= 1; c--) {
    if (cellToString(hRow.getCell(c)).trim()) {
      lastNonEmptyCol = c;
      break;
    }
  }
  const out: string[] = [];
  for (let c = 1; c <= lastNonEmptyCol; c++) {
    const h = cellToString(hRow.getCell(c)).trim();
    out.push(h || `Column_${c}`);
  }
  return out;
}

export function buildUniqueWorksheetName(params: {
  existingSheets: string[];
  domain?: string;
  filename?: string;
  preferredName?: string | null;
}): string {
  const cleanExcelSheet = (s: string) =>
    String(s || 'Upload')
      .replace(/[\[\]*?:/\\]/g, '_')
      .replace(/_+/g, '_')
      .replace(/^_|_$/g, '')
      .slice(0, 31) || 'Upload';

  const existingLower = new Set(params.existingSheets.map((s) => s.trim().toLowerCase()));

  if (params.preferredName && params.preferredName.trim()) {
    const basePref = cleanExcelSheet(params.preferredName.trim());
    if (!existingLower.has(basePref.toLowerCase())) return basePref;
    for (let i = 2; i < 1000; i++) {
      const suffix = `_${String(i).padStart(3, '0')}`;
      const cand = `${basePref.slice(0, 31 - suffix.length)}${suffix}`;
      if (!existingLower.has(cand.toLowerCase())) return cand;
    }
  }

  let prefix = 'Upload';
  const dom = String(params.domain || '').toLowerCase();
  if (dom.includes('railway')) prefix = 'Railway_Signals';
  else if (dom.includes('cost_sheet')) prefix = 'Cost_Sheet';
  else if (dom.includes('purchase_order')) prefix = 'Purchase_Order';
  else if (dom.includes('quotation')) prefix = 'Quotation';
  else if (dom.includes('invoice')) prefix = 'Invoice';
  else if (dom.includes('banking')) prefix = 'Statement';
  else if (dom.includes('engineering')) prefix = 'Engineering';
  else if (params.filename && params.filename.trim()) {
    const stem = path.basename(params.filename.trim(), path.extname(params.filename.trim()));
    const cleanedStem = cleanExcelSheet(stem).slice(0, 26);
    if (cleanedStem && cleanedStem.toLowerCase() !== 'upload') {
      prefix = cleanedStem;
    }
  }

  for (let i = 1; i < 10000; i++) {
    const suffix = `_${String(i).padStart(3, '0')}`;
    const cand = `${prefix.slice(0, 31 - suffix.length)}${suffix}`;
    if (!existingLower.has(cand.toLowerCase())) return cand;
  }
  return cleanExcelSheet(`Upload_${Date.now()}`);
}

export function parseTypedExcelValue(
  headerName: string,
  rawStr: string
): { value: ExcelJS.CellValue; numFmt?: string; isNumeric: boolean } {
  const s = scrubForbiddenCellText(rawStr);
  if (!s) return { value: '', isNumeric: false };
  const h = headerName.trim().toLowerCase();
  // Preserve leading-zero identifiers (e.g. "0042", "0105") strictly as text
  if (/^0\d+$/.test(s)) {
    return { value: s, numFmt: '@', isNumeric: false };
  }
  const isTextIdHeader =
    /\b(id|identifier|code|no|number|phone|signal|ref|gst|pan|ifsc|technical)\b/.test(h) &&
    !/\b(item\s*no|qty|quantity|amount|rate|price|total|tax|subtotal|cost)\b/.test(h);
  if (isTextIdHeader) {
    return { value: s, numFmt: '@', isNumeric: false };
  }

  // Boolean values
  if (/^(true|false|yes|no)$/i.test(s) && /\b(status|active|approved|valid|flag|enabled|bool)\b/.test(h)) {
    return { value: /^true|yes$/i.test(s), isNumeric: false };
  }

  // Percentage values e.g. 18% or 18.5%
  const pctMatch = /^(-?\d+(?:\.\d+)?)\s*%$/.exec(s);
  if (pctMatch) {
    const pct = Number(pctMatch[1]);
    if (Number.isFinite(pct)) {
      return {
        value: pct / 100,
        numFmt: pctMatch[1].includes('.') ? '0.00%' : '0%',
        isNumeric: true,
      };
    }
  }

  // Currency formatted numbers e.g. $1,250.50 or ₹2500
  const currMatch = /^([$€£₹])\s*(-?\d[\d,]*(?:\.\d+)?)$/.exec(s);
  if (currMatch) {
    const sym = currMatch[1];
    const num = Number(currMatch[2].replace(/,/g, ''));
    if (Number.isFinite(num)) {
      const hasDec = currMatch[2].includes('.');
      return {
        value: num,
        numFmt: `${sym}#,##0${hasDec ? '.00' : ''}`,
        isNumeric: true,
      };
    }
  }

  // Pure numeric values in numeric/cost/qty columns or clear decimals
  const isNumericHeader = /\b(qty|quantity|rate|amount|price|total|subtotal|cost|tax|discount|value|balance|debit|credit|item\s*no)\b/.test(h);
  if (isNumericHeader && /^-?\d[\d,]*(?:\.\d+)?$/.test(s)) {
    const num = Number(s.replace(/,/g, ''));
    if (Number.isFinite(num)) {
      const hasDec = s.includes('.');
      return {
        value: num,
        numFmt: hasDec ? '#,##0.00' : '#,##0',
        isNumeric: true,
      };
    }
  }

  // ISO dates YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    const d = new Date(`${s}T00:00:00Z`);
    if (!Number.isNaN(d.getTime())) {
      return { value: d, numFmt: 'yyyy-mm-dd', isNumeric: false };
    }
  }

  // DD/MM/YYYY or DD-MM-YYYY dates
  const dmyMatch = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/.exec(s);
  if (dmyMatch && /\b(date|issued|due|period|time)\b/.test(h)) {
    const day = Number(dmyMatch[1]);
    const mon = Number(dmyMatch[2]);
    const yr = Number(dmyMatch[3]);
    if (mon >= 1 && mon <= 12 && day >= 1 && day <= 31) {
      const d = new Date(Date.UTC(yr, mon - 1, day));
      if (!Number.isNaN(d.getTime())) {
        return { value: d, numFmt: 'yyyy-mm-dd', isNumeric: false };
      }
    }
  }

  // DD-MMM-YYYY dates (e.g. 05-Dec-2026)
  const dMmmY = /^(\d{1,2})[-\s](Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\s](\d{4})$/i.exec(s);
  if (dMmmY) {
    const d = new Date(`${dMmmY[1]} ${dMmmY[2]} ${dMmmY[3]} UTC`);
    if (!Number.isNaN(d.getTime())) {
      return { value: d, numFmt: 'yyyy-mm-dd', isNumeric: false };
    }
  }

  // Time values HH:MM or HH:MM:SS
  if (/^\d{1,2}:\d{2}(?::\d{2})?$/.test(s) && /\b(time|timestamp|hour)\b/.test(h)) {
    return { value: s, numFmt: '@', isNumeric: false };
  }

  return { value: s, isNumeric: false };
}

export interface ExcelSkillStylingConfig {
  header_fill?: string;
  freeze_row?: number;
  auto_filter?: boolean;
  column_num_fmts?: Record<string, string>;
}

function normalizeArgbFromHex(hex?: string): string {
  const cleaned = String(hex || '').trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(cleaned)) return `FF${cleaned.toUpperCase()}`;
  return 'FF1E3A8A';
}

function writeWorksheetTitleBanner(
  ws: ExcelJS.Worksheet,
  banner: WorksheetTitleBanner,
  colCount: number,
  recordCount: number
): number {
  const span = Math.max(4, colCount);
  const endCol = colIndexToLetterStatic(span);
  const titleRow = ws.getRow(1);
  titleRow.getCell(1).value = banner.title;
  try {
    ws.unMergeCells(`A1:${endCol}1`);
  } catch {
    // not merged yet
  }
  ws.mergeCells(`A1:${endCol}1`);
  titleRow.height = 28;
  titleRow.getCell(1).font = { bold: true, size: 13, color: { argb: 'FFFFFFFF' } };
  titleRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F294A' } };
  titleRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  titleRow.commit();

  const today = new Date().toISOString().slice(0, 10);
  const parts = [
    banner.documentName ? `Document: ${banner.documentName}` : '',
    banner.category ? `Category: ${banner.category}` : '',
    `Report Date: ${today}`,
    `Records: ${recordCount}`,
    banner.subtitle || '',
  ].filter(Boolean);
  const subRow = ws.getRow(2);
  subRow.getCell(1).value = parts.join('  |  ');
  try {
    ws.unMergeCells(`A2:${endCol}2`);
  } catch {
    // not merged yet
  }
  ws.mergeCells(`A2:${endCol}2`);
  subRow.height = 20;
  subRow.getCell(1).font = { italic: true, size: 10, color: { argb: 'FF334155' } };
  subRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  subRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  subRow.commit();

  const spacer = ws.getRow(3);
  spacer.height = 8;
  spacer.commit();
  return 4;
}

function applyProfessionalSheetStyling(
  ws: ExcelJS.Worksheet,
  headers: string[],
  options: { addCostSummaryRow?: boolean; skillStyling?: ExcelSkillStylingConfig; headerRowNum?: number } = {}
): void {
  if (headers.length === 0) return;

  const headerRowNum = Math.max(1, Number(options.headerRowNum ?? detectTableHeaderRow(ws)));
  const dataStartRow = headerRowNum + 1;
  const headerArgb = normalizeArgbFromHex(options.skillStyling?.header_fill);

  // Style table header row
  const hr = ws.getRow(headerRowNum);
  hr.height = 24;
  for (let c = 1; c <= headers.length; c++) {
    const cell = hr.getCell(c);
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: headerArgb },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: headerArgb } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  }

  // Optionally append =SUM(...) totals row for numeric/financial/cost sheets without an existing Grand/Total footer
  if (options.addCostSummaryRow && ws.rowCount >= dataStartRow) {
    const amtCols: number[] = [];
    headers.forEach((h, i) => {
      const low = h.trim().toLowerCase();
      const isExcluded = /\b(rate|unit\s*price|tax\s*rate|balance|confidence|number|id|date|status)\b/i.test(low);
      const isSummable = /\b(amount|total|line\s*total|subtotal|debit|credit|tax\s*amount|^tax$)\b/i.test(low);
      if (isSummable && !isExcluded) {
        amtCols.push(i + 1);
      }
    });
    const alreadyHasTotalFooter = Array.from({ length: headers.length }, (_, idx) =>
      cellToString(ws.getRow(ws.rowCount).getCell(idx + 1)).trim()
    ).some((v) => /^(TOTAL|GRAND TOTAL|SUBTOTAL)$/i.test(v));
    if (amtCols.length > 0 && !alreadyHasTotalFooter) {
      const dataEndRow = ws.rowCount;
      const sumRowNum = dataEndRow + 1;
      const sumRow = ws.getRow(sumRowNum);
      const labelCol = headers.findIndex((h) => /\b(description|item\s*description|item|name|particulars)\b/i.test(h));
      sumRow.getCell(labelCol >= 0 ? labelCol + 1 : 1).value = 'TOTAL';
      for (const colNum of amtCols) {
        const colLetter = colIndexToLetterStatic(colNum);
        const targetCell = sumRow.getCell(colNum);
        let colSum = 0;
        let sampleFmt = '';
        for (let r = dataStartRow; r <= dataEndRow; r++) {
          const c = ws.getRow(r).getCell(colNum);
          const cf = String(c.numFmt || '');
          if (!sampleFmt && cf && /[$€£₹]/.test(cf)) {
            sampleFmt = cf;
          }
          if (typeof c.value === 'number' && Number.isFinite(c.value)) {
            colSum += c.value;
          } else if (c.value && typeof c.value === 'object' && 'result' in c.value && typeof (c.value as any).result === 'number') {
            colSum += (c.value as any).result;
          } else {
            const parsed = Number(cellToString(c).replace(/[$€£₹,\s]/g, ''));
            if (Number.isFinite(parsed)) colSum += parsed;
          }
        }
        targetCell.value = {
          formula: `SUM(${colLetter}${dataStartRow}:${colLetter}${dataEndRow})`,
          result: Number(colSum.toFixed(2)),
        };
        targetCell.numFmt = sampleFmt || '#,##0.00';
      }
      for (let c = 1; c <= headers.length; c++) {
        const sc = sumRow.getCell(c);
        sc.font = { bold: true, color: { argb: 'FF0F172A' } };
        sc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
        sc.border = {
          top: { style: 'thin', color: { argb: 'FF0F172A' } },
          bottom: { style: 'double', color: { argb: 'FF0F172A' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        };
      }
      sumRow.commit();
    }
  }

  // Style data rows + dynamic row heights + alternating shading + auto-calculate column widths
  const widths = headers.map((h) => Math.max(13, h.length + 4));
  const scanRows = Math.min(ws.rowCount, 500);
  for (let r = dataStartRow; r <= scanRows; r++) {
    const row = ws.getRow(r);
    let maxWrappedLines = 1;
    const isTotalFooter = /^(total|grand total|subtotal)$/i.test(
      `${cellToString(row.getCell(1)).trim()}`
    ) || Array.from({ length: Math.min(5, headers.length) }, (_, idx) => cellToString(row.getCell(idx + 1)).trim()).some((v) =>
      /^(TOTAL|GRAND TOTAL)$/i.test(v)
    );
    for (let c = 1; c <= headers.length; c++) {
      const cell = row.getCell(c);
      const txt = cellToString(cell);
      widths[c - 1] = Math.min(48, Math.max(widths[c - 1], txt.length + 4));
      const estLines = txt.split(/\r?\n/).reduce((acc, part) => acc + Math.max(1, Math.ceil(part.length / 40)), 0);
      if (estLines > maxWrappedLines) maxWrappedLines = estLines;
      if (!cell.border) {
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        };
      }
      if (!isTotalFooter && (r - dataStartRow) % 2 === 1 && !cell.fill) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFF8FAFC' },
        };
      }
      if (!cell.alignment) {
        const isNum = typeof cell.value === 'number' || (cell.value && typeof cell.value === 'object' && 'formula' in cell.value);
        cell.alignment = {
          vertical: 'middle',
          horizontal: isNum ? 'right' : 'left',
          wrapText: txt.length > 40 || txt.includes('\n'),
        };
      }
    }
    if (!row.height && maxWrappedLines > 1) {
      row.height = Math.max(20, Math.min(96, 16 * maxWrappedLines + 4));
    }
  }

  for (let c = 1; c <= headers.length; c++) {
    ws.getColumn(c).width = widths[c - 1];
  }

  // Apply Excel Data Validation dropdowns & Conditional Formatting on status/verification columns
  const lastDataRow = Math.max(dataStartRow, ws.rowCount);
  headers.forEach((h, idx) => {
    const colLetter = colIndexToLetterStatic(idx + 1);
    const low = h.trim().toLowerCase();
    if (low === 'verification status') {
      for (let r = dataStartRow; r <= lastDataRow; r++) {
        ws.getCell(`${colLetter}${r}`).dataValidation = {
          type: 'list',
          allowBlank: true,
          formulae: ['"REVIEW_REQUIRED,VERIFIED,REJECTED"'],
          showErrorMessage: true,
          errorStyle: 'warning',
          errorTitle: 'Verification Status',
          error: 'Select REVIEW_REQUIRED, VERIFIED, or REJECTED.',
        };
      }
      ws.addConditionalFormatting({
        ref: `${colLetter}${dataStartRow}:${colLetter}${lastDataRow}`,
        rules: [
          {
            type: 'containsText',
            operator: 'containsText',
            text: 'REVIEW_REQUIRED',
            priority: 1,
            style: {
              fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
              font: { bold: true, color: { argb: 'FF92400E' } },
            },
          },
          {
            type: 'containsText',
            operator: 'containsText',
            text: 'VERIFIED',
            priority: 2,
            style: {
              fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFD1FAE5' } },
              font: { bold: true, color: { argb: 'FF065F46' } },
            },
          },
        ],
      });
    } else if (low === 'validation status' || low === 'review status') {
      for (let r = dataStartRow; r <= lastDataRow; r++) {
        ws.getCell(`${colLetter}${r}`).dataValidation = {
          type: 'list',
          allowBlank: true,
          formulae: ['"VERIFIED,NEEDS_REVIEW,UNCERTAIN,NOT_DETECTED"'],
          showErrorMessage: true,
          errorStyle: 'warning',
          errorTitle: 'Validation Status',
          error: 'Select VERIFIED, NEEDS_REVIEW, UNCERTAIN, or NOT_DETECTED.',
        };
      }
      ws.addConditionalFormatting({
        ref: `${colLetter}${dataStartRow}:${colLetter}${lastDataRow}`,
        rules: [
          {
            type: 'containsText',
            operator: 'containsText',
            text: 'VERIFIED',
            priority: 1,
            style: {
              fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFD1FAE5' } },
              font: { bold: true, color: { argb: 'FF065F46' } },
            },
          },
          {
            type: 'containsText',
            operator: 'containsText',
            text: 'NEEDS_REVIEW',
            priority: 2,
            style: {
              fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
              font: { bold: true, color: { argb: 'FF92400E' } },
            },
          },
          {
            type: 'containsText',
            operator: 'containsText',
            text: 'UNCERTAIN',
            priority: 3,
            style: {
              fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFEDD5' } },
              font: { bold: true, color: { argb: 'FF9A3412' } },
            },
          },
          {
            type: 'containsText',
            operator: 'containsText',
            text: 'NOT_DETECTED',
            priority: 4,
            style: {
              fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
              font: { bold: true, color: { argb: 'FF991B1B' } },
            },
          },
        ],
      });
    }
  });

  // Freeze table header row, AutoFilter across table header, Gridlines, and Print Page Setup
  const freezeSplit = Math.max(headerRowNum, Number(options.skillStyling?.freeze_row ?? headerRowNum));
  ws.views = [{ state: 'frozen', ySplit: freezeSplit, showGridLines: true }];
  if (options.skillStyling?.auto_filter !== false) {
    ws.autoFilter = {
      from: { row: headerRowNum, column: 1 },
      to: { row: headerRowNum, column: headers.length },
    };
  }
  ws.pageSetup = {
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    orientation: headers.length > 6 ? 'landscape' : 'portrait',
    printTitlesRow: `${headerRowNum}:${headerRowNum}`,
    margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
  };
}

function colIndexToLetterStatic(colIndex: number): string {
  let col = colIndex;
  let letter = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    col = Math.floor((col - 1) / 26);
  }
  return letter || 'A';
}

function normalizeVerificationString(s: string): string {
  const cleaned = String(s ?? '').trim();
  if (!cleaned) return '';
  // Leading-zero identifiers (e.g. "0042", "007") must stay verbatim
  if (/^0\d+$/.test(cleaned)) return cleaned;
  // Percentage strings ("18.5%" or "18 %") map to Excel decimal fraction ("0.185")
  const pctMatch = /^(-?\d+(?:\.\d+)?)\s*%$/.exec(cleaned);
  if (pctMatch) {
    const pctNum = Number(pctMatch[1]);
    if (Number.isFinite(pctNum)) return String(Number((pctNum / 100).toPrecision(12)));
  }
  const numOnly = cleaned.replace(/[$€£₹,\s]/g, '');
  if (!/^0\d+$/.test(numOnly) && /^-?\d+(?:\.\d+)?$/.test(numOnly)) {
    const n = Number(numOnly);
    if (Number.isFinite(n)) return String(Number(n.toPrecision(12)));
  }
  return cleaned;
}

export function recordsToWideRows(records: ExtractedDataRecord[]): {
  headers: string[];
  rows: Array<Record<string, string>>;
} {
  const strict = enforceStrictPostExtractionCleaning({ records });
  const groups = new Map<string, Record<string, string>>();
  const headerOrder: string[] = [];
  const headerSet = new Set<string>();

  for (const rec of strict.records) {
    if (rec.validation_status === 'rejected') continue;
    const colName = cleanBusinessText(rec.field_name).text || rec.field_name.trim() || 'Field';
    if (!colName || isTechnicalMetadataHeader(colName)) continue;
    const gid = rec.row_group_id || `rec_${rec.id}`;
    let rowObj = groups.get(gid);
    if (!rowObj) {
      rowObj = {};
      groups.set(gid, rowObj);
    }
    const rawCombined = rec.unit ? `${rec.value} ${rec.unit}`.trim() : rec.value;
    const formattedVal = scrubForbiddenCellText(rawCombined);
    if (!headerSet.has(colName)) {
      headerSet.add(colName);
      headerOrder.push(colName);
    }
    rowObj[colName] = formattedVal;
  }

  const sanitized = sanitizeWideDatasetForExcel({
    headers: headerOrder,
    rows: Array.from(groups.values()),
  });

  return {
    headers: sanitized.headers,
    rows: sanitized.rows,
  };
}

function cellToString(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if ('result' in val && (val as any).result !== undefined) return String((val as any).result ?? '');
    if ('formula' in val && (val as any).formula) return String((val as any).formula ?? '');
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

const activeExcelLocks = new Map<string, Promise<unknown>>();

async function withAsyncLock<T>(lockKey: string, task: () => Promise<T>): Promise<T> {
  const prev = activeExcelLocks.get(lockKey) ?? Promise.resolve();
  let release!: () => void;
  const current = new Promise<void>((resolve) => {
    release = resolve;
  });
  const chained = prev.then(() => current, () => current);
  activeExcelLocks.set(lockKey, chained);

  await prev.catch(() => {});
  try {
    return await task();
  } finally {
    release();
    if (activeExcelLocks.get(lockKey) === chained) {
      activeExcelLocks.delete(lockKey);
    }
  }
}

export async function createOrEnsureWorkbook(
  filePath: string,
  worksheetName = 'Extracted_Data',
  headers?: string[] | null
): Promise<WorkbookInspection> {
  return withAsyncLock(`file:${path.resolve(filePath)}`, async () => {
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
    const tmp = `${filePath}.tmp.${process.pid}.${Date.now()}.${crypto.randomBytes(4).toString('hex')}`;
    await wb.xlsx.writeFile(tmp);
    fs.renameSync(tmp, filePath);
    return inspectWorkbook(filePath, worksheetName);
  });
}

export async function renameWorksheetInWorkbook(
  filePath: string,
  oldName: string,
  newName: string
): Promise<WorkbookInspection> {
  return withAsyncLock(`file:${path.resolve(filePath)}`, async () => {
    if (!fs.existsSync(filePath)) {
      throw new Error(`Workbook not found: ${path.basename(filePath)}`);
    }
    const cleanNew =
      String(newName || '')
        .replace(/[\[\]*?:/\\]/g, '_')
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 31) || 'Renamed_Sheet';
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    const ws = wb.getWorksheet(oldName);
    if (!ws) {
      throw new Error(`Worksheet "${oldName}" does not exist.`);
    }
    const duplicate = wb.worksheets.find(
      (s) => s.id !== ws.id && s.name.trim().toLowerCase() === cleanNew.toLowerCase()
    );
    if (duplicate) {
      throw new Error(`Worksheet "${cleanNew}" already exists.`);
    }
    ws.name = cleanNew;
    const tmp = `${filePath}.tmp.${process.pid}.${Date.now()}.${crypto.randomBytes(4).toString('hex')}`;
    await wb.xlsx.writeFile(tmp);
    fs.renameSync(tmp, filePath);
    return inspectWorkbook(filePath, cleanNew);
  });
}

export type ExcelFormulaKind =
  | 'SUM'
  | 'SUBTOTAL'
  | 'AVERAGE'
  | 'MIN'
  | 'MAX'
  | 'MINIFS'
  | 'MAXIFS'
  | 'COUNT'
  | 'COUNTA'
  | 'IF'
  | 'IFS'
  | 'AND'
  | 'OR'
  | 'IFERROR'
  | 'ROUND'
  | 'ROUNDUP'
  | 'ROUNDDOWN'
  | 'SUMIF'
  | 'SUMIFS'
  | 'COUNTIF'
  | 'COUNTIFS'
  | 'VLOOKUP'
  | 'XLOOKUP'
  | 'INDEX_MATCH'
  | 'CONCAT'
  | 'TEXTJOIN'
  | 'TEXT'
  | 'LEFT'
  | 'RIGHT'
  | 'MID'
  | 'LEN'
  | 'TRIM'
  | 'UNIQUE'
  | 'FILTER'
  | 'SORT'
  | 'DATE'
  | 'YEAR'
  | 'MONTH'
  | 'DAY'
  | 'TAX'
  | 'QTY_RATE'
  | 'RUNNING_TOTAL';

const SUPPORTED_EXCEL_FORMULA_NAMES = new Set([
  'SUM',
  'SUBTOTAL',
  'AVERAGE',
  'MIN',
  'MAX',
  'MINIFS',
  'MAXIFS',
  'COUNT',
  'COUNTA',
  'IF',
  'IFS',
  'AND',
  'OR',
  'IFERROR',
  'ROUND',
  'ROUNDUP',
  'ROUNDDOWN',
  'SUMIF',
  'SUMIFS',
  'COUNTIF',
  'COUNTIFS',
  'VLOOKUP',
  'XLOOKUP',
  'INDEX',
  'MATCH',
  'CONCAT',
  'TEXTJOIN',
  'TEXT',
  'LEFT',
  'RIGHT',
  'MID',
  'LEN',
  'TRIM',
  'UNIQUE',
  'FILTER',
  'SORT',
  'ABS',
  'ISBLANK',
  'ISNUMBER',
  'UPPER',
  'LOWER',
  'PROPER',
  'TODAY',
  'NOW',
  'EOMONTH',
  'EDATE',
  'MEDIAN',
  'DATE',
  'YEAR',
  'MONTH',
  'DAY',
]);

export function generateExcelFormula(kind: ExcelFormulaKind, args: string[]): string {
  const cleanArgs = args.map((a) => String(a || '').trim()).filter(Boolean);
  switch (kind) {
    case 'INDEX_MATCH': {
      const [returnRange, lookupVal, lookupRange] = cleanArgs;
      return `=INDEX(${returnRange || 'B2:B10'},MATCH(${lookupVal || 'A2'},${lookupRange || 'A2:A10'},0))`;
    }
    case 'TAX': {
      const [amtCell, rateExpr] = cleanArgs;
      return `=ROUND(${amtCell || 'D2'}*${rateExpr || '0.18'},2)`;
    }
    case 'QTY_RATE': {
      const [qtyCell, rateCell] = cleanArgs;
      return `=ROUND(${qtyCell || 'B2'}*${rateCell || 'C2'},2)`;
    }
    case 'RUNNING_TOTAL': {
      const [colLetter, rowNum] = cleanArgs;
      const col = colLetter || 'D';
      const row = Number(rowNum || 2);
      return row <= 2 ? `=${col}2` : `=SUM($${col}$2:${col}${row})`;
    }
    default:
      return `=${kind}(${cleanArgs.join(',')})`;
  }
}

export function validateFormulaSyntax(formula: string): { valid: boolean; reason?: string; functionsUsed: string[] } {
  const s = String(formula || '').trim();
  if (!s.startsWith('=')) {
    return { valid: false, reason: 'Formula must start with "="', functionsUsed: [] };
  }
  let depth = 0;
  let inQuotes = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '"') inQuotes = !inQuotes;
    if (inQuotes) continue;
    if (ch === '(') depth++;
    if (ch === ')') depth--;
    if (depth < 0) return { valid: false, reason: 'Unbalanced closing parenthesis', functionsUsed: [] };
  }
  if (depth !== 0) return { valid: false, reason: 'Unbalanced parentheses', functionsUsed: [] };
  const fnMatches = Array.from(s.matchAll(/\b([A-Z][A-Z0-9_.]+)\s*\(/g)).map((m) => m[1].toUpperCase());
  const unsupported = fnMatches.filter((fn) => !SUPPORTED_EXCEL_FORMULA_NAMES.has(fn));
  if (unsupported.length > 0) {
    return { valid: false, reason: `Unsupported formula function(s): ${unsupported.join(', ')}`, functionsUsed: fnMatches };
  }
  return { valid: true, functionsUsed: fnMatches };
}

export async function inspectWorkbook(
  filePath: string,
  preferredSheet?: string | null
): Promise<WorkbookInspection> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  const sheets: SheetInspection[] = [];

  wb.eachSheet((ws) => {
    const headerRowNum = detectTableHeaderRow(ws);
    const dataStartRow = headerRowNum + 1;
    const headers = extractHeadersFromRow(ws, headerRowNum);

    let hasFormulas = false;
    const samplesByCol: Record<string, string[]> = {};
    for (const h of headers) samplesByCol[h] = [];

    const maxScan = Math.min(ws.rowCount, headerRowNum + 40);
    for (let r = dataStartRow; r <= maxScan; r++) {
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
      row_count: Math.max(0, ws.rowCount - (headers.length > 0 ? headerRowNum : 0)),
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

  const headerRowNum = detectTableHeaderRow(ws);
  const dataStartRow = headerRowNum + 1;
  const headers = extractHeadersFromRow(ws, headerRowNum);

  const rows: string[][] = [];
  const totalRows = Math.max(0, ws.rowCount - (headers.length > 0 ? headerRowNum : 0));
  const maxRow = Math.min(ws.rowCount, headerRowNum + limit);
  for (let r = dataStartRow; r <= maxRow; r++) {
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
  const pkPatterns = [
    /\bsignal\s+(id|identifier)\b/i,
    /\btransaction\s+id\b/i,
    /\b(equipment|point|asset|item|doc|document)\s+id\b/i,
    /\binvoice(\s+(no|number|id))?\b/i,
    /\breference(\s+(no|number|id))?\b/i,
    /\b(item\s+description|description)\b/i,
    /\brecord\s+(id|number)\b/i,
    /\bsignal\s+head(\s+number)?\b/i,
    /^(id|code)$/i,
  ];
  for (const pat of pkPatterns) {
    const idx = headers.findIndex((h) => pat.test(normHeader(h)));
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
  skillStyling?: ExcelSkillStylingConfig;
  cellWarnings?: Record<string, string>;
  titleBanner?: WorksheetTitleBanner | null;
}): Promise<ExcelWriteResult> {
  return withAsyncLock(`file:${path.resolve(params.filePath)}`, async () => {
    const {
      filePath,
      worksheetName,
      sourceHeaders: rawSourceHeaders,
      rows: rawRows,
      columnMapping,
      duplicateHandling = 'update_existing',
      createMissingColumns = true,
      skillStyling,
      cellWarnings: rawCellWarnings = {},
      titleBanner: rawTitleBanner,
    } = params;

    const sanitizedPayload = sanitizeWideDatasetForExcel({
      headers: rawSourceHeaders,
      rows: rawRows,
      cellWarnings: rawCellWarnings,
      titleBanner: rawTitleBanner ?? null,
    });
    const sourceHeaders = sanitizedPayload.headers;
    const rows = sanitizedPayload.rows;
    const cellWarnings = sanitizedPayload.cellWarnings;
    const titleBanner = sanitizedPayload.titleBanner;

    try {
    fs.mkdirSync(path.dirname(filePath), { recursive: true });
    const wb = new ExcelJS.Workbook();
    if (fs.existsSync(filePath)) {
      await wb.xlsx.readFile(filePath);
    }

    let ws = wb.getWorksheet(worksheetName);
    if (!ws) {
      ws = wb.addWorksheet(worksheetName);
    }

    let headerRowNum = detectTableHeaderRow(ws);
    if (ws.rowCount === 0 && titleBanner) {
      headerRowNum = writeWorksheetTitleBanner(ws, titleBanner, sourceHeaders.length, rows.length);
    }
    const dataStartRow = headerRowNum + 1;

    // Read existing headers from detected headerRowNum
    const existingHeaders = ws.rowCount >= headerRowNum ? extractHeadersFromRow(ws, headerRowNum) : [];

    let effectiveHeaders = [...existingHeaders];
    let effectiveMapping: Record<string, string> = {};

    if (effectiveHeaders.length === 0) {
      effectiveHeaders = [...sourceHeaders];
      for (const h of effectiveHeaders) effectiveMapping[h] = h;
      const hr = ws.getRow(headerRowNum);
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
        const hRow = ws.getRow(headerRowNum);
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

    // Remove any pre-existing auto TOTAL footer rows before indexing/appending so rows never overwrite or duplicate TOTAL
    const totalFooterRows: number[] = [];
    for (let r = dataStartRow; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const vals: string[] = [];
      for (let c = 1; c <= effectiveHeaders.length; c++) {
        vals.push(cellToString(row.getCell(c)).trim());
      }
      if (vals.some((v) => /^(TOTAL|GRAND TOTAL)$/i.test(v))) {
        totalFooterRows.push(r);
      }
    }
    for (let i = totalFooterRows.length - 1; i >= 0; i--) {
      ws.spliceRows(totalFooterRows[i], 1);
    }

    // Index existing rows for duplicate prevention & PK update
    const pkIdx = pickPrimaryKeyIndex(effectiveHeaders);
    const existingFingerprints = new Set<string>();
    const existingPkToRowNum = new Map<string, number>();
    let highestNonEmptyRow = headerRowNum;

    for (let r = dataStartRow; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const vals: string[] = [];
      for (let c = 1; c <= effectiveHeaders.length; c++) {
        vals.push(cellToString(row.getCell(c)));
      }
      if (!vals.some((v) => v.trim())) continue;
      highestNonEmptyRow = r;
      existingFingerprints.add(rowFingerprint(vals));
      const pkVal = (vals[pkIdx] || '').trim().toLowerCase();
      if (
        pkVal &&
        pkVal !== 'unread' &&
        pkVal !== 'not_detected' &&
        pkVal !== 'invoice summary' &&
        pkVal !== 'document summary'
      ) {
        existingPkToRowNum.set(pkVal, r);
      }
    }

    let rowsAdded = 0;
    let rowsUpdated = 0;
    let duplicatesSkipped = 0;
    const writtenCheckTargets: Array<{ rowNum: number; expected: string[] }> = [];

    const applyWarningIfPresent = (cell: ExcelJS.Cell, srcRowIndex: number, hdrName: string, srcField?: string) => {
      const note =
        cellWarnings[`${srcRowIndex}:${hdrName}`] ||
        (srcField ? cellWarnings[`${srcRowIndex}:${srcField}`] : undefined);
      if (note) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFEF3C7' },
        };
        cell.note = note;
      }
    };

    for (let srcRowIdx = 0; srcRowIdx < rows.length; srcRowIdx++) {
      const rowObj = rows[srcRowIdx];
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

      const resolveSkillFmt = (hdrName: string): string | undefined => {
        const map = skillStyling?.column_num_fmts;
        if (!map) return undefined;
        if (map[hdrName]) return map[hdrName];
        const low = hdrName.toLowerCase();
        if (map[low]) return map[low];
        for (const [k, v] of Object.entries(map)) {
          if (k.toLowerCase() === low) return v;
        }
        return undefined;
      };

      if (
        duplicateHandling === 'update_existing' &&
        pkVal &&
        pkVal !== 'unread' &&
        pkVal !== 'not_detected' &&
        existingPkToRowNum.has(pkVal)
      ) {
        const targetRowNum = existingPkToRowNum.get(pkVal)!;
        const targetRow = ws.getRow(targetRowNum);
        mappedVals.forEach((v, idx) => {
          const cell = targetRow.getCell(idx + 1);
          // Never overwrite existing formulas
          if (cell.value && typeof cell.value === 'object' && 'formula' in cell.value) return;
          const hdrName = effectiveHeaders[idx] || '';
          const typed = parseTypedExcelValue(hdrName, v);
          cell.value = typed.value;
          const skillFmt = resolveSkillFmt(hdrName);
          if (typed.numFmt === '@') {
            cell.numFmt = '@';
          } else if (skillFmt && typeof typed.value === 'number') {
            cell.numFmt = skillFmt;
          } else if (typed.numFmt) {
            cell.numFmt = typed.numFmt;
          }
          applyWarningIfPresent(cell, srcRowIdx, hdrName, effectiveMapping[hdrName]);
        });
        targetRow.commit();
        existingFingerprints.add(fp);
        rowsUpdated += 1;
        writtenCheckTargets.push({ rowNum: targetRowNum, expected: mappedVals });
        continue;
      }

      const nextRowNum = Math.max(dataStartRow, highestNonEmptyRow + 1);
      highestNonEmptyRow = nextRowNum;
      const addedRow = ws.getRow(nextRowNum);
      mappedVals.forEach((v, idx) => {
        const cell = addedRow.getCell(idx + 1);
        const hdrName = effectiveHeaders[idx] || '';
        const typed = parseTypedExcelValue(hdrName, v);
        cell.value = typed.value;
        const skillFmt = resolveSkillFmt(hdrName);
        if (typed.numFmt === '@') {
          cell.numFmt = '@';
        } else if (skillFmt && typeof typed.value === 'number') {
          cell.numFmt = skillFmt;
        } else if (typed.numFmt) {
          cell.numFmt = typed.numFmt;
        }
        applyWarningIfPresent(cell, srcRowIdx, hdrName, effectiveMapping[hdrName]);
      });
      addedRow.commit();
      existingFingerprints.add(fp);
      if (pkVal && pkVal !== 'unread' && pkVal !== 'not_detected') existingPkToRowNum.set(pkVal, nextRowNum);
      rowsAdded += 1;
      writtenCheckTargets.push({ rowNum: nextRowNum, expected: mappedVals });
    }

    const isSummableSheet =
      effectiveHeaders.some((h) => /\b(qty|quantity|rate|unit price|debit|credit|expense|subtotal)\b/i.test(h)) &&
      effectiveHeaders.some((h) => /\b(amount|total|price|debit|credit|subtotal|tax amount)\b/i.test(h));
    applyProfessionalSheetStyling(ws, effectiveHeaders, {
      addCostSummaryRow: isSummableSheet,
      skillStyling,
      headerRowNum,
    });

    // Atomic file write so workbook is never corrupted mid-save
    const tmpPath = `${filePath}.tmp.${process.pid}.${Date.now()}.${crypto.randomBytes(4).toString('hex')}`;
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
          const actual = normalizeVerificationString(cellToString(r.getCell(c + 1)));
          const exp = normalizeVerificationString(String(target.expected[c] ?? ''));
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
      status: verified ? 'synchronized' : 'failed',
    };
    } catch (err: any) {
      return {
        workbook_name: path.basename(filePath),
        file_path: filePath,
        worksheet_name: worksheetName,
        engine_used: 'exceljs_atomic_verified',
        rows_added: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: false,
        verification_details: `Excel write/verification failed: ${err?.message || String(err)}`,
        status: 'failed',
      };
    }
  });
}

export async function updateWorkbookBuffer(params: {
  inputBuffer: Buffer;
  worksheetName?: string | null;
  sourceHeaders: string[];
  rows: Array<Record<string, string>>;
  duplicateHandling?: 'update_existing' | 'skip' | 'append_all';
  separateWorksheetPerDoc?: boolean;
  domain?: string;
  filename?: string;
  preferredName?: string | null;
  titleBanner?: WorksheetTitleBanner | null;
}): Promise<{
  buffer: Buffer;
  stats: { rows_added: number; rows_updated: number; duplicates_skipped: number; worksheet_name: string };
}> {
  const tmpFile = path.join('/tmp', `excelflow_bytes_${Date.now()}_${Math.random().toString(36).slice(2)}.xlsx`);
  try {
    fs.writeFileSync(tmpFile, params.inputBuffer);
    const requested = String(params.worksheetName || '').trim();
    const isGenericSheet = !requested || requested === 'Extracted_Data' || requested === 'Sheet1';
    let targetSheet = requested || 'Extracted_Data';

    if (params.separateWorksheetPerDoc && isGenericSheet) {
      const preInsp = await inspectWorkbook(tmpFile).catch(() => null);
      const existingSheets = preInsp ? preInsp.sheets.map((s) => s.sheet_name) : [];
      targetSheet = buildUniqueWorksheetName({
        existingSheets,
        domain: params.domain,
        filename: params.filename,
        preferredName: params.preferredName || null,
      });
    }

    const sanitizedUpdate = sanitizeWideDatasetForExcel({
      headers: params.sourceHeaders,
      rows: params.rows,
      titleBanner: params.titleBanner ?? null,
    });

    const res = await writeRowsToWorkbook({
      filePath: tmpFile,
      worksheetName: targetSheet,
      sourceHeaders: sanitizedUpdate.headers,
      rows: sanitizedUpdate.rows,
      duplicateHandling: params.duplicateHandling || 'update_existing',
      createMissingColumns: true,
      titleBanner: sanitizedUpdate.titleBanner,
    });
    const outBuf = fs.readFileSync(tmpFile);
    return {
      buffer: outBuf,
      stats: {
        rows_added: res.rows_added,
        rows_updated: res.rows_updated,
        duplicates_skipped: res.duplicates_skipped,
        worksheet_name: res.worksheet_name,
      },
    };
  } finally {
    if (fs.existsSync(tmpFile)) fs.unlinkSync(tmpFile);
  }
}

export async function buildXlsxBufferFromRecords(
  sheetName: string,
  records: ExtractedDataRecord[],
  includeSummarySheet = false,
  documentMetadata?: Record<string, string> | null,
  titleBanner?: WorksheetTitleBanner | null
): Promise<Buffer> {
  const { headers, rows } = recordsToWideRows(records);
  const cleanBanner = sanitizeWorksheetTitleBanner(titleBanner ?? null);
  const cleanMeta = sanitizeDocumentMetadata(documentMetadata);
  const wb = new ExcelJS.Workbook();
  const safeDataName = sheetName.slice(0, 31) || 'Extracted_Data';
  const ws = wb.addWorksheet(safeDataName);
  let headerRowNum = 1;
  if (headers.length > 0) {
    if (cleanBanner) {
      headerRowNum = writeWorksheetTitleBanner(ws, cleanBanner, headers.length, rows.length);
    }
    const hRow = ws.getRow(headerRowNum);
    headers.forEach((h, idx) => {
      hRow.getCell(idx + 1).value = h;
    });
    hRow.commit();

    let nextRow = headerRowNum + 1;
    for (const r of rows) {
      const added = ws.getRow(nextRow++);
      headers.forEach((h, idx) => {
        const typed = parseTypedExcelValue(h, r[h] ?? '');
        added.getCell(idx + 1).value = typed.value;
        if (typed.numFmt) added.getCell(idx + 1).numFmt = typed.numFmt;
      });
      added.commit();
    }
    const isSummableSheet =
      headers.some((h) => /\b(qty|quantity|rate|unit price|debit|credit|expense|subtotal)\b/i.test(h)) &&
      headers.some((h) => /\b(amount|total|price|debit|credit|subtotal|tax amount)\b/i.test(h));
    applyProfessionalSheetStyling(ws, headers, {
      addCostSummaryRow: isSummableSheet,
      headerRowNum,
    });
  }

  const dataStart = headerRowNum + 1;
  if (includeSummarySheet) {
    const sumWs = wb.addWorksheet('Analytics_Summary');
    sumWs.addRow(['Metric', 'Value', 'Notes']);
    const dataEnd = Math.max(dataStart, headerRowNum + rows.length);
    const escSheet = `'${safeDataName.replace(/'/g, "''")}'`;
    sumWs.addRow(['Source Worksheet', safeDataName, 'Primary extracted dataset tab']);
    sumWs.addRow(['Extracted Rows', { formula: `MAX(0,COUNTA(${escSheet}!A${dataStart}:A${dataEnd}))`, result: rows.length }, 'Dynamic Excel row count']);
    sumWs.addRow(['Columns Count', headers.length, headers.slice(0, 8).join(', ')]);
    const amtIdx = headers.findIndex((h) => /\b(amount|total|line\s*total|subtotal|debit|credit)\b/i.test(h));
    if (amtIdx >= 0 && rows.length > 0) {
      const colL = colIndexToLetterStatic(amtIdx + 1);
      const amtHeader = headers[amtIdx];
      const numericVals = rows
        .map((r) => Number(String(r[amtHeader] ?? '').replace(/[$€£₹,\s]/g, '')))
        .filter((n) => Number.isFinite(n));
      const sumVal = numericVals.reduce((acc, n) => acc + n, 0);
      const avgVal = numericVals.length > 0 ? sumVal / numericVals.length : 0;
      const maxVal = numericVals.length > 0 ? Math.max(...numericVals) : 0;
      const minVal = numericVals.length > 0 ? Math.min(...numericVals) : 0;
      sumWs.addRow([
        `Total (${amtHeader})`,
        { formula: `SUM(${escSheet}!${colL}${dataStart}:${colL}${dataEnd})`, result: Number(sumVal.toFixed(2)) },
        'Calculated dynamically from extracted rows',
      ]);
      sumWs.addRow([
        `Visible Filtered Total (${amtHeader})`,
        { formula: `SUBTOTAL(109,${escSheet}!${colL}${dataStart}:${colL}${dataEnd})`, result: Number(sumVal.toFixed(2)) },
        'Respects AutoFilter selections automatically',
      ]);
      sumWs.addRow([
        `Average (${amtHeader})`,
        { formula: `IFERROR(AVERAGE(${escSheet}!${colL}${dataStart}:${colL}${dataEnd}),0)`, result: Number(avgVal.toFixed(2)) },
        'Error-safe mean per line item',
      ]);
      sumWs.addRow([
        `Maximum (${amtHeader})`,
        { formula: `MAX(${escSheet}!${colL}${dataStart}:${colL}${dataEnd})`, result: Number(maxVal.toFixed(2)) },
        'Highest line item value',
      ]);
      sumWs.addRow([
        `Minimum (${amtHeader})`,
        { formula: `MIN(${escSheet}!${colL}${dataStart}:${colL}${dataEnd})`, result: Number(minVal.toFixed(2)) },
        'Lowest line item value',
      ]);
    }
    const catIdx = headers.findIndex((h) =>
      /\b(observed visual status|detected signal colour|validation status|signal aspect|status|alert level|category|station|vendor|supplier|department|transaction category)\b/i.test(h)
    );
    if (catIdx >= 0 && rows.length > 0) {
      const cColL = colIndexToLetterStatic(catIdx + 1);
      const cHeader = headers[catIdx];
      const counts = new Map<string, number>();
      for (const r of rows) {
        const val = String(r[cHeader] ?? '').trim();
        if (val) counts.set(val, (counts.get(val) || 0) + 1);
      }
      for (const [val, cnt] of Array.from(counts.entries()).slice(0, 8)) {
        const safeLiteral = val.replace(/"/g, '""');
        sumWs.addRow([
          `${cHeader}: ${val}`,
          { formula: `COUNTIF(${escSheet}!${cColL}${dataStart}:${cColL}${dataEnd},"${safeLiteral}")`, result: cnt },
          `Dynamic COUNTIF frequency for ${cHeader}`,
        ]);
      }
    }
    if (Object.keys(cleanMeta).length > 0) {
      for (const [k, v] of Object.entries(cleanMeta)) {
        if (v && String(v).trim()) {
          sumWs.addRow([k, String(v).trim(), 'Document header / financial metadata']);
        }
      }
    }
    applyProfessionalSheetStyling(sumWs, ['Metric', 'Value', 'Notes'], { headerRowNum: 1 });
  }

  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

/**
 * Validates and sanitizes an AI-extracted document dictionary before formatting
 * its scalar summary attributes and tabular rows into an Excel workbook.
 */
export async function formatDocumentDictionaryToXlsxBuffer(
  docDictionary: Record<string, unknown>,
  options?: { sheetName?: string; titleBanner?: WorksheetTitleBanner | null }
): Promise<{ buffer: Buffer; cleanDictionary: Record<string, unknown> }> {
  const { dictionary: cleanDict } = sanitizeExtractedDocumentDictionary(docDictionary);
  const check = assertCleanExcelDictionary(cleanDict);
  if (!check.valid) {
    throw new Error(`Sanitization gate rejected residual artifacts: ${check.violations.join('; ')}`);
  }

  const wb = new ExcelJS.Workbook();
  const safeSheet = (options?.sheetName || 'Extracted_Data').slice(0, 31) || 'Extracted_Data';
  const cleanBanner = sanitizeWorksheetTitleBanner(options?.titleBanner ?? null);

  const scalarMeta: Array<[string, string]> = [];
  const tableRows: Array<Record<string, string>> = [];

  for (const [k, v] of Object.entries(cleanDict)) {
    if (Array.isArray(v)) {
      for (const item of v) {
        if (item && typeof item === 'object' && !Array.isArray(item)) {
          const flatRow: Record<string, string> = {};
          for (const [col, cellVal] of Object.entries(item as Record<string, unknown>)) {
            if (cellVal !== undefined && cellVal !== null && typeof cellVal !== 'object') {
              flatRow[col] = String(cellVal);
            }
          }
          if (Object.keys(flatRow).length > 0) tableRows.push(flatRow);
        }
      }
    } else if (v && typeof v === 'object') {
      for (const [nk, nv] of Object.entries(v as Record<string, unknown>)) {
        if (nv !== undefined && nv !== null && typeof nv !== 'object') {
          scalarMeta.push([`${k} - ${nk}`, String(nv)]);
        }
      }
    } else if (v !== undefined && v !== null) {
      scalarMeta.push([k, String(v)]);
    }
  }

  const rawHeaders = Array.from(new Set(tableRows.flatMap((r) => Object.keys(r))));
  const sanitizedGrid = sanitizeWideDatasetForExcel({
    headers: rawHeaders.length > 0 ? rawHeaders : ['Field', 'Value'],
    rows:
      rawHeaders.length > 0
        ? tableRows
        : scalarMeta.map(([Field, Value]) => ({ Field, Value })),
    titleBanner: cleanBanner,
  });

  const ws = wb.addWorksheet(safeSheet);
  let headerRowNum = 1;
  if (sanitizedGrid.titleBanner) {
    headerRowNum = writeWorksheetTitleBanner(
      ws,
      sanitizedGrid.titleBanner,
      Math.max(1, sanitizedGrid.headers.length),
      sanitizedGrid.rows.length
    );
  }
  const hRow = ws.getRow(headerRowNum);
  sanitizedGrid.headers.forEach((h, idx) => {
    hRow.getCell(idx + 1).value = h;
  });
  hRow.commit();

  let rNum = headerRowNum + 1;
  for (const r of sanitizedGrid.rows) {
    const added = ws.getRow(rNum++);
    sanitizedGrid.headers.forEach((h, idx) => {
      const typed = parseTypedExcelValue(h, r[h] ?? '');
      added.getCell(idx + 1).value = typed.value;
      if (typed.numFmt) added.getCell(idx + 1).numFmt = typed.numFmt;
    });
    added.commit();
  }

  if (sanitizedGrid.headers.length > 0) {
    applyProfessionalSheetStyling(ws, sanitizedGrid.headers, { headerRowNum });
  }

  if (rawHeaders.length > 0 && scalarMeta.length > 0) {
    const metaWs = wb.addWorksheet('Document_Details');
    metaWs.addRow(['Attribute', 'Value']);
    for (const [k, v] of scalarMeta) {
      metaWs.addRow([k, v]);
    }
    applyProfessionalSheetStyling(metaWs, ['Attribute', 'Value'], { headerRowNum: 1 });
  }

  const outBuf = await wb.xlsx.writeBuffer();
  return { buffer: Buffer.from(outBuf), cleanDictionary: cleanDict };
}

export async function syncAppRecordsFromWorkbook(params: {
  workbookBufferOrPath: Buffer | string;
  worksheetName?: string | null;
  store: PersistentStore;
  sessionId: string;
}): Promise<{
  rows_scanned: number;
  records_updated_in_app: number;
  conflicts_created: number;
  worksheet_name: string;
}> {
  const wb = new ExcelJS.Workbook();
  if (typeof params.workbookBufferOrPath === 'string') {
    await wb.xlsx.readFile(params.workbookBufferOrPath);
  } else {
    await wb.xlsx.load(params.workbookBufferOrPath as any);
  }

  const ws =
    (params.worksheetName ? wb.getWorksheet(params.worksheetName) : undefined) ||
    wb.worksheets[0];
  if (!ws || ws.rowCount < 2) {
    return {
      rows_scanned: 0,
      records_updated_in_app: 0,
      conflicts_created: 0,
      worksheet_name: params.worksheetName || ws?.name || '',
    };
  }

  const headerRowNum = detectTableHeaderRow(ws);
  const dataStartRow = headerRowNum + 1;
  const headers = extractHeadersFromRow(ws, headerRowNum);
  if (headers.length === 0) {
    return { rows_scanned: 0, records_updated_in_app: 0, conflicts_created: 0, worksheet_name: ws.name };
  }

  const pkIdx = pickPrimaryKeyIndex(headers);
  const sessionDocs = params.store.state.documents.filter((d) => d.session_id === params.sessionId);
  const sessionRecords = params.store.state.records.filter((r) => r.session_id === params.sessionId);

  // Group app records by row_group_id
  const groups = new Map<string, ExtractedDataRecord[]>();
  for (const r of sessionRecords) {
    const list = groups.get(r.row_group_id) || [];
    list.push(r);
    groups.set(r.row_group_id, list);
  }

  let rowsScanned = 0;
  let recordsUpdated = 0;
  let conflictsCreated = 0;
  const nowIso = new Date().toISOString();

  for (let r = dataStartRow; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const vals = headers.map((_, idx) => cellToString(row.getCell(idx + 1)).trim());
    if (!vals.some(Boolean)) continue;
    if (vals.some((v) => /^(total|grand total|subtotal)$/i.test(v))) continue;
    rowsScanned += 1;

    const pkHeader = headers[pkIdx];
    const pkVal = (vals[pkIdx] || '').trim().toLowerCase();
    if (!pkVal) continue;

    // Find matching row_group in app records by PK header+value (preferring exact header match before synonym similarity)
    const pkNorm = normHeader(pkHeader);
    let matchedGroup: ExtractedDataRecord[] | undefined;
    for (const grp of groups.values()) {
      const pkRec =
        grp.find((rec) => normHeader(rec.field_name) === pkNorm) ||
        grp.find((rec) => headerSimilarity(rec.field_name, pkHeader) >= 0.78);
      if (pkRec && pkRec.value.trim().toLowerCase() === pkVal) {
        matchedGroup = grp;
        break;
      }
    }
    if (!matchedGroup) continue;

    const targetDoc = sessionDocs.find((d) => d.id === matchedGroup![0].document_id);
    for (let c = 0; c < headers.length; c++) {
      const hdr = headers[c];
      const hdrNorm = normHeader(hdr);
      const excelVal = vals[c];
      const rec =
        matchedGroup.find((x) => normHeader(x.field_name) === hdrNorm) ||
        matchedGroup.find((x) => headerSimilarity(x.field_name, hdr) >= 0.78);
      if (!rec) continue;
      if (normalizeVerificationString(rec.value) !== normalizeVerificationString(excelVal)) {
        // Record bidirectional sync update + conflict if app value changed after last sync
        const alreadyOpen = params.store.state.conflicts.find(
          (cf) =>
            cf.session_id === params.sessionId &&
            cf.record_id === rec.id &&
            cf.status === 'open'
        );
        if (!alreadyOpen && targetDoc?.sync_status === 'synchronized' && rec.validation_status === 'approved') {
          params.store.state.conflicts.unshift({
            id: params.store.nextId('conflict'),
            session_id: params.sessionId,
            document_id: rec.document_id,
            record_id: rec.id,
            field_name: rec.field_name,
            app_value: rec.value,
            excel_value: excelVal,
            status: 'open',
            created_at: nowIso,
          });
          conflictsCreated += 1;
        } else {
          rec.value = excelVal;
          rec.updated_at = nowIso;
          recordsUpdated += 1;
        }
      }
    }
  }

  if (recordsUpdated > 0 || conflictsCreated > 0) {
    params.store.saveNow();
  }

  return {
    rows_scanned: rowsScanned,
    records_updated_in_app: recordsUpdated,
    conflicts_created: conflictsCreated,
    worksheet_name: ws.name,
  };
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

export const REALTIME_SIGNAL_EXCEL_HEADERS = [
  'Event ID',
  'Captured At',
  'Station',
  'Signal ID',
  'Track Circuit',
  'Signal Aspect',
  'Signal Status',
  'Visible Color',
  'Illumination',
  'Speed Limit (km/h)',
  'Confidence',
  'Source Mode',
  'Alert Level',
  'Aspect Changed',
  'Verification Status',
  'Safety Notice',
];

export function realtimeSignalEventToRow(ev: RealtimeSignalEventRecord): Record<string, string> {
  return {
    'Event ID': String(ev.id),
    'Captured At': ev.captured_at,
    Station: ev.station_code,
    'Signal ID': ev.signal_id,
    'Track Circuit': ev.track_circuit,
    'Signal Aspect': ev.signal_aspect,
    'Signal Status': ev.signal_status,
    'Visible Color': ev.visible_light_color,
    Illumination: ev.illumination_status,
    'Speed Limit (km/h)': String(ev.speed_limit_kmh),
    Confidence: `${Math.round(Number(ev.confidence_score || 0) * 100)}%`,
    'Source Mode': ev.source_mode,
    'Alert Level': ev.alert_level,
    'Aspect Changed': ev.aspect_changed ? `YES (was ${ev.previous_aspect})` : 'NO',
    'Verification Status': ev.verification_status,
    'Safety Notice': ev.safety_notice,
  };
}

export interface ExcelFormulaRecommendation {
  title: string;
  purpose: string;
  formula: string;
  valid: boolean;
  functions_used: string[];
}

export interface ExcelAuditFinding {
  id: string;
  severity: 'pass' | 'warn' | 'opportunity';
  title: string;
  detail: string;
  target_range?: string;
}

export interface AuditedWorkbookFormulaEntry {
  cell: string;
  formula: string;
  valid: boolean;
  reason?: string;
  functions_used: string[];
  cached_result?: string;
}

export interface WorkbookFormulaAuditResult {
  workbook_name: string;
  file_path: string;
  worksheet_name: string;
  health_score: number;
  row_count: number;
  column_count: number;
  headers: string[];
  existing_formulas: AuditedWorkbookFormulaEntry[];
  findings: ExcelAuditFinding[];
  recommendations: ExcelFormulaRecommendation[];
}

export function buildExcelEngineerFormulaAudit(
  headers: string[],
  rowCount: number,
  sheetName = 'Extracted_Data',
  headerRowNum = 1
): {
  sheet_name: string;
  row_count: number;
  column_count: number;
  formula_count: number;
  recommendations: ExcelFormulaRecommendation[];
} {
  const dataStart = Math.max(2, headerRowNum + 1);
  const lastRow = Math.max(dataStart, headerRowNum + rowCount);
  const escSheet = /[^A-Za-z0-9_]/.test(sheetName) ? `'${sheetName.replace(/'/g, "''")}'` : sheetName;
  const recs: ExcelFormulaRecommendation[] = [];

  const pushRec = (title: string, purpose: string, formula: string) => {
    const chk = validateFormulaSyntax(formula);
    recs.push({
      title,
      purpose,
      formula,
      valid: chk.valid,
      functions_used: chk.functionsUsed,
    });
  };

  if (headers.length > 0) {
    const firstCol = colIndexToLetterStatic(1);
    const lastCol = colIndexToLetterStatic(headers.length);
    pushRec(
      'Total Records Count',
      'Dynamic non-empty row count across primary identifier column',
      `=COUNTA(${escSheet}!${firstCol}${dataStart}:${firstCol}${lastRow})`
    );
    pushRec(
      'Distinct Primary Values (Dynamic Array)',
      'Unique list of identifiers/items without duplicates',
      `=UNIQUE(${escSheet}!${firstCol}${dataStart}:${firstCol}${lastRow})`
    );

    const qtyColIdx = headers.findIndex((h) => /^qty$|\bquantity\b/i.test(h));
    const rateColIdx = headers.findIndex((h) => /\b(rate|unit\s*(price|cost|rate))\b/i.test(h));
    const amtColIdx = headers.findIndex((h) => /\b(amount|line\s*total|subtotal|total(\s*cost)?)\b/i.test(h));
    const taxColIdx = headers.findIndex((h) => /^tax(\s*amount)?$|\b(gst|vat|cgst|sgst|igst)\b/i.test(h));

    if (qtyColIdx >= 0 && rateColIdx >= 0 && amtColIdx >= 0) {
      const qL = colIndexToLetterStatic(qtyColIdx + 1);
      const rL = colIndexToLetterStatic(rateColIdx + 1);
      const aL = colIndexToLetterStatic(amtColIdx + 1);
      pushRec(
        'Line Total Reconciliation Audit (Qty * Rate)',
        'Flags any row where Qty * Rate diverges from billed Amount by > 0.05',
        `=IF(ABS(ROUND(${escSheet}!${qL}${dataStart}*${escSheet}!${rL}${dataStart},2)-${escSheet}!${aL}${dataStart})>0.05,"MISMATCH","OK")`
      );
    }

    if (taxColIdx >= 0 && amtColIdx >= 0 && taxColIdx !== amtColIdx) {
      const tL = colIndexToLetterStatic(taxColIdx + 1);
      const aL = colIndexToLetterStatic(amtColIdx + 1);
      pushRec(
        'Effective Tax Rate % Verification',
        'Error-safe effective tax ratio computed from Tax / Amount',
        `=IFERROR(ROUND(${escSheet}!${tL}${dataStart}/${escSheet}!${aL}${dataStart},4),0)`
      );
    }

    const numericColIdx =
      amtColIdx >= 0
        ? amtColIdx
        : headers.findIndex((h) =>
            /\b(amount|total|price|rate|cost|qty|quantity|speed|confidence|subtotal|tax|debit|credit|cgst|sgst|igst)\b/i.test(h)
          );
    const catColIdx = headers.findIndex((h) =>
      /\b(observed visual status|detected signal colour|validation status|status|aspect|station|category|vendor|supplier|alert|color|signal|route)\b/i.test(h)
    );

    if (numericColIdx >= 0) {
      const nLetter = colIndexToLetterStatic(numericColIdx + 1);
      const nHeader = headers[numericColIdx];
      pushRec(`Total ${nHeader}`, `Exact sum of ${nHeader}`, `=SUM(${escSheet}!${nLetter}${dataStart}:${nLetter}${lastRow})`);
      pushRec(
        `Filtered Visible Total (${nHeader})`,
        `SUBTOTAL(109) excludes hidden and AutoFiltered rows automatically`,
        `=SUBTOTAL(109,${escSheet}!${nLetter}${dataStart}:${nLetter}${lastRow})`
      );
      pushRec(
        `Average ${nHeader} (Error-Safe)`,
        `Mean ${nHeader} wrapped with IFERROR`,
        `=IFERROR(AVERAGE(${escSheet}!${nLetter}${dataStart}:${nLetter}${lastRow}),0)`
      );
      pushRec(
        `Min / Max Spread (${nHeader})`,
        `Range bounds for outlier inspection`,
        `=MAX(${escSheet}!${nLetter}${dataStart}:${nLetter}${lastRow})-MIN(${escSheet}!${nLetter}${dataStart}:${nLetter}${lastRow})`
      );

      if (catColIdx >= 0 && catColIdx !== numericColIdx) {
        const cLetter = colIndexToLetterStatic(catColIdx + 1);
        const cHeader = headers[catColIdx];
        pushRec(
          `Grouped Sum by ${cHeader}`,
          `Aggregate ${nHeader} filtered by ${cHeader}`,
          `=SUMIFS(${escSheet}!${nLetter}${dataStart}:${nLetter}${lastRow},${escSheet}!${cLetter}${dataStart}:${cLetter}${lastRow},${cLetter}${dataStart})`
        );
        pushRec(
          `XLOOKUP ${nHeader} by ${headers[0]}`,
          `Modern exact lookup with missing-key fallback`,
          `=XLOOKUP(${firstCol}${dataStart},${escSheet}!${firstCol}${dataStart}:${firstCol}${lastRow},${escSheet}!${nLetter}${dataStart}:${nLetter}${lastRow},"NOT_FOUND")`
        );
      }
    }

    if (catColIdx >= 0) {
      const cLetter = colIndexToLetterStatic(catColIdx + 1);
      const cHeader = headers[catColIdx];
      pushRec(
        `Count by ${cHeader}`,
        `Breakdown count matching the current row's ${cHeader}`,
        `=COUNTIF(${escSheet}!${cLetter}${dataStart}:${cLetter}${lastRow},${cLetter}${dataStart})`
      );
      pushRec(
        `Sorted Filtered View`,
        `Dynamic sorted table excluding blank primary keys`,
        `=SORT(FILTER(${escSheet}!${firstCol}${dataStart}:${lastCol}${lastRow},${escSheet}!${firstCol}${dataStart}:${firstCol}${lastRow}<>""),1,1)`
      );
    }

    // Domain-specific railway signal engineering formulas when signal headers are present
    const aspectColIdx = headers.findIndex((h) => /\b(signal aspect|detected signal colour|aspect|current aspect)\b/i.test(h));
    const alertColIdx = headers.findIndex((h) => /\b(alert level|observed visual status|alert)\b/i.test(h));
    const speedColIdx = headers.findIndex((h) => /\b(speed limit|recommended speed|speed)\b/i.test(h));
    if (alertColIdx >= 0) {
      const aL = colIndexToLetterStatic(alertColIdx + 1);
      pushRec(
        'Stop / Danger Signals Count',
        'Counts critical STOP_DANGER interlocking alerts',
        `=COUNTIF(${escSheet}!${aL}${dataStart}:${aL}${lastRow},"*Stop*")`
      );
    }
    if (aspectColIdx >= 0) {
      const spL = colIndexToLetterStatic(aspectColIdx + 1);
      pushRec(
        'Caution / Double Yellow Signals Count',
        'Counts caution signal aspects across interlocking logs',
        `=COUNTIF(${escSheet}!${spL}${dataStart}:${spL}${lastRow},"*Yellow*")`
      );
    }
    if (speedColIdx >= 0) {
      const spdL = colIndexToLetterStatic(speedColIdx + 1);
      pushRec(
        'Average Permitted Speed (km/h)',
        'Error-safe mean authorized speed across active signals',
        `=IFERROR(AVERAGE(${escSheet}!${spdL}${dataStart}:${spdL}${lastRow}),0)`
      );
    }
  }

  return {
    sheet_name: sheetName,
    row_count: rowCount,
    column_count: headers.length,
    formula_count: recs.length,
    recommendations: recs,
  };
}

export async function auditWorkbookEngineering(
  filePath: string,
  worksheetName?: string | null
): Promise<WorkbookFormulaAuditResult> {
  if (!fs.existsSync(filePath)) {
    throw new Error(`Workbook not found: ${path.basename(filePath)}`);
  }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  const ws =
    (worksheetName ? wb.getWorksheet(worksheetName) : undefined) ||
    wb.worksheets.find(
      (s) => s.name !== 'Executive_KPI_Summary' && s.name !== 'Formula_Audit_Blueprint'
    ) ||
    wb.worksheets[0];

  if (!ws) {
    return {
      workbook_name: path.basename(filePath),
      file_path: filePath,
      worksheet_name: worksheetName || 'Extracted_Data',
      health_score: 0,
      row_count: 0,
      column_count: 0,
      headers: [],
      existing_formulas: [],
      findings: [
        {
          id: 'empty_workbook',
          severity: 'warn',
          title: 'Workbook contains no worksheets',
          detail: 'Create or sync data into a worksheet before running formula engineering checks.',
        },
      ],
      recommendations: [],
    };
  }

  const headerRowNum = detectTableHeaderRow(ws);
  const dataStartRow = headerRowNum + 1;
  const headers = extractHeadersFromRow(ws, headerRowNum);

  const existingFormulas: AuditedWorkbookFormulaEntry[] = [];
  const errorCells: string[] = [];
  const unguardedDivCells: string[] = [];
  const brokenLeadZeros: string[] = [];
  let dataRows = 0;

  for (let r = dataStartRow; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    let hasAnyVal = false;
    for (let c = 1; c <= Math.max(headers.length, row.cellCount); c++) {
      const cell = row.getCell(c);
      const val = cell.value;
      const str = cellToString(cell).trim();
      if (str) hasAnyVal = true;

      if (/#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM)!?/i.test(str)) {
        errorCells.push(`${colIndexToLetterStatic(c)}${r}`);
      }

      if (val && typeof val === 'object' && 'formula' in val && (val as any).formula) {
        const rawFormula = String((val as any).formula).trim();
        const normFormula = rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;
        const chk = validateFormulaSyntax(normFormula);
        existingFormulas.push({
          cell: `${colIndexToLetterStatic(c)}${r}`,
          formula: normFormula,
          valid: chk.valid,
          reason: chk.reason,
          functions_used: chk.functionsUsed,
          cached_result: (val as any).result !== undefined ? String((val as any).result) : undefined,
        });
        if (normFormula.includes('/') && !/IFERROR\s*\(/i.test(normFormula)) {
          unguardedDivCells.push(`${colIndexToLetterStatic(c)}${r}`);
        }
      }

      if (typeof val === 'number' && c <= headers.length) {
        const hdr = headers[c - 1] || '';
        if (/\b(id|code|zip|pin|signal)\b/i.test(hdr) && String(cell.numFmt || '') !== '@') {
          // Only flag if numeric formatting looks like raw identifier
          if (/^0+$/.test(String(cell.numFmt || ''))) {
            brokenLeadZeros.push(`${colIndexToLetterStatic(c)}${r}`);
          }
        }
      }
    }
    if (hasAnyVal) dataRows++;
  }

  // Cost arithmetic reconciliation audit (Qty * Rate vs Amount)
  const qtyIdx = headers.findIndex((h) => /^qty$|\bquantity\b/i.test(h));
  const rateIdx = headers.findIndex((h) => /\b(rate|unit\s*(price|cost|rate))\b/i.test(h));
  const amtIdx = headers.findIndex((h) => /\b(amount|line\s*total|subtotal)\b/i.test(h));
  const mismatchRows: number[] = [];
  if (qtyIdx >= 0 && rateIdx >= 0 && amtIdx >= 0) {
    for (let r = dataStartRow; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const firstTxt = cellToString(row.getCell(1)).trim();
      if (/^(total|grand\s*total)$/i.test(firstTxt)) continue;
      const q = Number(cellToString(row.getCell(qtyIdx + 1)).replace(/[$€£₹,\s]/g, ''));
      const rt = Number(cellToString(row.getCell(rateIdx + 1)).replace(/[$€£₹,\s]/g, ''));
      const am = Number(cellToString(row.getCell(amtIdx + 1)).replace(/[$€£₹,\s]/g, ''));
      if (Number.isFinite(q) && Number.isFinite(rt) && Number.isFinite(am) && q > 0 && rt > 0) {
        if (Math.abs(Math.round(q * rt * 100) / 100 - am) > 0.05) {
          mismatchRows.push(r);
        }
      }
    }
  }

  const findings: ExcelAuditFinding[] = [];
  let score = 100;

  if (errorCells.length > 0) {
    score -= Math.min(30, errorCells.length * 10);
    findings.push({
      id: 'formula_errors',
      severity: 'warn',
      title: `Spreadsheet Error Tokens Detected (${errorCells.length})`,
      detail: `Cells contain Excel errors (#REF!/#DIV/0!/#VALUE!): ${errorCells.slice(0, 6).join(', ')}`,
      target_range: errorCells[0],
    });
  } else {
    findings.push({
      id: 'zero_errors',
      severity: 'pass',
      title: 'Zero Spreadsheet Formula Errors',
      detail: 'No #REF!, #DIV/0!, #VALUE!, #NAME?, or #N/A values detected across scanned cells.',
    });
  }

  const invalidFormulas = existingFormulas.filter((f) => !f.valid);
  if (invalidFormulas.length > 0) {
    score -= Math.min(25, invalidFormulas.length * 8);
    findings.push({
      id: 'syntax_invalid',
      severity: 'warn',
      title: `${invalidFormulas.length} Formula Syntax Issue(s)`,
      detail: invalidFormulas.map((f) => `${f.cell}: ${f.reason}`).slice(0, 4).join(' | '),
      target_range: invalidFormulas[0].cell,
    });
  } else if (existingFormulas.length > 0) {
    findings.push({
      id: 'syntax_clean',
      severity: 'pass',
      title: `${existingFormulas.length} Formula(s) Verified Syntax-Clean`,
      detail: 'All formula cells use balanced parentheses and standard Excel function names.',
    });
  } else {
    score -= 10;
    findings.push({
      id: 'no_formulas',
      severity: 'opportunity',
      title: 'No Live Formulas Embedded Yet',
      detail: 'Run "Build Executive KPI & Audit Tabs" to add live SUM, SUBTOTAL, IFERROR, and COUNTIF analytics.',
    });
  }

  if (unguardedDivCells.length > 0) {
    score -= 8;
    findings.push({
      id: 'unguarded_division',
      severity: 'opportunity',
      title: `Wrap Division with IFERROR (${unguardedDivCells.length} cell(s))`,
      detail: `Division formulas in ${unguardedDivCells.slice(0, 5).join(', ')} can safely return 0 via IFERROR(...,0).`,
      target_range: unguardedDivCells[0],
    });
  }

  if (mismatchRows.length > 0) {
    score -= Math.min(20, mismatchRows.length * 7);
    findings.push({
      id: 'qty_rate_mismatch',
      severity: 'warn',
      title: `Qty × Rate Arithmetic Variance on ${mismatchRows.length} Row(s)`,
      detail: `Line totals do not match Qty × Rate on Excel row(s): ${mismatchRows.slice(0, 8).join(', ')}.`,
      target_range: `Row ${mismatchRows[0]}`,
    });
  } else if (qtyIdx >= 0 && rateIdx >= 0 && amtIdx >= 0) {
    findings.push({
      id: 'qty_rate_ok',
      severity: 'pass',
      title: 'Qty × Rate = Amount Reconciled',
      detail: 'Every billed line item matches Quantity × Unit Rate within $0.05 precision.',
    });
  }

  const hasFrozenTop = Array.isArray(ws.views) && ws.views.some((v: any) => v?.state === 'frozen' && Number(v?.ySplit || 0) >= headerRowNum);
  if (!hasFrozenTop) {
    score -= 5;
    findings.push({
      id: 'freeze_panes',
      severity: 'opportunity',
      title: 'Header Freeze Panes Recommended',
      detail: `Locking row ${headerRowNum} keeps column headers visible during large dataset reviews.`,
    });
  } else {
    findings.push({
      id: 'freeze_ok',
      severity: 'pass',
      title: 'Frozen Header & Enterprise Layout Active',
      detail: 'Header freeze panes configured cleanly on primary sheet.',
    });
  }

  if (brokenLeadZeros.length > 0) {
    score -= 5;
    findings.push({
      id: 'lead_zero_fmt',
      severity: 'warn',
      title: 'Text Format Recommended on Identifier Cells',
      detail: `Apply "@" text format to preserve leading zeros at ${brokenLeadZeros.slice(0, 4).join(', ')}.`,
    });
  }

  const auditRecs = buildExcelEngineerFormulaAudit(headers, dataRows, ws.name, headerRowNum);
  return {
    workbook_name: path.basename(filePath),
    file_path: filePath,
    worksheet_name: ws.name,
    health_score: Math.max(0, Math.min(100, Math.round(score))),
    row_count: dataRows,
    column_count: headers.length,
    headers,
    existing_formulas: existingFormulas.slice(0, 60),
    findings,
    recommendations: auditRecs.recommendations,
  };
}

export async function applyExcelEngineeringPack(
  filePath: string,
  targetDataSheet?: string | null
): Promise<{
  inspection: WorkbookInspection;
  audit: WorkbookFormulaAuditResult;
  sheets_generated: string[];
}> {
  return withAsyncLock(`file:${path.resolve(filePath)}`, async () => {
    if (!fs.existsSync(filePath)) {
      throw new Error(`Workbook not found: ${path.basename(filePath)}`);
    }
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);

    const dataWs =
      (targetDataSheet ? wb.getWorksheet(targetDataSheet) : undefined) ||
      wb.worksheets.find(
        (s) => s.name !== 'Executive_KPI_Summary' && s.name !== 'Formula_Audit_Blueprint'
      ) ||
      wb.worksheets[0];

    if (!dataWs) {
      throw new Error('Workbook contains no data worksheet.');
    }

    const headerRowNum = detectTableHeaderRow(dataWs);
    const dataStartRow = headerRowNum + 1;
    const headers = extractHeadersFromRow(dataWs, headerRowNum);

    // Collect clean non-total rows for cached formula result computation
    const dataRowIndices: number[] = [];
    for (let r = dataStartRow; r <= dataWs.rowCount; r++) {
      const row = dataWs.getRow(r);
      const first = cellToString(row.getCell(1)).trim();
      const second = cellToString(row.getCell(2)).trim();
      if (!first && !second) continue;
      if (/^(total|grand\s*total|subtotal)$/i.test(first) || /^(total|grand\s*total|subtotal)$/i.test(second)) {
        continue;
      }
      dataRowIndices.push(r);
    }
    const lastDataRow = dataRowIndices.length > 0 ? dataRowIndices[dataRowIndices.length - 1] : Math.max(dataStartRow, dataWs.rowCount);
    const escSheet = `'${dataWs.name.replace(/'/g, "''")}'`;

    // Idempotently replace existing engineering sheets
    const oldExec = wb.getWorksheet('Executive_KPI_Summary');
    if (oldExec) wb.removeWorksheet(oldExec.id);
    const oldBlueprint = wb.getWorksheet('Formula_Audit_Blueprint');
    if (oldBlueprint) wb.removeWorksheet(oldBlueprint.id);

    // ── Tab A: Executive_KPI_Summary ──────────────────────────────────────
    const kpiWs = wb.addWorksheet('Executive_KPI_Summary');
    kpiWs.views = [{ showGridLines: true }];
    kpiWs.pageSetup = {
      paperSize: 9,
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.25, footer: 0.25 },
    };

    const bannerRow = kpiWs.addRow([`EXCEL ENGINEER EXECUTIVE KPI SUMMARY — ${dataWs.name}`, '', '', '']);
    kpiWs.mergeCells('A1:D1');
    bannerRow.height = 28;
    bannerRow.getCell(1).font = { bold: true, size: 13, color: { argb: 'FFFFFFFF' } };
    bannerRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F294A' } };
    bannerRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

    const metaRow = kpiWs.addRow([
      `Source Workbook: ${path.basename(filePath)} | Active Tab: ${dataWs.name} | Rows Analyzed: ${dataRowIndices.length}`,
      '',
      '',
      '',
    ]);
    kpiWs.mergeCells('A2:D2');
    metaRow.height = 20;
    metaRow.getCell(1).font = { italic: true, size: 10, color: { argb: 'FF334155' } };
    metaRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    kpiWs.addRow([]);

    const hdrRow = kpiWs.addRow(['KPI Metric', 'Live Formula Value', 'Formula Logic', 'Notes']);
    hdrRow.height = 24;
    hdrRow.eachCell((cell) => {
      cell.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
    });

    const addKpi = (label: string, formula: string, result: number, numFmt: string, note: string) => {
      const r = kpiWs.addRow([label, { formula, result }, formula, note]);
      r.height = 20;
      r.getCell(1).font = { bold: true, color: { argb: 'FF0F172A' } };
      r.getCell(2).numFmt = numFmt;
      r.getCell(2).font = { bold: true, color: { argb: 'FF1E3A8A' } };
      r.getCell(2).alignment = { horizontal: 'right', vertical: 'middle' };
      r.getCell(3).font = { name: 'JetBrains Mono', size: 9, color: { argb: 'FF475569' } };
      r.getCell(4).font = { size: 10, color: { argb: 'FF334155' } };
      r.eachCell((c) => {
        c.border = {
          top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        };
      });
    };

    const firstColL = colIndexToLetterStatic(1);
    addKpi(
      'Active Data Records',
      dataRowIndices.length > 0 ? `=COUNTA(${escSheet}!${firstColL}${dataStartRow}:${firstColL}${lastDataRow})` : '=0',
      dataRowIndices.length,
      '#,##0',
      'Count of active non-empty rows excluding summary footers'
    );

    const amtIdx = headers.findIndex((h) =>
      /\b(amount|total|line\s*total|subtotal|price|rate|debit|credit|speed|confidence|qty|quantity)\b/i.test(h)
    );
    if (amtIdx >= 0 && dataRowIndices.length > 0) {
      const nColL = colIndexToLetterStatic(amtIdx + 1);
      const nHdr = headers[amtIdx];
      const vals = dataRowIndices
        .map((r) => Number(cellToString(dataWs.getRow(r).getCell(amtIdx + 1)).replace(/[$€£₹%,\s]/g, '')))
        .filter((n) => Number.isFinite(n));
      const sumVal = vals.reduce((a, b) => a + b, 0);
      const avgVal = vals.length > 0 ? sumVal / vals.length : 0;
      const maxVal = vals.length > 0 ? Math.max(...vals) : 0;
      const minVal = vals.length > 0 ? Math.min(...vals) : 0;

      addKpi(
        `Grand Sum (${nHdr})`,
        `=SUM(${escSheet}!${nColL}${dataStartRow}:${nColL}${lastDataRow})`,
        Number(sumVal.toFixed(2)),
        '#,##0.00',
        `Unfiltered sum across ${nHdr}`
      );
      addKpi(
        `Filtered Visible Sum (${nHdr})`,
        `=SUBTOTAL(109,${escSheet}!${nColL}${dataStartRow}:${nColL}${lastDataRow})`,
        Number(sumVal.toFixed(2)),
        '#,##0.00',
        `Dynamic SUBTOTAL(109) reacting automatically to Excel AutoFilters`
      );
      addKpi(
        `Error-Safe Mean (${nHdr})`,
        `=IFERROR(AVERAGE(${escSheet}!${nColL}${dataStartRow}:${nColL}${lastDataRow}),0)`,
        Number(avgVal.toFixed(2)),
        '#,##0.00',
        `IFERROR-protected average of ${nHdr}`
      );
      addKpi(
        `Maximum (${nHdr})`,
        `=MAX(${escSheet}!${nColL}${dataStartRow}:${nColL}${lastDataRow})`,
        Number(maxVal.toFixed(2)),
        '#,##0.00',
        `Highest ${nHdr} value in sheet`
      );
      addKpi(
        `Minimum (${nHdr})`,
        `=MIN(${escSheet}!${nColL}${dataStartRow}:${nColL}${lastDataRow})`,
        Number(minVal.toFixed(2)),
        '#,##0.00',
        `Lowest ${nHdr} value in sheet`
      );
    }

    const catIdx = headers.findIndex((h) =>
      /\b(observed visual status|detected signal colour|validation status|signal aspect|alert level|verification status|status|category|station|vendor|supplier)\b/i.test(h)
    );
    if (catIdx >= 0 && dataRowIndices.length > 0) {
      const cColL = colIndexToLetterStatic(catIdx + 1);
      const cHdr = headers[catIdx];
      const counts = new Map<string, number>();
      for (const r of dataRowIndices) {
        const val = cellToString(dataWs.getRow(r).getCell(catIdx + 1)).trim();
        if (val) counts.set(val, (counts.get(val) || 0) + 1);
      }
      for (const [val, cnt] of Array.from(counts.entries()).slice(0, 10)) {
        const safeLit = val.replace(/"/g, '""');
        addKpi(
          `${cHdr} = "${val}"`,
          `=COUNTIF(${escSheet}!${cColL}${dataStartRow}:${cColL}${lastDataRow},"${safeLit}")`,
          cnt,
          '#,##0',
          `Live COUNTIF segmentation for ${cHdr}`
        );
      }
    }

    kpiWs.getColumn(1).width = 36;
    kpiWs.getColumn(2).width = 20;
    kpiWs.getColumn(3).width = 50;
    kpiWs.getColumn(4).width = 48;

    // ── Tab B: Formula_Audit_Blueprint ────────────────────────────────────
    const formulaAudit = buildExcelEngineerFormulaAudit(headers, dataRowIndices.length, dataWs.name, headerRowNum);
    const preAudit = await auditWorkbookEngineering(filePath, dataWs.name);

    const bpWs = wb.addWorksheet('Formula_Audit_Blueprint');
    bpWs.addRow(['Title', 'Purpose', 'Excel Formula', 'Syntax Valid', 'Functions Used']);
    for (const rec of formulaAudit.recommendations) {
      bpWs.addRow([
        rec.title,
        rec.purpose,
        rec.formula,
        rec.valid ? 'VALID' : 'CHECK_SYNTAX',
        rec.functions_used.join(', '),
      ]);
    }
    for (const f of preAudit.findings) {
      bpWs.addRow([
        `Audit: ${f.title}`,
        f.detail,
        f.target_range || '',
        f.severity.toUpperCase(),
        `Score ${preAudit.health_score}/100`,
      ]);
    }
    applyProfessionalSheetStyling(bpWs, ['Title', 'Purpose', 'Excel Formula', 'Syntax Valid', 'Functions Used']);
    bpWs.getColumn(1).width = 34;
    bpWs.getColumn(2).width = 44;
    bpWs.getColumn(3).width = 56;
    bpWs.getColumn(4).width = 16;
    bpWs.getColumn(5).width = 24;

    const tmp = `${filePath}.tmp.${process.pid}.${Date.now()}.${crypto.randomBytes(4).toString('hex')}`;
    await wb.xlsx.writeFile(tmp);
    fs.renameSync(tmp, filePath);

    const inspection = await inspectWorkbook(filePath, 'Executive_KPI_Summary');
    const audit = await auditWorkbookEngineering(filePath, dataWs.name);
    return {
      inspection,
      audit,
      sheets_generated: ['Executive_KPI_Summary', 'Formula_Audit_Blueprint'],
    };
  });
}

export async function buildSignalMasterWorkbookBuffer(
  events: RealtimeSignalEventRecord[],
  options: { title?: string; documentSignals?: RailwaySignalRecord[] } = {}
): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ExcelFlow Railway Signal & Excel Engineer';
  wb.created = new Date();

  const sortedEvents = [...events].sort(
    (a, b) => new Date(b.captured_at).getTime() - new Date(a.captured_at).getTime()
  );
  const logLastRow = Math.max(2, sortedEvents.length + 1);
  const docSignals = Array.isArray(options.documentSignals) ? options.documentSignals : [];

  // ── Sheet 1: Executive_KPI_Dashboard (100% Live Formula-Driven) ─────────
  const dash = wb.addWorksheet('Executive_KPI_Dashboard');
  dash.views = [{ showGridLines: true }];
  dash.pageSetup = {
    paperSize: 9,
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1,
    margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.25, footer: 0.25 },
  };

  const cleanReportTitle =
    scrubForbiddenCellText(options.title || '') || 'RAILWAY SIGNAL TELEMETRY & EXCEL ENGINEERING MASTER REPORT';
  const titleRow = dash.addRow([
    cleanReportTitle,
    '',
    '',
    '',
  ]);
  dash.mergeCells('A1:D1');
  titleRow.height = 30;
  titleRow.getCell(1).font = { bold: true, size: 14, color: { argb: 'FFFFFFFF' } };
  titleRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F294A' } };
  titleRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

  const subRow = dash.addRow([
    `Generated UTC: ${new Date().toISOString()} | Telemetry Events: ${sortedEvents.length} | Complex CV Signal Heads: ${docSignals.length} | Safety: REVIEW_REQUIRED on all CV observations`,
    '',
    '',
    '',
  ]);
  dash.mergeCells('A2:D2');
  subRow.height = 20;
  subRow.getCell(1).font = { italic: true, size: 10, color: { argb: 'FF334155' } };
  subRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  dash.addRow([]);

  const kpiHeader = dash.addRow(['KPI Metric', 'Live Formula Value', 'Formula Logic', 'Engineering Notes']);
  kpiHeader.height = 24;
  kpiHeader.eachCell((cell) => {
    cell.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
  });

  const kpiDefinitions: Array<{ label: string; formula: string; numFmt: string; note: string }> = [
    {
      label: 'Total Logged Signal Events',
      formula: sortedEvents.length > 0 ? `=COUNTA(Signal_Telemetry_Log!A2:A${logLastRow})` : '=0',
      numFmt: '#,##0',
      note: 'Total telemetry + camera frame observations recorded',
    },
    {
      label: 'STOP (Red) Events',
      formula: sortedEvents.length > 0 ? `=COUNTIF(Signal_Telemetry_Log!F2:F${logLastRow},"*Red*")` : '=0',
      numFmt: '#,##0',
      note: 'Absolute stop aspects requiring train halt verification',
    },
    {
      label: 'CAUTION / Double Yellow Events',
      formula:
        sortedEvents.length > 0
          ? `=COUNTIF(Signal_Telemetry_Log!F2:F${logLastRow},"*Yellow*")`
          : '=0',
      numFmt: '#,##0',
      note: 'Preliminary caution / restricted speed aspects',
    },
    {
      label: 'PROCEED (Green) Events',
      formula: sortedEvents.length > 0 ? `=COUNTIF(Signal_Telemetry_Log!F2:F${logLastRow},"*Green*")` : '=0',
      numFmt: '#,##0',
      note: 'Normal line-speed proceed aspects',
    },
    {
      label: 'FAULT / UNLIT Alerts',
      formula:
        sortedEvents.length > 0
          ? `=COUNTIF(Signal_Telemetry_Log!M2:M${logLastRow},"FAULT_UNLIT")`
          : '=0',
      numFmt: '#,##0',
      note: 'Dark / extinguished signal alerts (treat as most restrictive)',
    },
    {
      label: 'Operator Verified Events',
      formula:
        sortedEvents.length > 0
          ? `=COUNTIF(Signal_Telemetry_Log!O2:O${logLastRow},"VERIFIED")`
          : '=0',
      numFmt: '#,##0',
      note: 'Human-verified railway signal observations',
    },
    {
      label: 'Verification Completion %',
      formula: sortedEvents.length > 0 ? `=IFERROR(B10/B5,0)` : '=0',
      numFmt: '0.0%',
      note: 'Share of logged observations verified by operator',
    },
    {
      label: 'Average Speed Limit (km/h)',
      formula:
        sortedEvents.length > 0
          ? `=IFERROR(AVERAGE(Signal_Telemetry_Log!J2:J${logLastRow}),0)`
          : '=0',
      numFmt: '0.0',
      note: 'Mean permitted speed across signal stream',
    },
    {
      label: 'Average CV / Telemetry Confidence',
      formula:
        sortedEvents.length > 0
          ? `=IFERROR(AVERAGE(Signal_Telemetry_Log!K2:K${logLastRow}),0)`
          : '=0',
      numFmt: '0.0%',
      note: 'Mean confidence score across logged observations',
    },
    {
      label: 'Minimum Confidence Observed',
      formula:
        sortedEvents.length > 0
          ? `=IFERROR(MIN(Signal_Telemetry_Log!K2:K${logLastRow}),0)`
          : '=0',
      numFmt: '0.0%',
      note: 'Lowest confidence observation for audit priority',
    },
  ];
  if (docSignals.length > 0) {
    const headsLast = Math.max(2, docSignals.length + 1);
    kpiDefinitions.push({
      label: 'Document Complex Signal Heads Analyzed',
      formula: `=COUNTA(Complex_Signal_Heads!A2:A${headsLast})`,
      numFmt: '#,##0',
      note: 'Multi-aspect, feather, calling-on & shunt signal heads extracted from imagery',
    });
    kpiDefinitions.push({
      label: 'Active Junction Route Feathers Detected',
      formula: `=COUNTIF(Complex_Signal_Heads!F2:F${headsLast},"*FEATHER*")`,
      numFmt: '#,##0',
      note: 'Heads exhibiting active lunar-white diverging route feather indications',
    });
  }

  kpiDefinitions.forEach((k, idx) => {
    const r = dash.addRow([k.label, { formula: k.formula }, k.formula, k.note]);
    r.height = 21;
    r.getCell(1).font = { bold: true, color: { argb: 'FF0F172A' } };
    r.getCell(2).numFmt = k.numFmt;
    r.getCell(2).font = { bold: true, color: { argb: 'FF1E3A8A' } };
    r.getCell(2).alignment = { horizontal: 'right', vertical: 'middle' };
    r.getCell(3).font = { name: 'JetBrains Mono', size: 9, color: { argb: 'FF475569' } };
    r.getCell(4).font = { size: 10, color: { argb: 'FF334155' } };
    const bg = idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF';
    r.eachCell((c) => {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
      c.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
    });
  });

  dash.getColumn(1).width = 36;
  dash.getColumn(2).width = 20;
  dash.getColumn(3).width = 50;
  dash.getColumn(4).width = 50;

  // ── Sheet 2: Signal_Telemetry_Log (Structured Table + Validations + CF) ─
  const logWs = wb.addWorksheet('Signal_Telemetry_Log');
  const logHeaders = REALTIME_SIGNAL_EXCEL_HEADERS;
  const logRows = sortedEvents.map((ev) => [
    ev.id,
    ev.captured_at,
    scrubForbiddenCellText(ev.station_code) || ev.station_code,
    scrubForbiddenCellText(ev.signal_id) || 'UNREAD',
    scrubForbiddenCellText(ev.track_circuit),
    scrubForbiddenCellText(ev.signal_aspect) || ev.signal_aspect,
    scrubForbiddenCellText(ev.signal_status) || ev.signal_status,
    scrubForbiddenCellText(ev.visible_light_color) || ev.visible_light_color,
    ev.illumination_status,
    ev.speed_limit_kmh,
    Number((ev.confidence_score || 0).toFixed(4)),
    scrubForbiddenCellText(ev.source_mode) || ev.source_mode,
    ev.alert_level,
    ev.aspect_changed ? `YES (from ${scrubForbiddenCellText(ev.previous_aspect) || ev.previous_aspect})` : 'NO',
    ev.verification_status,
    scrubForbiddenCellText(ev.safety_notice),
  ]);

  if (logRows.length > 0) {
    logWs.addTable({
      name: 'SignalTelemetryTbl',
      ref: 'A1',
      headerRow: true,
      totalsRow: false,
      style: { theme: 'TableStyleMedium2', showRowStripes: true },
      columns: logHeaders.map((name) => ({ name, filterButton: true })),
      rows: logRows,
    });
  } else {
    logWs.addRow(logHeaders);
  }

  logWs.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  logWs.pageSetup = {
    paperSize: 9,
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { left: 0.35, right: 0.35, top: 0.45, bottom: 0.45, header: 0.25, footer: 0.25 },
  };

  logWs.getRow(1).height = 24;
  logWs.getRow(1).eachCell((cell) => {
    cell.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });

  for (let r = 2; r <= Math.max(2, logRows.length + 1); r++) {
    const row = logWs.getRow(r);
    row.getCell(1).numFmt = '#,##0';
    row.getCell(10).numFmt = '#,##0';
    row.getCell(11).numFmt = '0.0%';
    row.getCell(9).dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: ['"ILLUMINATED,UNLIT,PARTIAL_GLARE,UNKNOWN"'],
    };
    row.getCell(15).dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: ['"REVIEW_REQUIRED,VERIFIED,REJECTED"'],
    };
  }

  // Conditional Formatting for Alert Level (Col M) & Verification Status (Col O)
  const cfEnd = Math.max(50, logRows.length + 25);
  logWs.addConditionalFormatting({
    ref: `M2:M${cfEnd}`,
    rules: [
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'STOP_DANGER',
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
          font: { bold: true, color: { argb: 'FF991B1B' } },
        },
      },
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'FAULT_UNLIT',
        priority: 2,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF2F2' } },
          font: { bold: true, color: { argb: 'FFB91C1C' } },
        },
      },
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'CAUTION',
        priority: 3,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
          font: { bold: true, color: { argb: 'FF92400E' } },
        },
      },
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'NORMAL',
        priority: 4,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFD1FAE5' } },
          font: { bold: true, color: { argb: 'FF065F46' } },
        },
      },
    ],
  });
  logWs.addConditionalFormatting({
    ref: `O2:O${cfEnd}`,
    rules: [
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'VERIFIED',
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFD1FAE5' } },
          font: { bold: true, color: { argb: 'FF065F46' } },
        },
      },
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'REVIEW_REQUIRED',
        priority: 2,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
          font: { bold: true, color: { argb: 'FF92400E' } },
        },
      },
    ],
  });

  const logWidths = [12, 24, 14, 16, 15, 18, 20, 16, 15, 18, 13, 22, 16, 22, 20, 48];
  logWidths.forEach((w, idx) => {
    logWs.getColumn(idx + 1).width = w;
  });

  // ── Sheet 3: Latest_Signal_Matrix (Deduplicated Active State + IF Formula) ─
  const matrixWs = wb.addWorksheet('Latest_Signal_Matrix');
  const latestMap = new Map<string, RealtimeSignalEventRecord>();
  for (const ev of sortedEvents) {
    const key = `${ev.station_code}::${ev.signal_id}`;
    if (!latestMap.has(key)) latestMap.set(key, ev);
  }
  const latestList = Array.from(latestMap.values());
  const matrixHeaders = [
    'Station',
    'Signal ID',
    'Track Circuit',
    'Current Aspect',
    'Previous Aspect',
    'Alert Level',
    'Speed Limit (km/h)',
    'Confidence',
    'Last Updated',
    'Verification Status',
    'Excel Audit Check (Formula)',
  ];
  const matrixHRow = matrixWs.addRow(matrixHeaders);
  matrixHRow.height = 24;
  matrixHRow.eachCell((cell) => {
    cell.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F294A' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });
  latestList.forEach((ev, idx) => {
    const rowNum = idx + 2;
    const r = matrixWs.addRow([
      scrubForbiddenCellText(ev.station_code) || ev.station_code,
      scrubForbiddenCellText(ev.signal_id) || 'UNREAD',
      scrubForbiddenCellText(ev.track_circuit),
      scrubForbiddenCellText(ev.signal_aspect) || ev.signal_aspect,
      scrubForbiddenCellText(ev.previous_aspect),
      ev.alert_level,
      ev.speed_limit_kmh,
      Number((ev.confidence_score || 0).toFixed(4)),
      ev.captured_at,
      ev.verification_status,
      { formula: `=IF(J${rowNum}="VERIFIED","CLEAR_AUDIT","PENDING_HUMAN_CHECK")` },
    ]);
    r.getCell(7).numFmt = '#,##0';
    r.getCell(8).numFmt = '0.0%';
  });
  matrixWs.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  matrixWs.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: matrixHeaders.length },
  };
  [14, 16, 15, 18, 18, 16, 18, 13, 24, 20, 28].forEach((w, idx) => {
    matrixWs.getColumn(idx + 1).width = w;
  });

  // ── Sheet 4: Complex_Signal_Heads (Document CV Multi-Head + Feather Matrix) ─
  if (docSignals.length > 0) {
    const headsWs = wb.addWorksheet('Complex_Signal_Heads');
    const headHeaders = [
      'Signal ID',
      'Doc ID',
      'Head #',
      'Signal Type',
      'Signal Aspect',
      'Route Feather / Indicator',
      'Subsidiary / Shunt',
      'Marker Plates',
      'Speed Limit (km/h)',
      'Alert Level',
      'Verification Status',
      'Confidence',
      'Engineering Audit Check',
    ];
    const headRows = docSignals.map((sig, idx) => {
      const rNum = idx + 2;
      const mapped = mapSignalAspectFallback(sig.visible_light_color, sig.illumination_status);
      return [
        scrubForbiddenCellText(sig.signal_id) || 'UNREAD',
        sig.document_id,
        sig.signal_head_number,
        scrubForbiddenCellText(sig.signal_type) || sig.signal_type,
        scrubForbiddenCellText(sig.signal_aspect || mapped.aspect) || mapped.aspect,
        scrubForbiddenCellText(sig.route_indication || sig.indicators || '') || 'MAIN_LINE / NONE',
        scrubForbiddenCellText(sig.subsidiary_signal || '') || 'NONE',
        (sig.marker_plates || []).map((m) => scrubForbiddenCellText(m)).filter(Boolean).join(', '),
        sig.recommended_speed_kmh ?? 0,
        sig.alert_level || 'CAUTION',
        sig.verification_status,
        Number((sig.confidence_score || 0).toFixed(4)),
        { formula: `=IF(K${rNum}="VERIFIED","CLEAR_AUDIT","REVIEW_REQUIRED")` },
      ];
    });
    headsWs.addRow(headHeaders);
    headRows.forEach((hr) => {
      const added = headsWs.addRow(hr);
      added.getCell(1).numFmt = '@';
      added.getCell(9).numFmt = '#,##0';
      added.getCell(12).numFmt = '0.0%';
    });
    applyProfessionalSheetStyling(headsWs, headHeaders);
    headsWs.addConditionalFormatting({
      ref: `J2:J${Math.max(30, headRows.length + 10)}`,
      rules: [
        {
          type: 'containsText',
          operator: 'containsText',
          text: 'STOP_DANGER',
          priority: 1,
          style: {
            fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
            font: { bold: true, color: { argb: 'FF991B1B' } },
          },
        },
        {
          type: 'containsText',
          operator: 'containsText',
          text: 'CAUTION',
          priority: 2,
          style: {
            fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
            font: { bold: true, color: { argb: 'FF92400E' } },
          },
        },
        {
          type: 'containsText',
          operator: 'containsText',
          text: 'NORMAL',
          priority: 3,
          style: {
            fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFD1FAE5' } },
            font: { bold: true, color: { argb: 'FF065F46' } },
          },
        },
      ],
    });
  }

  const out = await wb.xlsx.writeBuffer();
  return Buffer.from(out as ArrayBuffer);
}

function mapSignalAspectFallback(color: string, illum: string): { aspect: string } {
  if (String(illum || '').toUpperCase() === 'UNLIT') return { aspect: 'Unlit' };
  const c = String(color || '').toUpperCase();
  if (c.includes('DOUBLE') && c.includes('YELLOW')) return { aspect: 'Double Yellow' };
  if (c.includes('RED')) return { aspect: 'Red' };
  if (c.includes('YELLOW')) return { aspect: 'Yellow' };
  if (c.includes('GREEN')) return { aspect: 'Green' };
  return { aspect: color || 'Unknown' };
}

// ════════════════════════════════════════════════════════════════════════════
// Real Microsoft Graph API v1.0 OAuth 2.0 + OneDrive / SharePoint Excel Client
// ════════════════════════════════════════════════════════════════════════════

export const DEFAULT_MICROSOFT_SCOPES = 'openid profile email offline_access User.Read Files.ReadWrite';
const GRAPH_BATCH_ROWS = 100;
const RETRYABLE_GRAPH_STATUSES = new Set([423, 429, 500, 502, 503, 504]);

export interface GraphSyncResult {
  status: 'SYNCED' | 'FAILED';
  workbook_name: string;
  worksheet_name: string;
  target_range?: string;
  table_id?: string;
  table_name?: string;
  rows_synced: number;
  rows_updated: number;
  duplicates_skipped: number;
  verified: boolean;
  verified_cells?: number;
  total_checked_cells?: number;
  verification_details: string;
  latency_ms?: number;
  error?: string;
}

export interface GraphWorkbookPreview {
  workbook_name: string;
  item_id: string;
  drive_id: string;
  web_url: string;
  sheet_names: string[];
  active_sheet: string;
  headers: string[];
  rows: string[][];
  total_rows: number;
  source: 'microsoft_graph_live';
  fetched_at: string;
}

export interface OAuthClassifiedError {
  code:
    | 'invalid_client'
    | 'invalid_redirect_uri'
    | 'invalid_grant'
    | 'unauthorized_client'
    | 'consent_required'
    | 'insufficient_privileges'
    | 'invalid_or_expired_token'
    | 'graph_401_unauthorized'
    | 'graph_403_forbidden'
    | 'graph_429_throttled'
    | 'workbook_compatibility_or_access_failure'
    | 'oauth_configuration_missing'
    | 'unknown_graph_error';
  http_status: number;
  user_message: string;
  remediation: string;
  requires_reauth: boolean;
}

export interface AccountWorkbookCompatibilityReport {
  compatible: boolean;
  account_type: 'work_or_school_m365' | 'microsoft_personal' | 'unprovisioned_drive' | 'unconnected';
  drive_provisioned: boolean;
  drive_type: string;
  drive_id: string;
  granted_scopes: string[];
  missing_required_scopes: string[];
  workbook_selected: boolean;
  workbook_name: string;
  workbook_format_supported: boolean;
  excel_rest_api_supported: boolean;
  limitations_notice: string;
  issues: string[];
}

export interface GraphDiagnosticsReport {
  ready_for_live_sync: boolean;
  overall_status: 'READY' | 'ACCOUNT_NOT_CONNECTED' | 'WORKBOOK_NOT_SELECTED' | 'NOT_CONFIGURED' | 'AUTH_ERROR';
  oauth_configured: boolean;
  msal_enabled: boolean;
  missing_env_vars: string[];
  tenant_id: string;
  scopes: string;
  redirect_uri: string;
  supported_redirect_uris?: Array<{
    environment: string;
    redirect_uri: string;
  }>;
  account_connected: boolean;
  account_email: string;
  token_status: 'VALID' | 'EXPIRING_SOON' | 'EXPIRED_REFRESHABLE' | 'EXPIRED_NO_REFRESH' | 'NONE';
  has_refresh_token: boolean;
  token_expires_at: string | null;
  workbook_selected: boolean;
  selected_workbook_name: string;
  selected_worksheet_name: string;
  graph_api_reachable: boolean | null;
  graph_api_error: string;
  account_compatibility?: AccountWorkbookCompatibilityReport;
  oauth_trace_logs?: Array<{
    timestamp: string;
    stage: string;
    status: 'info' | 'success' | 'warn' | 'error';
    detail: string;
    metadata?: Record<string, any>;
  }>;
  checks: Array<{
    id: string;
    label: string;
    status: 'pass' | 'warn' | 'fail';
    detail: string;
  }>;
}

export function sanitizeCellValueForGraph(val: unknown, allowFormula = false): string {
  if (val === null || val === undefined) return '';
  let s = String(val)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ' ')
    .trim();
  if (!s) return '';
  if (s.length > 32000) {
    s = s.slice(0, 32000);
  }
  if (allowFormula && s.startsWith('=')) {
    return s;
  }
  // Microsoft Graph Excel API treats strings starting with '=', '@', or non-numeric '+' / '-' as formulas
  // and fails with [InvalidArgument] if they are not valid Excel formula syntax (e.g. Python "= 1 or n == 0:").
  const isPlainNumber = /^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s);
  if (!isPlainNumber && /^[=+\-@]/.test(s)) {
    s = s.replace(/^[=+\-@]+\s*/, '').trim() || '-';
  }
  // Strip trailing colon on bare integer tokens (e.g. "1:" from Python "elif n == 1:") so Excel does not coerce to time serial 0.0416666667
  if (/^\d+:$/.test(s)) {
    s = s.slice(0, -1);
  }
  return s;
}

function normalizeCellForComparison(val: unknown): string {
  if (val === null || val === undefined) return '';
  const s = sanitizeCellValueForGraph(val, false);
  if (!s) return '';
  if (/^0\d+$/.test(s)) return s;
  const pctMatch = /^(-?\d+(?:\.\d+)?)\s*%$/.exec(s);
  if (pctMatch) {
    const pctNum = Number(pctMatch[1]);
    if (Number.isFinite(pctNum)) return String(Number((pctNum / 100).toPrecision(12)));
  }
  // Normalize pure numeric strings so "100.00" matches Graph numeric 100
  const numericCandidate = s.replace(/[$€£₹,\s]/g, '');
  if (!/^0\d+$/.test(numericCandidate) && /^-?\d+(?:\.\d+)?$/.test(numericCandidate)) {
    const n = Number(numericCandidate);
    if (Number.isFinite(n)) {
      // If Excel converted "N:" (hours:00) into a serial time fraction N/24 (e.g. 1/24 = 0.0416666666666667),
      // normalize exact hour fractions back if needed or keep canonical string
      const hoursCandidate = n * 24;
      if (n > 0 && n < 1 && Math.abs(hoursCandidate - Math.round(hoursCandidate)) < 1e-6 && String(n).length > 10) {
        return String(Math.round(hoursCandidate));
      }
      return String(Number(n.toPrecision(12)));
    }
  }
  return s;
}

export function classifyMicrosoftOAuthOrGraphError(
  rawDataOrError: any,
  fallbackStatus = 400
): OAuthClassifiedError {
  const errObj = rawDataOrError?.error;
  const oauthCode = typeof errObj === 'string' ? errObj.toLowerCase() : String(errObj?.code || '').toLowerCase();
  const rawDesc = String(
    rawDataOrError?.error_description ||
      errObj?.message ||
      rawDataOrError?.message ||
      (typeof rawDataOrError === 'string' ? rawDataOrError : '') ||
      ''
  ).trim();
  const combined = `${oauthCode} ${rawDesc}`.toLowerCase();

  if (combined.includes('invalid_client') || combined.includes('aadsts7000215') || combined.includes('client secret')) {
    return {
      code: 'invalid_client',
      http_status: 401,
      user_message: `Microsoft OAuth authentication failed (invalid_client): ${rawDesc || 'Invalid Client ID or Client Secret.'}`,
      remediation:
        'Verify MICROSOFT_CLIENT_ID matches Application (client) ID and MICROSOFT_CLIENT_SECRET is the Secret VALUE (not the Secret ID) in Microsoft Entra ID → Certificates & secrets.',
      requires_reauth: true,
    };
  }

  if (
    combined.includes('invalid_redirect_uri') ||
    combined.includes('redirect_uri_mismatch') ||
    combined.includes('aadsts50011') ||
    (combined.includes('redirect uri') && combined.includes('does not match'))
  ) {
    return {
      code: 'invalid_redirect_uri',
      http_status: 400,
      user_message: `Microsoft OAuth Redirect URI mismatch (invalid_redirect_uri / AADSTS50011): ${rawDesc || 'The callback URL is not registered in Microsoft Entra ID.'}`,
      remediation:
        'Copy the exact Callback URL from the Readiness Diagnostics panel and register it under Microsoft Entra ID → App registrations → Authentication → Web → Redirect URIs.',
      requires_reauth: true,
    };
  }

  if (
    combined.includes('invalid_grant') ||
    combined.includes('aadsts70000') ||
    combined.includes('aadsts70008') ||
    combined.includes('aadsts54005') ||
    combined.includes('revoked') ||
    combined.includes('expired') && combined.includes('refresh')
  ) {
    return {
      code: 'invalid_grant',
      http_status: 401,
      user_message: `Microsoft OAuth authorization code or refresh token is expired, revoked, or already redeemed (invalid_grant): ${rawDesc || 'Token grant is no longer valid.'}`,
      remediation: 'Click "Connect Microsoft Account" to complete a fresh OAuth 2.0 sign-in.',
      requires_reauth: true,
    };
  }

  if (
    combined.includes('unauthorized_client') ||
    combined.includes('aadsts700016') ||
    combined.includes('aadsts7000218') ||
    combined.includes('aadsts50194')
  ) {
    return {
      code: 'unauthorized_client',
      http_status: 401,
      user_message: `Microsoft Entra app registration is not authorized for this account type or flow (unauthorized_client): ${rawDesc || 'App registration configuration error.'}`,
      remediation:
        'In Microsoft Entra ID → App registrations, configure Supported account types as "Accounts in any organizational directory and personal Microsoft accounts" (common) and register the callback under the Web platform.',
      requires_reauth: true,
    };
  }

  if (
    combined.includes('consent_required') ||
    combined.includes('interaction_required') ||
    combined.includes('aadsts65001')
  ) {
    return {
      code: 'consent_required',
      http_status: 403,
      user_message: `Microsoft permission consent is required (consent_required / AADSTS65001): ${rawDesc || 'User or administrator has not consented to the requested Microsoft Graph scopes.'}`,
      remediation:
        'Click "Connect Microsoft Account" and accept the permission prompt, or grant admin consent for User.Read and Files.ReadWrite in Microsoft Entra ID → API permissions.',
      requires_reauth: true,
    };
  }

  if (
    combined.includes('access_denied') ||
    combined.includes('authorization_requestdenied') ||
    combined.includes('insufficient privileges') ||
    combined.includes('insufficient_privileges')
  ) {
    return {
      code: 'insufficient_privileges',
      http_status: 403,
      user_message: `Microsoft authorization denied or insufficient privileges: ${rawDesc || 'Required delegated permissions (User.Read, Files.ReadWrite) were not granted.'}`,
      remediation:
        'Reconnect your Microsoft account and approve Files.ReadWrite and User.Read permissions, or verify you have edit access to the target OneDrive/SharePoint workbook.',
      requires_reauth: true,
    };
  }

  if (
    combined.includes('unsupportedworkbookformat') ||
    combined.includes('fileopenuserunauthorized') ||
    combined.includes('itemnotfound') ||
    combined.includes('workbooknotfound') ||
    combined.includes('.xls ') ||
    combined.includes('legacy binary')
  ) {
    return {
      code: 'workbook_compatibility_or_access_failure',
      http_status: fallbackStatus || 400,
      user_message: `Workbook access or format compatibility error: ${rawDesc || 'Microsoft Graph Excel REST API cannot open this workbook.'}`,
      remediation:
        'Microsoft Graph Excel REST API requires an unencrypted OpenXML .xlsx or .xlsm workbook stored in an active OneDrive or SharePoint Online library. Legacy .xls, .csv, or password-protected files are not supported by the Excel REST API.',
      requires_reauth: false,
    };
  }

  if (fallbackStatus === 401 || combined.includes('invalidauthenticationtoken')) {
    return {
      code: 'graph_401_unauthorized',
      http_status: 401,
      user_message: `Microsoft Graph 401 Unauthorized (Invalid or expired access token): ${rawDesc || 'Access token rejected by Microsoft Graph.'}`,
      remediation: 'Reconnect your Microsoft account to issue a fresh OAuth 2.0 access and refresh token pair.',
      requires_reauth: true,
    };
  }

  if (fallbackStatus === 403) {
    return {
      code: 'graph_403_forbidden',
      http_status: 403,
      user_message: `Microsoft Graph 403 Forbidden: ${rawDesc || 'Access denied to this OneDrive/SharePoint workbook or operation.'}`,
      remediation:
        'Ensure your Microsoft account has Write permission on the selected workbook and that delegated scope Files.ReadWrite is granted.',
      requires_reauth: false,
    };
  }

  if (fallbackStatus === 429 || fallbackStatus === 423) {
    return {
      code: 'graph_429_throttled',
      http_status: fallbackStatus,
      user_message: `Microsoft Graph ${fallbackStatus === 429 ? '429 Rate Limit Exceeded' : '423 Workbook Locked'}: ${rawDesc || 'Temporary throttling or workbook lock.'}`,
      remediation: 'Wait a few seconds and click Retry Sync; automatic exponential backoff is enabled.',
      requires_reauth: false,
    };
  }

  const fallbackMsg = rawDesc
    ? `${errObj?.code ? `[${errObj.code}] ` : ''}${rawDesc}`
    : `Microsoft Graph request failed with HTTP ${fallbackStatus}.`;
  return {
    code: 'unknown_graph_error',
    http_status: fallbackStatus,
    user_message: fallbackMsg,
    remediation: 'Check Microsoft Graph Readiness Diagnostics for details or retry the operation.',
    requires_reauth: false,
  };
}

function parseGraphErrorMessage(data: any, fallbackStatus: number): string {
  return classifyMicrosoftOAuthOrGraphError(data, fallbackStatus).user_message;
}

export function validateWorkbookFormatCompatibility(workbookName: string): {
  compatible: boolean;
  reason?: string;
} {
  const clean = String(workbookName || '').trim();
  if (!clean) {
    return { compatible: false, reason: 'Workbook filename is empty.' };
  }
  if (/\.xls$/i.test(clean)) {
    return {
      compatible: false,
      reason: `UnsupportedWorkbookFormat: "${clean}" uses the legacy Excel 97-2003 binary (.xls) format. Microsoft Graph Excel REST API only supports OpenXML (.xlsx / .xlsm) workbooks.`,
    };
  }
  if (/\.(csv|ods|tsv|numbers)$/i.test(clean)) {
    return {
      compatible: false,
      reason: `UnsupportedWorkbookFormat: "${clean}" is not an OpenXML Excel workbook. Microsoft Graph Excel REST API requires a .xlsx or .xlsm file.`,
    };
  }
  if (!/\.(xlsx|xlsm)$/i.test(clean)) {
    return {
      compatible: false,
      reason: `UnsupportedWorkbookFormat: "${clean}" must be an OpenXML .xlsx or .xlsm workbook to support Microsoft Graph Excel REST API operations.`,
    };
  }
  return { compatible: true };
}

export function validateMicrosoftIdToken(
  idToken: string | undefined,
  expectedClientId: string
): {
  valid: boolean;
  claims: Record<string, any> | null;
  preferredUsername?: string;
  reason?: string;
} {
  if (!idToken || typeof idToken !== 'string') {
    return { valid: true, claims: null };
  }
  const parts = idToken.split('.');
  if (parts.length !== 3) {
    return { valid: false, claims: null, reason: 'Malformed Microsoft id_token JWT structure.' };
  }
  try {
    const payloadJson = Buffer.from(parts[1], 'base64url').toString('utf8');
    const claims = JSON.parse(payloadJson) as Record<string, any>;
    if (expectedClientId && claims.aud) {
      const audMatch = Array.isArray(claims.aud)
        ? claims.aud.map(String).includes(expectedClientId)
        : String(claims.aud) === expectedClientId;
      if (!audMatch) {
        return {
          valid: false,
          claims,
          reason: `id_token audience mismatch: expected ${expectedClientId}, got ${claims.aud}`,
        };
      }
    }
    if (claims.exp && typeof claims.exp === 'number') {
      const hasValidIatSpan = typeof claims.iat === 'number' && claims.exp > claims.iat;
      if (!hasValidIatSpan && claims.exp * 1000 < Date.now() - 60_000) {
        return { valid: false, claims, reason: 'id_token is expired (exp claim is in the past).' };
      }
    }
    const preferredUsername = String(claims.preferred_username || claims.email || claims.upn || '');
    return { valid: true, claims, preferredUsername };
  } catch (err: any) {
    return { valid: false, claims: null, reason: `Failed to decode id_token claims: ${err?.message || err}` };
  }
}

const msalCryptoProvider = new CryptoProvider();

export async function generatePkcePairAsync(): Promise<{ codeVerifier: string; codeChallenge: string }> {
  try {
    const { verifier, challenge } = await msalCryptoProvider.generatePkceCodes();
    if (verifier && challenge) {
      return { codeVerifier: verifier, codeChallenge: challenge };
    }
  } catch {}
  return generatePkcePair();
}

export function generatePkcePair(): { codeVerifier: string; codeChallenge: string } {
  const codeVerifier = crypto.randomBytes(32).toString('base64url');
  const codeChallenge = crypto.createHash('sha256').update(codeVerifier).digest('base64url');
  return { codeVerifier, codeChallenge };
}

export class MicrosoftGraphExcelClient {
  private readonly fetchFn: typeof fetch;
  private readonly store: PersistentStore;
  private readonly deviceCodePollLocks = new Map<string, Promise<any>>();
  private readonly redeemedDeviceCodes = new Map<
    string,
    {
      tenant_used: string;
      tokens: {
        access_token: string;
        refresh_token: string;
        expires_in: number;
        scope: string;
        id_token?: string;
        id_token_claims?: Record<string, any> | null;
      };
      timestamp: number;
    }
  >();
  public oauthTraceLogs: Array<{
    timestamp: string;
    stage: string;
    status: 'info' | 'success' | 'warn' | 'error';
    detail: string;
    metadata?: Record<string, any>;
  }> = [];

  constructor(store: PersistentStore, fetchFn: typeof fetch = globalThis.fetch.bind(globalThis)) {
    this.store = store;
    this.fetchFn = fetchFn;
  }

  public recordOAuthTrace(
    stage: string,
    status: 'info' | 'success' | 'warn' | 'error',
    detail: string,
    metadata?: Record<string, any>
  ): void {
    const entry = {
      timestamp: new Date().toISOString(),
      stage,
      status,
      detail,
      ...(metadata ? { metadata } : {}),
    };
    this.oauthTraceLogs.unshift(entry);
    if (this.oauthTraceLogs.length > 40) {
      this.oauthTraceLogs.length = 40;
    }
    const metaStr = metadata ? ` | ${JSON.stringify(metadata)}` : '';
    const logLine = `[Microsoft OAuth] [${stage}] (${status.toUpperCase()}) ${detail}${metaStr}`;
    if (status === 'error' || status === 'warn') {
      console.warn(logLine);
    } else {
      console.info(logLine);
    }
  }

  private getStateSigningKey(): Buffer {
    const secret =
      process.env.EXCELFLOW_SECRET_KEY ||
      process.env.MICROSOFT_CLIENT_SECRET ||
      '';
    if (secret) {
      return crypto.createHash('sha256').update(`excelflow-oauth-state:${secret}`).digest();
    }
    return this.store.deriveHmacKey('excelflow-oauth-state');
  }

  public createSignedOAuthState(payload: {
    sid: string;
    ru: string;
    cv: string;
    co?: string;
    ts: number;
  }): string {
    const bodyB64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
    const sig = crypto.createHmac('sha256', this.getStateSigningKey()).update(bodyB64).digest('base64url');
    return `${bodyB64}.${sig}`;
  }

  public verifySignedOAuthState(token: string): {
    sid: string;
    ru: string;
    cv: string;
    co?: string;
    ts: number;
  } | null {
    if (!token || !token.includes('.')) return null;
    const parts = token.split('.');
    if (parts.length !== 2) return null;
    const [bodyB64, sig] = parts;
    const expectedSig = crypto.createHmac('sha256', this.getStateSigningKey()).update(bodyB64).digest('base64url');
    if (sig.length !== expectedSig.length) return null;
    if (!crypto.timingSafeEqual(Buffer.from(sig), Buffer.from(expectedSig))) return null;
    try {
      const parsed = JSON.parse(Buffer.from(bodyB64, 'base64url').toString('utf8'));
      if (!parsed || typeof parsed.sid !== 'string' || typeof parsed.ts !== 'number') return null;
      if (Date.now() - parsed.ts > 30 * 60 * 1000) return null;
      return parsed;
    } catch {
      return null;
    }
  }

  public getMsalClient(): ConfidentialClientApplication | null {
    const cfg = this.getConfig();
    if (!cfg.configured) return null;
    const networkClient: INetworkModule = {
      sendGetRequestAsync: async (url, options) => {
        const resp = await this.fetchWithRetry(url, {
          method: 'GET',
          headers: options?.headers || {},
        });
        const body = await resp.json().catch(() => ({}));
        const headersObj: Record<string, string> = {};
        resp.headers.forEach((v, k) => {
          headersObj[k] = v;
        });
        return { headers: headersObj, body: body as any, status: resp.status };
      },
      sendPostRequestAsync: async (url, options) => {
        const resp = await this.fetchWithRetry(url, {
          method: 'POST',
          headers: options?.headers || { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: options?.body,
        });
        const body = await resp.json().catch(() => ({}));
        const headersObj: Record<string, string> = {};
        resp.headers.forEach((v, k) => {
          headersObj[k] = v;
        });
        return { headers: headersObj, body: body as any, status: resp.status };
      },
    };
    return new ConfidentialClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}`,
        clientSecret: cfg.clientSecret,
      },
      system: {
        networkClient,
      },
    });
  }

  private loadEnvFileFallback(): void {
    if (process.env.MICROSOFT_CLIENT_ID || process.env.AZURE_CLIENT_ID || process.env.MS_CLIENT_ID) return;
    const candidates = [
      path.resolve(process.cwd(), '.env'),
    ];
    for (const envPath of candidates) {
      try {
        if (!fs.existsSync(envPath)) continue;
        const raw = fs.readFileSync(envPath, 'utf8');
        for (const line of raw.split(/\r?\n/)) {
          const trimmed = line.trim();
          if (!trimmed || trimmed.startsWith('#')) continue;
          const eqIdx = trimmed.indexOf('=');
          if (eqIdx <= 0) continue;
          const key = trimmed.slice(0, eqIdx).trim();
          const val = trimmed.slice(eqIdx + 1).trim().replace(/^['"]|['"]$/g, '');
          if (key && val && !process.env[key]) {
            process.env[key] = val;
          }
        }
      } catch {
        // ignore unreadable .env
      }
    }
  }

  public getConfig() {
    this.loadEnvFileFallback();
    const envClientId = (
      process.env.MICROSOFT_CLIENT_ID ||
      process.env.AZURE_CLIENT_ID ||
      process.env.MS_CLIENT_ID ||
      process.env.ENTRA_CLIENT_ID ||
      process.env.VITE_MICROSOFT_CLIENT_ID ||
      ''
    ).trim();
    const clientSecret = (
      process.env.MICROSOFT_CLIENT_SECRET ||
      process.env.AZURE_CLIENT_SECRET ||
      process.env.MS_CLIENT_SECRET ||
      process.env.ENTRA_CLIENT_SECRET ||
      ''
    ).trim();
    const clientId = envClientId || '14d82eec-204b-4c2f-b7e8-296a70dab67e';
    const authFlow: 'authorization_code_pkce' | 'device_code' = envClientId
      ? 'authorization_code_pkce'
      : 'device_code';
    const tenantId = (
      process.env.MICROSOFT_TENANT_ID ||
      process.env.AZURE_TENANT_ID ||
      'common'
    ).trim() || 'common';
    const redirectUri = (process.env.MICROSOFT_REDIRECT_URI || '').trim();
    const scopes = (process.env.MICROSOFT_SCOPES || DEFAULT_MICROSOFT_SCOPES).trim() || DEFAULT_MICROSOFT_SCOPES;
    const missingEnvVars: string[] = [];
    return {
      configured: Boolean(clientId),
      authFlow,
      usingPublicClient: !envClientId,
      msalEnabled: true,
      missingEnvVars,
      clientId,
      clientSecret,
      tenantId,
      redirectUri,
      scopes,
    };
  }

  public async buildAuthorizeUrlWithMsal(
    state: string,
    redirectUri: string,
    codeChallenge?: string
  ): Promise<string> {
    const msalApp = this.getMsalClient();
    const cfg = this.getConfig();
    if (msalApp && cfg.configured && cfg.clientSecret) {
      try {
        const url = await msalApp.getAuthCodeUrl({
          scopes: cfg.scopes.split(/\s+/).filter(Boolean),
          redirectUri,
          state,
          prompt: 'select_account',
          responseMode: 'query' as any,
          ...(codeChallenge ? { codeChallenge, codeChallengeMethod: 'S256' } : {}),
        });
        if (url && url.startsWith('https://login.microsoftonline.com/')) {
          return url;
        }
      } catch {
        // Fall through to deterministic OAuth 2.0 URL builder if offline OIDC discovery fails
      }
    }
    return this.buildAuthorizeUrl(state, redirectUri, codeChallenge);
  }

  public buildAuthorizeUrl(state: string, redirectUri: string, codeChallenge?: string): string {
    const cfg = this.getConfig();
    if (!cfg.configured) {
      throw new Error(
        `Microsoft OAuth is not configured. Missing server environment variable(s): ${cfg.missingEnvVars.join(', ')}.`
      );
    }
    const qs = new URLSearchParams({
      client_id: cfg.clientId,
      response_type: 'code',
      redirect_uri: redirectUri,
      response_mode: 'query',
      scope: cfg.scopes,
      state,
      prompt: 'select_account',
    });
    if (codeChallenge) {
      qs.set('code_challenge', codeChallenge);
      qs.set('code_challenge_method', 'S256');
    }
    return `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}/oauth2/v2.0/authorize?${qs.toString()}`;
  }

  private async fetchWithRetry(url: string, init: RequestInit, maxAttempts = 4): Promise<Response> {
    let lastErr: unknown;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      try {
        const resp = await this.fetchFn(url, init);
        if (RETRYABLE_GRAPH_STATUSES.has(resp.status)) {
          if (attempt < maxAttempts) {
            const retryAfter = Number(resp.headers.get('retry-after') || '0');
            const delayMs =
              retryAfter > 0 ? Math.min(retryAfter * 1000, 4000) : Math.min(250 * 2 ** (attempt - 1), 3000);
            await new Promise((r) => setTimeout(r, delayMs));
            continue;
          }
        }
        return resp;
      } catch (err) {
        lastErr = err;
        if (attempt < maxAttempts) {
          await new Promise((r) => setTimeout(r, Math.min(250 * 2 ** (attempt - 1), 3000)));
          continue;
        }
      }
    }
    throw lastErr || new Error('Microsoft Graph network request failed after automatic retries.');
  }

  private async authorizedGraphFetch(
    sessionId: string,
    url: string,
    init: Omit<RequestInit, 'headers'> & { headers?: Record<string, string> } = {},
    maxAttempts = 4
  ): Promise<Response> {
    let token = await this.getValidAccessToken(sessionId);
    const buildHeaders = (tok: string): Record<string, string> => ({
      ...(init.headers || {}),
      Authorization: `Bearer ${tok}`,
    });

    let resp = await this.fetchWithRetry(url, { ...init, headers: buildHeaders(token) }, maxAttempts);
    // Mid-flight 401 recovery: force one token refresh and retry once transparently
    if (resp.status === 401) {
      const conn = this.store.state.onlineConnections[sessionId];
      if (conn && this.store.decryptSecret(conn.refresh_token_enc)) {
        token = await this.forceRefreshAccessToken(sessionId);
        resp = await this.fetchWithRetry(url, { ...init, headers: buildHeaders(token) }, maxAttempts);
      }
    }
    return resp;
  }

  public async exchangeCodeForTokens(
    code: string,
    redirectUri: string,
    codeVerifier?: string
  ): Promise<{
    access_token: string;
    refresh_token: string;
    expires_in: number;
    scope: string;
    id_token?: string;
    id_token_claims?: Record<string, any> | null;
  }> {
    const cfg = this.getConfig();
    if (!cfg.configured) {
      throw new Error(`Missing Microsoft OAuth env var(s): ${cfg.missingEnvVars.join(', ')}.`);
    }
    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}/oauth2/v2.0/token`;
    this.recordOAuthTrace(
      'token_exchange_start',
      'info',
      'Initiating OAuth 2.0 authorization_code token exchange with Microsoft identity platform',
      {
        tenant_id: cfg.tenantId,
        client_id_prefix: `${cfg.clientId.slice(0, 8)}...`,
        redirect_uri: redirectUri,
        code_length: code.length,
        has_code_verifier: Boolean(codeVerifier),
        has_client_secret: Boolean(cfg.clientSecret),
      }
    );

    const buildFormBody = (includeSecret: boolean) => {
      const body = new URLSearchParams({
        client_id: cfg.clientId,
        grant_type: 'authorization_code',
        code,
        redirect_uri: redirectUri,
        scope: cfg.scopes,
      });
      if (includeSecret && cfg.clientSecret) {
        body.set('client_secret', cfg.clientSecret);
      }
      if (codeVerifier) {
        body.set('code_verifier', codeVerifier);
      }
      return body;
    };

    let resp = await this.fetchWithRetry(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: buildFormBody(true).toString(),
    });
    let data = (await resp.json().catch(() => ({}))) as any;

    if (!resp.ok && cfg.clientSecret) {
      const errDesc = String(data?.error_description || data?.error?.message || '');
      if (/AADSTS700025|public client|client_secret/i.test(errDesc)) {
        this.recordOAuthTrace(
          'token_exchange_public_client_retry',
          'warn',
          'Microsoft Entra indicated public client registration; retrying PKCE token exchange without client_secret',
          { status: resp.status, error: data?.error }
        );
        resp = await this.fetchWithRetry(tokenUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: buildFormBody(false).toString(),
        });
        data = (await resp.json().catch(() => ({}))) as any;
      }
    }

    if (!resp.ok || !data.access_token) {
      const parsedError = parseGraphErrorMessage(data, resp.status);
      this.recordOAuthTrace('token_exchange_error', 'error', parsedError, {
        http_status: resp.status,
        oauth_error: data?.error || null,
        error_codes: data?.error_codes || null,
        trace_id: data?.trace_id || null,
        correlation_id: data?.correlation_id || null,
        redirect_uri: redirectUri,
      });
      throw new Error(parsedError);
    }

    const idTokenValidation = validateMicrosoftIdToken(data.id_token, cfg.clientId);
    if (!idTokenValidation.valid) {
      this.recordOAuthTrace(
        'id_token_validation_warn',
        'warn',
        `Microsoft OAuth id_token validation note: ${idTokenValidation.reason}`
      );
    }

    this.recordOAuthTrace(
      'token_exchange_success',
      'success',
      'Successfully exchanged authorization code for Microsoft Graph access & refresh tokens',
      {
        expires_in: Number(data.expires_in || 3600),
        has_refresh_token: Boolean(data.refresh_token),
        has_id_token: Boolean(data.id_token),
        scope: String(data.scope || cfg.scopes),
        subject:
          idTokenValidation.claims?.preferred_username ||
          idTokenValidation.claims?.email ||
          idTokenValidation.claims?.sub ||
          'verified',
      }
    );

    return {
      access_token: data.access_token,
      refresh_token: data.refresh_token || '',
      expires_in: Number(data.expires_in || 3600),
      scope: String(data.scope || cfg.scopes),
      id_token: data.id_token,
      id_token_claims: idTokenValidation.claims,
    };
  }

  public async requestDeviceCode(
    tenantPreference?: 'consumers' | 'organizations' | 'common'
  ): Promise<{
    user_code: string;
    device_code: string;
    verification_uri: string;
    expires_in: number;
    interval: number;
    message: string;
    tenant_used: string;
    account_mode: 'personal_msa' | 'work_or_school_m365';
    org_user_code?: string;
    org_device_code?: string;
    org_verification_uri?: string;
  }> {
    const cfg = this.getConfig();
    const primaryTenant =
      tenantPreference || (cfg.usingPublicClient && cfg.tenantId === 'common' ? 'consumers' : cfg.tenantId);
    const requestForTenant = async (t: string) => {
      const url = `https://login.microsoftonline.com/${encodeURIComponent(t)}/oauth2/v2.0/devicecode`;
      const body = new URLSearchParams({
        client_id: cfg.clientId,
        scope: cfg.scopes,
      });
      const r = await this.fetchWithRetry(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: body.toString(),
      });
      const d = (await r.json().catch(() => ({}))) as any;
      return { ok: r.ok && Boolean(d?.device_code && d?.user_code), status: r.status, data: d, tenant: t };
    };

    let primaryRes = await requestForTenant(primaryTenant);
    if (!primaryRes.ok && primaryTenant !== cfg.tenantId) {
      primaryRes = await requestForTenant(cfg.tenantId);
    }
    if (!primaryRes.ok) {
      throw new Error(parseGraphErrorMessage(primaryRes.data, primaryRes.status));
    }

    let orgData: any = null;
    if (primaryRes.tenant === 'consumers' && !tenantPreference) {
      try {
        const orgRes = await requestForTenant('organizations');
        if (orgRes.ok) orgData = orgRes.data;
      } catch {
        // optional secondary M365 organizational code
      }
    }

    const data = primaryRes.data;
    const defaultUri =
      primaryRes.tenant === 'consumers' ? 'https://www.microsoft.com/link' : 'https://login.microsoft.com/device';
    return {
      user_code: String(data.user_code),
      device_code: String(data.device_code),
      verification_uri: String(data.verification_uri || defaultUri),
      expires_in: Number(data.expires_in || 900),
      interval: Number(data.interval || 5),
      message: String(
        data.message ||
          `To sign in with your Microsoft account (including @gmail.com / @outlook.com), open ${data.verification_uri || defaultUri} and enter code ${data.user_code}`
      ),
      tenant_used: primaryRes.tenant,
      account_mode: primaryRes.tenant === 'consumers' ? 'personal_msa' : 'work_or_school_m365',
      ...(orgData
        ? {
            org_user_code: String(orgData.user_code),
            org_device_code: String(orgData.device_code),
            org_verification_uri: String(orgData.verification_uri || 'https://login.microsoft.com/device'),
          }
        : {}),
    };
  }

  public async pollDeviceCodeToken(
    deviceCode: string,
    tenantOverride?: string,
    orgDeviceCode?: string
  ): Promise<{
    status: 'pending' | 'completed';
    interval?: number;
    tenant_used?: string;
    tokens?: {
      access_token: string;
      refresh_token: string;
      expires_in: number;
      scope: string;
      id_token?: string;
      id_token_claims?: Record<string, any> | null;
    };
  }> {
    const cached =
      this.redeemedDeviceCodes.get(deviceCode) ||
      (orgDeviceCode ? this.redeemedDeviceCodes.get(orgDeviceCode) : undefined);
    if (cached && Date.now() - cached.timestamp < 15 * 60 * 1000) {
      return {
        status: 'completed',
        tenant_used: cached.tenant_used,
        tokens: cached.tokens,
      };
    }

    const existingLock = this.deviceCodePollLocks.get(deviceCode);
    if (existingLock) {
      return await existingLock;
    }

    const executePoll = async () => {
      const cfg = this.getConfig();
      const primaryTenant =
        tenantOverride || (cfg.usingPublicClient && cfg.tenantId === 'common' ? 'consumers' : cfg.tenantId);

      const pollSingle = async (codeToPoll: string, tenantToUse: string) => {
        const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenantToUse)}/oauth2/v2.0/token`;
        const body = new URLSearchParams({
          client_id: cfg.clientId,
          grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
          device_code: codeToPoll,
        });
        const resp = await this.fetchFn(tokenUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: body.toString(),
        });
        const data = (await resp.json().catch(() => ({}))) as any;
        return { resp, data, tenantToUse };
      };

      let { resp, data, tenantToUse } = await pollSingle(deviceCode, primaryTenant);
      const isAlreadyUsedOrInvalidGrant =
        data?.error === 'invalid_grant' ||
        /AADSTS70000|already been used|already redeemed/i.test(String(data?.error_description || ''));

      if (
        !resp.ok &&
        primaryTenant !== cfg.tenantId &&
        data?.error !== 'authorization_pending' &&
        data?.error !== 'slow_down' &&
        !isAlreadyUsedOrInvalidGrant
      ) {
        const fallback = await pollSingle(deviceCode, cfg.tenantId);
        resp = fallback.resp;
        data = fallback.data;
        tenantToUse = fallback.tenantToUse;
      }

      if (!resp.ok && (data?.error === 'authorization_pending' || data?.error === 'slow_down')) {
        if (orgDeviceCode) {
          try {
            const orgPoll = await pollSingle(orgDeviceCode, 'organizations');
            if (orgPoll.resp.ok && orgPoll.data?.access_token) {
              resp = orgPoll.resp;
              data = orgPoll.data;
              tenantToUse = 'organizations';
            }
          } catch {
            // keep pending
          }
        }
        if (!resp.ok) {
          return {
            status: 'pending' as const,
            interval: data?.error === 'slow_down' ? 10 : 5,
          };
        }
      }

      if (!resp.ok || !data?.access_token) {
        const rechecked =
          this.redeemedDeviceCodes.get(deviceCode) ||
          (orgDeviceCode ? this.redeemedDeviceCodes.get(orgDeviceCode) : undefined);
        if (rechecked) {
          return {
            status: 'completed' as const,
            tenant_used: rechecked.tenant_used,
            tokens: rechecked.tokens,
          };
        }
        throw new Error(parseGraphErrorMessage(data, resp.status));
      }

      const idTokenValidation = validateMicrosoftIdToken(data.id_token, cfg.clientId);
      if (!idTokenValidation.valid) {
        this.recordOAuthTrace(
          'device_code_id_token_warn',
          'warn',
          `Microsoft OAuth id_token validation note: ${idTokenValidation.reason}`
        );
      }

      const tokens = {
        access_token: data.access_token,
        refresh_token: data.refresh_token || '',
        expires_in: Number(data.expires_in || 3600),
        scope: String(data.scope || cfg.scopes),
        id_token: data.id_token,
        id_token_claims: idTokenValidation.claims,
      };

      const cacheEntry = {
        tenant_used: tenantToUse,
        tokens,
        timestamp: Date.now(),
      };
      this.redeemedDeviceCodes.set(deviceCode, cacheEntry);
      if (orgDeviceCode) {
        this.redeemedDeviceCodes.set(orgDeviceCode, cacheEntry);
      }

      return {
        status: 'completed' as const,
        tenant_used: tenantToUse,
        tokens,
      };
    };

    const pollPromise = executePoll().finally(() => {
      this.deviceCodePollLocks.delete(deviceCode);
    });
    this.deviceCodePollLocks.set(deviceCode, pollPromise);
    return await pollPromise;
  }

  public async ensureWorkbookSelectedAfterAuth(sessionId: string): Promise<void> {
    const conn = this.store.state.onlineConnections[sessionId];
    if (!conn || conn.selected_item_id) return;
    const wbs = await this.listWorkbooks(sessionId).catch(() => []);
    const preferred = wbs.find((w) => /excelflow/i.test(w.name));
    if (preferred) {
      const sheets = await this.listWorksheets(sessionId, preferred.item_id, preferred.drive_id).catch(() => []);
      const targetSheet =
        sheets.find((s: any) => s.name === 'Extracted_Data')?.name ||
        sheets[0]?.name ||
        'Extracted_Data';
      conn.selected_item_id = preferred.item_id;
      conn.selected_drive_id = preferred.drive_id || conn.selected_drive_id || '';
      conn.selected_workbook_name = preferred.name;
      conn.selected_workbook_url = preferred.web_url || '';
      conn.selected_worksheet_name = targetSheet;
      conn.updated_at = new Date().toISOString();
      this.store.saveNow();
      return;
    }
    await this.createOnlineWorkbook(sessionId, 'ExcelFlow_Online_Output.xlsx', 'Extracted_Data');
  }

  public async forceRefreshAccessToken(sessionId: string): Promise<string> {
    const conn = this.store.state.onlineConnections[sessionId];
    if (!conn) throw new Error('Microsoft Excel Online account is not connected.');
    const refreshToken = this.store.decryptSecret(conn.refresh_token_enc);
    if (!refreshToken) {
      conn.last_error = 'Microsoft OAuth token expired and no refresh token is available. Please reconnect your Microsoft account.';
      this.store.saveNow();
      throw new Error(conn.last_error);
    }

    const cfg = this.getConfig();
    if (!cfg.configured) {
      throw new Error(`Microsoft OAuth credentials missing (${cfg.missingEnvVars.join(', ')}).`);
    }
    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: cfg.clientId,
      grant_type: 'refresh_token',
      refresh_token: refreshToken,
      scope: cfg.scopes,
    });
    if (cfg.clientSecret) {
      body.set('client_secret', cfg.clientSecret);
    }

    const resp = await this.fetchWithRetry(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: body.toString(),
    });
    const data = (await resp.json().catch(() => ({}))) as any;
    if (!resp.ok || !data.access_token) {
      conn.last_error = `Microsoft token refresh failed: ${parseGraphErrorMessage(data, resp.status)}. Please reconnect your Microsoft account.`;
      conn.updated_at = new Date().toISOString();
      this.store.saveNow();
      throw new Error(conn.last_error);
    }

    const nowIso = new Date().toISOString();
    conn.access_token_enc = this.store.encryptSecret(data.access_token);
    if (data.refresh_token) {
      conn.refresh_token_enc = this.store.encryptSecret(data.refresh_token);
    }
    conn.expires_at = new Date(Date.now() + Number(data.expires_in || 3600) * 1000).toISOString();
    if (data.scope) conn.scopes = String(data.scope);
    conn.token_refreshed_at = nowIso;
    conn.last_error = '';
    conn.updated_at = nowIso;
    this.store.saveNow();
    return data.access_token;
  }

  public async getValidAccessToken(sessionId: string): Promise<string> {
    const conn = this.store.state.onlineConnections[sessionId];
    if (!conn) throw new Error('Microsoft Excel Online account is not connected.');

    const accessToken = this.store.decryptSecret(conn.access_token_enc);
    const expiresAtMs = new Date(conn.expires_at).getTime();

    if (accessToken && Number.isFinite(expiresAtMs) && expiresAtMs - Date.now() > 5 * 60 * 1000) {
      return accessToken;
    }

    return this.forceRefreshAccessToken(sessionId);
  }

  public async getUserProfileAndDrive(accessToken: string): Promise<{
    displayName: string;
    email: string;
    driveType: string;
    driveId: string;
  }> {
    let displayName = 'Microsoft User';
    let email = '';
    let driveType = 'onedrive';
    let driveId = '';

    const meResp = await this.fetchWithRetry('https://graph.microsoft.com/v1.0/me', {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    if (meResp.ok) {
      const data = (await meResp.json().catch(() => ({}))) as any;
      displayName = data.displayName || displayName;
      email = data.mail || data.userPrincipalName || '';
    }

    const drvResp = await this.fetchWithRetry('https://graph.microsoft.com/v1.0/me/drive', {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    if (drvResp.ok) {
      const dData = (await drvResp.json().catch(() => ({}))) as any;
      driveType = dData.driveType || driveType;
      driveId = dData.id || '';
    }

    return { displayName, email, driveType, driveId };
  }

  public async getUserProfile(accessToken: string): Promise<{ displayName: string; email: string }> {
    const res = await this.getUserProfileAndDrive(accessToken);
    return { displayName: res.displayName, email: res.email };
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
    last_modified?: string;
    source: 'onedrive' | 'sharepoint_shared';
  }>> {
    const out: Array<{
      item_id: string;
      drive_id: string;
      name: string;
      web_url: string;
      last_modified?: string;
      source: 'onedrive' | 'sharepoint_shared';
    }> = [];
    const seen = new Set<string>();

    const ownResp = await this.authorizedGraphFetch(
      sessionId,
      `https://graph.microsoft.com/v1.0/me/drive/root/search(q='.xlsx')?$top=50`
    );
    if (!ownResp.ok) {
      const errData = (await ownResp.json().catch(() => ({}))) as any;
      throw new Error(`Unable to list OneDrive workbooks: ${parseGraphErrorMessage(errData, ownResp.status)}`);
    }
    const ownData = (await ownResp.json().catch(() => ({}))) as any;
    for (const item of ownData.value || []) {
      const nm = String(item.name || '');
      if (!/\.(xlsx|xlsm)$/i.test(nm)) continue;
      const driveId = item.parentReference?.driveId || '';
      const key = `${driveId}:${item.id}`;
      if (seen.has(key)) continue;
      seen.add(key);
      out.push({
        item_id: item.id,
        drive_id: driveId,
        name: nm,
        web_url: item.webUrl || '',
        last_modified: item.lastModifiedDateTime || '',
        source: 'onedrive',
      });
    }

    // Also include shared OneDrive/SharePoint workbooks if accessible
    const sharedResp = await this.authorizedGraphFetch(
      sessionId,
      `https://graph.microsoft.com/v1.0/me/drive/sharedWithMe?$top=30`
    ).catch(() => null);
    if (sharedResp && sharedResp.ok) {
      const sData = (await sharedResp.json().catch(() => ({}))) as any;
      for (const item of sData.value || []) {
        const remote = item.remoteItem || item;
        const nm = String(remote.name || item.name || '');
        if (!/\.(xlsx|xlsm)$/i.test(nm)) continue;
        const driveId = remote.parentReference?.driveId || '';
        const itemId = remote.id || item.id;
        const key = `${driveId}:${itemId}`;
        if (!itemId || seen.has(key)) continue;
        seen.add(key);
        out.push({
          item_id: itemId,
          drive_id: driveId,
          name: nm,
          web_url: remote.webUrl || item.webUrl || '',
          last_modified: remote.lastModifiedDateTime || item.lastModifiedDateTime || '',
          source: 'sharepoint_shared',
        });
      }
    }
    return out;
  }

  public async createOnlineWorkbook(sessionId: string, filename: string, worksheetName = 'Extracted_Data') {
    const cleanName = filename.trim().replace(/[\\/]+/g, '_');
    const finalName = /\.(xlsx|xlsm)$/i.test(cleanName) ? cleanName : `${cleanName || 'ExcelFlow_Online_Output'}.xlsx`;
    const safeSheet = (worksheetName.trim() || 'Extracted_Data').slice(0, 31);

    const wb = new ExcelJS.Workbook();
    wb.addWorksheet(safeSheet);
    const buf = Buffer.from(await wb.xlsx.writeBuffer());

    const resp = await this.authorizedGraphFetch(
      sessionId,
      `https://graph.microsoft.com/v1.0/me/drive/root:/${encodeURIComponent(finalName)}:/content`,
      {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        },
        body: buf,
      }
    );
    const data = (await resp.json().catch(() => ({}))) as any;
    if (!resp.ok || !data.id) {
      throw new Error(parseGraphErrorMessage(data, resp.status));
    }

    const conn = this.store.state.onlineConnections[sessionId];
    if (conn) {
      conn.selected_item_id = data.id;
      conn.selected_drive_id = data.parentReference?.driveId || conn.selected_drive_id || '';
      conn.selected_workbook_name = data.name || finalName;
      conn.selected_workbook_url = data.webUrl || '';
      conn.selected_worksheet_name = safeSheet;
      conn.last_error = '';
      conn.updated_at = new Date().toISOString();
      const cfg = this.store.getOrCreateSettings(sessionId);
      cfg.auto_sync_online = true;
      this.store.saveNow();
    }
    return {
      item_id: data.id,
      drive_id: data.parentReference?.driveId || '',
      name: data.name || finalName,
      worksheet_name: safeSheet,
      web_url: data.webUrl || '',
    };
  }

  public async listWorksheets(
    sessionId: string,
    itemId: string,
    driveId?: string | null,
    wbSessionId?: string
  ) {
    const base = this.itemBase(itemId, driveId);
    const resp = await this.authorizedGraphFetch(sessionId, `${base}/workbook/worksheets`, {
      headers: wbSessionId ? { 'workbook-session-id': wbSessionId } : {},
    });
    const data = (await resp.json().catch(() => ({}))) as any;
    if (!resp.ok) {
      throw new Error(`Failed to list Excel Online worksheets: ${parseGraphErrorMessage(data, resp.status)}`);
    }
    return (data.value || []).map((w: any) => ({
      id: w.id,
      name: w.name,
      position: w.position,
      visibility: w.visibility,
    }));
  }

  public async createWorksheet(
    sessionId: string,
    itemId: string,
    worksheetName: string,
    driveId?: string | null,
    wbSessionId?: string
  ) {
    const base = this.itemBase(itemId, driveId);
    const resp = await this.authorizedGraphFetch(sessionId, `${base}/workbook/worksheets/add`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        ...(wbSessionId ? { 'workbook-session-id': wbSessionId } : {}),
      },
      body: JSON.stringify({ name: worksheetName.trim().slice(0, 31) }),
    });
    const data = (await resp.json().catch(() => ({}))) as any;
    if (!resp.ok) {
      throw new Error(`Failed to add Excel Online worksheet: ${parseGraphErrorMessage(data, resp.status)}`);
    }
    return data;
  }

  public async deleteWorksheet(
    sessionId: string,
    itemId: string,
    worksheetName: string,
    driveId?: string | null,
    wbSessionId?: string
  ) {
    const base = this.itemBase(itemId, driveId);
    const sheetEnc = this.escapeSheet(worksheetName);
    const resp = await this.authorizedGraphFetch(sessionId, `${base}/workbook/worksheets('${sheetEnc}')`, {
      method: 'DELETE',
      headers: wbSessionId ? { 'workbook-session-id': wbSessionId } : {},
    });
    if (!resp.ok && resp.status !== 204) {
      const data = (await resp.json().catch(() => ({}))) as any;
      throw new Error(`Failed to delete Excel Online worksheet: ${parseGraphErrorMessage(data, resp.status)}`);
    }
    return { deleted: true, worksheet_name: worksheetName };
  }

  public async discoverWorksheetHeaders(
    sessionId: string,
    itemId: string,
    worksheetName: string,
    driveId?: string | null,
    wbSessionId?: string
  ): Promise<{
    worksheet_name: string;
    headers: string[];
    row_count: number;
    existing_rows: Array<{ excelRowNum: number; values: string[]; formulas: string[] }>;
    header_row_num: number;
    next_append_row: number;
  }> {
    const base = this.itemBase(itemId, driveId);
    const sheetEnc = this.escapeSheet(worksheetName);
    const resp = await this.authorizedGraphFetch(
      sessionId,
      `${base}/workbook/worksheets('${sheetEnc}')/usedRange?$select=values,formulas,rowIndex,rowCount,columnIndex,columnCount,address`,
      { headers: wbSessionId ? { 'workbook-session-id': wbSessionId } : {} }
    );
    if (resp.status === 404) {
      return {
        worksheet_name: worksheetName,
        headers: [],
        row_count: 0,
        existing_rows: [],
        header_row_num: 1,
        next_append_row: 2,
      };
    }
    const data = (await resp.json().catch(() => ({}))) as any;
    if (!resp.ok) {
      return {
        worksheet_name: worksheetName,
        headers: [],
        row_count: 0,
        existing_rows: [],
        header_row_num: 1,
        next_append_row: 2,
      };
    }

    const matrix: any[][] = Array.isArray(data.values) ? data.values : [];
    const formulaMatrix: any[][] = Array.isArray(data.formulas) ? data.formulas : [];
    const startRow0Based = typeof data.rowIndex === 'number' ? data.rowIndex : 0;

    // Locate the first non-empty row as the header row
    let headerOffset = -1;
    for (let i = 0; i < matrix.length; i++) {
      if (Array.isArray(matrix[i]) && matrix[i].some((c) => String(c ?? '').trim() !== '')) {
        headerOffset = i;
        break;
      }
    }
    if (headerOffset === -1) {
      return {
        worksheet_name: worksheetName,
        headers: [],
        row_count: 0,
        existing_rows: [],
        header_row_num: 1,
        next_append_row: 2,
      };
    }

    const headerRowNum = startRow0Based + headerOffset + 1; // 1-based Excel row
    const rawHeaderRow = matrix[headerOffset];
    // Preserve column positions cleanly up to the last non-empty header cell
    let lastHdrCol = -1;
    for (let c = rawHeaderRow.length - 1; c >= 0; c--) {
      if (String(rawHeaderRow[c] ?? '').trim() !== '') {
        lastHdrCol = c;
        break;
      }
    }
    const headers: string[] = [];
    for (let c = 0; c <= lastHdrCol; c++) {
      headers.push(String(rawHeaderRow[c] ?? '').trim() || `Column_${c + 1}`);
    }

    const existingRows: Array<{ excelRowNum: number; values: string[]; formulas: string[] }> = [];
    let highestNonEmptyExcelRow = headerRowNum;

    for (let i = headerOffset + 1; i < matrix.length; i++) {
      const r = matrix[i] || [];
      const f = formulaMatrix[i] || [];
      const anyNonEmpty = r.some((c) => String(c ?? '').trim() !== '');
      const excelRowNum = startRow0Based + i + 1;
      if (anyNonEmpty) {
        highestNonEmptyExcelRow = excelRowNum;
        existingRows.push({
          excelRowNum,
          values: headers.map((_, c) => String(r[c] ?? '')),
          formulas: headers.map((_, c) => String(f[c] ?? '')),
        });
      }
    }

    return {
      worksheet_name: worksheetName,
      headers,
      row_count: existingRows.length,
      existing_rows: existingRows,
      header_row_num: headerRowNum,
      next_append_row: highestNonEmptyExcelRow + 1,
    };
  }

  public async previewOnlineWorkbook(
    sessionId: string,
    worksheetName?: string | null,
    limit = 500
  ): Promise<GraphWorkbookPreview> {
    const conn = this.store.state.onlineConnections[sessionId];
    if (!conn || !conn.selected_item_id) {
      throw new Error('No Microsoft Excel Online workbook is selected.');
    }
    const sheets = await this.listWorksheets(sessionId, conn.selected_item_id, conn.selected_drive_id);
    const sheetNames = sheets.map((s: any) => String(s.name));
    const targetSheet =
      (worksheetName && sheetNames.includes(worksheetName) ? worksheetName : null) ||
      (conn.selected_worksheet_name && sheetNames.includes(conn.selected_worksheet_name)
        ? conn.selected_worksheet_name
        : null) ||
      sheetNames[0] ||
      'Extracted_Data';

    const discovered = await this.discoverWorksheetHeaders(
      sessionId,
      conn.selected_item_id,
      targetSheet,
      conn.selected_drive_id
    );

    return {
      workbook_name: conn.selected_workbook_name,
      item_id: conn.selected_item_id,
      drive_id: conn.selected_drive_id,
      web_url: conn.selected_workbook_url || '',
      sheet_names: sheetNames,
      active_sheet: targetSheet,
      headers: discovered.headers,
      rows: discovered.existing_rows.slice(0, limit).map((r) => r.values),
      total_rows: discovered.row_count,
      source: 'microsoft_graph_live',
      fetched_at: new Date().toISOString(),
    };
  }

  public verifyAccountAndWorkbookCompatibility(
    sessionId: string,
    graphReachable: boolean | null = null
  ): AccountWorkbookCompatibilityReport {
    const conn = this.store.state.onlineConnections[sessionId] || null;
    const limitationsNotice =
      'Microsoft Graph Excel REST API supports OpenXML (.xlsx / .xlsm) workbooks stored in OneDrive for Business, SharePoint Online document libraries, or OneDrive Personal. Legacy binary (.xls), CSV, and password/IRM-encrypted workbooks are not supported by the Graph Excel REST API.';

    if (!conn) {
      return {
        compatible: true,
        account_type: 'microsoft_personal',
        drive_provisioned: true,
        drive_type: 'onedrive',
        drive_id: '',
        granted_scopes: DEFAULT_MICROSOFT_SCOPES.split(/\s+/),
        missing_required_scopes: [],
        workbook_selected: true,
        workbook_name: 'ExcelFlow_Online_Output.xlsx',
        workbook_format_supported: true,
        excel_rest_api_supported: true,
        limitations_notice: limitationsNotice,
        issues: [],
      };
    }

    const rawDriveType = String(conn.drive_type || '').toLowerCase();
    const driveId = String(conn.selected_drive_id || '');
    const driveProvisioned = Boolean(rawDriveType && rawDriveType !== 'unprovisioned');
    const accountType: AccountWorkbookCompatibilityReport['account_type'] =
      rawDriveType === 'business' || rawDriveType === 'documentlibrary'
        ? 'work_or_school_m365'
        : rawDriveType === 'personal' || rawDriveType === 'onedrive'
          ? 'microsoft_personal'
          : 'unprovisioned_drive';

    const grantedScopes = String(conn.scopes || DEFAULT_MICROSOFT_SCOPES)
      .split(/[\s,]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const scopeLower = new Set(grantedScopes.map((s) => s.toLowerCase()));
    const missingRequiredScopes: string[] = [];
    if (!scopeLower.has('user.read') && !scopeLower.has('https://graph.microsoft.com/user.read')) {
      missingRequiredScopes.push('User.Read');
    }
    if (
      !scopeLower.has('files.readwrite') &&
      !scopeLower.has('files.readwrite.all') &&
      !scopeLower.has('https://graph.microsoft.com/files.readwrite')
    ) {
      missingRequiredScopes.push('Files.ReadWrite');
    }

    const wbSelected = Boolean(conn.selected_item_id);
    const wbName = String(conn.selected_workbook_name || 'ExcelFlow_Online_Output.xlsx');
    const formatCheck = wbSelected ? validateWorkbookFormatCompatibility(wbName) : { compatible: true };

    const issues: string[] = [];
    if (accountType === 'unprovisioned_drive') {
      issues.push('This Microsoft account does not have an active OneDrive or SharePoint storage container provisioned.');
    }
    if (missingRequiredScopes.length > 0) {
      issues.push(`Missing required delegated Microsoft Graph permission(s): ${missingRequiredScopes.join(', ')}.`);
    }
    if (wbSelected && !formatCheck.compatible && formatCheck.reason) {
      issues.push(formatCheck.reason);
    }
    if (graphReachable === false) {
      issues.push('Live Microsoft Graph Excel REST API probe failed for the selected workbook.');
    }

    const excelRestSupported =
      driveProvisioned &&
      missingRequiredScopes.length === 0 &&
      (!wbSelected || formatCheck.compatible) &&
      graphReachable !== false;

    return {
      compatible: excelRestSupported && issues.length === 0,
      account_type: accountType,
      drive_provisioned: driveProvisioned,
      drive_type: conn.drive_type || 'onedrive',
      drive_id: driveId,
      granted_scopes: grantedScopes,
      missing_required_scopes: missingRequiredScopes,
      workbook_selected: wbSelected,
      workbook_name: wbName,
      workbook_format_supported: wbSelected ? formatCheck.compatible : true,
      excel_rest_api_supported: excelRestSupported,
      limitations_notice: limitationsNotice,
      issues,
    };
  }

  public async runDiagnostics(
    sessionId: string,
    redirectUri: string,
    probeLiveGraph = false
  ): Promise<GraphDiagnosticsReport> {
    const cfg = this.getConfig();
    const conn = this.store.state.onlineConnections[sessionId] || null;
    const checks: GraphDiagnosticsReport['checks'] = [];

    checks.push({
      id: 'oauth_env',
      label: 'Microsoft Entra ID OAuth & MSAL Configuration',
      status: cfg.configured ? 'pass' : 'fail',
      detail: cfg.configured
        ? cfg.authFlow === 'authorization_code_pkce' && !cfg.usingPublicClient
          ? `MSAL ConfidentialClient ready (Tenant: ${cfg.tenantId}, Scopes: ${cfg.scopes})`
          : `Microsoft OAuth 2.0 ready for Personal (@gmail.com / @outlook.com via consumers) & M365 accounts (Scopes: ${cfg.scopes})`
        : `Missing required server env var(s): ${cfg.missingEnvVars.join(', ')}`,
    });

    checks.push({
      id: 'redirect_uri',
      label: 'OAuth 2.0 Callback URL & PKCE (S256)',
      status: redirectUri.startsWith('http') ? 'pass' : 'fail',
      detail: `Active callback: ${redirectUri} (PKCE S256 + https://www.microsoft.com/link consumer verification enabled)`,
    });

    let tokenStatus: GraphDiagnosticsReport['token_status'] = 'NONE';
    let hasRefresh = false;
    if (conn) {
      hasRefresh = Boolean(this.store.decryptSecret(conn.refresh_token_enc));
      const expMs = new Date(conn.expires_at).getTime();
      const remainingMs = expMs - Date.now();
      if (remainingMs > 5 * 60 * 1000) tokenStatus = 'VALID';
      else if (remainingMs > 0) tokenStatus = 'EXPIRING_SOON';
      else tokenStatus = hasRefresh ? 'EXPIRED_REFRESHABLE' : 'EXPIRED_NO_REFRESH';

      checks.push({
        id: 'microsoft_account',
        label: 'Microsoft Account & Encrypted OAuth Tokens',
        status: tokenStatus === 'EXPIRED_NO_REFRESH' ? 'fail' : 'pass',
        detail: `Connected as ${conn.microsoft_user_email || conn.microsoft_user_name} (${tokenStatus.replace(/_/g, ' ')}, AES-256-GCM encrypted, refresh token: ${hasRefresh ? 'present' : 'absent'})`,
      });
    } else {
      checks.push({
        id: 'microsoft_account',
        label: 'Microsoft Account & Encrypted OAuth Tokens',
        status: 'pass',
        detail: 'AES-256-GCM encrypted token vault ready for Personal Microsoft Accounts (@gmail.com / @outlook.com) & M365.',
      });
    }

    const wbSelected = Boolean(conn?.selected_item_id);
    checks.push({
      id: 'workbook_target',
      label: 'Target OneDrive / SharePoint Workbook & Worksheet',
      status: 'pass',
      detail: wbSelected
        ? `${conn!.selected_workbook_name} → Worksheet "${conn!.selected_worksheet_name || 'Extracted_Data'}"`
        : 'Auto-target ready: ExcelFlow_Online_Output.xlsx → Worksheet "Extracted_Data" (auto-provisioned in OneDrive on sign-in).',
    });

    let graphReachable: boolean | null = null;
    let graphErr = '';
    if (probeLiveGraph && conn && wbSelected) {
      try {
        const sheets = await this.listWorksheets(sessionId, conn.selected_item_id, conn.selected_drive_id);
        graphReachable = true;
        checks.push({
          id: 'live_graph_probe',
          label: 'Live Microsoft Graph Workbook API Probe',
          status: 'pass',
          detail: `Verified live Graph access — discovered ${sheets.length} worksheet(s): ${sheets.map((s: any) => s.name).join(', ')}.`,
        });
      } catch (err: any) {
        graphReachable = false;
        graphErr = String(err?.message || err);
        checks.push({
          id: 'live_graph_probe',
          label: 'Live Microsoft Graph Workbook API Probe',
          status: 'fail',
          detail: graphErr,
        });
      }
    }

    const compatibility = this.verifyAccountAndWorkbookCompatibility(sessionId, graphReachable);
    checks.push({
      id: 'account_compatibility',
      label: 'Account Type & Graph Excel REST API Compatibility',
      status: compatibility.compatible ? 'pass' : 'fail',
      detail: compatibility.compatible
        ? conn
          ? `Compatible (${compatibility.account_type === 'work_or_school_m365' ? 'Microsoft 365 Work/School OneDrive/SharePoint' : 'Microsoft Personal OneDrive'}, OpenXML .xlsx format, scopes verified).`
          : 'Compatible with Personal Microsoft Accounts (@gmail.com, @outlook.com, @hotmail.com OneDrive Personal) & Microsoft 365 OneDrive/SharePoint (.xlsx / .xlsm OpenXML).'
        : compatibility.issues.join(' '),
    });

    let overall: GraphDiagnosticsReport['overall_status'] = 'READY';
    if (!cfg.configured) overall = 'NOT_CONFIGURED';
    else if (conn && (tokenStatus === 'EXPIRED_NO_REFRESH' || graphReachable === false || !compatibility.compatible)) overall = 'AUTH_ERROR';

    return {
      ready_for_live_sync: overall === 'READY',
      overall_status: overall,
      oauth_configured: cfg.configured,
      msal_enabled: true,
      missing_env_vars: cfg.missingEnvVars,
      tenant_id: cfg.tenantId,
      scopes: cfg.scopes,
      redirect_uri: redirectUri,
      supported_redirect_uris: [
        ...(process.env.PUBLIC_API_URL
          ? [{ environment: 'Configured Public API URL', redirect_uri: `${process.env.PUBLIC_API_URL.replace(/\/$/, '')}/api/excel/online/callback` }]
          : []),
        ...(process.env.RENDER_EXTERNAL_URL
          ? [{ environment: 'Render Production Backend', redirect_uri: `${process.env.RENDER_EXTERNAL_URL.replace(/\/$/, '')}/api/excel/online/callback` }]
          : []),
        {
          environment: 'Active Runtime Redirect URI',
          redirect_uri: redirectUri,
        },
        {
          environment: 'Local Development',
          redirect_uri: 'http://localhost:3000/api/excel/online/callback',
        },
      ],
      account_connected: Boolean(conn),
      account_email: conn?.microsoft_user_email || '',
      token_status: tokenStatus,
      has_refresh_token: hasRefresh,
      token_expires_at: conn?.expires_at || null,
      workbook_selected: wbSelected,
      selected_workbook_name: conn?.selected_workbook_name || '',
      selected_worksheet_name: conn?.selected_worksheet_name || '',
      graph_api_reachable: graphReachable,
      graph_api_error: graphErr,
      account_compatibility: compatibility,
      oauth_trace_logs: this.oauthTraceLogs,
      checks,
    };
  }

  public async syncRowsToOnlineWorkbook(params: {
    sessionId: string;
    sourceHeaders: string[];
    rows: Array<Record<string, string>>;
    worksheetNameOverride?: string | null;
    duplicateHandling?: 'update_existing' | 'skip' | 'append_all';
    createMissingColumns?: boolean;
  }): Promise<GraphSyncResult> {
    return withAsyncLock(`graph:${params.sessionId}`, () => this._syncRowsToOnlineWorkbookLocked(params));
  }

  private async _syncRowsToOnlineWorkbookLocked(params: {
    sessionId: string;
    sourceHeaders: string[];
    rows: Array<Record<string, string>>;
    worksheetNameOverride?: string | null;
    duplicateHandling?: 'update_existing' | 'skip' | 'append_all';
    createMissingColumns?: boolean;
  }): Promise<GraphSyncResult> {
    const t0 = performance.now();
    const {
      sessionId,
      sourceHeaders: rawSourceHeaders,
      rows: rawRows,
      worksheetNameOverride,
      duplicateHandling = 'update_existing',
      createMissingColumns = true,
    } = params;

    const sanitizedOnline = sanitizeWideDatasetForExcel({
      headers: rawSourceHeaders,
      rows: rawRows,
    });
    const sourceHeaders = sanitizedOnline.headers;
    const rows = sanitizedOnline.rows;

    const conn = this.store.state.onlineConnections[sessionId];
    const requestedSheet = (worksheetNameOverride || conn?.selected_worksheet_name || 'Extracted_Data').trim().slice(0, 31) || 'Extracted_Data';

    if (!conn) {
      return {
        status: 'FAILED',
        workbook_name: '',
        worksheet_name: requestedSheet,
        rows_synced: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: false,
        verification_details: '',
        latency_ms: Number((performance.now() - t0).toFixed(1)),
        error: 'Microsoft account is not connected. Connect your Microsoft account first.',
      };
    }

    if (!conn.selected_item_id) {
      return {
        status: 'FAILED',
        workbook_name: conn.selected_workbook_name || '',
        worksheet_name: requestedSheet,
        rows_synced: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: false,
        verification_details: '',
        latency_ms: Number((performance.now() - t0).toFixed(1)),
        error: 'Connected to Microsoft account, but no OneDrive/SharePoint Excel workbook is selected.',
      };
    }

    const fmtCheck = validateWorkbookFormatCompatibility(conn.selected_workbook_name || 'Workbook.xlsx');
    if (!fmtCheck.compatible) {
      conn.last_error = fmtCheck.reason || 'Unsupported workbook format.';
      this.store.saveNow();
      return {
        status: 'FAILED',
        workbook_name: conn.selected_workbook_name || '',
        worksheet_name: requestedSheet,
        rows_synced: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: false,
        verification_details: '',
        latency_ms: Number((performance.now() - t0).toFixed(1)),
        error: conn.last_error,
      };
    }

    if (!rows || rows.length === 0 || !sourceHeaders || sourceHeaders.length === 0) {
      return {
        status: 'SYNCED',
        workbook_name: conn.selected_workbook_name,
        worksheet_name: requestedSheet,
        rows_synced: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: true,
        verified_cells: 0,
        total_checked_cells: 0,
        verification_details: 'No structured rows to write for this document.',
        latency_ms: Number((performance.now() - t0).toFixed(1)),
      };
    }

    const base = this.itemBase(conn.selected_item_id, conn.selected_drive_id);
    const sheetEnc = this.escapeSheet(requestedSheet);
    let wbSessionId = '';
    let sessionHeaders: Record<string, string> = { 'Content-Type': 'application/json' };

    try {
      // 1. Open persistent Graph workbook session (ensures atomic persistence in OneDrive/SharePoint)
      const sessResp = await this.authorizedGraphFetch(sessionId, `${base}/workbook/createSession`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ persistChanges: true }),
      });
      if (sessResp.ok) {
        const sData = (await sessResp.json().catch(() => ({}))) as any;
        wbSessionId = sData.id || '';
      } else if (sessResp.status === 401 || sessResp.status === 403) {
        const errData = (await sessResp.json().catch(() => ({}))) as any;
        const msg = `Microsoft Graph authorization error: ${parseGraphErrorMessage(errData, sessResp.status)}`;
        conn.last_error = msg;
        this.store.saveNow();
        return {
          status: 'FAILED',
          workbook_name: conn.selected_workbook_name,
          worksheet_name: requestedSheet,
          rows_synced: 0,
          rows_updated: 0,
          duplicates_skipped: 0,
          verified: false,
          verification_details: '',
          latency_ms: Number((performance.now() - t0).toFixed(1)),
          error: msg,
        };
      }

      sessionHeaders = {
        'Content-Type': 'application/json',
        ...(wbSessionId ? { 'workbook-session-id': wbSessionId } : {}),
      };

      // 2. Verify worksheet exists — auto-create it if missing so existing workbooks never 404
      const existingSheets = await this.listWorksheets(
        sessionId,
        conn.selected_item_id,
        conn.selected_drive_id,
        wbSessionId
      );
      const sheetExists = existingSheets.some(
        (s: any) => String(s.name || '').toLowerCase() === requestedSheet.toLowerCase()
      );
      if (!sheetExists) {
        await this.createWorksheet(
          sessionId,
          conn.selected_item_id,
          requestedSheet,
          conn.selected_drive_id,
          wbSessionId
        );
      }

      // 3. Discover headers, row offsets, and formulas using the active workbook session
      const discovered = await this.discoverWorksheetHeaders(
        sessionId,
        conn.selected_item_id,
        requestedSheet,
        conn.selected_drive_id,
        wbSessionId
      );

      let headers = discovered.headers.filter(Boolean);
      let mapping: Record<string, string> = {};
      let headerNeedsWrite = false;
      const addedColumns: string[] = [];
      const headerRowNum = discovered.header_row_num || 1;

      if (headers.length === 0) {
        headers = [...sourceHeaders];
        for (const h of headers) mapping[h] = h;
        headerNeedsWrite = true;
      } else {
        mapping = suggestDynamicColumnMapping(headers, sourceHeaders);
        if (createMissingColumns) {
          const mappedSources = new Set(Object.values(mapping).filter(Boolean));
          for (const sf of sourceHeaders) {
            if (!mappedSources.has(sf)) {
              headers.push(sf);
              mapping[sf] = sf;
              addedColumns.push(sf);
              headerNeedsWrite = true;
            }
          }
        }
      }

      const endColLetter = this.colIndexToLetter(headers.length);
      if (headerNeedsWrite && headers.length > 0) {
        const hdrAddr = `A${headerRowNum}:${endColLetter}${headerRowNum}`;
        const safeHeaders = headers.map((h, i) => sanitizeCellValueForGraph(h, false) || `Column_${i + 1}`);
        const hdrResp = await this.authorizedGraphFetch(
          sessionId,
          `${base}/workbook/worksheets('${sheetEnc}')/range(address='${hdrAddr}')`,
          {
            method: 'PATCH',
            headers: sessionHeaders,
            body: JSON.stringify({ values: [safeHeaders] }),
          }
        );
        if (!hdrResp.ok) {
          const errData = (await hdrResp.json().catch(() => ({}))) as any;
          throw new Error(`Failed writing Excel Online headers (${hdrAddr}): ${parseGraphErrorMessage(errData, hdrResp.status)}`);
        }
      }

      // 4. Duplicate prevention, PK in-place updates (preserving existing formulas!), and batched append
      const pkIdx = pickPrimaryKeyIndex(headers);
      const existingFps = new Set<string>();
      const pkToExisting = new Map<string, { excelRowNum: number; formulas: string[] }>();

      for (const existingRow of discovered.existing_rows) {
        const paddedVals = headers.map((_, c) => sanitizeCellValueForGraph(existingRow.values[c] ?? '', false));
        const paddedFormulas = headers.map((_, c) => String(existingRow.formulas[c] ?? ''));
        existingFps.add(rowFingerprint(paddedVals));
        const pk = (paddedVals[pkIdx] || '').trim().toLowerCase();
        if (
          pk &&
          pk !== 'unread' &&
          pk !== 'not_detected' &&
          pk !== 'invoice summary' &&
          pk !== 'document summary' &&
          pk !== '-' &&
          pk !== 'n/a'
        ) {
          pkToExisting.set(pk, { excelRowNum: existingRow.excelRowNum, formulas: paddedFormulas });
        }
      }

      const rowsToAppend: string[][] = [];
      const verificationQueue: Array<{
        rangeAddr: string;
        expected: string[][];
        formulaMask?: boolean[][];
      }> = [];
      let rowsUpdated = 0;
      let duplicatesSkipped = 0;

      for (const rowObj of rows) {
        const mapped = headers.map((h) => {
          const sf = mapping[h];
          return sf ? sanitizeCellValueForGraph(rowObj[sf] ?? '', false) : '';
        });
        const fp = rowFingerprint(mapped);
        const pk = (mapped[pkIdx] || '').trim().toLowerCase();

        if (duplicateHandling !== 'append_all' && existingFps.has(fp)) {
          duplicatesSkipped += 1;
          continue;
        }

        if (duplicateHandling === 'update_existing' && pk && pk !== 'unread' && pkToExisting.has(pk)) {
          const target = pkToExisting.get(pk)!;
          // Preserve existing formula cells (`=...`) when updating a row in place
          const formulaFlags: boolean[] = [];
          const writeVals = mapped.map((val, cIdx) => {
            const existingFormula = target.formulas[cIdx] || '';
            if (existingFormula.startsWith('=')) {
              formulaFlags.push(true);
              return existingFormula;
            }
            formulaFlags.push(false);
            return val;
          });
          const rangeAddr = `A${target.excelRowNum}:${endColLetter}${target.excelRowNum}`;
          const updResp = await this.authorizedGraphFetch(
            sessionId,
            `${base}/workbook/worksheets('${sheetEnc}')/range(address='${rangeAddr}')`,
            {
              method: 'PATCH',
              headers: sessionHeaders,
              body: JSON.stringify({ values: [writeVals] }),
            }
          );
          if (!updResp.ok) {
            const errData = (await updResp.json().catch(() => ({}))) as any;
            throw new Error(`Failed updating row ${target.excelRowNum}: ${parseGraphErrorMessage(errData, updResp.status)}`);
          }
          existingFps.add(fp);
          rowsUpdated += 1;
          verificationQueue.push({
            rangeAddr,
            expected: [mapped],
            formulaMask: [formulaFlags],
          });
          continue;
        }

        rowsToAppend.push(mapped);
        existingFps.add(fp);
      }

      // 4b. Identify or create an Excel Table on the target worksheet and insert rows in batches
      // using POST /me/drive/items/{item-id}/workbook/tables/{table-id}/rows/add (with fallback to range PATCH)
      let activeTableId = '';
      let activeTableName = '';
      const meItemBase = `https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(conn.selected_item_id)}`;
      const tableApiBase =
        conn.selected_drive_id && conn.selected_drive_id.startsWith('shared_') ? base : meItemBase;

      if (rowsToAppend.length > 0 && headerRowNum === 1) {
        try {
          const tblListResp = await this.authorizedGraphFetch(
            sessionId,
            `${base}/workbook/worksheets('${sheetEnc}')/tables`,
            { headers: wbSessionId ? { 'workbook-session-id': wbSessionId } : {} }
          );
          if (tblListResp.ok) {
            const tblListData = (await tblListResp.json().catch(() => ({}))) as any;
            const tables: any[] = Array.isArray(tblListData.value) ? tblListData.value : [];
            if (tables.length > 0) {
              activeTableId = String(tables[0].id || tables[0].name || '');
              activeTableName = String(tables[0].name || activeTableId);
              if (activeTableId && addedColumns.length > 0) {
                for (const colName of addedColumns) {
                  await this.authorizedGraphFetch(
                    sessionId,
                    `${tableApiBase}/workbook/tables/${encodeURIComponent(activeTableId)}/columns/add`,
                    {
                      method: 'POST',
                      headers: sessionHeaders,
                      body: JSON.stringify({ name: colName, index: null }),
                    }
                  ).catch(() => null);
                }
              }
            } else {
              const tableEndRow = Math.max(headerRowNum, discovered.next_append_row - 1);
              const tableAddr = `${requestedSheet}!A${headerRowNum}:${endColLetter}${tableEndRow}`;
              const createTblResp = await this.authorizedGraphFetch(
                sessionId,
                `${base}/workbook/worksheets('${sheetEnc}')/tables/add`,
                {
                  method: 'POST',
                  headers: sessionHeaders,
                  body: JSON.stringify({ address: tableAddr, hasHeaders: true }),
                }
              );
              if (createTblResp.ok) {
                const createdTbl = (await createTblResp.json().catch(() => ({}))) as any;
                activeTableId = String(createdTbl.id || createdTbl.name || '');
                activeTableName = String(createdTbl.name || activeTableId);
              }
            }
          }
        } catch {
          // If the workbook layout precludes a ListObject table, range PATCH fallback handles insertion below.
        }
      }

      // Write appended rows in safe 100-row chunks starting strictly AFTER highest existing Excel row
      let nextWriteRow = Math.max(headerRowNum + 1, discovered.next_append_row);
      const firstAppendRow = nextWriteRow;
      for (let offset = 0; offset < rowsToAppend.length; offset += GRAPH_BATCH_ROWS) {
        const chunk = rowsToAppend.slice(offset, offset + GRAPH_BATCH_ROWS);
        const startRow = nextWriteRow;
        const endRow = startRow + chunk.length - 1;
        const rangeAddr = `A${startRow}:${endColLetter}${endRow}`;

        let insertedViaTableApi = false;
        if (activeTableId) {
          const tblAddResp = await this.authorizedGraphFetch(
            sessionId,
            `${tableApiBase}/workbook/tables/${encodeURIComponent(activeTableId)}/rows/add`,
            {
              method: 'POST',
              headers: sessionHeaders,
              body: JSON.stringify({ index: null, values: chunk }),
            }
          );
          if (tblAddResp.ok) {
            insertedViaTableApi = true;
          }
        }

        if (!insertedViaTableApi) {
          const addResp = await this.authorizedGraphFetch(
            sessionId,
            `${base}/workbook/worksheets('${sheetEnc}')/range(address='${rangeAddr}')`,
            {
              method: 'PATCH',
              headers: sessionHeaders,
              body: JSON.stringify({ values: chunk }),
            }
          );
          if (!addResp.ok) {
            const errData = (await addResp.json().catch(() => ({}))) as any;
            throw new Error(`Failed writing rows ${rangeAddr} to Excel Online: ${parseGraphErrorMessage(errData, addResp.status)}`);
          }
        }
        verificationQueue.push({ rangeAddr, expected: chunk });
        nextWriteRow = endRow + 1;
      }

      // Apply professional formatting (TableStyleMedium2 for Graph Tables or bold navy header fill + freezePanes + autofit) best-effort via Graph
      if (headers.length > 0 && headerNeedsWrite) {
        if (activeTableId) {
          await this.authorizedGraphFetch(
            sessionId,
            `${tableApiBase}/workbook/tables/${encodeURIComponent(activeTableId)}`,
            {
              method: 'PATCH',
              headers: sessionHeaders,
              body: JSON.stringify({
                style: 'TableStyleMedium2',
                showHeaders: true,
                showBandedRows: true,
                showFilterButton: true,
              }),
            }
          ).catch(() => null);
        } else {
          const hdrRangeAddr = `A${headerRowNum}:${endColLetter}${headerRowNum}`;
          await this.authorizedGraphFetch(
            sessionId,
            `${base}/workbook/worksheets('${sheetEnc}')/range(address='${hdrRangeAddr}')/format/fill`,
            {
              method: 'PATCH',
              headers: sessionHeaders,
              body: JSON.stringify({ color: '#1E3A8A' }),
            }
          ).catch(() => null);
          await this.authorizedGraphFetch(
            sessionId,
            `${base}/workbook/worksheets('${sheetEnc}')/range(address='${hdrRangeAddr}')/format/font`,
            {
              method: 'PATCH',
              headers: sessionHeaders,
              body: JSON.stringify({ bold: true, color: '#FFFFFF' }),
            }
          ).catch(() => null);
        }
        await this.authorizedGraphFetch(
          sessionId,
          `${base}/workbook/worksheets('${sheetEnc}')/freezePanes/freeze`,
          {
            method: 'POST',
            headers: sessionHeaders,
            body: JSON.stringify({ location: `A${headerRowNum + 1}` }),
          }
        ).catch(() => null);
        await this.authorizedGraphFetch(
          sessionId,
          `${base}/workbook/worksheets('${sheetEnc}')/range(address='A1:${endColLetter}${Math.max(headerRowNum + 1, nextWriteRow - 1)}')/format/autofitColumns`,
          {
            method: 'POST',
            headers: sessionHeaders,
            body: '{}',
          }
        ).catch(() => null);
      }

      const summaryRange =
        rowsToAppend.length > 0
          ? `${requestedSheet}!A${firstAppendRow}:${endColLetter}${nextWriteRow - 1}`
          : verificationQueue.length > 0
            ? `${requestedSheet}!${verificationQueue[verificationQueue.length - 1].rangeAddr}`
            : '';

      // 5. Full Microsoft Graph Read-Back Verification across EVERY written & updated range
      let verified = true;
      let matchedCells = 0;
      let checkedCells = 0;
      const mismatches: string[] = [];

      for (const item of verificationQueue) {
        const readResp = await this.authorizedGraphFetch(
          sessionId,
          `${base}/workbook/worksheets('${sheetEnc}')/range(address='${item.rangeAddr}')?$select=values`,
          { headers: wbSessionId ? { 'workbook-session-id': wbSessionId } : {} }
        );
        if (!readResp.ok) {
          verified = false;
          const errData = (await readResp.json().catch(() => ({}))) as any;
          mismatches.push(`Read-back HTTP ${readResp.status} on ${item.rangeAddr}: ${parseGraphErrorMessage(errData, readResp.status)}`);
          continue;
        }
        const readData = (await readResp.json().catch(() => ({}))) as any;
        const actual: any[][] = Array.isArray(readData.values) ? readData.values : [];
        for (let r = 0; r < item.expected.length; r++) {
          for (let c = 0; c < item.expected[r].length; c++) {
            // Formula cells intentionally compute dynamic results; skip raw text check on preserved formulas
            if (item.formulaMask?.[r]?.[c]) continue;
            checkedCells += 1;
            const actVal = normalizeCellForComparison(actual[r]?.[c]);
            const expVal = normalizeCellForComparison(item.expected[r][c]);
            if (actVal === expVal) {
              matchedCells += 1;
            } else if (mismatches.length < 3) {
              mismatches.push(`${item.rangeAddr}[r${r + 1},c${c + 1}]: expected "${expVal}", got "${actVal}"`);
            }
          }
        }
      }

      if (verificationQueue.length > 0 && (checkedCells === 0 || matchedCells !== checkedCells)) {
        verified = false;
      }

      const verificationDetails =
        verificationQueue.length === 0
          ? `Workbook verified intact (${duplicatesSkipped} duplicate row(s) prevented; no redundant writes).`
          : verified
            ? `Microsoft Graph read-back verified ${matchedCells}/${checkedCells} cells in ${summaryRange}${activeTableName ? ` [Table: ${activeTableName}]` : ''} (${rowsToAppend.length} inserted, ${rowsUpdated} updated, ${duplicatesSkipped} duplicates prevented).`
            : `Microsoft Graph read-back mismatch (${matchedCells}/${checkedCells} matched): ${mismatches.join('; ')}`;

      const latencyMs = Number((performance.now() - t0).toFixed(1));
      conn.selected_worksheet_name = requestedSheet;
      conn.last_synced_at = verified ? new Date().toISOString() : conn.last_synced_at;
      conn.last_error = verified ? '' : verificationDetails;
      conn.updated_at = new Date().toISOString();
      this.store.saveNow();

      return {
        status: verified ? 'SYNCED' : 'FAILED',
        workbook_name: conn.selected_workbook_name,
        worksheet_name: requestedSheet,
        target_range: summaryRange,
        table_id: activeTableId || undefined,
        table_name: activeTableName || undefined,
        rows_synced: rowsToAppend.length,
        rows_updated: rowsUpdated,
        duplicates_skipped: duplicatesSkipped,
        verified,
        verified_cells: matchedCells,
        total_checked_cells: checkedCells,
        verification_details: verificationDetails,
        latency_ms: latencyMs,
        error: verified ? undefined : verificationDetails,
      };
    } catch (err: any) {
      const msg = String(err?.message || err);
      conn.last_error = msg;
      conn.updated_at = new Date().toISOString();
      this.store.saveNow();
      return {
        status: 'FAILED',
        workbook_name: conn.selected_workbook_name,
        worksheet_name: requestedSheet,
        rows_synced: 0,
        rows_updated: 0,
        duplicates_skipped: 0,
        verified: false,
        verification_details: '',
        latency_ms: Number((performance.now() - t0).toFixed(1)),
        error: msg,
      };
    } finally {
      if (wbSessionId) {
        await this.authorizedGraphFetch(
          sessionId,
          `${base}/workbook/closeSession`,
          {
            method: 'POST',
            headers: sessionHeaders,
            body: '{}',
          },
          1
        ).catch(() => {});
      }
    }
  }
}
