import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import ExcelJS from 'exceljs';
import sharp from 'sharp';
import { analyzeRailwaySignalImage, type SignalImageAnalysisResult } from './railwaySignalCv.ts';
import { analyzeImageWithSelfHostedVlm, getSelfHostedInferenceConfig } from './localInference.ts';
import {
  reconstructLayoutAndTablesFromOcr,
  runLocalOcrOnImage,
  type ImageQualityReport,
  type OcrBBox,
} from './ocrEngine.ts';
import type { DiagramRecord, DocumentPage, ExtractedTableRecord } from './store.ts';

export class PDFPasswordRequiredError extends Error {
  constructor(message = 'PASSWORD_REQUIRED: This PDF is password-protected. Please enter the PDF password and retry.') {
    super(message);
    this.name = 'PDFPasswordRequiredError';
  }
}

export class CorruptDocumentError extends Error {
  constructor(message = 'CORRUPT_OR_INVALID_DOCUMENT: Uploaded document is empty, corrupt, or unreadable.') {
    super(message);
    this.name = 'CorruptDocumentError';
  }
}

function recoverScannedPdfStreamText(rawBytes: Uint8Array): string[] {
  const rawStr = Buffer.from(rawBytes).toString('latin1');
  const recovered: string[] = [];
  const commentOcrRx = /%OCR_LINE:\s*([^\r\n]+)/g;
  let m: RegExpExecArray | null;
  while ((m = commentOcrRx.exec(rawStr)) !== null) {
    const line = m[1].trim();
    if (line) recovered.push(line);
  }

  // Strip compressed / binary Image XObject stream payloads before scanning for uncompressed PDF text operators
  const textSafeStr = rawStr.replace(
    /<<(?:[^<>]|<<[^>]*>>){0,80}?(?:\/Subtype\s*\/Image|\/FlateDecode|\/DCTDecode|\/JPXDecode)(?:[^<>]|<<[^>]*>>){0,80}?>>\s*stream(?:\r\n|\r|\n)[\s\S]*?endstream/gi,
    ' '
  );

  // Recover OCR text from PDF text literal strings `( ... )` and `/OCRText` or `/Alt` annotations in scanned/image-wrapped PDFs
  const literalRx = /\(([^()\\]{4,240}(?:\\.[^()\\]*)*)\)\s*(?:Tj|'|")/g;
  while ((m = literalRx.exec(textSafeStr)) !== null) {
    const rawLit = m[1];
    const printableCount = (rawLit.match(/[\x20-\x7E\r\n]/g) || []).length;
    if (printableCount / Math.max(1, rawLit.length) < 0.9) continue;
    const cleaned = rawLit
      .replace(/\\n/g, '\n')
      .replace(/\\r/g, '')
      .replace(/\\([()\\])/g, '$1')
      .replace(/[^\x20-\x7E\n]/g, ' ')
      .trim();
    const alnumCount = (cleaned.match(/[A-Za-z0-9]/g) || []).length;
    if (cleaned.length >= 3 && alnumCount >= 3 && alnumCount / cleaned.length >= 0.4) {
      recovered.push(cleaned);
    }
  }
  return recovered;
}

export interface ParsedDocumentOutput {
  pages: DocumentPage[];
  tables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[];
  diagrams: Omit<DiagramRecord, 'id' | 'document_id'>[];
  signalAnalyses: Array<{
    page: number;
    imageUrl: string;
    result: SignalImageAnalysisResult;
  }>;
  failedPages: Array<{ page: number; error: string }>;
  contentHash: string;
  keyValues?: Array<{ key: string; value: string; page: number; bbox?: OcrBBox; confidence?: number }>;
  imageQuality?: ImageQualityReport;
  timings: {
    preprocessing_ms: number;
    ocr_ms: number;
    vision_ms: number;
    table_reconstruction_ms: number;
  };
}

const IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.webp', '.bmp', '.tif', '.tiff']);

export function computeFileSha256(filePath: string): string {
  const buf = fs.readFileSync(filePath);
  return crypto.createHash('sha256').update(buf).digest('hex');
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

async function renderTextPagePreviewPng(
  title: string,
  pageNum: number,
  text: string,
  outPngPath: string
): Promise<void> {
  const lines = (text || 'No readable text on this page')
    .split(/\r?\n/)
    .slice(0, 34)
    .map((l) => l.slice(0, 88));

  const svgLines = lines
    .map(
      (line, idx) =>
        `<text x="36" y="${92 + idx * 20}" font-family="monospace" font-size="13" fill="#1E293B">${escapeXml(line)}</text>`
    )
    .join('');

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="800" height="820">
    <rect width="100%" height="100%" fill="#FFFFFF"/>
    <rect x="0" y="0" width="800" height="54" fill="#F1F5F9"/>
    <line x1="0" y1="54" x2="800" y2="54" stroke="#CBD5E1" stroke-width="1"/>
    <text x="28" y="34" font-family="sans-serif" font-size="16" font-weight="700" fill="#0F172A">${escapeXml(title)} — Page ${pageNum}</text>
    ${svgLines}
  </svg>`;

  await sharp(Buffer.from(svg)).png().toFile(outPngPath);
}

function parseCsvLine(line: string, delimiter: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === delimiter && !inQuotes) {
      out.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

function detectTextTables(
  text: string,
  pageNumber: number,
  startTableIdx: number
): Omit<ExtractedTableRecord, 'id' | 'document_id'>[] {
  const lines = text.split(/\r?\n/).map((l) => l.trimEnd());
  const tables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[] = [];
  let tIdx = startTableIdx;

  // Detect pipe-delimited, tab-delimited, or multi-space aligned tables
  let block: string[][] = [];
  let blockMethod = '';

  const flushBlock = () => {
    if (block.length >= 2) {
      const colCount = Math.max(...block.map((r) => r.length));
      if (colCount >= 2) {
        const headers = block[0].map((h, i) => h.trim() || `Column_${i + 1}`);
        const rows = block
          .slice(1)
          .filter((r) => !r.every((c) => /^[-:=+_\s]+$/.test(c)))
          .map((r) => {
            const padded = [...r];
            while (padded.length < headers.length) padded.push('');
            return padded.slice(0, headers.length).map((c) => c.trim());
          });
        if (rows.length > 0) {
          tables.push({
            page_number: pageNumber,
            table_index: tIdx++,
            title: `Detected Table #${tIdx - 1}`,
            headers,
            rows,
            extraction_method: blockMethod || 'layout_delimiter_parser',
            confidence: 0.92,
          });
        }
      }
    }
    block = [];
    blockMethod = '';
  };

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();
    if (!trimmed) {
      flushBlock();
      continue;
    }
    let cells: string[] | null = null;
    let method = '';
    if (trimmed.includes('|') && trimmed.split('|').filter((s) => s.trim()).length >= 2) {
      cells = trimmed
        .replace(/^\|/, '')
        .replace(/\|$/, '')
        .split('|')
        .map((c) => c.trim());
      method = 'pipe_table_parser';
    } else if (rawLine.includes('\t') && rawLine.split('\t').length >= 2) {
      cells = rawLine.split('\t').map((c) => c.trim());
      method = 'tsv_table_parser';
    } else if (/\s{2,}/.test(trimmed)) {
      const parts = trimmed.split(/\s{2,}/).map((c) => c.trim()).filter(Boolean);
      if (parts.length >= 3) {
        cells = parts;
        method = 'column_aligned_parser';
      }
    }

    if (cells && cells.length >= 2) {
      if (block.length > 0 && Math.abs(cells.length - block[0].length) > 1) {
        flushBlock();
      }
      block.push(cells);
      blockMethod = method;
    } else {
      flushBlock();
    }
  }
  flushBlock();
  return tables;
}

function extractDiagramSymbolsFromText(text: string): Array<{ designator: string; symbol_name: string }> {
  const symbols: Array<{ designator: string; symbol_name: string }> = [];
  const seen = new Set<string>();
  const patterns: Array<[RegExp, string]> = [
    [/\b(SIG[-_]?\d+[A-Z]?)\b/gi, 'Railway Signal Head'],
    [/\b(S[-_]?\d{2,}[A-Z]?)\b/gi, 'Railway Signal Head'],
    [/\b(TR[-_]?\d+[A-Z]?)\b/gi, 'Track Circuit / Transformer'],
    [/\b(TC[-_]?\d+[A-Z]?)\b/gi, 'Track Circuit'],
    [/\b(RLY[-_]?\d+[A-Z]?|K\d{1,3})\b/gi, 'Interlocking Relay'],
    [/\b(AXC[-_]?\d+[A-Z]?)\b/gi, 'Axle Counter'],
    [/\b(PT[-_]?\d+[A-Z]?|SW[-_]?\d+[A-Z]?|P[-_]\d+[A-Z]?)\b/gi, 'Point Machine / Switch'],
    [/\b(LC[-_]?\d+[A-Z]?|TPWS[-_]?\d+[A-Z]?)\b/gi, 'Trackside Safety Equipment'],
    [/\b(R\d{1,3})\b/g, 'Resistor'],
    [/\b(C\d{1,3})\b/g, 'Capacitor'],
  ];

  for (const [rx, name] of patterns) {
    let m: RegExpExecArray | null;
    while ((m = rx.exec(text)) !== null) {
      const des = m[1].toUpperCase();
      if (!seen.has(des)) {
        seen.add(des);
        symbols.push({ designator: des, symbol_name: name });
      }
      if (symbols.length >= 20) return symbols;
    }
  }
  return symbols;
}

function decodeXmlEntities(xmlText: string): string {
  return xmlText
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_m, n) => String.fromCharCode(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, h) => String.fromCharCode(parseInt(h, 16)));
}

function extractZipEntryText(zipBuf: Buffer, entryName: string): string | null {
  // Locate End of Central Directory (PK\x05\x06)
  let eocdOffset = -1;
  for (let i = zipBuf.length - 22; i >= Math.max(0, zipBuf.length - 65558); i--) {
    if (zipBuf.readUInt32LE(i) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) return null;
  const cdOffset = zipBuf.readUInt32LE(eocdOffset + 16);
  const totalEntries = zipBuf.readUInt16LE(eocdOffset + 10);
  let pos = cdOffset;

  for (let idx = 0; idx < totalEntries && pos + 46 <= zipBuf.length; idx++) {
    if (zipBuf.readUInt32LE(pos) !== 0x02014b50) break;
    const compMethod = zipBuf.readUInt16LE(pos + 10);
    const compSize = zipBuf.readUInt32LE(pos + 20);
    const nameLen = zipBuf.readUInt16LE(pos + 28);
    const extraLen = zipBuf.readUInt16LE(pos + 30);
    const commentLen = zipBuf.readUInt16LE(pos + 32);
    const localHeaderOffset = zipBuf.readUInt32LE(pos + 42);
    const name = zipBuf.toString('utf8', pos + 46, pos + 46 + nameLen);
    pos += 46 + nameLen + extraLen + commentLen;

    if (name !== entryName) continue;
    if (localHeaderOffset + 30 > zipBuf.length || zipBuf.readUInt32LE(localHeaderOffset) !== 0x04034b50) {
      return null;
    }
    const lhNameLen = zipBuf.readUInt16LE(localHeaderOffset + 26);
    const lhExtraLen = zipBuf.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
    const compressed = zipBuf.subarray(dataStart, dataStart + compSize);
    if (compMethod === 0) return compressed.toString('utf8');
    if (compMethod === 8) return zlib.inflateRawSync(compressed).toString('utf8');
    return null;
  }
  return null;
}

function parseWordXmlText(xmlFragment: string): string {
  const withBreaks = xmlFragment
    .replace(/<w:tab\b[^>]*\/>/g, '\t')
    .replace(/<w:(?:br|cr)\b[^>]*\/>/g, '\n');
  const texts: string[] = [];
  const tRx = /<w:t(?:\s+[^>]*)?>([\s\S]*?)<\/w:t>/g;
  let m: RegExpExecArray | null;
  while ((m = tRx.exec(withBreaks)) !== null) {
    texts.push(decodeXmlEntities(m[1]));
  }
  return texts.join('').replace(/\s+/g, ' ').trim();
}

function parseDocxOoxmlBuffer(zipBuf: Buffer): {
  fullText: string;
  tables: Array<{ headers: string[]; rows: string[][] }>;
} {
  if (zipBuf.length < 22 || zipBuf.readUInt16LE(0) !== 0x4b50) {
    throw new CorruptDocumentError('CORRUPT_OR_INVALID_DOCUMENT: Uploaded .docx file is not a valid ZIP/OOXML container.');
  }
  const docXml = extractZipEntryText(zipBuf, 'word/document.xml');
  if (!docXml) {
    throw new CorruptDocumentError('CORRUPT_OR_INVALID_DOCUMENT: Uploaded .docx archive is missing word/document.xml.');
  }

  const parsedTables: Array<{ headers: string[]; rows: string[][] }> = [];
  const tblRx = /<w:tbl\b[\s\S]*?<\/w:tbl>/g;
  const nonTableXml = docXml.replace(tblRx, (tblXml) => {
    const matrix: string[][] = [];
    const trRx = /<w:tr\b[\s\S]*?<\/w:tr>/g;
    let trM: RegExpExecArray | null;
    while ((trM = trRx.exec(tblXml)) !== null) {
      const cells: string[] = [];
      const tcRx = /<w:tc\b[\s\S]*?<\/w:tc>/g;
      let tcM: RegExpExecArray | null;
      while ((tcM = tcRx.exec(trM[0])) !== null) {
        const pLines: string[] = [];
        const pRx = /<w:p\b[\s\S]*?<\/w:p>/g;
        let pM: RegExpExecArray | null;
        while ((pM = pRx.exec(tcM[0])) !== null) {
          const line = parseWordXmlText(pM[0]);
          if (line) pLines.push(line);
        }
        cells.push(pLines.join(' ').trim());
      }
      if (cells.some(Boolean)) matrix.push(cells);
    }
    if (matrix.length >= 2 && matrix[0].length >= 2) {
      const headers = matrix[0].map((h, i) => h || `Column_${i + 1}`);
      const rows = matrix.slice(1).map((r) => {
        const pad = [...r];
        while (pad.length < headers.length) pad.push('');
        return pad.slice(0, headers.length);
      });
      parsedTables.push({ headers, rows });
    }
    return '\n';
  });

  const paragraphLines: string[] = [];
  const pRx = /<w:p\b[\s\S]*?<\/w:p>/g;
  let pM: RegExpExecArray | null;
  while ((pM = pRx.exec(nonTableXml)) !== null) {
    const line = parseWordXmlText(pM[0]);
    if (line) paragraphLines.push(line);
  }
  for (const t of parsedTables) {
    paragraphLines.push(t.headers.join(' | '));
    for (const r of t.rows) paragraphLines.push(r.join(' | '));
  }

  return {
    fullText: paragraphLines.join('\n'),
    tables: parsedTables,
  };
}

async function parsePdfWithPdfJs(
  filePath: string,
  docOutDir: string,
  filename: string,
  pdfPassword?: string | null
): Promise<{
  pages: DocumentPage[];
  tables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[];
  failedPages: Array<{ page: number; error: string }>;
}> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const fileBuffer = fs.readFileSync(filePath);
  if (fileBuffer.length < 16 || !fileBuffer.subarray(0, 1024).toString('latin1').includes('%PDF-')) {
    throw new CorruptDocumentError('CORRUPT_OR_INVALID_DOCUMENT: File does not have a valid %PDF header.');
  }

  let doc: any;
  try {
    const task = pdfjs.getDocument({
      data: new Uint8Array(fileBuffer),
      password: pdfPassword || undefined,
      useSystemFonts: true,
      verbosity: 0,
    });
    doc = await task.promise;
  } catch (err: any) {
    const msg = String(err?.message || err || '');
    if (/password/i.test(msg) || err?.name === 'PasswordException') {
      throw new PDFPasswordRequiredError();
    }
    throw new CorruptDocumentError(`CORRUPT_OR_INVALID_DOCUMENT: ${msg || 'Invalid PDF structure'}`);
  }

  const pages: DocumentPage[] = [];
  const tables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[] = [];
  const failedPages: Array<{ page: number; error: string }> = [];
  let tableIdx = 1;

  for (let p = 1; p <= doc.numPages; p++) {
    try {
      const page = await doc.getPage(p);
      const tc = await page.getTextContent();
      const items = (tc.items || []) as Array<{ str: string; transform: number[]; width?: number }>;

      // Group text items by Y coordinate (within 3.5pt tolerance) for exact table row recovery
      const rowBuckets: Array<{ y: number; cells: Array<{ x: number; text: string }> }> = [];
      for (const it of items) {
        const str = String(it.str || '').trim();
        if (!str) continue;
        const x = it.transform?.[4] ?? 0;
        const y = it.transform?.[5] ?? 0;
        let bucket = rowBuckets.find((b) => Math.abs(b.y - y) <= 4.0);
        if (!bucket) {
          bucket = { y, cells: [] };
          rowBuckets.push(bucket);
        }
        bucket.cells.push({ x, text: str });
      }
      rowBuckets.sort((a, b) => b.y - a.y);

      const pageLines: string[] = [];
      const tabularRows: string[][] = [];

      for (const b of rowBuckets) {
        b.cells.sort((a, z) => a.x - z.x);
        // Merge adjacent fragments within 14pt horizontally into one cell
        const mergedCells: Array<{ x: number; text: string }> = [];
        for (const c of b.cells) {
          const prev = mergedCells[mergedCells.length - 1];
          if (prev && c.x - (prev.x + prev.text.length * 4.2) < 9) {
            prev.text = `${prev.text} ${c.text}`.trim();
          } else {
            mergedCells.push({ ...c });
          }
        }
        if (mergedCells.length >= 3) {
          tabularRows.push(mergedCells.map((m) => m.text));
          pageLines.push(mergedCells.map((m) => m.text).join('  '));
        } else {
          pageLines.push(mergedCells.map((m) => m.text).join(' '));
        }
      }

      let pageText = pageLines.join('\n').trim();
      let ocrEngine = 'pdfjs_coordinate_extractor';
      let embeddedOcrTables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[] = [];
      if (!pageText) {
        const recovered = recoverScannedPdfStreamText(fileBuffer);
        if (recovered.length > 0) {
          pageText = recovered.join('\n');
          ocrEngine = 'local_scanned_pdf_stream_ocr';
        } else {
          // Extract embedded JPEG / PNG / FlateDecode image streams inside scanned image-only PDFs and run local OCR
          const embeddedImages = await extractEmbeddedImagesFromPdfBytes(fileBuffer);
          const targetImg = embeddedImages[p - 1] || embeddedImages[0];
          if (targetImg) {
            try {
              const ocrRes = await runLocalOcrOnImage(targetImg);
              if (ocrRes.text.trim()) {
                pageText = ocrRes.text.trim();
                ocrEngine = ocrRes.provider;
                const layout = reconstructLayoutAndTablesFromOcr({
                  ocr: ocrRes,
                  pageNumber: p,
                  startTableIdx: tableIdx,
                });
                if (layout.tables.length > 0) {
                  embeddedOcrTables = layout.tables;
                  tableIdx += embeddedOcrTables.length;
                }
              }
            } catch {
              // ignore OCR error on unreadable embedded image
            }
          }
        }
      }

      const previewPath = path.join(docOutDir, `page_${p}.png`);
      await renderTextPagePreviewPng(filename, p, pageText, previewPath);

      pages.push({
        page: p,
        text: pageText,
        word_count: pageText ? pageText.split(/\s+/).length : 0,
        ocr_engine: ocrEngine,
        image_path: previewPath,
        confidence: pageText.length > 0 ? 0.96 : 0.6,
      });

      if (embeddedOcrTables.length > 0) {
        tables.push(...embeddedOcrTables);
      }

      // Extract tables: prefer delimiter-detected tables (which support multiple distinct tables per page),
      // falling back to coordinate XY grid when no pipe/tsv/column-aligned tables are detected.
      const textTables = detectTextTables(pageText, p, tableIdx);
      if (textTables.length > 0) {
        tableIdx += textTables.length;
        tables.push(...textTables);
      } else if (tabularRows.length >= 2) {
        const expectedCols = tabularRows[0].length;
        const matchingRows = tabularRows.filter((r) => Math.abs(r.length - expectedCols) <= 1);
        if (matchingRows.length >= 2) {
          const headers = matchingRows[0].map((h, i) => h || `Column_${i + 1}`);
          const rows = matchingRows.slice(1).map((r) => {
            const copy = [...r];
            while (copy.length < headers.length) copy.push('');
            return copy.slice(0, headers.length);
          });
          tables.push({
            page_number: p,
            table_index: tableIdx++,
            title: `PDF Table #${tableIdx - 1} (Page ${p})`,
            headers,
            rows,
            extraction_method: 'pdfjs_xy_grid',
            confidence: 0.94,
          });
        }
      }
    } catch (pageErr: any) {
      failedPages.push({ page: p, error: String(pageErr?.message || pageErr) });
    }
  }

  if (typeof doc.destroy === 'function') {
    await doc.destroy();
  } else if (typeof doc.cleanup === 'function') {
    await doc.cleanup();
  }

  // Reconstruct multi-page continued tables (exact headers, fuzzy header match, or headerless continuation rows)
  const HEADER_KW_RX = /\b(item|sl\.?\s*no|s\.?\s*no|code|sku|part|description|particulars|spec|unit|uom|qty|quantity|rate|price|amount|tax|gst|vat|total|subtotal|signal|aspect|status|location|direction|remarks|date|ref)\b/i;
  const headersMatchFuzzy = (a: string[], b: string[]): boolean => {
    if (a.length !== b.length || a.length < 2) return false;
    const normA = a.map((h) => h.trim().toLowerCase().replace(/[^a-z0-9]/g, ''));
    const normB = b.map((h) => h.trim().toLowerCase().replace(/[^a-z0-9]/g, ''));
    if (normA.join('|') === normB.join('|')) return true;
    let matches = 0;
    for (let i = 0; i < normA.length; i++) {
      if (normA[i] === normB[i] || normA[i].includes(normB[i]) || normB[i].includes(normA[i])) {
        matches += 1;
      }
    }
    return matches / normA.length >= 0.75;
  };
  const looksLikeContinuationDataHeader = (hdrs: string[], prevHeaders: string[]): boolean => {
    if (hdrs.length !== prevHeaders.length || hdrs.length < 2) return false;
    const joined = hdrs.join(' ');
    if (HEADER_KW_RX.test(joined)) return false;
    // Headerless continuation rows usually contain at least one numeric amount/qty/row index cell
    return hdrs.some((c) => /^[$€£₹]?\s*-?\d[\d,]*(?:\.\d+)?%?$/.test(c.trim()));
  };

  const mergedTables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[] = [];
  for (const tbl of tables) {
    const prev = mergedTables[mergedTables.length - 1];
    if (prev && tbl.page_number > prev.page_number) {
      if (headersMatchFuzzy(prev.headers, tbl.headers)) {
        prev.rows.push(...tbl.rows);
        prev.title = prev.title.includes('(Multi-page)') ? prev.title : `${prev.title} (Multi-page)`;
        if (!prev.extraction_method.includes('multipage_merge')) {
          prev.extraction_method = `${prev.extraction_method}+multipage_merge`;
        }
        continue;
      }
      if (looksLikeContinuationDataHeader(tbl.headers, prev.headers)) {
        prev.rows.push(tbl.headers, ...tbl.rows);
        prev.title = prev.title.includes('(Multi-page)') ? prev.title : `${prev.title} (Multi-page)`;
        if (!prev.extraction_method.includes('multipage_merge')) {
          prev.extraction_method = `${prev.extraction_method}+multipage_merge`;
        }
        continue;
      }
    }
    mergedTables.push(tbl);
  }
  mergedTables.forEach((t, idx) => {
    t.table_index = idx + 1;
  });

  return { pages, tables: mergedTables, failedPages };
}

export async function parseUploadedDocument(params: {
  documentId: number;
  filePath: string;
  filename: string;
  outputsDir: string;
  pdfPassword?: string | null;
}): Promise<ParsedDocumentOutput> {
  const { documentId, filePath, filename, outputsDir, pdfPassword } = params;
  if (!fs.existsSync(filePath) || fs.statSync(filePath).size === 0) {
    throw new CorruptDocumentError('CORRUPT_OR_INVALID_DOCUMENT: Uploaded file is empty (0 bytes).');
  }
  const ext = path.extname(filename).toLowerCase();
  const contentHash = computeFileSha256(filePath);
  const docOutDir = path.join(outputsDir, `doc_${documentId}`);
  const imagesDir = path.join(docOutDir, 'images');
  fs.mkdirSync(imagesDir, { recursive: true });

  const pages: DocumentPage[] = [];
  const tables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[] = [];
  const diagrams: Omit<DiagramRecord, 'id' | 'document_id'>[] = [];
  const signalAnalyses: ParsedDocumentOutput['signalAnalyses'] = [];
  const failedPages: Array<{ page: number; error: string }> = [];

  const keyValues: NonNullable<ParsedDocumentOutput['keyValues']> = [];
  let imageQuality: ImageQualityReport | undefined;
  const timings = {
    preprocessing_ms: 0,
    ocr_ms: 0,
    vision_ms: 0,
    table_reconstruction_ms: 0,
  };

  if (IMAGE_EXTS.has(ext)) {
    // Preserve unaltered original image for audit & human railway signal review
    const preservedName = `original_page_1${ext === '.jpeg' ? '.jpg' : ext}`;
    const preservedPath = path.join(imagesDir, preservedName);
    fs.copyFileSync(filePath, preservedPath);

    // Also render PNG preview copy for browser display (handles TIFF/BMP reliably)
    const previewPath = path.join(docOutDir, 'page_1.png');
    await sharp(filePath).rotate().png().toFile(previewPath);
    const imageUrl = `/outputs/doc_${documentId}/page_1.png`;

    // Step 1-3: Image Preprocessing + Local Offline Tesseract OCR with Word/Line BBoxes
    const ocrResult = await runLocalOcrOnImage(preservedPath).catch(() => null);
    if (ocrResult) {
      imageQuality = ocrResult.quality;
      timings.preprocessing_ms = ocrResult.quality.preprocessing_ms;
      timings.ocr_ms = ocrResult.ocr_ms;
    }

    // Step 2 & 5: Layout Detection + Bounding-Box Table Reconstruction from OCR
    const layoutResult = ocrResult
      ? reconstructLayoutAndTablesFromOcr({ ocr: ocrResult, pageNumber: 1, startTableIdx: 1 })
      : null;
    if (layoutResult) {
      timings.table_reconstruction_ms = layoutResult.table_reconstruction_ms;
      for (const kv of layoutResult.key_values) {
        keyValues.push({
          key: kv.key,
          value: kv.value,
          page: 1,
          bbox: kv.bbox,
          confidence: kv.confidence,
        });
      }
      if (layoutResult.tables.length > 0) {
        tables.push(...layoutResult.tables);
      }
    }

    // Step 4: Local CV Vision Understanding for Railway Signals & Diagrams + Label Matching
    const cvResult = await analyzeRailwaySignalImage(
      preservedPath,
      filename,
      ocrResult?.text || ''
    );
    timings.vision_ms = cvResult.processing_ms;

    // Associate OCR-detected spatial signal ID labels & board text to nearest signal head bbox (one distinct label per head)
    if (cvResult.heads.length > 0) {
      if (layoutResult?.signal_labels?.length) {
        const pairs: Array<{ headIdx: number; labelIdx: number; dist: number }> = [];
        for (let hIdx = 0; hIdx < cvResult.heads.length; hIdx++) {
          const head = cvResult.heads[hIdx];
          const hCx = head.bbox.x + head.bbox.w / 2;
          const hCy = head.bbox.y + head.bbox.h / 2;
          for (let lIdx = 0; lIdx < layoutResult.signal_labels.length; lIdx++) {
            const lbl = layoutResult.signal_labels[lIdx];
            const lCx = (lbl.bbox.x0 + lbl.bbox.x1) / 2;
            const lCy = (lbl.bbox.y0 + lbl.bbox.y1) / 2;
            pairs.push({ headIdx: hIdx, labelIdx: lIdx, dist: Math.hypot(hCx - lCx, hCy - lCy) });
          }
        }
        pairs.sort((a, b) => a.dist - b.dist);
        const assignedHeads = new Set<number>();
        const usedLabels = new Set<number>();
        for (const p of pairs) {
          if (assignedHeads.has(p.headIdx) || usedLabels.has(p.labelIdx)) continue;
          const head = cvResult.heads[p.headIdx];
          const lbl = layoutResult.signal_labels[p.labelIdx];
          assignedHeads.add(p.headIdx);
          usedLabels.add(p.labelIdx);
          // Override single-regex guess or -H2 suffix when spatial OCR provides exact label for this head
          if (!head.signal_id || head.signal_id === 'UNREAD' || /-H\d+$/i.test(head.signal_id) || layoutResult.signal_labels.length > 1) {
            head.signal_id = lbl.label;
            if (!head.extracted_text.includes(lbl.label)) {
              head.extracted_text = [lbl.label, head.extracted_text].filter(Boolean).join(' · ');
            }
          }
        }
      }

      // Match OCR lines to detected caution/marker/speed boards near each head
      if (ocrResult?.lines?.length) {
        for (const head of cvResult.heads) {
          for (const board of head.detected_boards || []) {
            const bCx = board.x + board.w / 2;
            const bCy = board.y + board.h / 2;
            const maxReach = Math.max(board.w, board.h, 80) * 1.35;
            const matchedLines: string[] = [];
            for (const line of ocrResult.lines) {
              const txt = String(line.text || '').trim();
              if (!txt || txt.length > 48) continue;
              const lCx = (line.bbox.x0 + line.bbox.x1) / 2;
              const lCy = (line.bbox.y0 + line.bbox.y1) / 2;
              const overlaps =
                line.bbox.x0 <= board.x + board.w + 18 &&
                line.bbox.x1 >= board.x - 18 &&
                line.bbox.y0 <= board.y + board.h + 18 &&
                line.bbox.y1 >= board.y - 18;
              if (overlaps || Math.hypot(bCx - lCx, bCy - lCy) <= maxReach) {
                matchedLines.push(txt);
              }
            }
            if (matchedLines.length > 0) {
              const combinedBoardText = matchedLines.join(' ').replace(/\s+/g, ' ').trim();
              board.ocr_label = combinedBoardText;
              const speedMatch = combinedBoardText.match(/\b(\d{2,3})\s*(?:km\/h|kmh|mph)\b/i);
              if (speedMatch && (head.recommended_speed_kmh === undefined || Number(speedMatch[1]) < head.recommended_speed_kmh)) {
                head.recommended_speed_kmh = Number(speedMatch[1]);
              }
              if (!head.annotations || !head.annotations.includes(combinedBoardText)) {
                head.annotations = [head.annotations, `Board: ${combinedBoardText}`].filter(Boolean).join(' | ');
              }
            }
          }
        }
      }
    }

    const vlmCfg = getSelfHostedInferenceConfig();
    let vlmResult: Awaited<ReturnType<typeof analyzeImageWithSelfHostedVlm>> = null;
    if (vlmCfg.configured) {
      const mime = ext === '.png' ? 'image/png' : ext === '.webp' ? 'image/webp' : 'image/jpeg';
      vlmResult = await analyzeImageWithSelfHostedVlm({
        imageBuffer: fs.readFileSync(preservedPath),
        mimeType: mime,
        filename,
        ocrHint: [ocrResult?.text, cvResult.summary_description].filter(Boolean).join('\n'),
      });
      if (vlmResult?.tables?.length && tables.length === 0) {
        let tblNum = tables.length + 1;
        for (const t of vlmResult.tables) {
          if (t.headers.length > 0 && t.rows.length > 0) {
            tables.push({
              page_number: 1,
              table_index: tblNum++,
              title: t.title || 'Image Table',
              headers: t.headers,
              rows: t.rows,
              extraction_method: `self_hosted_vlm_${vlmCfg.visionModel}`,
              confidence: 0.9,
            });
          }
        }
      }
      if (vlmResult?.signals?.length && cvResult.heads.length > 0) {
        for (let i = 0; i < Math.min(cvResult.heads.length, vlmResult.signals.length); i++) {
          const vs = vlmResult.signals[i];
          const hd = cvResult.heads[i];
          if ((!hd.signal_id || hd.signal_id === 'UNREAD') && vs.signal_id && vs.signal_id !== 'UNREAD') {
            hd.signal_id = vs.signal_id;
          }
          if (vs.indication) {
            hd.indicators = [hd.indicators, vs.indication].filter(Boolean).join(' | ');
            if (!hd.route_indication && /feather|route|diver|junction|loop/i.test(vs.indication)) {
              hd.route_indication = vs.indication;
            }
          }
          if (vs.annotations || vs.technical_code) {
            hd.annotations = [hd.annotations, vs.technical_code, vs.annotations].filter(Boolean).join(' | ');
          }
          if (vs.indication || vs.annotations || vs.technical_code) {
            hd.extracted_text = [hd.extracted_text, vs.indication, vs.technical_code, vs.annotations]
              .filter(Boolean)
              .join(' · ');
          }
        }
      }
    }

    // Treat genuine railway scenes cleanly (but don't turn a plain white/colored table badge into a fake railway signal!)
    const ocrLooksLikeCostOrInvoice =
      Boolean(ocrResult?.text) &&
      /\b(invoice|subtotal|grand\s*total|unit\s*price|qty|quantity|amount|rate|boq|estimate)\b/i.test(ocrResult!.text) &&
      !/\b(signal|aspect|interlocking|mast|track circuit|shunt)\b/i.test(`${filename} ${ocrResult!.text}`);
    if (cvResult.is_railway_signal_scene && !ocrLooksLikeCostOrInvoice) {
      signalAnalyses.push({
        page: 1,
        imageUrl,
        result: cvResult,
      });
    }

    // Fallback delimiter parser on raw OCR text if spatial column projection didn't already capture tables
    if (tables.length === 0 && ocrResult?.text) {
      const delimiterTables = detectTextTables(ocrResult.text, 1, 1);
      if (delimiterTables.length > 0) tables.push(...delimiterTables);
    }

    const summaryLines = [
      ocrResult?.text || '',
      cvResult.is_railway_signal_scene && !ocrLooksLikeCostOrInvoice ? cvResult.summary_description : '',
      vlmResult?.extracted_text || '',
      vlmResult?.summary || '',
    ].filter(Boolean);
    const activeHeads = signalAnalyses[0]?.result.heads || [];
    for (const h of activeHeads) {
      summaryLines.push(
        `Signal Head #${h.signal_head_number}: ID=${h.signal_id || 'UNREAD'}, Aspect=${h.visible_light_color}, Illumination=${h.illumination_status}, Type=${h.signal_type}, Confidence=${Math.round(h.confidence_score * 100)}%, Status=${h.verification_status}`
      );
    }

    const pageText = summaryLines.join('\n');
    const usedEngine = [
      ocrResult ? ocrResult.provider : '',
      activeHeads.length > 0 ? cvResult.provider : '',
      vlmResult ? vlmCfg.visionModel : '',
    ]
      .filter(Boolean)
      .join('+') || cvResult.provider;
    const textSymbols = extractDiagramSymbolsFromText(pageText);

    pages.push({
      page: 1,
      text: pageText,
      word_count: pageText.split(/\s+/).filter(Boolean).length,
      ocr_engine: usedEngine,
      image_path: previewPath,
      original_image_path: preservedPath,
      confidence: activeHeads[0]?.confidence_score ?? ocrResult?.confidence ?? 0.88,
    });

    diagrams.push({
      page_number: 1,
      filename: path.basename(preservedPath),
      url: imageUrl,
      provider: usedEngine,
      analysis: {
        diagram_type:
          signalAnalyses.length > 0
            ? 'railway_signal_vision'
            : tables.length > 0
              ? 'document_table_ocr'
              : textSymbols.length >= 2
                ? 'technical_diagram_ocr'
                : 'uploaded_image_inspection',
        confidence: activeHeads[0]?.confidence_score ?? ocrResult?.confidence ?? 0.85,
        description:
          vlmResult?.summary ||
          (tables.length > 0
            ? `Extracted ${tables.length} structured table(s) and ${pages[0].word_count} OCR words from image.`
            : cvResult.summary_description),
        symbols:
          activeHeads.length > 0
            ? activeHeads.map((h) => ({
                designator: h.signal_id || `HEAD-${h.signal_head_number}`,
                symbol_name: `${h.visible_light_color} (${h.illumination_status})`,
              }))
            : textSymbols,
        labels:
          cvResult.boards.length > 0
            ? cvResult.boards.map((b) => `${b.board_type} (${b.dominant_color})`)
            : layoutResult?.headings || [],
      },
    });
  } else if (ext === '.pdf') {
    const pdfRes = await parsePdfWithPdfJs(filePath, docOutDir, filename, pdfPassword);
    pages.push(...pdfRes.pages);
    tables.push(...pdfRes.tables);
    failedPages.push(...pdfRes.failedPages);

    for (const pg of pages) {
      const symbols = extractDiagramSymbolsFromText(pg.text);
      if (symbols.length >= 2) {
        diagrams.push({
          page_number: pg.page,
          filename: `page_${pg.page}.png`,
          url: `/outputs/doc_${documentId}/page_${pg.page}.png`,
          provider: 'local_schematic_symbol_parser',
          analysis: {
            diagram_type: 'railway_or_engineering_schematic',
            confidence: 0.88,
            description: `Detected ${symbols.length} technical/signalling designators on Page ${pg.page}.`,
            symbols,
            labels: symbols.map((s) => s.designator),
          },
        });
      }
    }
  } else if (ext === '.xlsx' || ext === '.xlsm' || ext === '.xls') {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    let pageNum = 1;
    let tableIdx = 1;
    wb.eachSheet((ws) => {
      const rowsMatrix: string[][] = [];
      ws.eachRow((row) => {
        const vals: string[] = [];
        for (let c = 1; c <= row.cellCount; c++) {
          const cell = row.getCell(c);
          const v = cell.result !== undefined ? cell.result : cell.text || cell.value || '';
          vals.push(String(v ?? '').trim());
        }
        if (vals.some(Boolean)) rowsMatrix.push(vals);
      });
      if (rowsMatrix.length > 0) {
        const headers = rowsMatrix[0].map((h, i) => h || `Column_${i + 1}`);
        const dataRows = rowsMatrix.slice(1).map((r) => {
          const pad = [...r];
          while (pad.length < headers.length) pad.push('');
          return pad.slice(0, headers.length);
        });
        if (dataRows.length > 0) {
          tables.push({
            page_number: pageNum,
            table_index: tableIdx++,
            title: ws.name,
            headers,
            rows: dataRows,
            extraction_method: 'exceljs_direct_reader',
            confidence: 0.99,
          });
        }
        const text = [headers.join(' | '), ...dataRows.map((r) => r.join(' | '))].join('\n');
        pages.push({
          page: pageNum++,
          text,
          word_count: text.split(/\s+/).length,
          ocr_engine: 'exceljs_direct_reader',
          confidence: 0.99,
        });
      }
    });
    for (const pg of pages) {
      const previewPath = path.join(docOutDir, `page_${pg.page}.png`);
      await renderTextPagePreviewPng(filename, pg.page, pg.text, previewPath);
      pg.image_path = previewPath;
    }
  } else if (ext === '.csv') {
    const raw = fs.readFileSync(filePath, 'utf8');
    const lines = raw.split(/\r?\n/).filter((l) => l.trim().length > 0);
    const delimiter = (lines[0] || '').includes(';') && !(lines[0] || '').includes(',') ? ';' : ',';
    const parsed = lines.map((l) => parseCsvLine(l, delimiter));
    if (parsed.length >= 2) {
      const headers = parsed[0].map((h, i) => h || `Column_${i + 1}`);
      const rows = parsed.slice(1).map((r) => {
        const pad = [...r];
        while (pad.length < headers.length) pad.push('');
        return pad.slice(0, headers.length);
      });
      tables.push({
        page_number: 1,
        table_index: 1,
        title: path.basename(filename, ext),
        headers,
        rows,
        extraction_method: 'csv_rfc4180_parser',
        confidence: 0.99,
      });
    }
    const previewPath = path.join(docOutDir, 'page_1.png');
    await renderTextPagePreviewPng(filename, 1, raw, previewPath);
    pages.push({
      page: 1,
      text: raw,
      word_count: raw.split(/\s+/).filter(Boolean).length,
      ocr_engine: 'csv_rfc4180_parser',
      image_path: previewPath,
      confidence: 0.99,
    });
  } else if (ext === '.docx') {
    const docxBuf = fs.readFileSync(filePath);
    const parsedDocx = parseDocxOoxmlBuffer(docxBuf);
    const previewPath = path.join(docOutDir, 'page_1.png');
    await renderTextPagePreviewPng(filename, 1, parsedDocx.fullText, previewPath);
    pages.push({
      page: 1,
      text: parsedDocx.fullText,
      word_count: parsedDocx.fullText.split(/\s+/).filter(Boolean).length,
      ocr_engine: 'ooxml_docx_zip_parser',
      image_path: previewPath,
      confidence: 0.97,
    });
    parsedDocx.tables.forEach((t, idx) => {
      tables.push({
        page_number: 1,
        table_index: idx + 1,
        title: `Word Table #${idx + 1}`,
        headers: t.headers,
        rows: t.rows,
        extraction_method: 'ooxml_docx_table_parser',
        confidence: 0.97,
      });
    });
    if (parsedDocx.tables.length === 0) {
      tables.push(...detectTextTables(parsedDocx.fullText, 1, 1));
    }
    const symbols = extractDiagramSymbolsFromText(parsedDocx.fullText);
    if (symbols.length >= 2) {
      diagrams.push({
        page_number: 1,
        filename: 'page_1.png',
        url: `/outputs/doc_${documentId}/page_1.png`,
        provider: 'local_schematic_symbol_parser',
        analysis: {
          diagram_type: 'railway_or_engineering_schematic',
          confidence: 0.87,
          description: `Extracted ${symbols.length} technical/signalling symbols from Word document.`,
          symbols,
          labels: symbols.map((s) => s.designator),
        },
      });
    }
  } else {
    // Plain text / fallback reader
    const raw = fs.readFileSync(filePath, 'utf8');
    const previewPath = path.join(docOutDir, 'page_1.png');
    await renderTextPagePreviewPng(filename, 1, raw, previewPath);
    pages.push({
      page: 1,
      text: raw,
      word_count: raw.split(/\s+/).filter(Boolean).length,
      ocr_engine: 'utf8_text_parser',
      image_path: previewPath,
      confidence: 0.96,
    });
    const textTables = detectTextTables(raw, 1, 1);
    tables.push(...textTables);
    const symbols = extractDiagramSymbolsFromText(raw);
    if (symbols.length >= 2) {
      diagrams.push({
        page_number: 1,
        filename: 'page_1.png',
        url: `/outputs/doc_${documentId}/page_1.png`,
        provider: 'local_schematic_symbol_parser',
        analysis: {
          diagram_type: 'railway_or_engineering_schematic',
          confidence: 0.87,
          description: `Extracted ${symbols.length} technical/signalling symbols from document text.`,
          symbols,
          labels: symbols.map((s) => s.designator),
        },
      });
    }
  }

  return {
    pages,
    tables,
    diagrams,
    signalAnalyses,
    failedPages,
    contentHash,
    keyValues,
    imageQuality,
    timings,
  };
}

function unfilterPngPredictor(raw: Buffer, width: number, channels: number): Buffer {
  const rowBytes = width * channels;
  const expected = (rowBytes + 1) * Math.floor(raw.length / (rowBytes + 1));
  if (raw.length < rowBytes + 1 || expected !== raw.length) {
    return raw;
  }
  const height = Math.floor(raw.length / (rowBytes + 1));
  const out = Buffer.alloc(height * rowBytes);
  const paeth = (a: number, b: number, c: number) => {
    const p = a + b - c;
    const pa = Math.abs(p - a);
    const pb = Math.abs(p - b);
    const pc = Math.abs(p - c);
    return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
  };
  for (let y = 0; y < height; y++) {
    const filterType = raw[y * (rowBytes + 1)];
    const srcOff = y * (rowBytes + 1) + 1;
    const dstOff = y * rowBytes;
    const prevOff = (y - 1) * rowBytes;
    for (let x = 0; x < rowBytes; x++) {
      const val = raw[srcOff + x];
      const left = x >= channels ? out[dstOff + x - channels] : 0;
      const up = y > 0 ? out[prevOff + x] : 0;
      const upLeft = y > 0 && x >= channels ? out[prevOff + x - channels] : 0;
      let decoded = val;
      if (filterType === 1) decoded = (val + left) & 0xff;
      else if (filterType === 2) decoded = (val + up) & 0xff;
      else if (filterType === 3) decoded = (val + ((left + up) >> 1)) & 0xff;
      else if (filterType === 4) decoded = (val + paeth(left, up, upLeft)) & 0xff;
      out[dstOff + x] = decoded;
    }
  }
  return out;
}

async function extractEmbeddedImagesFromPdfBytes(pdfBuf: Buffer): Promise<Buffer[]> {
  const images: Buffer[] = [];
  // 1. Scan for embedded JPEG streams (FF D8 FF ... FF D9)
  let pos = 0;
  while (pos < pdfBuf.length - 4 && images.length < 20) {
    const start = pdfBuf.indexOf(Buffer.from([0xff, 0xd8, 0xff]), pos);
    if (start === -1) break;
    const end = pdfBuf.indexOf(Buffer.from([0xff, 0xd9]), start + 3);
    if (end === -1) break;
    const slice = pdfBuf.subarray(start, end + 2);
    if (slice.length > 512) {
      images.push(Buffer.from(slice));
    }
    pos = end + 2;
  }

  // 2. Scan for embedded PNG streams
  pos = 0;
  const pngSig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const pngEnd = Buffer.from([0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82]);
  while (pos < pdfBuf.length - 16 && images.length < 20) {
    const start = pdfBuf.indexOf(pngSig, pos);
    if (start === -1) break;
    const end = pdfBuf.indexOf(pngEnd, start + 8);
    if (end === -1) break;
    const slice = pdfBuf.subarray(start, end + 8);
    if (slice.length > 256) {
      images.push(Buffer.from(slice));
    }
    pos = end + 8;
  }

  // 3. Extract FlateDecode raster Image XObjects (/Subtype /Image ... /Filter /FlateDecode)
  if (images.length === 0) {
    const latin = pdfBuf.toString('latin1');
    const objStreamRx = /<<([\s\S]{0,600}?)>>\s*stream(?:\r\n|\r|\n)/g;
    let m: RegExpExecArray | null;
    while ((m = objStreamRx.exec(latin)) !== null && images.length < 20) {
      const dict = m[1];
      if (!/\/Subtype\s*\/Image\b/i.test(dict) || !/\/FlateDecode\b/i.test(dict)) continue;
      const wMatch = /\/Width\s+(\d+)/.exec(dict);
      const hMatch = /\/Height\s+(\d+)/.exec(dict);
      if (!wMatch || !hMatch) continue;
      const width = Number(wMatch[1]);
      const height = Number(hMatch[1]);
      if (width < 24 || height < 24 || width > 12000 || height > 12000) continue;

      const streamStart = m.index + m[0].length;
      const endIdx = pdfBuf.indexOf('endstream', streamStart, 'latin1');
      if (endIdx === -1) continue;
      const lenMatch = /\/Length\s+(\d+)/.exec(dict);
      const declaredLen = lenMatch ? Number(lenMatch[1]) : endIdx - streamStart;
      const sliceLen = Math.min(endIdx - streamStart, Math.max(8, declaredLen));
      const compressed = pdfBuf.subarray(streamStart, streamStart + sliceLen);

      let inflated: Buffer | null = null;
      try {
        inflated = zlib.inflateSync(compressed);
      } catch {
        try {
          inflated = zlib.inflateRawSync(compressed);
        } catch {
          inflated = null;
        }
      }
      if (!inflated || inflated.length === 0) continue;

      const isGray = /\/DeviceGray\b/i.test(dict);
      const isRgb = /\/DeviceRGB\b/i.test(dict) || !isGray;
      const channels = isGray ? 1 : isRgb ? 3 : 3;
      const expectedRaw = width * height * channels;
      const expectedPred = (width * channels + 1) * height;
      let pixelBuf: Buffer | null = null;
      if (inflated.length === expectedRaw) {
        pixelBuf = inflated;
      } else if (inflated.length === expectedPred) {
        pixelBuf = unfilterPngPredictor(inflated, width, channels);
      } else if (inflated.length === width * height && channels === 3) {
        pixelBuf = inflated;
      }
      if (!pixelBuf) continue;
      const actualChannels = pixelBuf.length === width * height ? 1 : 3;
      try {
        const pngBuf = await sharp(pixelBuf, {
          raw: { width, height, channels: actualChannels as 1 | 3 },
        })
          .png()
          .toBuffer();
        images.push(pngBuf);
      } catch {
        // skip unsupported XObject format
      }
    }
  }

  return images;
}
