import path from 'node:path';
import sharp from 'sharp';
import { createWorker, PSM, type Worker } from 'tesseract.js';
import type { ExtractedTableRecord } from './store.ts';
import { cleanBusinessText, isTechnicalMetadataHeader } from './dataCleaner.ts';

export interface OcrBBox {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export interface OcrWordItem {
  text: string;
  confidence: number;
  bbox: OcrBBox;
}

export interface OcrLineItem {
  text: string;
  confidence: number;
  bbox: OcrBBox;
  words: OcrWordItem[];
}

export interface ImageQualityReport {
  original_width: number;
  original_height: number;
  processed_width: number;
  processed_height: number;
  scale_factor: number;
  is_low_resolution: boolean;
  is_blurry: boolean;
  brightness_mean: number;
  contrast_spread: number;
  sharpness_score: number;
  skew_angle_deg?: number;
  orientation_deg?: number;
  warnings: string[];
  preprocessing_ms: number;
}

export interface PreprocessedImageResult {
  ocrBuffer: Buffer;
  quality: ImageQualityReport;
}

export interface OcrExtractionResult {
  text: string;
  confidence: number;
  words: OcrWordItem[];
  lines: OcrLineItem[];
  quality: ImageQualityReport;
  ocr_ms: number;
  provider: string;
}

export interface LayoutAnalysisResult {
  title: string;
  headings: string[];
  footnotes: string[];
  key_values: Array<{ key: string; value: string; bbox: OcrBBox; confidence: number }>;
  tables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[];
  signal_labels: Array<{ label: string; bbox: OcrBBox; confidence: number }>;
  table_reconstruction_ms: number;
}

let ocrWorkerPromise: Promise<Worker> | null = null;
let ocrMutex: Promise<unknown> = Promise.resolve();
let ocrInFlight = 0;
let ocrIdleTimer: ReturnType<typeof setTimeout> | null = null;

const IS_TEST_CONTEXT = Boolean(
  process.env.NODE_TEST_CONTEXT ||
    process.argv.some((a) => /--test|\.test\./i.test(a))
);

function scheduleOcrIdleCleanup(): void {
  if (ocrIdleTimer) {
    clearTimeout(ocrIdleTimer);
    ocrIdleTimer = null;
  }
  const idleMs = IS_TEST_CONTEXT ? 450 : 120_000;
  ocrIdleTimer = setTimeout(() => {
    ocrIdleTimer = null;
    if (ocrInFlight === 0) {
      void terminateOcrWorker();
    }
  }, idleMs);
  if (!IS_TEST_CONTEXT && typeof ocrIdleTimer.unref === 'function') {
    ocrIdleTimer.unref();
  }
}

function withOcrLock<T>(task: () => Promise<T>): Promise<T> {
  if (ocrIdleTimer) {
    clearTimeout(ocrIdleTimer);
    ocrIdleTimer = null;
  }
  ocrInFlight += 1;
  const prev = ocrMutex;
  let release!: () => void;
  const gate = new Promise<void>((resolve) => {
    release = resolve;
  });
  ocrMutex = prev.then(() => gate, () => gate);
  return prev.then(task, task).finally(() => {
    release();
    ocrInFlight = Math.max(0, ocrInFlight - 1);
    if (ocrInFlight === 0) {
      scheduleOcrIdleCleanup();
    }
  });
}

async function getOcrWorker(): Promise<Worker> {
  if (!ocrWorkerPromise) {
    const localLangDir = path.resolve(process.cwd(), 'node_modules/@tesseract.js-data/eng/4.0.0');
    ocrWorkerPromise = createWorker('eng', 1, {
      langPath: localLangDir,
      gzip: true,
      cacheMethod: 'none',
      logger: () => {},
    })
      .then(async (w) => {
        await w.setParameters({
          tessedit_pageseg_mode: PSM.AUTO,
          preserve_interword_spaces: '1',
          user_defined_dpi: '300',
        });
        return w;
      })
      .catch((err) => {
        ocrWorkerPromise = null;
        throw err;
      });
  }
  return ocrWorkerPromise;
}

export async function terminateOcrWorker(): Promise<void> {
  if (ocrIdleTimer) {
    clearTimeout(ocrIdleTimer);
    ocrIdleTimer = null;
  }
  if (!ocrWorkerPromise) return;
  const pending = ocrWorkerPromise;
  ocrWorkerPromise = null;
  try {
    const w = await pending;
    await w.terminate();
  } catch {
    // ignore shutdown cleanup errors
  }
}

/**
 * Estimates slight page skew angle (in degrees, within [-7, +7]) via horizontal
 * dark-pixel projection profile variance on a downsampled grayscale image.
 */
function estimateSkewAngleDeg(
  graySample: Buffer,
  width: number,
  height: number,
  brightnessMean: number
): number {
  const threshold = Math.max(40, Math.min(200, brightnessMean * 0.78));
  const darkCoords: Array<{ x: number; y: number }> = [];
  const cx = width / 2;
  const cy = height / 2;
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (graySample[y * width + x] < threshold) {
        darkCoords.push({ x: x - cx, y: y - cy });
      }
    }
  }
  if (darkCoords.length < 30 || darkCoords.length > width * height * 0.65) {
    return 0;
  }

  const candidateAngles = [-6, -4.5, -3, -2, -1.5, -1, 0, 1, 1.5, 2, 3, 4.5, 6];
  const binsLen = height * 3;
  const shift = Math.floor(binsLen / 2);
  let zeroScore = 0;
  let bestAngle = 0;
  let bestScore = -1;

  for (const deg of candidateAngles) {
    const rad = (deg * Math.PI) / 180;
    const sinA = Math.sin(rad);
    const cosA = Math.cos(rad);
    const bins = new Int32Array(binsLen);
    for (let i = 0; i < darkCoords.length; i++) {
      const p = darkCoords[i];
      const yRot = Math.round(p.x * sinA + p.y * cosA) + shift;
      if (yRot >= 0 && yRot < binsLen) {
        bins[yRot] += 1;
      }
    }
    let energy = 0;
    for (let b = 0; b < binsLen; b++) {
      const c = bins[b];
      if (c > 0) energy += c * c;
    }
    if (deg === 0) zeroScore = energy;
    if (energy > bestScore) {
      bestScore = energy;
      bestAngle = deg;
    }
  }

  // Require meaningful improvement (>= 8%) over 0 deg so straight text is never falsely rotated
  if (bestAngle !== 0 && zeroScore > 0 && bestScore < zeroScore * 1.08) {
    return 0;
  }
  return bestAngle;
}

/**
 * Step 1: Image Preprocessing (auto-orientation, deskew, quality & blur diagnostics,
 * contrast normalization, denoising, sharpening, and adaptive upscaling).
 * Never mutates the preserved original file on disk.
 */
export async function preprocessImageForOcr(
  input: string | Buffer,
  forcedOrientationDeg = 0
): Promise<PreprocessedImageResult> {
  const t0 = performance.now();
  let basePipe = sharp(input).rotate();
  if (forcedOrientationDeg && forcedOrientationDeg % 360 !== 0) {
    basePipe = basePipe.rotate(forcedOrientationDeg, { background: '#FFFFFF' });
  }
  const orientedBuffer = await basePipe.png().toBuffer();
  const meta = await sharp(orientedBuffer).metadata();
  const origW = Math.max(1, meta.width || 640);
  const origH = Math.max(1, meta.height || 480);

  // Measure luminance mean, contrast spread, edge gradient sharpness, and skew
  const sampleW = Math.min(280, origW);
  const sampleH = Math.max(16, Math.round((origH / origW) * sampleW));
  const { data: graySample } = await sharp(orientedBuffer)
    .resize(sampleW, sampleH, { fit: 'fill' })
    .grayscale()
    .raw()
    .toBuffer({ resolveWithObject: true });

  let sumLum = 0;
  let minLum = 255;
  let maxLum = 0;
  let gradEnergy = 0;
  let gradCount = 0;
  for (let y = 0; y < sampleH; y++) {
    for (let x = 0; x < sampleW; x++) {
      const idx = y * sampleW + x;
      const v = graySample[idx];
      sumLum += v;
      if (v < minLum) minLum = v;
      if (v > maxLum) maxLum = v;
      if (x > 0 && y > 0) {
        const dx = Math.abs(v - graySample[idx - 1]);
        const dy = Math.abs(v - graySample[idx - sampleW]);
        gradEnergy += dx + dy;
        gradCount += 1;
      }
    }
  }
  const brightnessMean = Number((sumLum / Math.max(1, sampleW * sampleH)).toFixed(1));
  const contrastSpread = maxLum - minLum;
  const sharpnessScore = Number((gradEnergy / Math.max(1, gradCount)).toFixed(2));
  const isLowRes = origW < 500 || origH < 320;
  const isBlurry = sharpnessScore < 4.5 && contrastSpread > 25;
  const skewAngleDeg = estimateSkewAngleDeg(graySample, sampleW, sampleH, brightnessMean);

  const warnings: string[] = [];
  if (isLowRes) {
    warnings.push(`Low-resolution image (${origW}x${origH}px); upscaled for OCR accuracy.`);
  }
  if (isBlurry) {
    warnings.push(`Soft/blurry focus detected (edge score ${sharpnessScore}); sharpening filter applied.`);
  }
  if (contrastSpread < 45 && contrastSpread > 0) {
    warnings.push(`Low contrast detected (range ${contrastSpread}); histogram normalization applied.`);
  }
  if (skewAngleDeg !== 0) {
    warnings.push(`Document skew detected (~${skewAngleDeg > 0 ? '+' : ''}${skewAngleDeg} deg); deskew applied.`);
  }
  if (forcedOrientationDeg) {
    warnings.push(`Visual orientation corrected by ${forcedOrientationDeg} deg for legible OCR.`);
  }

  // Adaptive scale for reliable Tesseract glyph recognition (target min width ~1400px for small docs/crops)
  let scaleFactor = 1;
  if (origW < 900) {
    scaleFactor = Math.min(3, Math.max(1.5, Number((1400 / origW).toFixed(2))));
  } else if (origW < 1300) {
    scaleFactor = 1.5;
  }
  const procW = Math.round(origW * scaleFactor);
  const procH = Math.round(origH * scaleFactor);

  // Enhance contrast, deskew if tilted, lightly denoise after upscaling, grayscale, sharpen
  let pipeline = sharp(orientedBuffer)
    .flatten({ background: '#FFFFFF' })
    .grayscale()
    .normalize();

  if (skewAngleDeg !== 0) {
    pipeline = pipeline.rotate(skewAngleDeg, { background: '#FFFFFF' });
  }
  if (scaleFactor > 1.05) {
    pipeline = pipeline.resize(procW, procH, { kernel: 'lanczos3' });
  }
  if (brightnessMean < 110) {
    pipeline = pipeline.gamma(1.35);
  }
  if (scaleFactor >= 1.4 && (isBlurry || contrastSpread < 110)) {
    pipeline = pipeline.median(3);
  }
  if (isBlurry || isLowRes || contrastSpread < 90) {
    pipeline = pipeline.sharpen({ sigma: 1.0, m1: 0.7, m2: 1.3 });
  }
  const ocrBuffer = await pipeline.png().toBuffer();

  return {
    ocrBuffer,
    quality: {
      original_width: origW,
      original_height: origH,
      processed_width: procW,
      processed_height: procH,
      scale_factor: scaleFactor,
      is_low_resolution: isLowRes,
      is_blurry: isBlurry,
      brightness_mean: brightnessMean,
      contrast_spread: contrastSpread,
      sharpness_score: sharpnessScore,
      skew_angle_deg: skewAngleDeg,
      orientation_deg: forcedOrientationDeg,
      warnings,
      preprocessing_ms: Number((performance.now() - t0).toFixed(2)),
    },
  };
}

function buildOcrExtractionFromRec(
  rec: any,
  prep: PreprocessedImageResult,
  t0: number
): OcrExtractionResult {
  const invScale = 1 / Math.max(0.1, prep.quality.scale_factor);
  const words: OcrWordItem[] = [];
  const lines: OcrLineItem[] = [];
  const blocks = rec?.data?.blocks || [];

  for (const blk of blocks) {
    for (const para of blk.paragraphs || []) {
      for (const line of para.lines || []) {
        const cleanLineText = String(line.text || '').replace(/\s+/g, ' ').trim();
        if (!cleanLineText) continue;
        const lineWords: OcrWordItem[] = [];
        for (const w of line.words || []) {
          const wt = String(w.text || '').trim();
          if (!wt) continue;
          const item: OcrWordItem = {
            text: wt,
            confidence: Number(((w.confidence || 0) / 100).toFixed(3)),
            bbox: {
              x0: Math.round((w.bbox?.x0 ?? 0) * invScale),
              y0: Math.round((w.bbox?.y0 ?? 0) * invScale),
              x1: Math.round((w.bbox?.x1 ?? 0) * invScale),
              y1: Math.round((w.bbox?.y1 ?? 0) * invScale),
            },
          };
          words.push(item);
          lineWords.push(item);
        }
        lines.push({
          text: cleanLineText,
          confidence: Number(((line.confidence || 0) / 100).toFixed(3)),
          bbox: {
            x0: Math.round((line.bbox?.x0 ?? 0) * invScale),
            y0: Math.round((line.bbox?.y0 ?? 0) * invScale),
            x1: Math.round((line.bbox?.x1 ?? 0) * invScale),
            y1: Math.round((line.bbox?.y1 ?? 0) * invScale),
          },
          words: lineWords,
        });
      }
    }
  }

  const rawText = String(rec?.data?.text || '')
    .split(/\r?\n/)
    .map((l) => l.trimEnd())
    .filter((l) => l.trim().length > 0)
    .join('\n');

  const confRaw = Number(rec?.data?.confidence || 0);
  const confidence = Number(Math.max(0.15, Math.min(0.99, confRaw / 100)).toFixed(3));

  return {
    text: rawText,
    confidence,
    words,
    lines,
    quality: prep.quality,
    ocr_ms: Number((performance.now() - t0).toFixed(2)),
    provider: 'tesseract_js_local_eng',
  };
}

function scoreOcrReadability(res: OcrExtractionResult): number {
  const realWords = res.words.filter(
    (w) => /[a-zA-Z0-9]{2,}/.test(w.text) && !/[^\x20-\x7E]/.test(w.text) && w.confidence >= 0.35
  );
  const junkWords = res.words.filter((w) => /[^\x20-\x7E]/.test(w.text));
  return Math.max(0, realWords.length * (0.6 + res.confidence) + res.confidence * 2 - junkWords.length * 1.5);
}

async function recognizeWithRecovery(ocrBuffer: Buffer) {
  return withOcrLock(async () => {
    const worker = await getOcrWorker();
    try {
      return await worker.recognize(ocrBuffer, {}, { blocks: true, text: true, tsv: false });
    } catch (err) {
      await terminateOcrWorker();
      throw err;
    }
  });
}

/**
 * Step 3: Local Offline OCR Extraction with Bounding Boxes (tesseract.js + @tesseract.js-data/eng)
 * Automatically checks 90°/180°/270° visual orientation if initial 0° pass yields low readability.
 */
export async function runLocalOcrOnImage(input: string | Buffer): Promise<OcrExtractionResult> {
  const tStart = performance.now();
  const prep0 = await preprocessImageForOcr(input, 0);
  const rec0 = await recognizeWithRecovery(prep0.ocrBuffer);
  let bestResult = buildOcrExtractionFromRec(rec0, prep0, tStart);
  let bestScore = scoreOcrReadability(bestResult);

  const meaningfulWords0 = bestResult.words.filter(
    (w) => /[a-zA-Z0-9]{2,}/.test(w.text) && !/[^\x20-\x7E]/.test(w.text)
  ).length;
  const needsOrientationProbe =
    bestResult.words.length === 0 ||
    meaningfulWords0 === 0 ||
    (meaningfulWords0 < 4 && bestResult.confidence < 0.72) ||
    (bestResult.confidence < 0.58 && meaningfulWords0 < 12);

  if (needsOrientationProbe) {
    for (const deg of [90, 270, 180]) {
      const prepRot = await preprocessImageForOcr(input, deg);
      const recRot = await recognizeWithRecovery(prepRot.ocrBuffer);
      const cand = buildOcrExtractionFromRec(recRot, prepRot, tStart);
      const candScore = scoreOcrReadability(cand);
      if (candScore > bestScore * 1.35 && cand.words.length >= 2) {
        bestResult = cand;
        bestScore = candScore;
        if (cand.confidence >= 0.78 && cand.words.length >= 5) {
          break;
        }
      }
    }
  }

  bestResult.ocr_ms = Number((performance.now() - tStart).toFixed(2));
  return bestResult;
}

const TABLE_HEADER_KEYWORDS =
  /\b(item|sl\.?\s*no|s\.?\s*no|code|sku|part|description|particulars|spec|unit|uom|qty|quantity|rate|price|amount|tax|gst|vat|total|subtotal|signal|aspect|status|location|direction|confidence|remarks|date|ref)\b/i;

const FOOTER_ROW_RX = /^(sub\s*total|subtotal|tax|gst|vat|cgst|sgst|discount|grand\s*total|total\s*(due|amount)?)\b/i;

function isLikelyNumericOrCodeToken(tok: string): boolean {
  const t = tok.trim();
  return /^[$€£₹]?\s*-?\d[\d,]*(?:\.\d+)?%?$/.test(t) || /^[A-Z]{1,4}[-_]?\d{1,5}[A-Z]?$/i.test(t);
}

/**
 * Steps 2 & 5: Layout Detection + Spatial Bounding-Box Table Reconstruction
 * Groups OCR words by horizontal baseline and vertical column gutters so irregular
 * tables, multi-line descriptions, and key-value headers reconstruct without shifting.
 */
export function reconstructLayoutAndTablesFromOcr(params: {
  ocr: OcrExtractionResult;
  pageNumber?: number;
  startTableIdx?: number;
}): LayoutAnalysisResult {
  const t0 = performance.now();
  const { ocr, pageNumber = 1, startTableIdx = 1 } = params;
  const lines = ocr.lines;

  if (lines.length === 0) {
    return {
      title: '',
      headings: [],
      footnotes: [],
      key_values: [],
      tables: [],
      signal_labels: [],
      table_reconstruction_ms: Number((performance.now() - t0).toFixed(2)),
    };
  }

  // Compute median character width & line height
  const wordHeights = ocr.words.map((w) => Math.max(8, w.bbox.y1 - w.bbox.y0)).sort((a, b) => a - b);
  const medianH = wordHeights[Math.floor(wordHeights.length / 2)] || 14;
  const charWidths = ocr.words
    .filter((w) => w.text.length >= 2)
    .map((w) => (w.bbox.x1 - w.bbox.x0) / w.text.length)
    .sort((a, b) => a - b);
  const medianCharW = charWidths[Math.floor(charWidths.length / 2)] || medianH * 0.55;
  const cellSplitGap = Math.max(medianCharW * 2.1, medianH * 0.95);

  // Merge words across the same visual baseline row (handles column cells Tesseract split across lines)
  const visualRows: Array<{
    cy: number;
    y0: number;
    y1: number;
    words: OcrWordItem[];
    cells: Array<{ text: string; x0: number; x1: number; confidence: number }>;
    rawText: string;
  }> = [];

  const sortedWords = [...ocr.words].sort((a, b) => a.bbox.y0 - b.bbox.y0 || a.bbox.x0 - b.bbox.x0);
  for (const w of sortedWords) {
    const cy = (w.bbox.y0 + w.bbox.y1) / 2;
    let row = visualRows.find((r) => Math.abs(r.cy - cy) <= medianH * 0.62);
    if (!row) {
      row = {
        cy,
        y0: w.bbox.y0,
        y1: w.bbox.y1,
        words: [],
        cells: [],
        rawText: '',
      };
      visualRows.push(row);
    }
    row.words.push(w);
    row.y0 = Math.min(row.y0, w.bbox.y0);
    row.y1 = Math.max(row.y1, w.bbox.y1);
    row.cy = row.words.reduce((s, x) => s + (x.bbox.y0 + x.bbox.y1) / 2, 0) / row.words.length;
  }
  visualRows.sort((a, b) => a.cy - b.cy);

  for (const row of visualRows) {
    row.words.sort((a, b) => a.bbox.x0 - b.bbox.x0);
    const cells: Array<{ text: string; x0: number; x1: number; confs: number[] }> = [];
    for (const w of row.words) {
      const prev = cells[cells.length - 1];
      const gap = prev ? w.bbox.x0 - prev.x1 : Infinity;
      if (prev && gap <= cellSplitGap && !w.text.includes('|')) {
        prev.text = `${prev.text} ${w.text}`.trim();
        prev.x1 = Math.max(prev.x1, w.bbox.x1);
        prev.confs.push(w.confidence);
      } else {
        const cleaned = w.text.replace(/^\|+|\|+$/g, '').trim();
        if (cleaned) {
          cells.push({
            text: cleaned,
            x0: w.bbox.x0,
            x1: w.bbox.x1,
            confs: [w.confidence],
          });
        }
      }
    }
    row.cells = cells.map((c) => ({
      text: c.text,
      x0: c.x0,
      x1: c.x1,
      confidence: c.confs.reduce((s, n) => s + n, 0) / Math.max(1, c.confs.length),
    }));
    row.rawText = row.cells.map((c) => c.text).join('  ');
  }

  // Signal / technical labels detection (handles single tokens like SIG-101, OCR I/1/l variants, or two-token pairs like SIG 204)
  const signalLabels: Array<{ label: string; bbox: OcrBBox; confidence: number }> = [];
  const normalizeSignalToken = (tok: string): string =>
    tok.replace(/^S[I1l|]{1,2}G(?=[-_]?\d)/i, 'SIG');
  const SINGLE_SIG_RX = /^(?:SIG|SIGMA|S|H|D|SH|ADV|STR|CO|IB|G|RT|JN|TC|AXC|PT|RLY)[-_]?\d{1,4}[A-Z]?$/i;
  const PREFIX_SIG_RX = /^(?:SIG|S|H|D|SH|ADV|STR|CO|IB|G|RT|JN|TC|AXC|PT|RLY)[-_]?$/i;
  for (const row of visualRows) {
    for (let wi = 0; wi < row.words.length; wi++) {
      const w = row.words[wi];
      const rawClean = w.text.replace(/^[(["']+|[,.;:)\]"']+$/g, '').trim();
      const cleanW = normalizeSignalToken(rawClean);
      if (SINGLE_SIG_RX.test(cleanW)) {
        signalLabels.push({
          label: cleanW.replace(/\s+/g, '-').toUpperCase(),
          bbox: w.bbox,
          confidence: w.confidence,
        });
        continue;
      }
      if (PREFIX_SIG_RX.test(cleanW) && wi + 1 < row.words.length) {
        const nextW = row.words[wi + 1];
        const cleanNext = nextW.text.replace(/^[(["']+|[,.;:)\]"']+$/g, '').trim();
        const horizGap = nextW.bbox.x0 - w.bbox.x1;
        if (/^\d{1,4}[A-Z]?$/i.test(cleanNext) && horizGap <= medianCharW * 2.5) {
          const prefix = cleanW.replace(/[-_]+$/, '');
          signalLabels.push({
            label: `${prefix}-${cleanNext}`.toUpperCase(),
            bbox: {
              x0: Math.min(w.bbox.x0, nextW.bbox.x0),
              y0: Math.min(w.bbox.y0, nextW.bbox.y0),
              x1: Math.max(w.bbox.x1, nextW.bbox.x1),
              y1: Math.max(w.bbox.y1, nextW.bbox.y1),
            },
            confidence: Math.min(w.confidence, nextW.confidence),
          });
          wi += 1;
        }
      }
    }
  }

  // Detect title, headings, key-values, and multi-column table blocks
  const headings: string[] = [];
  const footnotes: string[] = [];
  const keyValues: Array<{ key: string; value: string; bbox: OcrBBox; confidence: number }> = [];
  let title = '';

  const imgH = ocr.quality.processed_height / Math.max(0.1, ocr.quality.scale_factor);
  for (let i = 0; i < visualRows.length; i++) {
    const r = visualRows[i];
    const rowText = r.cells.map((c) => c.text).join(' ').trim();
    if (!rowText) continue;
    const avgHeight = r.y1 - r.y0;
    if (i === 0 && r.cells.length <= 2 && rowText.length <= 90 && !/:/.test(rowText)) {
      title = rowText;
      headings.push(rowText);
      continue;
    }
    if (r.y0 > imgH * 0.88 && /^(note|footnote|page\s+\d+|terms|\*)/i.test(rowText)) {
      footnotes.push(rowText);
      continue;
    }
    if (r.cells.length === 1 && avgHeight > medianH * 1.18 && rowText.length <= 80 && !TABLE_HEADER_KEYWORDS.test(rowText)) {
      headings.push(rowText);
    }

    // Explicit Key: Value pattern or 2-cell label-value pair outside multi-column tables
    const kvColon = /^([A-Za-z][A-Za-z0-9\s/_#()-]{1,36}?)\s*:\s*(.+)$/.exec(rowText);
    if (kvColon && r.cells.length <= 2) {
      const cleanKey = cleanBusinessText(kvColon[1]).text;
      const cleanVal = cleanBusinessText(kvColon[2]).text;
      if (cleanKey && cleanVal && !isTechnicalMetadataHeader(cleanKey)) {
        keyValues.push({
          key: cleanKey,
          value: cleanVal,
          bbox: {
            x0: r.cells[0]?.x0 ?? 0,
            y0: r.y0,
            x1: r.cells[r.cells.length - 1]?.x1 ?? 0,
            y1: r.y1,
          },
          confidence: r.cells.reduce((s, c) => s + c.confidence, 0) / Math.max(1, r.cells.length),
        });
      }
    }
  }

  // Identify contiguous table regions (rows with >= 3 cells or matching a column header row)
  const tables: Omit<ExtractedTableRecord, 'id' | 'document_id'>[] = [];
  let tableIdx = startTableIdx;
  let i = 0;
  while (i < visualRows.length) {
    const row = visualRows[i];
    const joined = row.cells.map((c) => c.text).join(' ');
    const looksLikeHeader = row.cells.length >= 2 && TABLE_HEADER_KEYWORDS.test(joined);
    const looksTabular = row.cells.length >= 3 || looksLikeHeader;
    if (!looksTabular) {
      i += 1;
      continue;
    }

    // Collect contiguous table rows (allow continuation lines that align within table X span)
    const tableStart = i;
    const regionRows = [row];
    const minX = Math.min(...row.cells.map((c) => c.x0));
    const maxX = Math.max(...row.cells.map((c) => c.x1));
    i += 1;

    while (i < visualRows.length) {
      const next = visualRows[i];
      const nextJoined = next.cells.map((c) => c.text).join(' ').trim();
      const yGap = next.y0 - visualRows[i - 1].y1;
      if (yGap > medianH * 3.8 && next.cells.length < 2) break;
      if (FOOTER_ROW_RX.test(nextJoined) && next.cells.length <= 3) {
        // Capture footer subtotal/total as key-value instead of polluting line-item table rows
        const mFooter = /^(sub\s*total|subtotal|tax|gst|vat|grand\s*total|total(?:\s+due)?)\s*[:\-]?\s*(.+)$/i.exec(nextJoined);
        if (mFooter && next.cells.length >= 2) {
          keyValues.push({
            key: mFooter[1].trim(),
            value: next.cells[next.cells.length - 1].text.trim(),
            bbox: { x0: next.cells[0].x0, y0: next.y0, x1: next.cells[next.cells.length - 1].x1, y1: next.y1 },
            confidence: next.cells[next.cells.length - 1].confidence,
          });
        }
        i += 1;
        if (/grand\s*total/i.test(nextJoined)) break;
        continue;
      }

      const overlapsSpan =
        next.cells.length >= 1 &&
        next.cells[0].x0 >= minX - medianH * 2 &&
        next.cells[next.cells.length - 1].x1 <= maxX + medianH * 4;

      if (next.cells.length >= 2 || (overlapsSpan && regionRows.length >= 1 && next.cells.length === 1 && !/^(note|terms|page)/i.test(nextJoined))) {
        regionRows.push(next);
        i += 1;
      } else {
        break;
      }
    }

    if (regionRows.length < 2) {
      i = tableStart + 1;
      continue;
    }

    // Choose header row (first row with keyword match inside top 2 rows, else row 0)
    let hdrPos = 0;
    if (
      regionRows.length >= 2 &&
      !TABLE_HEADER_KEYWORDS.test(regionRows[0].cells.map((c) => c.text).join(' ')) &&
      TABLE_HEADER_KEYWORDS.test(regionRows[1].cells.map((c) => c.text).join(' '))
    ) {
      hdrPos = 1;
    }
    const headerRow = regionRows[hdrPos];
    if (headerRow.cells.length < 2) continue;

    // Build column intervals anchored cleanly to header cell centers & spans
    const colAnchors = headerRow.cells.map((c, idx) => {
      const prevEnd = idx > 0 ? headerRow.cells[idx - 1].x1 : 0;
      const nextStart = idx + 1 < headerRow.cells.length ? headerRow.cells[idx + 1].x0 : Infinity;
      const leftBound = idx === 0 ? 0 : (prevEnd + c.x0) / 2 - medianCharW;
      const rightBound = idx + 1 === headerRow.cells.length ? Infinity : (c.x1 + nextStart) / 2 + medianCharW;
      return {
        header: c.text,
        cx: (c.x0 + c.x1) / 2,
        x0: c.x0,
        x1: c.x1,
        leftBound,
        rightBound,
      };
    });

    const headers = colAnchors.map((ca, idx) => ca.header.trim() || `Column_${idx + 1}`);
    const headerSig = headers.map((h) => h.toLowerCase()).join('|');
    const matrix: string[][] = [];
    const descColIdx = headers.findIndex((h) => /\b(description|particulars|item\s*name|spec|notes)\b/i.test(h));

    for (let r = hdrPos + 1; r < regionRows.length; r++) {
      const rr = regionRows[r];
      const rowCells = new Array<string>(headers.length).fill('');
      for (const cell of rr.cells) {
        const cellCx = (cell.x0 + cell.x1) / 2;
        // Find best matching column by bounding overlap or nearest center
        let bestCol = 0;
        let bestScore = -Infinity;
        for (let c = 0; c < colAnchors.length; c++) {
          const anch = colAnchors[c];
          const overlap = Math.max(0, Math.min(cell.x1, anch.x1 + medianH) - Math.max(cell.x0, anch.x0 - medianH));
          const inBand = cellCx >= anch.leftBound && cellCx <= anch.rightBound ? 200 : 0;
          const distPenalty = Math.abs(cellCx - anch.cx);
          const sc = overlap * 3 + inBand - distPenalty;
          if (sc > bestScore) {
            bestScore = sc;
            bestCol = c;
          }
        }
        rowCells[bestCol] = rowCells[bestCol] ? `${rowCells[bestCol]} ${cell.text}`.trim() : cell.text;
      }

      // Skip repeated headers (e.g., mid-table header repeat)
      if (rowCells.map((v) => v.trim().toLowerCase()).join('|') === headerSig) {
        continue;
      }

      // Merge multi-line continuation rows (only description/text column filled, numeric cols blank)
      const nonEmptyIndices = rowCells.map((v, idx) => (v.trim() ? idx : -1)).filter((idx) => idx >= 0);
      const hasAnyNumeric = nonEmptyIndices.some((idx) => isLikelyNumericOrCodeToken(rowCells[idx]));
      if (
        matrix.length > 0 &&
        nonEmptyIndices.length === 1 &&
        !hasAnyNumeric &&
        (descColIdx >= 0 ? nonEmptyIndices[0] === descColIdx || nonEmptyIndices[0] <= 2 : nonEmptyIndices[0] <= 2)
      ) {
        const targetCol = descColIdx >= 0 ? descColIdx : nonEmptyIndices[0];
        const prevRow = matrix[matrix.length - 1];
        prevRow[targetCol] = `${prevRow[targetCol]} ${rowCells[nonEmptyIndices[0]]}`.trim();
        continue;
      }

      if (rowCells.some((v) => v.trim())) {
        matrix.push(rowCells);
      }
    }

    if (matrix.length > 0) {
      tables.push({
        page_number: pageNumber,
        table_index: tableIdx++,
        title: title && tableIdx === startTableIdx + 1 ? `${title} (Table)` : `OCR Spatial Table #${tableIdx - 1}`,
        headers,
        rows: matrix,
        extraction_method: 'ocr_spatial_column_projection',
        confidence: ocr.confidence,
      });
    }
  }

  return {
    title,
    headings,
    footnotes,
    key_values: keyValues,
    tables,
    signal_labels: signalLabels,
    table_reconstruction_ms: Number((performance.now() - t0).toFixed(2)),
  };
}
