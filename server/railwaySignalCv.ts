import path from 'node:path';
import sharp from 'sharp';
import type { DetectedBoard, DetectedLens } from './store.ts';

export interface SignalHeadObservation {
  signal_head_number: number;
  signal_id: string;
  signal_type: string;
  visible_light_color: string;
  illumination_status: 'ILLUMINATED' | 'UNLIT' | 'PARTIAL_GLARE' | 'UNKNOWN';
  light_position: string;
  number_of_visible_aspects: number;
  confidence_score: number;
  verification_status: 'REVIEW_REQUIRED';
  extracted_text: string;
  location?: string;
  direction?: string;
  remarks?: string;
  bbox: { x: number; y: number; w: number; h: number };
  detected_lenses: DetectedLens[];
  detected_boards: DetectedBoard[];
  safety_notice: string;
}

export interface SignalImageAnalysisResult {
  image_width: number;
  image_height: number;
  processing_ms: number;
  is_railway_signal_scene: boolean;
  heads: SignalHeadObservation[];
  boards: DetectedBoard[];
  summary_description: string;
  provider: 'local_cv_hsv_sharp';
}

const SAFETY_NOTICE =
  'Observation only (local CV model). Human verification (REVIEW_REQUIRED) is mandatory; never rely on automated vision output for train movement authority.';

type LampClass = 'RED' | 'YELLOW' | 'GREEN' | 'BLUE' | 'WHITE';

interface ComponentBlob {
  color: LampClass;
  area: number;
  minX: number;
  maxX: number;
  minY: number;
  maxY: number;
  cx: number;
  cy: number;
  sumS: number;
  sumV: number;
  maxV: number;
  blownWhitePixels: number;
}

function rgbToHsv(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const d = max - min;

  let h = 0;
  if (d !== 0) {
    if (max === rn) {
      h = 60 * (((gn - bn) / d) % 6);
    } else if (max === gn) {
      h = 60 * ((bn - rn) / d + 2);
    } else {
      h = 60 * ((rn - gn) / d + 4);
    }
  }
  if (h < 0) h += 360;
  const s = max === 0 ? 0 : d / max;
  const v = max;
  return [h, s, v];
}

function classifyPixelColor(h: number, s: number, v: number): LampClass | null {
  if (v < 0.24) return null;
  if (s >= 0.42 && v >= 0.34) {
    if (h <= 17 || h >= 340) return 'RED';
    if (h >= 20 && h <= 62) return 'YELLOW';
    if (h >= 78 && h <= 178) return 'GREEN';
    if (h >= 195 && h <= 255) return 'BLUE';
  }
  if (s <= 0.16 && v >= 0.90) {
    return 'WHITE';
  }
  return null;
}

function sampleRingLuminance(
  lum: Float32Array,
  w: number,
  h: number,
  cx: number,
  cy: number,
  rInner: number,
  rOuter: number
): number {
  let sum = 0;
  let count = 0;
  const x0 = Math.max(0, Math.floor(cx - rOuter));
  const x1 = Math.min(w - 1, Math.ceil(cx + rOuter));
  const y0 = Math.max(0, Math.floor(cy - rOuter));
  const y1 = Math.min(h - 1, Math.ceil(cy + rOuter));
  const rIn2 = rInner * rInner;
  const rOut2 = rOuter * rOuter;

  for (let y = y0; y <= y1; y += 2) {
    const dy = y - cy;
    for (let x = x0; x <= x1; x += 2) {
      const dx = x - cx;
      const d2 = dx * dx + dy * dy;
      if (d2 >= rIn2 && d2 <= rOut2) {
        sum += lum[y * w + x];
        count += 1;
      }
    }
  }
  return count > 0 ? sum / count : 0.5;
}

function sampleRingColorCounts(
  hsvH: Float32Array,
  hsvS: Float32Array,
  hsvV: Float32Array,
  w: number,
  h: number,
  cx: number,
  cy: number,
  rInner: number,
  rOuter: number
): Record<LampClass, number> {
  const counts: Record<LampClass, number> = { RED: 0, YELLOW: 0, GREEN: 0, BLUE: 0, WHITE: 0 };
  const x0 = Math.max(0, Math.floor(cx - rOuter));
  const x1 = Math.min(w - 1, Math.ceil(cx + rOuter));
  const y0 = Math.max(0, Math.floor(cy - rOuter));
  const y1 = Math.min(h - 1, Math.ceil(cy + rOuter));
  const rIn2 = rInner * rInner;
  const rOut2 = rOuter * rOuter;

  for (let y = y0; y <= y1; y++) {
    const dy = y - cy;
    for (let x = x0; x <= x1; x++) {
      const dx = x - cx;
      const d2 = dx * dx + dy * dy;
      if (d2 >= rIn2 && d2 <= rOut2) {
        const idx = y * w + x;
        const c = classifyPixelColor(hsvH[idx], hsvS[idx], hsvV[idx]);
        if (c && c !== 'WHITE') counts[c] += 1;
      }
    }
  }
  return counts;
}

function extractSignalIdFromHint(hint: string): string {
  const normalized = (hint || '').replace(/_/g, ' ');
  const m = /\b((?:SIG|S|H|D|SH|ADV|STR|UP|DN)[-\s]?\d{1,4}[A-Z]?)\b/i.exec(normalized);
  return m ? m[1].toUpperCase().replace(/\s+/g, '-') : '';
}

function extractLocationAndDirectionHints(hint: string): { location?: string; direction?: string } {
  const text = (hint || '').replace(/_/g, ' ');
  const dirMatch = /\b(UP\s+MAIN|DOWN\s+MAIN|DN\s+MAIN|UP\s+LINE|DOWN\s+LINE|NORTHBOUND|SOUTHBOUND|EASTBOUND|WESTBOUND|UP|DOWN)\b/i.exec(text);
  const locMatch = /\b(KM\s*\d+(?:\.\d+)?|MP\s*\d+(?:\.\d+)?|YARD\s*[A-Z0-9-]+|PLATFORM\s*\d+|GANTRY\s*[A-Z0-9-]+|APPROACH|JUNCTION)\b/i.exec(text);
  return {
    ...(locMatch ? { location: locMatch[1].toUpperCase().replace(/\s+/g, ' ') } : {}),
    ...(dirMatch ? { direction: dirMatch[1].toUpperCase().replace(/\s+/g, ' ') } : {}),
  };
}

function determineVerticalPosition(lens: DetectedLens, headBbox: { y: number; h: number }): string {
  if (headBbox.h <= 1) return 'CENTER';
  const rel = (lens.cy - headBbox.y) / headBbox.h;
  if (rel < 0.35) return 'TOP';
  if (rel > 0.65) return 'BOTTOM';
  return 'MIDDLE';
}

export async function analyzeRailwaySignalImage(
  imagePath: string,
  filenameHint = '',
  extractedTextHint = ''
): Promise<SignalImageAnalysisResult> {
  const t0 = performance.now();
  const meta = await sharp(imagePath).metadata();
  const origW = meta.width || 640;
  const origH = meta.height || 480;

  const maxDim = 640;
  const scale = Math.min(1, maxDim / Math.max(origW, origH));
  const procW = Math.max(32, Math.round(origW * scale));
  const procH = Math.max(32, Math.round(origH * scale));
  const invScale = origW / procW;

  const { data } = await sharp(imagePath)
    .resize(procW, procH, { fit: 'fill' })
    .ensureAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });

  const totalPixels = procW * procH;
  const hsvH = new Float32Array(totalPixels);
  const hsvS = new Float32Array(totalPixels);
  const hsvV = new Float32Array(totalPixels);
  const lum = new Float32Array(totalPixels);
  const classCode = new Uint8Array(totalPixels); // 0=none, 1=RED, 2=YELLOW, 3=GREEN, 4=BLUE, 5=WHITE

  const codeToColor: Record<number, LampClass> = {
    1: 'RED',
    2: 'YELLOW',
    3: 'GREEN',
    4: 'BLUE',
    5: 'WHITE',
  };
  const colorToCode: Record<LampClass, number> = {
    RED: 1,
    YELLOW: 2,
    GREEN: 3,
    BLUE: 4,
    WHITE: 5,
  };

  let darkHousingPixels = 0;
  for (let i = 0; i < totalPixels; i++) {
    const r = data[i * 4];
    const g = data[i * 4 + 1];
    const b = data[i * 4 + 2];
    const [h, s, v] = rgbToHsv(r, g, b);
    hsvH[i] = h;
    hsvS[i] = s;
    hsvV[i] = v;
    const yLum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255;
    lum[i] = yLum;
    if (yLum < 0.22 && s < 0.45) darkHousingPixels += 1;

    const c = classifyPixelColor(h, s, v);
    if (c) classCode[i] = colorToCode[c];
  }

  // BFS Connected Components on color mask
  const visited = new Uint8Array(totalPixels);
  const blobs: ComponentBlob[] = [];
  const queue = new Int32Array(totalPixels);

  for (let y = 0; y < procH; y++) {
    for (let x = 0; x < procW; x++) {
      const idx = y * procW + x;
      const code = classCode[idx];
      if (code === 0 || visited[idx]) continue;

      let head = 0;
      let tail = 0;
      queue[tail++] = idx;
      visited[idx] = 1;

      let area = 0;
      let minX = x;
      let maxX = x;
      let minY = y;
      let maxY = y;
      let sumX = 0;
      let sumY = 0;
      let sumS = 0;
      let sumV = 0;
      let maxV = 0;
      let blownWhite = 0;

      while (head < tail) {
        const cur = queue[head++];
        const cy = Math.floor(cur / procW);
        const cx = cur - cy * procW;

        area += 1;
        if (cx < minX) minX = cx;
        if (cx > maxX) maxX = cx;
        if (cy < minY) minY = cy;
        if (cy > maxY) maxY = cy;
        sumX += cx;
        sumY += cy;
        sumS += hsvS[cur];
        sumV += hsvV[cur];
        if (hsvV[cur] > maxV) maxV = hsvV[cur];
        if (hsvV[cur] > 0.94 && hsvS[cur] < 0.14) blownWhite += 1;

        const neighbors = [
          cx > 0 ? cur - 1 : -1,
          cx + 1 < procW ? cur + 1 : -1,
          cy > 0 ? cur - procW : -1,
          cy + 1 < procH ? cur + procW : -1,
        ];
        for (const n of neighbors) {
          if (n >= 0 && !visited[n] && classCode[n] === code) {
            visited[n] = 1;
            queue[tail++] = n;
          }
        }
      }

      if (area >= 24) {
        blobs.push({
          color: codeToColor[code],
          area,
          minX,
          maxX,
          minY,
          maxY,
          cx: sumX / area,
          cy: sumY / area,
          sumS,
          sumV,
          maxV,
          blownWhitePixels: blownWhite,
        });
      }
    }
  }

  const candidateLenses: DetectedLens[] = [];
  const candidateBoards: DetectedBoard[] = [];

  for (const b of blobs) {
    const bw = b.maxX - b.minX + 1;
    const bh = b.maxY - b.minY + 1;
    const aspect = bw / Math.max(1, bh);
    const fillRatio = b.area / Math.max(1, bw * bh);
    const meanS = b.sumS / b.area;
    const meanV = b.sumV / b.area;
    const radius = Math.sqrt(b.area / Math.PI);
    const areaFrac = b.area / totalPixels;

    // Signal Board detection: solid rectangular yellow/red caution or speed board
    if (
      (b.color === 'YELLOW' || b.color === 'RED') &&
      fillRatio >= 0.84 &&
      areaFrac >= 0.008 &&
      areaFrac <= 0.25 &&
      (aspect >= 1.35 || aspect <= 0.72 || (fillRatio >= 0.92 && bw > 45 && bh > 45))
    ) {
      candidateBoards.push({
        x: Math.round(b.minX * invScale),
        y: Math.round(b.minY * invScale),
        w: Math.round(bw * invScale),
        h: Math.round(bh * invScale),
        board_type: b.color === 'YELLOW' ? 'CAUTION_OR_SPEED_BOARD' : 'STOP_OR_WARNING_BOARD',
        dominant_color: b.color,
        confidence: Number(Math.min(0.92, 0.65 + fillRatio * 0.25).toFixed(3)),
      });
      continue;
    }

    // Circular / elliptical signal lamp filtering
    if (aspect < 0.55 || aspect > 1.85) continue;
    if (fillRatio < 0.45 || fillRatio > 0.93) continue; // circles have fillRatio ~ pi/4 = 0.785
    if (areaFrac > 0.35 || radius < 3.5) continue;

    const ringLum = sampleRingLuminance(lum, procW, procH, b.cx, b.cy, radius * 1.25, radius * 2.2);
    const bezelContrast = Math.max(0, meanV - ringLum);
    const darkBezelBonus = ringLum < 0.34 ? 0.16 : ringLum < 0.48 ? 0.08 : 0;
    const circularityScore = Math.max(0, 1 - Math.abs(fillRatio - 0.785) * 2.2);

    // Reject colorful badges/dots sitting on bright white pages when there is no dark housing/bezel and no railway hint
    const globalDarkFrac = darkHousingPixels / totalPixels;
    const hasRailwayCue = /signal|aspect|mast|rail|shunt|gantry|sig[-_ ]?\d/i.test(`${filenameHint} ${extractedTextHint}`);
    if (ringLum > 0.72 && globalDarkFrac < 0.015 && !hasRailwayCue) {
      continue;
    }

    let effectiveColor: string = b.color;
    let illumination: DetectedLens['illumination'] = 'ILLUMINATED';

    if (b.color === 'WHITE') {
      // Check if bright white blob is glare or a shunt white lamp inside dark housing
      const halo = sampleRingColorCounts(hsvH, hsvS, hsvV, procW, procH, b.cx, b.cy, radius * 1.05, radius * 1.65);
      const bestHalo = (['RED', 'YELLOW', 'GREEN', 'BLUE'] as LampClass[])
        .map((c) => ({ c, n: halo[c] }))
        .sort((a, z) => z.n - a.n)[0];

      if (bestHalo && bestHalo.n >= Math.max(12, b.area * 0.12)) {
        effectiveColor = bestHalo.c;
        illumination = 'PARTIAL_GLARE';
      } else if (ringLum < 0.28 && bezelContrast > 0.55) {
        effectiveColor = 'WHITE';
        illumination = 'ILLUMINATED';
      } else {
        // Likely bright sun glare or washed-out reflection
        if (areaFrac > 0.004 && meanV > 0.92) {
          effectiveColor = 'GLARE_OBSCURED';
          illumination = 'PARTIAL_GLARE';
        } else {
          continue;
        }
      }
    }

    const rawConf =
      0.46 +
      circularityScore * 0.22 +
      Math.min(0.18, bezelContrast * 0.24) +
      darkBezelBonus +
      (effectiveColor !== 'WHITE' && effectiveColor !== 'GLARE_OBSCURED' ? Math.min(0.12, meanS * 0.14) : 0.04) -
      (illumination === 'PARTIAL_GLARE' ? 0.26 : 0);

    const confidence = Number(Math.max(0.28, Math.min(0.98, rawConf)).toFixed(3));
    if (confidence < 0.35 && illumination !== 'PARTIAL_GLARE') continue;

    candidateLenses.push({
      cx: Math.round(b.cx * invScale),
      cy: Math.round(b.cy * invScale),
      r: Math.round(radius * invScale),
      x: Math.round(b.minX * invScale),
      y: Math.round(b.minY * invScale),
      w: Math.round(bw * invScale),
      h: Math.round(bh * invScale),
      color: effectiveColor,
      illumination,
      confidence,
      mean_s: Number(meanS.toFixed(3)),
      mean_v: Number(meanV.toFixed(3)),
    });
  }

  // Deduplicate overlapping lenses (e.g. blown white core + colored outer halo)
  const mergedLenses: DetectedLens[] = [];
  const sortedLenses = [...candidateLenses].sort((a, b) => {
    const aGlare = a.illumination === 'PARTIAL_GLARE' ? 1 : 0;
    const bGlare = b.illumination === 'PARTIAL_GLARE' ? 1 : 0;
    if (aGlare !== bGlare) return aGlare - bGlare;
    return b.confidence - a.confidence;
  });

  for (const lens of sortedLenses) {
    const existing = mergedLenses.find((m) => {
      const dist = Math.hypot(m.cx - lens.cx, m.cy - lens.cy);
      return dist < Math.max(m.r, lens.r) * 1.4;
    });
    if (existing) {
      if (lens.illumination === 'PARTIAL_GLARE' && existing.illumination === 'ILLUMINATED') {
        existing.illumination = 'PARTIAL_GLARE';
        existing.confidence = Number(Math.max(0.45, existing.confidence - 0.14).toFixed(3));
      }
      continue;
    }
    mergedLenses.push(lens);
  }

  // Cluster lenses into Signal Heads by horizontal & vertical proximity
  const heads: SignalHeadObservation[] = [];
  const clusters: DetectedLens[][] = [];
  const sortedByX = [...mergedLenses].sort((a, b) => a.cx - b.cx || a.cy - b.cy);

  for (const lens of sortedByX) {
    let placed = false;
    for (const cluster of clusters) {
      const avgX = cluster.reduce((s, l) => s + l.cx, 0) / cluster.length;
      const avgR = cluster.reduce((s, l) => s + l.r, 0) / cluster.length;
      const maxDistX = Math.max(avgR * 3.2, origW * 0.14);
      const minY = Math.min(...cluster.map((l) => l.cy));
      const maxY = Math.max(...cluster.map((l) => l.cy));
      const distY = lens.cy < minY ? minY - lens.cy : lens.cy > maxY ? lens.cy - maxY : 0;
      const maxDistY = Math.max(avgR * 7.5, origH * 0.45);

      if (Math.abs(lens.cx - avgX) <= maxDistX && distY <= maxDistY) {
        cluster.push(lens);
        placed = true;
        break;
      }
    }
    if (!placed) clusters.push([lens]);
  }

  const parsedSignalId = extractSignalIdFromHint(`${filenameHint} ${extractedTextHint}`);
  const { location: parsedLocation, direction: parsedDirection } = extractLocationAndDirectionHints(
    `${filenameHint} ${extractedTextHint}`
  );

  clusters.forEach((cluster, idx) => {
    cluster.sort((a, b) => a.cy - b.cy);
    const pad = Math.round(Math.max(16, cluster[0].r * 1.35));
    const minX = Math.max(0, Math.min(...cluster.map((l) => l.x)) - pad);
    const minY = Math.max(0, Math.min(...cluster.map((l) => l.y)) - pad);
    const maxX = Math.min(origW, Math.max(...cluster.map((l) => l.x + l.w)) + pad);
    const maxY = Math.min(origH, Math.max(...cluster.map((l) => l.y + l.h)) + pad);
    const bbox = { x: minX, y: minY, w: maxX - minX, h: maxY - minY };

    const colors = cluster.map((l) => l.color);
    const yellowCount = colors.filter((c) => c === 'YELLOW').length;
    const whiteCount = colors.filter((c) => c === 'WHITE').length;
    const redCount = colors.filter((c) => c === 'RED').length;
    const glareCount = cluster.filter((l) => l.illumination === 'PARTIAL_GLARE').length;

    let visibleColor = colors[0] || 'UNKNOWN';
    let signalType = 'COLOUR_LIGHT_MAIN_SIGNAL';

    if (yellowCount >= 2 && colors.every((c) => c === 'YELLOW')) {
      visibleColor = 'DOUBLE YELLOW';
      signalType = 'FOUR_ASPECT_COLOUR_LIGHT';
    } else if (whiteCount >= 2 && cluster.length === 2) {
      const dx = Math.abs(cluster[0].cx - cluster[1].cx);
      const dy = Math.abs(cluster[0].cy - cluster[1].cy);
      visibleColor = dx > 10 && dy > 10 ? 'WHITE (DIAGONAL SHUNT)' : 'DOUBLE WHITE';
      signalType = 'POSITION_LIGHT_SHUNT_SIGNAL';
    } else if (redCount === 1 && whiteCount === 1) {
      visibleColor = 'RED + WHITE';
      signalType = 'SHUNT_OR_SUBSIDIARY_SIGNAL';
    } else if (cluster.length > 1) {
      visibleColor = colors.join(' + ');
      signalType = 'MULTI_ASPECT_SIGNAL_HEAD';
    } else if (visibleColor === 'WHITE') {
      signalType = 'SHUNT_OR_ROUTE_SIGNAL';
    }

    const illuminationStatus: SignalHeadObservation['illumination_status'] =
      glareCount === cluster.length
        ? 'PARTIAL_GLARE'
        : glareCount > 0
          ? 'PARTIAL_GLARE'
          : 'ILLUMINATED';

    const avgConf = cluster.reduce((s, l) => s + l.confidence, 0) / cluster.length;
    const positions = cluster.map((l) => determineVerticalPosition(l, bbox));

    heads.push({
      signal_head_number: idx + 1,
      signal_id: idx === 0 ? parsedSignalId || 'UNREAD' : parsedSignalId ? `${parsedSignalId}-H${idx + 1}` : 'UNREAD',
      signal_type: signalType,
      visible_light_color: visibleColor,
      illumination_status: illuminationStatus,
      light_position: positions.join(' + '),
      number_of_visible_aspects: cluster.length,
      confidence_score: Number(avgConf.toFixed(3)),
      verification_status: 'REVIEW_REQUIRED',
      extracted_text: extractedTextHint.slice(0, 200),
      ...(parsedLocation ? { location: parsedLocation } : {}),
      ...(parsedDirection ? { direction: parsedDirection } : {}),
      bbox,
      detected_lenses: cluster,
      detected_boards: idx === 0 ? candidateBoards : [],
      safety_notice: SAFETY_NOTICE,
    });
  });

  // If no illuminated lamps found, inspect for dark UNLIT signal housing
  const darkHousingRatio = darkHousingPixels / totalPixels;
  const hintSuggestsSignal = /signal|aspect|mast|rail|shunt|semaphore|lamp|head|unlit|red|green|yellow/i.test(
    `${filenameHint} ${extractedTextHint}`
  );

  if (heads.length === 0 && (darkHousingRatio >= 0.05 || candidateBoards.length > 0 || hintSuggestsSignal)) {
    // Locate bounding box of largest dark housing mass
    let dMinX = procW;
    let dMinY = procH;
    let dMaxX = 0;
    let dMaxY = 0;
    let dCount = 0;
    for (let y = Math.floor(procH * 0.05); y < Math.floor(procH * 0.95); y += 2) {
      for (let x = Math.floor(procW * 0.05); x < Math.floor(procW * 0.95); x += 2) {
        const idx = y * procW + x;
        if (lum[idx] < 0.22 && hsvS[idx] < 0.4) {
          dCount++;
          if (x < dMinX) dMinX = x;
          if (x > dMaxX) dMaxX = x;
          if (y < dMinY) dMinY = y;
          if (y > dMaxY) dMaxY = y;
        }
      }
    }

    const bbox =
      dCount > 30
        ? {
            x: Math.round(dMinX * invScale),
            y: Math.round(dMinY * invScale),
            w: Math.round(Math.max(24, dMaxX - dMinX) * invScale),
            h: Math.round(Math.max(24, dMaxY - dMinY) * invScale),
          }
        : {
            x: Math.round(origW * 0.25),
            y: Math.round(origH * 0.15),
            w: Math.round(origW * 0.5),
            h: Math.round(origH * 0.7),
          };

    const unlitConf = Number((candidateBoards.length > 0 ? 0.62 : 0.48).toFixed(3));
    heads.push({
      signal_head_number: 1,
      signal_id: parsedSignalId || 'UNREAD',
      signal_type: candidateBoards.length > 0 ? 'SIGNAL_BOARD_OR_UNLIT_HEAD' : 'COLOUR_LIGHT_UNLIT_OR_DARK',
      visible_light_color: 'UNLIT',
      illumination_status: 'UNLIT',
      light_position: 'NONE_ILLUMINATED',
      number_of_visible_aspects: 0,
      confidence_score: unlitConf,
      verification_status: 'REVIEW_REQUIRED',
      extracted_text: extractedTextHint.slice(0, 200),
      bbox,
      detected_lenses: [
        {
          cx: Math.round(bbox.x + bbox.w / 2),
          cy: Math.round(bbox.y + bbox.h / 2),
          r: Math.round(Math.min(bbox.w, bbox.h) * 0.22),
          x: bbox.x,
          y: bbox.y,
          w: bbox.w,
          h: bbox.h,
          color: 'UNLIT',
          illumination: 'UNLIT',
          confidence: unlitConf,
          mean_s: 0.05,
          mean_v: 0.12,
        },
      ],
      detected_boards: candidateBoards,
      safety_notice: SAFETY_NOTICE,
    });
  }

  const processingMs = Number((performance.now() - t0).toFixed(2));
  const isSignalScene = heads.length > 0 || candidateBoards.length > 0;
  const summaryParts = heads.map(
    (h) =>
      `Head #${h.signal_head_number}: ${h.visible_light_color} (${h.illumination_status}, ${Math.round(h.confidence_score * 100)}% conf)`
  );
  if (candidateBoards.length > 0) {
    summaryParts.push(`${candidateBoards.length} signal board(s) detected`);
  }

  return {
    image_width: origW,
    image_height: origH,
    processing_ms: processingMs,
    is_railway_signal_scene: isSignalScene,
    heads,
    boards: candidateBoards,
    summary_description:
      summaryParts.length > 0
        ? `Local CV (${path.basename(imagePath)}): ${summaryParts.join('; ')}. Human verification required.`
        : `Local CV inspected ${origW}x${origH} image — no illuminated railway signal heads detected.`,
    provider: 'local_cv_hsv_sharp',
  };
}
