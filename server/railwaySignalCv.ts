import path from 'node:path';
import sharp from 'sharp';
import type { DetectedBoard, DetectedLens } from './store.ts';
import { cleanBusinessText } from './dataCleaner.ts';

export interface RouteFeatherObservation {
  direction:
    | 'FEATHER_LEFT_45'
    | 'FEATHER_LEFT_90'
    | 'FEATHER_RIGHT_45'
    | 'FEATHER_RIGHT_90'
    | 'FEATHER_STRAIGHT'
    | 'ROUTE_STRIP';
  label: string;
  lamp_count: number;
  angle_deg: number;
  confidence: number;
  lenses: DetectedLens[];
  bbox: { x: number; y: number; w: number; h: number };
}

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
  remarks?: string;
  bbox: { x: number; y: number; w: number; h: number };
  detected_lenses: DetectedLens[];
  detected_boards: DetectedBoard[];
  route_feathers?: RouteFeatherObservation[];
  safety_notice: string;
}

export interface SignalImageAnalysisResult {
  image_width: number;
  image_height: number;
  processing_ms: number;
  is_railway_signal_scene: boolean;
  heads: SignalHeadObservation[];
  boards: DetectedBoard[];
  route_feathers?: RouteFeatherObservation[];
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
  if (s >= 0.40 && v >= 0.33) {
    if (h <= 18 || h >= 338) return 'RED';
    if (h >= 19 && h <= 63) return 'YELLOW';
    if (h >= 75 && h <= 180) return 'GREEN';
    if (h >= 195 && h <= 258) return 'BLUE';
  }
  if (s <= 0.18 && v >= 0.88) {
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

  const step = rOuter > 12 ? 2 : 1;
  for (let y = y0; y <= y1; y += step) {
    const dy = y - cy;
    for (let x = x0; x <= x1; x += step) {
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
  const m = /\b((?:SIG|S|H|D|SH|ADV|STR|CO|IB|G|UP|DN|JN|RT)[-\s]?\d{1,4}[A-Z]?)\b/i.exec(normalized);
  return m ? m[1].toUpperCase().replace(/\s+/g, '-') : '';
}

function extractComplexSignallingHints(hint: string): {
  location?: string;
  direction?: string;
  marker_plates: string[];
  speed_hint_kmh?: number;
  theatre_route?: string;
} {
  const text = (hint || '').replace(/_/g, ' ');
  const dirMatch =
    /\b(UP\s+MAIN|DOWN\s+MAIN|DN\s+MAIN|UP\s+LOOP|DOWN\s+LOOP|UP\s+LINE|DOWN\s+LINE|NORTHBOUND|SOUTHBOUND|EASTBOUND|WESTBOUND|UP|DOWN)\b/i.exec(
      text
    );
  const locMatch =
    /\b(KM\s*\d+(?:\.\d+)?|MP\s*\d+(?:\.\d+)?|YARD\s*[A-Z0-9-]+|PLATFORM\s*\d+|GANTRY\s*[A-Z0-9-]+|APPROACH|JUNCTION)\b/i.exec(
      text
    );

  const markerPlates: string[] = [];
  if (/\b(?:MARKER\s*[:\-]?\s*A|AUTOMATIC\s*SIGNAL|\[A\]|\bA\s*MARKER\b)\b/i.test(text)) {
    markerPlates.push('A (Automatic)');
  }
  if (/\b(?:MARKER\s*[:\-]?\s*G|GATE\s*SIGNAL|\[G\]|\bG\s*MARKER\b)\b/i.test(text)) {
    markerPlates.push('G (Gate)');
  }
  if (/\b(?:MARKER\s*[:\-]?\s*IB|INTERMEDIATE\s*BLOCK|\[IB\]|\bIB\s*MARKER\b)\b/i.test(text)) {
    markerPlates.push('IB (Intermediate Block)');
  }
  if (/\b(?:MARKER\s*[:\-]?\s*C|CALLING[\s-]*ON|\[C\]|\bC\s*MARKER\b)\b/i.test(text)) {
    markerPlates.push('C (Calling-On)');
  }

  let speedHint: number | undefined;
  const spdMatch = /\b(?:SPEED|MAX\s*SPEED|PSR|TSR|CAUTION)\s*[:\-]?\s*(\d{2,3})\s*(?:KM\/?H|KMPH)?\b/i.exec(text) ||
    /\b(\d{2,3})\s*(?:KM\/?H|KMPH)\b/i.exec(text);
  if (spdMatch) {
    const val = Number(spdMatch[1]);
    if (Number.isFinite(val) && val >= 5 && val <= 250) {
      speedHint = val;
    }
  }

  let theatreRoute: string | undefined;
  const rtMatch = /\b(?:ROUTE|THEATRE|DIVERT)\s*[:\-]?\s*([A-Z0-9]{1,5}(?:\s*(?:MAIN|LOOP|YD|YARD))?)\b/i.exec(text);
  if (rtMatch) {
    theatreRoute = rtMatch[1].toUpperCase().trim();
  }

  return {
    ...(locMatch ? { location: locMatch[1].toUpperCase().replace(/\s+/g, ' ') } : {}),
    ...(dirMatch ? { direction: dirMatch[1].toUpperCase().replace(/\s+/g, ' ') } : {}),
    marker_plates: markerPlates,
    ...(speedHint !== undefined ? { speed_hint_kmh: speedHint } : {}),
    ...(theatreRoute ? { theatre_route: theatreRoute } : {}),
  };
}

function determineVerticalPosition(lens: DetectedLens, headBbox: { y: number; h: number }): string {
  if (headBbox.h <= 1) return 'CENTER';
  const rel = (lens.cy - headBbox.y) / headBbox.h;
  if (rel < 0.35) return 'TOP';
  if (rel > 0.65) return 'BOTTOM';
  return 'MIDDLE';
}

/**
 * Detects collinear lunar-white Junction Route Feather indicators (>= 3 evenly-spaced white lamps).
 * Kept strictly >= 3 lamps so 2-lamp Position-Light Shunt signals are never misclassified as feathers.
 */
function detectRouteFeatherGroups(
  whiteLenses: DetectedLens[]
): { feathers: RouteFeatherObservation[]; consumedWhiteSet: Set<DetectedLens> } {
  const feathers: RouteFeatherObservation[] = [];
  const consumed = new Set<DetectedLens>();
  if (whiteLenses.length < 3) return { feathers, consumedWhiteSet: consumed };

  const remaining = [...whiteLenses];

  while (remaining.length >= 3) {
    let bestLine: DetectedLens[] = [];

    for (let i = 0; i < remaining.length; i++) {
      for (let j = i + 1; j < remaining.length; j++) {
        const a = remaining[i];
        const b = remaining[j];
        const dx = b.cx - a.cx;
        const dy = b.cy - a.cy;
        const len = Math.hypot(dx, dy);
        if (len < Math.max(a.r, b.r) * 3) continue;

        const ux = dx / len;
        const uy = dy / len;
        const avgR = (a.r + b.r) / 2;
        const perpTol = Math.max(avgR * 1.15, 7);

        const collinear = remaining.filter((pt) => {
          const rRatio = Math.max(pt.r, avgR) / Math.max(1, Math.min(pt.r, avgR));
          if (rRatio > 2.3) return false;
          const px = pt.cx - a.cx;
          const py = pt.cy - a.cy;
          const perp = Math.abs(px * uy - py * ux);
          return perp <= perpTol;
        });

        if (collinear.length < 3) continue;

        // Sort along line axis and check spacing consistency
        const projected = collinear
          .map((pt) => ({ pt, t: (pt.cx - a.cx) * ux + (pt.cy - a.cy) * uy }))
          .sort((p, q) => p.t - q.t);

        const run: DetectedLens[] = [projected[0].pt];
        const gaps: number[] = [];
        for (let k = 1; k < projected.length; k++) {
          const gap = projected[k].t - projected[k - 1].t;
          const maxAllowedGap = Math.max(avgR * 8.5, 64);
          if (gap <= maxAllowedGap) {
            run.push(projected[k].pt);
            gaps.push(gap);
          } else if (run.length < 3) {
            run.length = 0;
            run.push(projected[k].pt);
            gaps.length = 0;
          }
        }

        if (run.length >= 3 && gaps.length >= 2) {
          const meanGap = gaps.reduce((s, g) => s + g, 0) / gaps.length;
          const uniform = gaps.every((g) => g >= meanGap * 0.42 && g <= meanGap * 1.75);
          if (uniform && run.length > bestLine.length) {
            bestLine = run;
          }
        }
      }
    }

    if (bestLine.length < 3) break;

    // Anchor = bottom-most (highest Y in image coords), Tip = top-most (or furthest away)
    const sortedByY = [...bestLine].sort((p, q) => q.cy - p.cy || p.cx - q.cx);
    const anchor = sortedByY[0];
    const tip = sortedByY[sortedByY.length - 1];
    // For horizontal feather (|dy| small), pick direction away from horizontal center
    const dx = tip.cx - anchor.cx;
    const dyUp = anchor.cy - tip.cy; // positive = upward
    const rawAngle = Math.atan2(dx, Math.max(0.01, Math.abs(dyUp) < 4 ? 0.01 : dyUp)) * (180 / Math.PI);
    const angleDeg = Number(rawAngle.toFixed(1));

    let direction: RouteFeatherObservation['direction'] = 'FEATHER_STRAIGHT';
    let label = 'Straight / Main Feather';
    if (Math.abs(dyUp) < Math.max(anchor.r * 1.1, 8) && Math.abs(dx) > Math.abs(dyUp) * 2.5) {
      if (dx < 0) {
        direction = 'FEATHER_LEFT_90';
        label = 'Junction Feather Left 90°';
      } else {
        direction = 'FEATHER_RIGHT_90';
        label = 'Junction Feather Right 90°';
      }
    } else if (angleDeg <= -66) {
      direction = 'FEATHER_LEFT_90';
      label = 'Junction Feather Left 90°';
    } else if (angleDeg < -16) {
      direction = 'FEATHER_LEFT_45';
      label = 'Junction Feather Left 45°';
    } else if (angleDeg > 66) {
      direction = 'FEATHER_RIGHT_90';
      label = 'Junction Feather Right 90°';
    } else if (angleDeg > 16) {
      direction = 'FEATHER_RIGHT_45';
      label = 'Junction Feather Right 45°';
    }

    const pad = Math.round(Math.max(8, anchor.r * 1.1));
    const minX = Math.min(...bestLine.map((l) => l.x)) - pad;
    const minY = Math.min(...bestLine.map((l) => l.y)) - pad;
    const maxX = Math.max(...bestLine.map((l) => l.x + l.w)) + pad;
    const maxY = Math.max(...bestLine.map((l) => l.y + l.h)) + pad;
    const avgConf = bestLine.reduce((s, l) => s + l.confidence, 0) / bestLine.length;

    bestLine.forEach((l) => {
      l.role = 'ROUTE_FEATHER';
      consumed.add(l);
      const idx = remaining.indexOf(l);
      if (idx >= 0) remaining.splice(idx, 1);
    });

    feathers.push({
      direction,
      label,
      lamp_count: bestLine.length,
      angle_deg: angleDeg,
      confidence: Number(Math.min(0.96, avgConf + 0.04).toFixed(3)),
      lenses: bestLine,
      bbox: {
        x: Math.max(0, minX),
        y: Math.max(0, minY),
        w: Math.max(10, maxX - Math.max(0, minX)),
        h: Math.max(10, maxY - Math.max(0, minY)),
      },
    });
  }

  return { feathers, consumedWhiteSet: consumed };
}

function interpretComplexAspect(params: {
  visibleColor: string;
  illuminationStatus: SignalHeadObservation['illumination_status'];
  routeIndication?: string;
  subsidiarySignal?: string;
  speedHint?: number;
}): {
  signal_aspect: string;
  signal_status: string;
  recommended_speed_kmh: number;
  alert_level: 'NORMAL' | 'CAUTION' | 'STOP_DANGER' | 'FAULT_UNLIT';
} {
  const col = params.visibleColor.toUpperCase();
  const hasFeather = Boolean(params.routeIndication);
  const sub = (params.subsidiarySignal || '').toUpperCase();

  if (params.illuminationStatus === 'UNLIT' || col === 'UNLIT' || col === 'OFF') {
    return {
      signal_aspect: 'Unlit',
      signal_status: 'Verify Required',
      recommended_speed_kmh: 0,
      alert_level: 'FAULT_UNLIT',
    };
  }

  if (col.includes('RED') && sub.includes('CALLING_ON')) {
    return {
      signal_aspect: 'Red + Calling-On',
      signal_status: 'Proceed At Caution (Low Speed)',
      recommended_speed_kmh: params.speedHint ?? 15,
      alert_level: 'CAUTION',
    };
  }

  if (col.includes('RED') && sub.includes('SHUNT_OFF')) {
    return {
      signal_aspect: 'Red + Shunt Off',
      signal_status: 'Shunt Proceed (Main Proceed Locked)',
      recommended_speed_kmh: params.speedHint ?? 15,
      alert_level: 'CAUTION',
    };
  }

  if (col.includes('RED')) {
    return {
      signal_aspect: hasFeather ? `Red (${params.routeIndication})` : 'Red',
      signal_status: hasFeather ? `Stop (${params.routeIndication})` : 'Stop',
      recommended_speed_kmh: 0,
      alert_level: 'STOP_DANGER',
    };
  }

  if (col.includes('DOUBLE') && col.includes('YELLOW')) {
    return {
      signal_aspect: hasFeather ? `Double Yellow + ${params.routeIndication}` : 'Double Yellow',
      signal_status: hasFeather
        ? `Preliminary Caution (${params.routeIndication})`
        : 'Preliminary Caution',
      recommended_speed_kmh: params.speedHint ?? (hasFeather ? 45 : 60),
      alert_level: 'CAUTION',
    };
  }

  if (col.includes('YELLOW')) {
    return {
      signal_aspect: hasFeather ? `Yellow + ${params.routeIndication}` : 'Yellow',
      signal_status: hasFeather ? `Caution (${params.routeIndication})` : 'Caution',
      recommended_speed_kmh: params.speedHint ?? 30,
      alert_level: 'CAUTION',
    };
  }

  if (col.includes('GREEN')) {
    return {
      signal_aspect: hasFeather ? `Green + ${params.routeIndication}` : 'Green',
      signal_status: hasFeather ? `Proceed (${params.routeIndication})` : 'Proceed',
      recommended_speed_kmh: params.speedHint ?? (hasFeather ? 60 : 110),
      alert_level: 'NORMAL',
    };
  }

  if (col.includes('DIAGONAL SHUNT')) {
    return {
      signal_aspect: 'Shunt Off (Diagonal White)',
      signal_status: 'Shunt Proceed',
      recommended_speed_kmh: params.speedHint ?? 15,
      alert_level: 'CAUTION',
    };
  }

  if (col.includes('DOUBLE WHITE')) {
    return {
      signal_aspect: 'Shunt On (Horizontal White)',
      signal_status: 'Shunt Stop',
      recommended_speed_kmh: 0,
      alert_level: 'STOP_DANGER',
    };
  }

  if (col.includes('BLUE')) {
    return {
      signal_aspect: 'Blue (Auxiliary / Shunt Stop)',
      signal_status: 'Auxiliary Stop / Protection Engaged',
      recommended_speed_kmh: 0,
      alert_level: 'STOP_DANGER',
    };
  }

  if (hasFeather) {
    return {
      signal_aspect: `Route Indicator (${params.routeIndication})`,
      signal_status: `Junction Route Lit (${params.routeIndication}) — Verify Main Head`,
      recommended_speed_kmh: params.speedHint ?? 30,
      alert_level: 'CAUTION',
    };
  }

  return {
    signal_aspect: params.visibleColor || 'Unknown',
    signal_status: 'Verify Required',
    recommended_speed_kmh: params.speedHint ?? 0,
    alert_level: 'CAUTION',
  };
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

  const maxDim = 960;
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
  const minBlobArea = Math.max(14, Math.min(24, Math.round(totalPixels * 0.000045)));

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

      if (area >= minBlobArea) {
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
  const complexHints = extractComplexSignallingHints(`${filenameHint} ${extractedTextHint}`);

  for (const b of blobs) {
    const bw = b.maxX - b.minX + 1;
    const bh = b.maxY - b.minY + 1;
    const aspect = bw / Math.max(1, bh);
    const fillRatio = b.area / Math.max(1, bw * bh);
    const meanS = b.sumS / b.area;
    const meanV = b.sumV / b.area;
    const radius = Math.sqrt(b.area / Math.PI);
    const areaFrac = b.area / totalPixels;

    // Signal Board detection: solid rectangular yellow/red caution, warning, or speed board
    if (
      (b.color === 'YELLOW' || b.color === 'RED') &&
      fillRatio >= 0.84 &&
      areaFrac >= 0.006 &&
      areaFrac <= 0.28 &&
      (aspect >= 1.35 || aspect <= 0.72 || (fillRatio >= 0.92 && bw > 40 && bh > 40))
    ) {
      candidateBoards.push({
        x: Math.round(b.minX * invScale),
        y: Math.round(b.minY * invScale),
        w: Math.round(bw * invScale),
        h: Math.round(bh * invScale),
        board_type: b.color === 'YELLOW' ? 'CAUTION_OR_SPEED_BOARD' : 'STOP_OR_WARNING_BOARD',
        dominant_color: b.color,
        confidence: Number(Math.min(0.92, 0.65 + fillRatio * 0.25).toFixed(3)),
        ...(complexHints.speed_hint_kmh && b.color === 'YELLOW'
          ? { ocr_label: `${complexHints.speed_hint_kmh} km/h` }
          : {}),
      });
      continue;
    }

    // Circular / elliptical signal lamp filtering
    if (aspect < 0.55 || aspect > 1.85) continue;
    if (fillRatio < 0.45 || fillRatio > 0.93) continue; // circles have fillRatio ~ pi/4 = 0.785
    if (areaFrac > 0.35 || radius < 2.2) continue;

    const ringLum = sampleRingLuminance(lum, procW, procH, b.cx, b.cy, radius * 1.25, radius * 2.3);
    const bezelContrast = Math.max(0, meanV - ringLum);
    const darkBezelBonus = ringLum < 0.34 ? 0.16 : ringLum < 0.48 ? 0.08 : 0;
    const circularityScore = Math.max(0, 1 - Math.abs(fillRatio - 0.785) * 2.2);

    // Reject colorful badges/dots sitting on bright white pages when there is no dark housing/bezel and no railway hint
    const globalDarkFrac = darkHousingPixels / totalPixels;
    const hasRailwayCue = /signal|aspect|mast|rail|shunt|gantry|feather|calling|sig[-_ ]?\d/i.test(
      `${filenameHint} ${extractedTextHint}`
    );
    if (ringLum > 0.72 && globalDarkFrac < 0.015 && !hasRailwayCue) {
      continue;
    }

    let effectiveColor: string = b.color;
    let illumination: DetectedLens['illumination'] = 'ILLUMINATED';

    if (b.color === 'WHITE') {
      // Check if bright white blob is glare or a lunar-white lamp inside dark housing (feather / shunt / calling-on)
      const halo = sampleRingColorCounts(hsvH, hsvS, hsvV, procW, procH, b.cx, b.cy, radius * 1.05, radius * 1.7);
      const bestHalo = (['RED', 'YELLOW', 'GREEN', 'BLUE'] as LampClass[])
        .map((c) => ({ c, n: halo[c] }))
        .sort((a, z) => z.n - a.n)[0];

      if (bestHalo && bestHalo.n >= Math.max(10, b.area * 0.12)) {
        effectiveColor = bestHalo.c;
        illumination = 'PARTIAL_GLARE';
      } else if (ringLum < 0.32 && bezelContrast > 0.5) {
        effectiveColor = 'WHITE';
        illumination = 'ILLUMINATED';
      } else {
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
      role: effectiveColor === 'GLARE_OBSCURED' ? 'GLARE' : 'MAIN_ASPECT',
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

  // Step A: Extract Junction Route Feather Indicators (3+ collinear lunar-white lamps)
  const whiteCandidates = mergedLenses.filter((l) => l.color === 'WHITE' && l.illumination === 'ILLUMINATED');
  const { feathers: routeFeathers, consumedWhiteSet } = detectRouteFeatherGroups(whiteCandidates);
  const nonFeatherLenses = mergedLenses.filter((l) => !consumedWhiteSet.has(l));

  // Step B: Cluster remaining main/subsidiary lenses into Signal Heads
  const heads: SignalHeadObservation[] = [];
  const clusters: DetectedLens[][] = [];
  const sortedByX = [...nonFeatherLenses].sort((a, b) => a.cx - b.cx || a.cy - b.cy);

  for (const lens of sortedByX) {
    let placed = false;
    for (const cluster of clusters) {
      const avgX = cluster.reduce((s, l) => s + l.cx, 0) / cluster.length;
      const avgR = cluster.reduce((s, l) => s + l.r, 0) / cluster.length;
      const isWhiteShuntPair =
        lens.color === 'WHITE' && cluster.some((l) => l.color === 'WHITE');
      const maxDistX = isWhiteShuntPair
        ? Math.max(avgR * 6.5, origW * 0.25)
        : Math.max(avgR * 3.2, origW * 0.14);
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

  // Assign each Route Feather to its closest main head (or create a standalone Junction Indicator head if none)
  const feathersByHeadIdx = new Map<number, RouteFeatherObservation[]>();
  const orphanFeathers: RouteFeatherObservation[] = [];

  for (const feather of routeFeathers) {
    const fCx = feather.bbox.x + feather.bbox.w / 2;
    const fBottom = feather.bbox.y + feather.bbox.h;
    let bestHeadIdx = -1;
    let bestDist = Infinity;
    clusters.forEach((cl, idx) => {
      const clCx = cl.reduce((s, l) => s + l.cx, 0) / cl.length;
      const clTop = Math.min(...cl.map((l) => l.y));
      const dx = Math.abs(fCx - clCx);
      const dy = Math.max(0, clTop - fBottom);
      const dist = dx * 1.4 + dy;
      if (dx <= Math.max(origW * 0.25, 180) && dist < bestDist) {
        bestDist = dist;
        bestHeadIdx = idx;
      }
    });
    if (bestHeadIdx >= 0) {
      const arr = feathersByHeadIdx.get(bestHeadIdx) || [];
      arr.push(feather);
      feathersByHeadIdx.set(bestHeadIdx, arr);
    } else {
      orphanFeathers.push(feather);
    }
  }

  const parsedSignalId = extractSignalIdFromHint(`${filenameHint} ${extractedTextHint}`);

  clusters.forEach((cluster, idx) => {
    cluster.sort((a, b) => a.cy - b.cy);
    const attachedFeathers = feathersByHeadIdx.get(idx) || [];

    // Separate main aspect lenses vs miniature lower subsidiary lenses (Calling-on / Shunt) when main colored lamps exist
    const coloredMainLenses = cluster.filter((l) => l.color !== 'WHITE' && l.color !== 'GLARE_OBSCURED');
    const whiteInCluster = cluster.filter((l) => l.color === 'WHITE');
    let mainLenses = cluster;
    let subsidiaryLabel: string | undefined;

    if (coloredMainLenses.length >= 1 && whiteInCluster.length >= 1) {
      const avgMainR = coloredMainLenses.reduce((s, l) => s + l.r, 0) / coloredMainLenses.length;
      const mainMaxY = Math.max(...coloredMainLenses.map((l) => l.cy));
      const lowerWhites = whiteInCluster.filter((wl) => wl.cy > mainMaxY + avgMainR * 0.5);
      const hasSmallerSubsidiary = lowerWhites.some((wl) => wl.r <= avgMainR * 0.78);

      if (lowerWhites.length === 2 && (hasSmallerSubsidiary || lowerWhites.every((wl) => wl.cy - mainMaxY > avgMainR * 1.8))) {
        const dx = Math.abs(lowerWhites[0].cx - lowerWhites[1].cx);
        const dy = Math.abs(lowerWhites[0].cy - lowerWhites[1].cy);
        const isDiag = dx > Math.max(6, avgMainR * 0.4) && dy > Math.max(6, avgMainR * 0.4);
        subsidiaryLabel = isDiag ? 'SHUNT_OFF_DIAGONAL (2 White)' : 'SHUNT_ON_HORIZONTAL (2 White)';
        lowerWhites.forEach((wl) => {
          wl.role = 'SHUNT_POSITION';
        });
        mainLenses = cluster.filter((l) => !lowerWhites.includes(l));
      } else if (lowerWhites.length === 1 && hasSmallerSubsidiary) {
        subsidiaryLabel = 'CALLING_ON_LIT (Miniature White)';
        lowerWhites[0].role = 'CALLING_ON';
        mainLenses = cluster.filter((l) => l !== lowerWhites[0]);
      }
    }

    const allHeadLenses = [...cluster, ...attachedFeathers.flatMap((f) => f.lenses)];
    const pad = Math.round(Math.max(16, (mainLenses[0] || cluster[0]).r * 1.35));
    const minX = Math.max(0, Math.min(...allHeadLenses.map((l) => l.x)) - pad);
    const minY = Math.max(0, Math.min(...allHeadLenses.map((l) => l.y)) - pad);
    const maxX = Math.min(origW, Math.max(...allHeadLenses.map((l) => l.x + l.w)) + pad);
    const maxY = Math.min(origH, Math.max(...allHeadLenses.map((l) => l.y + l.h)) + pad);
    const bbox = { x: minX, y: minY, w: maxX - minX, h: maxY - minY };

    const mainColors = mainLenses.map((l) => l.color);
    const yellowCount = mainColors.filter((c) => c === 'YELLOW').length;
    const whiteCount = mainColors.filter((c) => c === 'WHITE').length;
    const redCount = mainColors.filter((c) => c === 'RED').length;
    const glareCount = mainLenses.filter((l) => l.illumination === 'PARTIAL_GLARE').length;

    let visibleColor = mainColors[0] || 'UNKNOWN';
    let signalType = 'COLOUR_LIGHT_MAIN_SIGNAL';

    if (yellowCount >= 2 && mainColors.every((c) => c === 'YELLOW')) {
      visibleColor = 'DOUBLE YELLOW';
      signalType = attachedFeathers.length > 0 ? 'FOUR_ASPECT_JUNCTION_SIGNAL' : 'FOUR_ASPECT_COLOUR_LIGHT';
    } else if (whiteCount >= 2 && mainLenses.length === 2) {
      const dx = Math.abs(mainLenses[0].cx - mainLenses[1].cx);
      const dy = Math.abs(mainLenses[0].cy - mainLenses[1].cy);
      visibleColor = dx > 10 && dy > 10 ? 'WHITE (DIAGONAL SHUNT)' : 'DOUBLE WHITE';
      signalType = 'POSITION_LIGHT_SHUNT_SIGNAL';
      mainLenses.forEach((l) => {
        l.role = 'SHUNT_POSITION';
      });
    } else if (redCount === 1 && whiteCount === 1 && mainLenses.length === 2) {
      visibleColor = 'RED + WHITE';
      signalType = 'SHUNT_OR_SUBSIDIARY_SIGNAL';
    } else if (mainLenses.length > 1) {
      visibleColor = mainColors.join(' + ');
      signalType = 'MULTI_ASPECT_SIGNAL_HEAD';
    } else if (visibleColor === 'WHITE') {
      signalType = 'SHUNT_OR_ROUTE_SIGNAL';
    }

    if (subsidiaryLabel && !signalType.includes('SUBSIDIARY')) {
      signalType = subsidiaryLabel.includes('CALLING_ON') ? 'MAIN_WITH_CALLING_ON' : 'MAIN_WITH_SUBSIDIARY_SHUNT';
    } else if (attachedFeathers.length > 0 && !signalType.includes('JUNCTION')) {
      signalType = `${signalType}_JUNCTION_FEATHER`;
    }

    const illuminationStatus: SignalHeadObservation['illumination_status'] =
      glareCount > 0 ? 'PARTIAL_GLARE' : 'ILLUMINATED';

    const avgConf = allHeadLenses.reduce((s, l) => s + l.confidence, 0) / allHeadLenses.length;
    const positions = mainLenses.map((l) => determineVerticalPosition(l, bbox));

    const routeIndStr =
      attachedFeathers.length > 0
        ? attachedFeathers.map((f) => f.direction).join(' + ')
        : complexHints.theatre_route
          ? `THEATRE_${complexHints.theatre_route}`
          : undefined;

    const interpreted = interpretComplexAspect({
      visibleColor,
      illuminationStatus,
      routeIndication: routeIndStr,
      subsidiarySignal: subsidiaryLabel,
      speedHint: complexHints.speed_hint_kmh,
    });

    const indicatorParts: string[] = [];
    if (attachedFeathers.length > 0) {
      indicatorParts.push(attachedFeathers.map((f) => `${f.label} (${f.lamp_count} lamps, ${f.angle_deg} deg)`).join('; '));
    }
    if (complexHints.theatre_route) {
      indicatorParts.push(`Theatre Route: ${complexHints.theatre_route}`);
    }
    if (subsidiaryLabel) {
      indicatorParts.push(`Subsidiary: ${subsidiaryLabel}`);
    }

    const annotationParts: string[] = [...complexHints.marker_plates];
    if (idx === 0 && candidateBoards.length > 0) {
      annotationParts.push(
        candidateBoards.map((b) => (b.ocr_label ? `${b.board_type} (${b.ocr_label})` : b.board_type)).join(', ')
      );
    }

    heads.push({
      signal_head_number: idx + 1,
      signal_id: idx === 0 ? parsedSignalId || 'UNREAD' : parsedSignalId ? `${parsedSignalId}-H${idx + 1}` : 'UNREAD',
      signal_type: signalType,
      visible_light_color: visibleColor,
      illumination_status: illuminationStatus,
      light_position: positions.join(' + '),
      number_of_visible_aspects: mainLenses.length,
      confidence_score: Number(avgConf.toFixed(3)),
      verification_status: 'REVIEW_REQUIRED',
      extracted_text: cleanBusinessText(extractedTextHint).text.slice(0, 200),
      signal_aspect: interpreted.signal_aspect,
      signal_status: interpreted.signal_status,
      ...(routeIndStr ? { route_indication: routeIndStr } : {}),
      ...(subsidiaryLabel ? { subsidiary_signal: subsidiaryLabel } : {}),
      recommended_speed_kmh: interpreted.recommended_speed_kmh,
      alert_level: interpreted.alert_level,
      ...(complexHints.marker_plates.length > 0 ? { marker_plates: complexHints.marker_plates } : {}),
      ...(indicatorParts.length > 0 ? { indicators: indicatorParts.join(' | ') } : {}),
      ...(annotationParts.length > 0 ? { annotations: annotationParts.join(' | ') } : {}),
      ...(complexHints.location ? { location: complexHints.location } : {}),
      ...(complexHints.direction ? { direction: complexHints.direction } : {}),
      bbox,
      detected_lenses: allHeadLenses,
      detected_boards: idx === 0 ? candidateBoards : [],
      ...(attachedFeathers.length > 0 ? { route_feathers: attachedFeathers } : {}),
      safety_notice: SAFETY_NOTICE,
    });
  });

  // Add standalone Junction Route Indicators if feathers exist without an illuminated main head below
  orphanFeathers.forEach((feather) => {
    const headIdx = heads.length + 1;
    const interpreted = interpretComplexAspect({
      visibleColor: 'WHITE',
      illuminationStatus: 'ILLUMINATED',
      routeIndication: feather.direction,
      speedHint: complexHints.speed_hint_kmh,
    });
    heads.push({
      signal_head_number: headIdx,
      signal_id: parsedSignalId ? `${parsedSignalId}-R${headIdx}` : 'UNREAD',
      signal_type: 'JUNCTION_ROUTE_INDICATOR',
      visible_light_color: `${feather.lamp_count} WHITE (${feather.direction})`,
      illumination_status: 'ILLUMINATED',
      light_position: feather.direction,
      number_of_visible_aspects: feather.lamp_count,
      confidence_score: feather.confidence,
      verification_status: 'REVIEW_REQUIRED',
      extracted_text: cleanBusinessText(extractedTextHint).text.slice(0, 200),
      signal_aspect: interpreted.signal_aspect,
      signal_status: interpreted.signal_status,
      route_indication: feather.direction,
      recommended_speed_kmh: interpreted.recommended_speed_kmh,
      alert_level: interpreted.alert_level,
      ...(complexHints.marker_plates.length > 0 ? { marker_plates: complexHints.marker_plates } : {}),
      indicators: `${feather.label} (${feather.lamp_count} lamps, ${feather.angle_deg} deg)`,
      ...(complexHints.location ? { location: complexHints.location } : {}),
      ...(complexHints.direction ? { direction: complexHints.direction } : {}),
      bbox: feather.bbox,
      detected_lenses: feather.lenses,
      detected_boards: heads.length === 0 ? candidateBoards : [],
      route_feathers: [feather],
      safety_notice: SAFETY_NOTICE,
    });
  });

  // If no illuminated lamps found, inspect for dark UNLIT signal housing
  const darkHousingRatio = darkHousingPixels / totalPixels;
  const hintSuggestsSignal = /signal|aspect|mast|rail|shunt|semaphore|lamp|head|unlit|red|green|yellow/i.test(
    `${filenameHint} ${extractedTextHint}`
  );

  if (heads.length === 0 && (darkHousingRatio >= 0.05 || candidateBoards.length > 0 || hintSuggestsSignal)) {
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
    const interpreted = interpretComplexAspect({
      visibleColor: 'UNLIT',
      illuminationStatus: 'UNLIT',
      speedHint: complexHints.speed_hint_kmh,
    });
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
      extracted_text: cleanBusinessText(extractedTextHint).text.slice(0, 200),
      signal_aspect: interpreted.signal_aspect,
      signal_status: interpreted.signal_status,
      recommended_speed_kmh: 0,
      alert_level: 'FAULT_UNLIT',
      ...(complexHints.marker_plates.length > 0 ? { marker_plates: complexHints.marker_plates } : {}),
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
          role: 'MAIN_ASPECT',
        },
      ],
      detected_boards: candidateBoards,
      safety_notice: SAFETY_NOTICE,
    });
  }

  const processingMs = Number((performance.now() - t0).toFixed(2));
  const isSignalScene = heads.length > 0 || candidateBoards.length > 0;
  const summaryParts = heads.map((h) => {
    const extra = [h.route_indication, h.subsidiary_signal].filter(Boolean).join(', ');
    return `Head #${h.signal_head_number}: ${h.visible_light_color}${extra ? ` [${extra}]` : ''} (${h.illumination_status}, ${Math.round(h.confidence_score * 100)}% conf)`;
  });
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
    ...(routeFeathers.length > 0 ? { route_feathers: routeFeathers } : {}),
    summary_description:
      summaryParts.length > 0
        ? `Local CV (${path.basename(imagePath)}): ${summaryParts.join('; ')}. Human verification required.`
        : `Local CV inspected ${origW}x${origH} image — no illuminated railway signal heads detected.`,
    provider: 'local_cv_hsv_sharp',
  };
}
