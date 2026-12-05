import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import sharp from 'sharp';
import { analyzeRailwaySignalImage } from './railwaySignalCv.ts';

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-cv-'));

async function renderSvgToPng(svg: string, name: string): Promise<string> {
  const out = path.join(tmpDir, name);
  await sharp(Buffer.from(svg)).png().toFile(out);
  return out;
}

test('Railway Signal CV recognizes RED, GREEN, YELLOW, DOUBLE YELLOW, multi-head, board, and UNLIT locally', async () => {
  const timings: number[] = [];

  // 1. RED signal
  const redPath = await renderSvgToPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="420">
      <rect width="320" height="420" fill="#8EA2B5"/>
      <rect x="110" y="60" width="100" height="280" rx="22" fill="#14181E"/>
      <circle cx="160" cy="125" r="24" fill="#2A2F36"/>
      <circle cx="160" cy="200" r="24" fill="#2A2F36"/>
      <circle cx="160" cy="275" r="26" fill="#FF1E1E"/>
    </svg>`,
    'SIG-101_red.png'
  );
  const redRes = await analyzeRailwaySignalImage(redPath, 'SIG-101_red.png');
  timings.push(redRes.processing_ms);
  assert.equal(redRes.heads.length, 1);
  assert.equal(redRes.heads[0].visible_light_color, 'RED');
  assert.equal(redRes.heads[0].illumination_status, 'ILLUMINATED');
  assert.equal(redRes.heads[0].verification_status, 'REVIEW_REQUIRED');
  assert.equal(redRes.heads[0].signal_id, 'SIG-101');
  assert.ok(redRes.heads[0].confidence_score >= 0.72, `Expected RED conf >= 0.72, got ${redRes.heads[0].confidence_score}`);

  // 2. GREEN signal
  const greenPath = await renderSvgToPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="420">
      <rect width="320" height="420" fill="#7D93A8"/>
      <rect x="110" y="60" width="100" height="280" rx="22" fill="#12161C"/>
      <circle cx="160" cy="125" r="26" fill="#00E054"/>
      <circle cx="160" cy="200" r="24" fill="#272C33"/>
      <circle cx="160" cy="275" r="24" fill="#272C33"/>
    </svg>`,
    'SIG-102_green.png'
  );
  const greenRes = await analyzeRailwaySignalImage(greenPath, 'SIG-102_green.png');
  timings.push(greenRes.processing_ms);
  assert.equal(greenRes.heads.length, 1);
  assert.equal(greenRes.heads[0].visible_light_color, 'GREEN');
  assert.equal(greenRes.heads[0].illumination_status, 'ILLUMINATED');
  assert.equal(greenRes.heads[0].verification_status, 'REVIEW_REQUIRED');

  // 3. YELLOW signal + rectangular yellow caution board
  const yellowPath = await renderSvgToPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="460" height="420">
      <rect width="460" height="420" fill="#8A9FB2"/>
      <rect x="80" y="60" width="100" height="260" rx="22" fill="#13171D"/>
      <circle cx="130" cy="190" r="26" fill="#FFCC00"/>
      <rect x="270" y="130" width="130" height="70" fill="#FFD000"/>
    </svg>`,
    'SIG-103_yellow_board.png'
  );
  const yellowRes = await analyzeRailwaySignalImage(yellowPath, 'SIG-103_yellow_board.png');
  timings.push(yellowRes.processing_ms);
  assert.equal(yellowRes.heads.length, 1);
  assert.equal(yellowRes.heads[0].visible_light_color, 'YELLOW');
  assert.ok(yellowRes.boards.length >= 1, 'Expected yellow caution board detection');

  // 4. DOUBLE YELLOW (4-aspect)
  const doubleYellowPath = await renderSvgToPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="460">
      <rect width="320" height="460" fill="#8094A6"/>
      <rect x="110" y="40" width="100" height="360" rx="22" fill="#12151B"/>
      <circle cx="160" cy="105" r="25" fill="#FFCC00"/>
      <circle cx="160" cy="200" r="24" fill="#252A30"/>
      <circle cx="160" cy="295" r="25" fill="#FFCC00"/>
    </svg>`,
    'SIG-104_double_yellow.png'
  );
  const dyRes = await analyzeRailwaySignalImage(doubleYellowPath, 'SIG-104_double_yellow.png');
  timings.push(dyRes.processing_ms);
  assert.equal(dyRes.heads.length, 1);
  assert.equal(dyRes.heads[0].visible_light_color, 'DOUBLE YELLOW');
  assert.equal(dyRes.heads[0].number_of_visible_aspects, 2);
  assert.equal(dyRes.heads[0].signal_type, 'FOUR_ASPECT_COLOUR_LIGHT');

  // 5. Multi-head signal gantry (Head 1 RED, Head 2 GREEN)
  const multiPath = await renderSvgToPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="600" height="380">
      <rect width="600" height="380" fill="#7E93A6"/>
      <rect x="80" y="50" width="100" height="260" rx="20" fill="#11151B"/>
      <circle cx="130" cy="220" r="25" fill="#FF1E1E"/>
      <rect x="400" y="50" width="100" height="260" rx="20" fill="#11151B"/>
      <circle cx="450" cy="120" r="25" fill="#00E054"/>
    </svg>`,
    'SIG-200_multi_gantry.png'
  );
  const multiRes = await analyzeRailwaySignalImage(multiPath, 'SIG-200_multi_gantry.png');
  timings.push(multiRes.processing_ms);
  assert.equal(multiRes.heads.length, 2);
  assert.equal(multiRes.heads[0].visible_light_color, 'RED');
  assert.equal(multiRes.heads[1].visible_light_color, 'GREEN');

  // 6. UNLIT signal housing
  const unlitPath = await renderSvgToPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="420">
      <rect width="320" height="420" fill="#8C9EAE"/>
      <rect x="105" y="55" width="110" height="290" rx="22" fill="#14181E"/>
      <circle cx="160" cy="125" r="24" fill="#232830"/>
      <circle cx="160" cy="200" r="24" fill="#232830"/>
      <circle cx="160" cy="275" r="24" fill="#232830"/>
    </svg>`,
    'SIG-300_unlit.png'
  );
  const unlitRes = await analyzeRailwaySignalImage(unlitPath, 'SIG-300_unlit.png');
  timings.push(unlitRes.processing_ms);
  assert.equal(unlitRes.heads.length, 1);
  assert.equal(unlitRes.heads[0].visible_light_color, 'UNLIT');
  assert.equal(unlitRes.heads[0].illumination_status, 'UNLIT');
  assert.equal(unlitRes.heads[0].verification_status, 'REVIEW_REQUIRED');

  const avgMs = timings.reduce((a, b) => a + b, 0) / timings.length;
  console.log(`[BENCHMARK] Railway Signal Local CV: 6/6 scenarios accurate, avg ${avgMs.toFixed(1)} ms/image`);
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

test('Railway Signal CV decodes complex junction route feathers, subsidiary calling-on/shunt lamps, and marker/speed hints', async () => {
  const complexDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-cv-complex-'));

  const renderPng = async (svg: string, name: string) => {
    const out = path.join(complexDir, name);
    await sharp(Buffer.from(svg)).png().toFile(out);
    return out;
  };

  // 1. Double Yellow + Left 45-degree 4-lamp Lunar White Route Feather on black backplate
  const featherPath = await renderPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="520" height="540">
      <rect width="520" height="540" fill="#7C91A5"/>
      <!-- Main 4-aspect housing -->
      <rect x="230" y="210" width="110" height="270" rx="22" fill="#11151B"/>
      <circle cx="285" cy="260" r="22" fill="#FFCC00"/>
      <circle cx="285" cy="340" r="21" fill="#232830"/>
      <circle cx="285" cy="420" r="22" fill="#FFCC00"/>
      <!-- Diagonal Left-45 Feather Bar -->
      <polygon points="105,65 145,45 275,180 235,205" fill="#10141A"/>
      <circle cx="135" cy="70" r="10" fill="#FFFFFF"/>
      <circle cx="168" cy="105" r="10" fill="#FFFFFF"/>
      <circle cx="201" cy="140" r="10" fill="#FFFFFF"/>
      <circle cx="234" cy="175" r="10" fill="#FFFFFF"/>
    </svg>`,
    'JN-401_double_yellow_feather_left.png'
  );
  const featherRes = await analyzeRailwaySignalImage(featherPath, 'JN-401_double_yellow_feather_left.png', 'JN-401 45 km/h');
  assert.ok(featherRes.heads.length >= 1, 'Expected at least 1 complex signal head');
  const mainHead = featherRes.heads[0];
  assert.equal(mainHead.visible_light_color, 'DOUBLE YELLOW');
  assert.equal(mainHead.signal_id, 'JN-401');
  assert.ok(mainHead.route_indication?.includes('FEATHER_LEFT_45'), `Expected FEATHER_LEFT_45, got ${mainHead.route_indication}`);
  const featherLenses = mainHead.detected_lenses.filter((l) => l.role === 'ROUTE_FEATHER');
  assert.ok(featherLenses.length >= 3, `Expected >=3 ROUTE_FEATHER lenses, got ${featherLenses.length}`);
  assert.equal(mainHead.recommended_speed_kmh, 45);
  assert.equal(mainHead.verification_status, 'REVIEW_REQUIRED');

  // 2. RED main head + Miniature Calling-On white lamp directly beneath on same mast
  const callingOnPath = await renderPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="360" height="520">
      <rect width="360" height="520" fill="#8297AB"/>
      <rect x="130" y="60" width="100" height="250" rx="20" fill="#12161D"/>
      <circle cx="180" cy="120" r="20" fill="#232830"/>
      <circle cx="180" cy="190" r="20" fill="#232830"/>
      <circle cx="180" cy="260" r="23" fill="#FF1E1E"/>
      <!-- Calling-on miniature lamp mounted underneath -->
      <rect x="148" y="340" width="64" height="64" rx="12" fill="#12161D"/>
      <circle cx="180" cy="372" r="11" fill="#FFFFFF"/>
    </svg>`,
    'SIG-502_red_calling_on.png'
  );
  const coRes = await analyzeRailwaySignalImage(callingOnPath, 'SIG-502_red_calling_on.png', 'SIG-502 CO');
  assert.ok(coRes.heads.length >= 1);
  assert.ok(
    coRes.heads.some((h) => h.visible_light_color === 'RED + CALLING-ON' || h.subsidiary_signal?.includes('CALLING_ON')),
    `Expected RED + CALLING-ON subsidiary detection, got ${JSON.stringify(coRes.heads.map((h) => ({ color: h.visible_light_color, sub: h.subsidiary_signal })))}`
  );

  // 3. Standalone 2-lamp Diagonal Position-Light Shunt Proceed Signal
  const shuntPath = await renderPng(
    `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="320">
      <rect width="320" height="320" fill="#7E93A6"/>
      <rect x="90" y="90" width="140" height="140" rx="18" fill="#12161C"/>
      <circle cx="130" cy="190" r="14" fill="#FFFFFF"/>
      <circle cx="190" cy="130" r="14" fill="#FFFFFF"/>
    </svg>`,
    'SH-77_shunt_off.png'
  );
  const shuntRes = await analyzeRailwaySignalImage(shuntPath, 'SH-77_shunt_off.png');
  assert.equal(shuntRes.heads.length, 1);
  assert.equal(shuntRes.heads[0].signal_id, 'SH-77');
  assert.equal(shuntRes.heads[0].visible_light_color, 'WHITE (DIAGONAL SHUNT)');
  assert.equal(shuntRes.heads[0].signal_aspect, 'Shunt Off (Diagonal White)');

  fs.rmSync(complexDir, { recursive: true, force: true });
});

