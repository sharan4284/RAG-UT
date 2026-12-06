import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import zlib from 'node:zlib';
import sharp from 'sharp';
import ExcelJS from 'exceljs';
import { createAppServer } from '../server.ts';
import { runLocalOcrOnImage } from './ocrEngine.ts';
import { parseUploadedDocument } from './documentParser.ts';
import { analyzeRailwaySignalImage } from './railwaySignalCv.ts';
import {
  classifyDocumentDomain,
  extractDocumentMetadata,
  extractStructuredRecords,
  validateExtractedDataset,
} from './ragEngine.ts';
import { buildXlsxBufferFromRecords, validateFormulaSyntax } from './excelEngine.ts';

function buildRealPdfBuffer(pagesLines: string[][]): Buffer {
  const esc = (s: string) => s.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
  const objects: string[] = [];
  const pageCount = pagesLines.length;
  const pageObjNums: number[] = [];
  for (let i = 0; i < pageCount; i++) {
    pageObjNums.push(3 + i * 2);
  }

  objects.push('1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n');
  objects.push(
    `2 0 obj << /Type /Pages /Kids [${pageObjNums.map((n) => `${n} 0 R`).join(' ')}] /Count ${pageCount} >> endobj\n`
  );

  const fontObjNum = 3 + pageCount * 2;
  for (let i = 0; i < pageCount; i++) {
    const pObj = 3 + i * 2;
    const cObj = 4 + i * 2;
    const textOps = pagesLines[i]
      .map((line, idx) => `BT /F1 10 Tf 36 ${750 - idx * 18} Td (${esc(line)}) Tj ET`)
      .join('\n');
    objects.push(
      `${pObj} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${cObj} 0 R /Resources << /Font << /F1 ${fontObjNum} 0 R >> >> >> endobj\n`
    );
    objects.push(
      `${cObj} 0 obj << /Length ${Buffer.byteLength(textOps, 'utf8')} >> stream\n${textOps}\nendstream endobj\n`
    );
  }
  objects.push(`${fontObjNum} 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n`);

  let body = '%PDF-1.4\n';
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(body, 'utf8'));
    body += obj;
  }
  const xrefPos = Buffer.byteLength(body, 'utf8');
  body += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i < offsets.length; i++) {
    body += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  body += `trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return Buffer.from(body, 'utf8');
}

function buildFlateImagePdf(width: number, height: number, rgbRaw: Buffer): Buffer {
  const compressed = zlib.deflateSync(rgbRaw);
  const imgHeader = `4 0 obj << /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${compressed.length} >> stream\n`;
  const imgFooter = '\nendstream endobj\n';

  const contentOp = `q ${width} 0 0 ${height} 40 400 cm /Im1 Do Q`;
  const obj1 = Buffer.from('1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n', 'utf8');
  const obj2 = Buffer.from('2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n', 'utf8');
  const obj3 = Buffer.from(
    '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /XObject << /Im1 4 0 R >> >> >> endobj\n',
    'utf8'
  );
  const obj4 = Buffer.concat([Buffer.from(imgHeader, 'latin1'), compressed, Buffer.from(imgFooter, 'latin1')]);
  const obj5 = Buffer.from(
    `5 0 obj << /Length ${Buffer.byteLength(contentOp, 'utf8')} >> stream\n${contentOp}\nendstream endobj\n`,
    'utf8'
  );

  const header = Buffer.from('%PDF-1.4\n', 'utf8');
  const objs = [obj1, obj2, obj3, obj4, obj5];
  const offsets: number[] = [0];
  let curLen = header.length;
  for (const o of objs) {
    offsets.push(curLen);
    curLen += o.length;
  }
  const xrefPos = curLen;
  let xref = `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i < offsets.length; i++) {
    xref += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  xref += `trailer << /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return Buffer.concat([header, ...objs, Buffer.from(xref, 'utf8')]);
}

test('Scenario Suite 1-8: OCR orientation/skew, FlateDecode PDF, multi-signal CV, cost reconciliation, RAG filters & security', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-comp20-'));
  const outputsDir = path.join(tmpDir, 'outputs');
  fs.mkdirSync(outputsDir, { recursive: true });

  // ── 1. OCR orientation probe (180 deg upside-down) + deskew (+3 deg tilt) without EXIF ──
  const rotatedSvg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="840" height="260">
      <rect width="100%" height="100%" fill="#FFFFFF"/>
      <text x="40" y="90" font-family="DejaVu Sans, Arial, sans-serif" font-size="38" font-weight="bold" fill="#000000">INVOICE INV-9082</text>
      <text x="40" y="165" font-family="DejaVu Sans, Arial, sans-serif" font-size="34" font-weight="bold" fill="#000000">TOTAL USD 1250</text>
    </svg>`;
  const upsideDownPng = await sharp(Buffer.from(rotatedSvg)).rotate(180).png().toBuffer();
  const ocrRot = await runLocalOcrOnImage(upsideDownPng);
  assert.ok(ocrRot.quality.orientation_deg && ocrRot.quality.orientation_deg !== 0, 'Expected auto orientation correction for upside-down image');
  assert.match(ocrRot.text.toUpperCase(), /9082|1250|INVOICE|TOTAL/, 'Upside-down OCR should recover invoice keywords');

  const skewedPng = await sharp(Buffer.from(rotatedSvg)).rotate(3, { background: '#FFFFFF' }).png().toBuffer();
  const ocrSkew = await runLocalOcrOnImage(skewedPng);
  assert.ok((ocrSkew.quality.skew_angle_deg || 0) < 0, 'Expected negative deskew correction for +3 deg tilted text');
  assert.match(ocrSkew.text.toUpperCase(), /9082|1250|INVOICE|TOTAL/, 'Deskewed OCR should recover invoice keywords');

  // ── 2. Scanned PDF with compressed /FlateDecode /DeviceRGB Image XObject ──
  const scannedSvg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="760" height="220">
      <rect width="100%" height="100%" fill="#FFFFFF"/>
      <text x="40" y="95" font-family="DejaVu Sans, Arial, sans-serif" font-size="36" font-weight="bold" fill="#000000">SIGNAL SIG-401</text>
      <text x="40" y="165" font-family="DejaVu Sans, Arial, sans-serif" font-size="34" font-weight="bold" fill="#000000">VOLTAGE 24V PASS</text>
    </svg>`;
  const { data: rawRgb, info: rawInfo } = await sharp(Buffer.from(scannedSvg))
    .flatten({ background: '#FFFFFF' })
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  const flatePdfPath = path.join(tmpDir, 'scanned_flate.pdf');
  fs.writeFileSync(flatePdfPath, buildFlateImagePdf(rawInfo.width, rawInfo.height, rawRgb));
  const parsedFlate = await parseUploadedDocument({
    documentId: 101,
    filePath: flatePdfPath,
    filename: 'scanned_flate.pdf',
    outputsDir,
  });
  assert.ok(parsedFlate.pages.length >= 1, 'FlateDecode scanned PDF should emit at least 1 page');
  assert.match(parsedFlate.pages[0].text.toUpperCase(), /401|24V|SIGNAL|VOLTAGE/, 'FlateDecode XObject should be inflated & OCRed');

  // ── 3A. Multi-signal gantry image with spatially distinct OCR IDs ──
  const gantrySvg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="840" height="380">
      <rect width="100%" height="100%" fill="#E2E8F0"/>
      <rect x="85" y="30" width="120" height="210" rx="22" fill="#0F172A" stroke="#334155" stroke-width="4"/>
      <circle cx="145" cy="85" r="28" fill="#FF1E1E"/>
      <circle cx="145" cy="175" r="24" fill="#1E293B"/>
      <rect x="45" y="260" width="210" height="72" rx="6" fill="#FFFFFF" stroke="#94A3B8" stroke-width="2"/>
      <text x="75" y="308" font-family="DejaVu Sans, Arial, sans-serif" font-size="34" font-weight="bold" fill="#000000">SIG-101</text>

      <rect x="535" y="30" width="120" height="210" rx="22" fill="#0F172A" stroke="#334155" stroke-width="4"/>
      <circle cx="595" cy="85" r="24" fill="#1E293B"/>
      <circle cx="595" cy="175" r="28" fill="#10F550"/>
      <rect x="495" y="260" width="210" height="72" rx="6" fill="#FFFFFF" stroke="#94A3B8" stroke-width="2"/>
      <text x="525" y="308" font-family="DejaVu Sans, Arial, sans-serif" font-size="34" font-weight="bold" fill="#000000">SIG-204</text>
    </svg>`;
  const gantryPath = path.join(tmpDir, 'yard_gantry.png');
  await sharp(Buffer.from(gantrySvg)).png().toFile(gantryPath);
  const parsedGantry = await parseUploadedDocument({
    documentId: 102,
    filePath: gantryPath,
    filename: 'yard_gantry.png',
    outputsDir,
  });
  const gantryHeads = parsedGantry.signalAnalyses[0]?.result?.heads || [];
  assert.ok(gantryHeads.length >= 2, `Expected >=2 heads on gantry, got ${gantryHeads.length}`);
  const detectedIds = gantryHeads.map((s) => s.signal_id);
  assert.ok(detectedIds.includes('SIG-101') && detectedIds.includes('SIG-204'), `Expected distinct SIG-101 & SIG-204, got ${detectedIds.join(', ')}`);

  // ── 3B. White background chart with colored dots must NOT falsely trigger Railway CV ──
  const chartSvg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="640" height="400">
      <rect width="100%" height="100%" fill="#FFFFFF"/>
      <circle cx="140" cy="180" r="18" fill="#EF4444"/>
      <circle cx="320" cy="180" r="18" fill="#22C55E"/>
      <circle cx="500" cy="180" r="18" fill="#F59E0B"/>
    </svg>`;
  const chartPath = path.join(tmpDir, 'quarterly_status_chart.png');
  await sharp(Buffer.from(chartSvg)).png().toFile(chartPath);
  const chartCv = await analyzeRailwaySignalImage(chartPath, 'quarterly_status_chart.png', 'Q1 KPI metrics summary');
  assert.equal(chartCv.is_railway_signal_scene, false);
  assert.equal(chartCv.heads.length, 0);

  // ── 4. Multi-page headerless PDF table continuation merging ──
  const twoPageTablePdfPath = path.join(tmpDir, 'multipage_boq.pdf');
  const twoPagePdf = buildRealPdfBuffer([
    [
      'Item Code  |  Description  |  Unit  |  Qty  |  Rate  |  Amount',
      'ITM-001  |  Copper Feeder Cable  |  Meter  |  10  |  45.00  |  450.00',
      'ITM-002  |  Point Clamp Kit  |  Nos  |  2  |  125.00  |  250.00',
    ],
    [
      'ITM-003  |  Track Relay Box  |  Nos  |  4  |  250.00  |  1000.00',
      'ITM-004  |  Signal Trunk Cable  |  Meter  |  10  |  25.00  |  250.00',
    ],
  ]);
  fs.writeFileSync(twoPageTablePdfPath, twoPagePdf);
  const parsedTwoPage = await parseUploadedDocument({
    documentId: 103,
    filePath: twoPageTablePdfPath,
    filename: 'multipage_boq.pdf',
    outputsDir,
  });
  assert.equal(parsedTwoPage.tables.length, 1, 'Page 2 headerless rows should merge into Page 1 table');
  assert.equal(parsedTwoPage.tables[0].rows.length, 4, 'Merged table should contain all 4 data rows');

  // ── 5. Cost estimation Grand Total reconciliation & Analytics_Summary + Excel dataValidation ──
  const costRecords = extractStructuredRecords({
    documentId: 104,
    sessionId: 'sess_cost',
    filename: 'cost_estimate.pdf',
    domain: 'cost_sheet',
    pages: [
      {
        page: 1,
        text: 'Subtotal: 500.00\nTax: 50.00\nGrand Total: 620.00',
        word_count: 8,
        ocr_engine: 'test',
      },
    ],
    tables: [
      {
        id: 1,
        document_id: 104,
        page_number: 1,
        table_index: 1,
        title: 'BOQ',
        headers: ['Item Code', 'Description', 'Unit', 'Qty', 'Rate', 'Amount'],
        rows: [
          ['C-1', 'Switch Motor', 'Nos', '2', '250', '500'],
          ['Subtotal', '', '', '', '', '500'],
          ['Tax', '', '', '', '', '50'],
          ['Grand Total', '', '', '', '', '620'],
        ],
        extraction_method: 'test',
        confidence: 0.95,
      },
    ],
    signals: [],
    keyValues: [
      { key: 'Subtotal', value: '500.00', page: 1 },
      { key: 'Tax', value: '50.00', page: 1 },
      { key: 'Grand Total', value: '620.00', page: 1 },
    ],
    nextRecordId: (() => {
      let id = 1;
      return () => id++;
    })(),
  });
  const qc = validateExtractedDataset({
    records: costRecords,
    tables: [
      {
        id: 1,
        document_id: 104,
        page_number: 1,
        table_index: 1,
        title: 'BOQ',
        headers: ['Item Code', 'Description', 'Unit', 'Qty', 'Rate', 'Amount'],
        rows: [
          ['C-1', 'Switch Motor', 'Nos', '2', '250', '500'],
          ['Subtotal', '', '', '', '', '500'],
          ['Tax', '', '', '', '', '50'],
          ['Grand Total', '', '', '', '', '620'],
        ],
        extraction_method: 'test',
        confidence: 0.95,
      },
    ],
    keyValues: [
      { key: 'Subtotal', value: '500.00' },
      { key: 'Tax', value: '50.00' },
      { key: 'Grand Total', value: '620.00' },
    ],
  });
  assert.equal(qc.total_reconciliation_status, 'mismatch');
  assert.ok(qc.warnings.some((w) => /Grand Total/i.test(w)), 'Should flag Subtotal + Tax != Grand Total mismatch');
  assert.ok(costRecords.some((r) => r.value === '620'), 'Extracted source Grand Total 620 must never be mutated');

  // Verify Excel export with Analytics_Summary formulas & Verification Status dropdown
  const signalRecords = extractStructuredRecords({
    documentId: 105,
    sessionId: 'sess_sig',
    filename: 'yard_gantry.png',
    domain: 'railway_signal',
    pages: [{ page: 1, text: 'SIG-101 Red', word_count: 2, ocr_engine: 'test' }],
    tables: [],
    signals: gantryHeads.map((s, idx) => ({
      id: idx + 1,
      document_id: 105,
      session_id: 'sess_sig',
      ...s,
      image_url: '/outputs/doc_105/page_1.png',
      image_width: 840,
      image_height: 380,
      human_verified_by: '',
      human_verified_at: null,
      human_notes: '',
      created_at: new Date().toISOString(),
    })),
    nextRecordId: (() => {
      let id = 1;
      return () => id++;
    })(),
  });
  const xlsxBuf = await buildXlsxBufferFromRecords('Signals', signalRecords, true);
  const wbVerify = new ExcelJS.Workbook();
  await wbVerify.xlsx.load(xlsxBuf as any);
  assert.equal(wbVerify.worksheets.length, 2);
  assert.equal(wbVerify.worksheets[1].name, 'Analytics_Summary');
  const sumFormulaCell = wbVerify.worksheets[1].getCell('B3').value as any;
  assert.ok(sumFormulaCell && typeof sumFormulaCell === 'object' && /COUNTA/.test(sumFormulaCell.formula || ''));
  const dataWs = wbVerify.worksheets[0];
  const verColIdx = (dataWs.getRow(1).values as any[]).findIndex((v) => String(v || '').trim() === 'Validation Status');
  assert.ok(verColIdx >= 1, 'Signals sheet should include Validation Status column');
  const dv = dataWs.getCell(2, verColIdx).dataValidation;
  assert.equal(dv?.type, 'list');
  assert.ok(dv?.formulae?.[0]?.includes('NEEDS_REVIEW'));
  assert.ok(dv?.formulae?.[0]?.includes('VERIFIED'));

  // ── 6, 7 & 8. HTTP E2E: Security guards, RAG filters, XLSX+Summary, Consecutive Uploads & Restart ──
  const { server, store, worker } = createAppServer(tmpDir);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const addr = server.address() as { port: number };
  const baseUrl = `http://127.0.0.1:${addr.port}`;

  try {
    // 7A: PersistentStore HMAC derivation check
    const k1 = store.deriveHmacKey('excelflow-oauth-state');
    const k2 = store.deriveHmacKey('excelflow-oauth-state');
    assert.equal(k1.length, 32);
    assert.ok(k1.equals(k2));

    // 7B: Untrusted Origin guard blocks forged POST /api/settings
    const evilOriginRes = await fetch(`${baseUrl}/api/settings`, {
      method: 'PUT',
      headers: {
        'Content-Type': 'application/json',
        Origin: 'https://evil-attacker.example.com',
      },
      body: JSON.stringify({ operating_mode: 'review' }),
    });
    assert.equal(evilOriginRes.status, 403);

    // 7C: Cross-session OAuth recent_state_fallback hijacking rejected
    store.state.oauthStates['victim_state_123'] = {
      state: 'victim_state_123',
      session_id: 'session_victim_abc',
      redirect_uri: `${baseUrl}/api/excel/online/callback`,
      code_verifier: 'verifier_xyz',
      created_at: Date.now(),
    };
    store.saveNow();
    const hijackRes = await fetch(`${baseUrl}/api/excel/online/callback?code=fake_code&state=unknown_state`, {
      headers: { Cookie: 'excelflow_session=session_attacker_999' },
    });
    const hijackHtml = await hijackRes.text();
    assert.ok(store.state.oauthStates['victim_state_123'], 'Victim OAuth state must NOT be consumed by attacker session');
    assert.match(hijackHtml, /OAuth|session|client|error|failed/i);

    // 8A: Consecutive uploads (Cost CSV -> Railway Signal PNG -> Corrupt PDF) with authenticated session
    const authRes = await fetch(`${baseUrl}/api/auth/register`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ username: 'qa_tester', email: 'qa@excelflow.test', password: 'StrongPassword1!' }),
    });
    assert.equal(authRes.status, 200);
    const authJson = (await authRes.json()) as any;
    const authHeaders = { Authorization: `Bearer ${authJson.access_token}` };

    await fetch(`${baseUrl}/api/excel/auto-connect`, {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ open_in_desktop: false }),
    });

    const csvText = 'Item Code,Description,Unit,Qty,Rate,Amount\nR-10,Relay Coil,Nos,3,120,360\nR-11,Mast Lamp,Nos,2,80,160\n';
    const uploadCsvFd = new FormData();
    uploadCsvFd.append('files', new Blob([csvText], { type: 'text/csv' }), 'cost_boq.csv');
    const up1 = await fetch(`${baseUrl}/api/upload?auto_process=true`, {
      method: 'POST',
      headers: authHeaders,
      body: uploadCsvFd,
    });
    assert.equal(up1.status, 200);
    const up1Docs = (await up1.json()) as any[];
    const csvDocId = up1Docs[0].id;

    // Wait for completion
    for (let i = 0; i < 60; i++) {
      const st = (await (await fetch(`${baseUrl}/api/documents/${csvDocId}/processing-status`, { headers: authHeaders })).json()) as any;
      if (st.overall_status === 'completed' || st.overall_status === 'failed') break;
      await new Promise((r) => setTimeout(r, 80));
    }

    // 6: Hybrid RAG metadata filtering via HTTP
    const ragAllRes = await fetch(`${baseUrl}/api/documents/${csvDocId}/rag-query`, {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ query: 'Relay Coil', chunk_type: 'table', page_number: 1 }),
    });
    assert.equal(ragAllRes.status, 200);
    const ragAll = (await ragAllRes.json()) as any;
    assert.ok(ragAll.retrieved_count >= 1, 'Table filter on page 1 should match Relay Coil');
    assert.ok(ragAll.results.every((r: any) => r.chunk_type === 'table' && r.page_number === 1));

    const ragMissRes = await fetch(`${baseUrl}/api/documents/${csvDocId}/rag-query`, {
      method: 'POST',
      headers: { ...authHeaders, 'Content-Type': 'application/json' },
      body: JSON.stringify({ query: 'Relay Coil', page_number: 99 }),
    });
    const ragMiss = (await ragMissRes.json()) as any;
    assert.equal(ragMiss.retrieved_count, 0, 'Non-existent page filter should return 0 hits');

    // Export Excel with ?include_summary=true
    const sumExpRes = await fetch(`${baseUrl}/api/documents/${csvDocId}/export-excel?include_summary=true`, {
      headers: authHeaders,
    });
    assert.equal(sumExpRes.status, 200);
    const sumExpBuf = Buffer.from(await sumExpRes.arrayBuffer());
    const expWb = new ExcelJS.Workbook();
    await expWb.xlsx.load(sumExpBuf as any);
    assert.ok(expWb.getWorksheet('Analytics_Summary'), 'Exported XLSX with include_summary=true must contain Analytics_Summary');

    // 0-byte empty upload rejected upfront with HTTP 400
    const emptyFd = new FormData();
    emptyFd.append('files', new Blob([], { type: 'application/pdf' }), 'empty.pdf');
    const emptyRes = await fetch(`${baseUrl}/api/upload?auto_process=true`, {
      method: 'POST',
      headers: authHeaders,
      body: emptyFd,
    });
    assert.equal(emptyRes.status, 400);

    // Non-empty corrupt PDF fails gracefully in background worker without breaking session
    const corruptFd = new FormData();
    corruptFd.append('files', new Blob(['NOT_A_VALID_PDF_STREAM'], { type: 'application/pdf' }), 'broken.pdf');
    const upCorrupt = await fetch(`${baseUrl}/api/upload?auto_process=true`, {
      method: 'POST',
      headers: authHeaders,
      body: corruptFd,
    });
    assert.equal(upCorrupt.status, 200);
    const corruptDocs = (await upCorrupt.json()) as any[];
    const corruptDocId = corruptDocs[0].id;
    let corruptStatus = '';
    for (let i = 0; i < 60; i++) {
      const st = (await (await fetch(`${baseUrl}/api/documents/${corruptDocId}/processing-status`, { headers: authHeaders })).json()) as any;
      if (st.overall_status === 'failed' || st.overall_status === 'completed') {
        corruptStatus = st.overall_status;
        break;
      }
      await new Promise((r) => setTimeout(r, 80));
    }
    assert.equal(corruptStatus, 'failed', 'Corrupt PDF bytes must enter failed state cleanly');

    // 8B: Restart persistence check — recreate server on same tmpDir & verify records + RAG persist
    await worker.stop(3000);
    await new Promise<void>((resolve) => server.close(() => resolve()));

    const srv2 = createAppServer(tmpDir);
    await new Promise<void>((resolve) => srv2.server.listen(0, '127.0.0.1', resolve));
    const addr2 = srv2.server.address() as { port: number };
    const baseUrl2 = `http://127.0.0.1:${addr2.port}`;
    try {
      const docsAfterRestart = (await (await fetch(`${baseUrl2}/api/documents`, { headers: authHeaders })).json()) as any[];
      assert.ok(docsAfterRestart.some((d) => d.id === csvDocId && d.status === 'completed'), 'Processed document must persist across server restart');
      const ragRestart = (await (
        await fetch(`${baseUrl2}/api/documents/${csvDocId}/rag-query`, {
          method: 'POST',
          headers: { ...authHeaders, 'Content-Type': 'application/json' },
          body: JSON.stringify({ query: 'Relay Coil', chunk_type: 'table' }),
        })
      ).json()) as any;
      assert.ok(ragRestart.retrieved_count >= 1, 'Persisted RAG vectors must remain queryable after restart');
    } finally {
      await srv2.worker.stop(3000);
      await new Promise<void>((resolve) => srv2.server.close(() => resolve()));
    }
  } finally {
    await worker.stop(3000);
    await new Promise<void>((resolve) => {
      if (server.listening) server.close(() => resolve());
      else resolve();
    });
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('Scenario 9: Every uploaded image or document creates a new dedicated worksheet in connected workbooks across auto, review, manual update, sync trigger, and browser update-bytes', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-newsheet-'));
  const { server, worker, store } = createAppServer(tmpDir);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const addr = server.address() as { port: number };
  const baseUrl = `http://127.0.0.1:${addr.port}`;

  try {
    // Seed session cookie & connect a custom workbook with an existing 'Master' worksheet
    const authRes = await fetch(`${baseUrl}/api/auth/me`);
    const cookie = (authRes.headers.get('set-cookie') || '').split(';')[0];
    const headers: Record<string, string> = cookie ? { Cookie: cookie } : {};

    const customWbPath = path.join(store.workbooksDir, 'User_Connected_Master.xlsx');
    const initWb = new ExcelJS.Workbook();
    const masterSheet = initWb.addWorksheet('Master');
    masterSheet.addRow(['Baseline', 'Amount']);
    masterSheet.addRow(['OpeningBalance', 900]);
    await initWb.xlsx.writeFile(customWbPath);

    const connRes = await fetch(`${baseUrl}/api/excel/connect`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        file_path: customWbPath,
        worksheet_name: 'Master',
        operating_mode: 'auto',
        separate_worksheet_per_doc: true,
      }),
    });
    assert.equal(connRes.status, 200);

    const waitDocDone = async (docId: number) => {
      for (let i = 0; i < 80; i++) {
        const st = (await (
          await fetch(`${baseUrl}/api/documents/${docId}/processing-status`, { headers })
        ).json()) as any;
        if (st.overall_status === 'completed' || st.overall_status === 'failed') return st;
        await new Promise((r) => setTimeout(r, 80));
      }
      throw new Error(`Doc #${docId} timed out`);
    };

    // 1. Upload an image in auto mode -> creates new sheet #1
    const imgSvg = Buffer.from(
      `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="240">
        <rect width="320" height="240" fill="#0f172a"/>
        <circle cx="160" cy="80" r="24" fill="#ef4444"/>
        <text x="115" y="150" fill="#ffffff" font-size="22" font-family="sans-serif">SIG-301</text>
      </svg>`
    );
    const pngBuf = await sharp(imgSvg).png().toBuffer();
    const fd1 = new FormData();
    fd1.append('files', new Blob([new Uint8Array(pngBuf)], { type: 'image/png' }), 'north_signal.png');
    const up1 = await (await fetch(`${baseUrl}/api/upload?auto_process=true`, { method: 'POST', headers, body: fd1 })).json() as any[];
    const st1 = await waitDocDone(up1[0].id);
    assert.equal(st1.overall_status, 'completed');

    // 2. Upload a PDF document in auto mode -> creates new sheet #2
    const pdfBuf = buildRealPdfBuffer([[
      'Invoice Number: INV-9901',
      'Vendor: Metro Signalling Co',
      'Total Amount: 12500.00',
    ]]);
    const fd2 = new FormData();
    fd2.append('files', new Blob([new Uint8Array(pdfBuf)], { type: 'application/pdf' }), 'metro_invoice.pdf');
    const up2 = await (await fetch(`${baseUrl}/api/upload?auto_process=true`, { method: 'POST', headers, body: fd2 })).json() as any[];
    const st2 = await waitDocDone(up2[0].id);
    assert.equal(st2.overall_status, 'completed');

    // 3. Upload CSV in review mode, then call POST /api/excel/update passing 'Master' (workbook default) -> still creates NEW sheet #3!
    const fd3 = new FormData();
    fd3.append('files', new Blob(['Item,Qty,Rate,Amount\nTrack Relay,2,1500,3000\n'], { type: 'text/csv' }), 'review_boq.csv');
    const up3 = await (
      await fetch(`${baseUrl}/api/upload?auto_process=true&operating_mode=review`, { method: 'POST', headers, body: fd3 })
    ).json() as any[];
    const st3 = await waitDocDone(up3[0].id);
    assert.equal(st3.overall_status, 'completed');

    const manualUpdateRes = (await (
      await fetch(`${baseUrl}/api/excel/update`, {
        method: 'POST',
        headers: { ...headers, 'Content-Type': 'application/json' },
        body: JSON.stringify({
          document_id: up3[0].id,
          file_path: customWbPath,
          worksheet_name: 'Master',
        }),
      })
    ).json()) as any;
    assert.equal(manualUpdateRes.verified, true);
    assert.notEqual(manualUpdateRes.worksheet_name, 'Master');

    // 4. Upload second CSV in review mode, then call POST /api/sync/trigger -> creates NEW sheet #4!
    const fd4 = new FormData();
    fd4.append('files', new Blob(['Signal ID,Aspect,Station\nS-880,GREEN,Central\n'], { type: 'text/csv' }), 'review_signals.csv');
    const up4 = await (
      await fetch(`${baseUrl}/api/upload?auto_process=true&operating_mode=review`, { method: 'POST', headers, body: fd4 })
    ).json() as any[];
    const st4 = await waitDocDone(up4[0].id);
    assert.equal(st4.overall_status, 'completed');

    const syncTrigRes = (await (
      await fetch(`${baseUrl}/api/sync/trigger`, {
        method: 'POST',
        headers: { ...headers, 'Content-Type': 'application/json' },
        body: JSON.stringify({ document_id: up4[0].id, destinations: ['desktop'] }),
      })
    ).json()) as any;
    assert.equal(syncTrigRes.destinations.desktop.status, 'SYNCED');
    assert.notEqual(syncTrigRes.destinations.desktop.worksheet_name, 'Master');

    // Verify all 4 uploads created 4 distinct NEW worksheets in User_Connected_Master.xlsx & kept Master intact
    const verifyWb = new ExcelJS.Workbook();
    await verifyWb.xlsx.readFile(customWbPath);
    const allSheetNames = verifyWb.worksheets.map((w) => w.name);
    assert.ok(allSheetNames.includes('Master'), 'Original connected worksheet Master must be preserved');
    assert.equal(verifyWb.getWorksheet('Master')!.getRow(2).getCell(2).value, 900);
    assert.equal(allSheetNames.length, 5, `Expected Master + 4 new upload sheets, got: ${allSheetNames.join(', ')}`);
    assert.equal(new Set(allSheetNames).size, 5, 'All created worksheet names must be strictly unique');

    // 5. Browser handle update-bytes flow: passing generic 'Extracted_Data' with multiple documents creates separate sheets per doc
    const emptyBytesWb = new ExcelJS.Workbook();
    emptyBytesWb.addWorksheet('ExistingTab').addRow(['KeepMe']);
    const startBuf = Buffer.from(await emptyBytesWb.xlsx.writeBuffer());

    const bytesForm = new FormData();
    bytesForm.append('workbook_file', new Blob([new Uint8Array(startBuf)]), 'BrowserLocal.xlsx');
    bytesForm.append('document_ids', `${up1[0].id},${up2[0].id}`);
    bytesForm.append('worksheet_name', 'Extracted_Data');
    const bytesRes = await fetch(`${baseUrl}/api/excel/update-bytes`, {
      method: 'POST',
      headers,
      body: bytesForm,
    });
    assert.equal(bytesRes.status, 200);
    const bytesStats = JSON.parse(bytesRes.headers.get('x-excelflow-sync-stats') || '{}');
    assert.equal(bytesStats.worksheets_written.length, 2);
    assert.notEqual(bytesStats.worksheets_written[0], bytesStats.worksheets_written[1]);

    const outBuf = Buffer.from(await bytesRes.arrayBuffer());
    const verifyBrowserWb = new ExcelJS.Workbook();
    await verifyBrowserWb.xlsx.load(outBuf as any);
    const browserSheets = verifyBrowserWb.worksheets.map((w) => w.name);
    assert.ok(browserSheets.includes('ExistingTab'));
    assert.equal(browserSheets.length, 3, `Expected ExistingTab + 2 per-upload tabs, got: ${browserSheets.join(', ')}`);
  } finally {
    await worker.stop(3000);
    await new Promise<void>((resolve) => {
      if (server.listening) server.close(() => resolve());
      else resolve();
    });
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('Scenario 10: PO/Quotation/GST Invoice metadata, financial reconciliation, extended Excel formulas & Analytics_Summary', async () => {
  // 1. Domain classification across PO, Quotation, Invoice, Cost Sheet, and Railway Signalling
  assert.equal(
    classifyDocumentDomain('PO_2026_104.pdf', 'Purchase Order PO Number: PO-991 Supplier: Acme Ltd Ship To: Depot 4', 0),
    'purchase_order'
  );
  assert.equal(
    classifyDocumentDomain('Quote_44.pdf', 'Quotation Number: Q-44 Valid Until: 2026-12-31 Unit Price', 0),
    'quotation'
  );
  assert.equal(
    classifyDocumentDomain('Tax_Invoice_88.pdf', 'Tax Invoice Invoice No: INV-88 GSTIN: 27ABCDE1234F1Z5 CGST SGST Grand Total', 0),
    'financial_invoice'
  );
  assert.equal(
    classifyDocumentDomain('BOQ_Estimate_2026.pdf', 'Bill of Quantities BOQ Civil Works Subtotal Rate', 0),
    'cost_sheet'
  );
  assert.equal(
    classifyDocumentDomain('junction.png', 'railway signal aspect red caution main line', 0),
    'railway_signalling'
  );

  // 2. Document metadata extraction (GST + Invoice headers) without polluting table columns
  const meta = extractDocumentMetadata({
    domain: 'financial_invoice',
    keyValues: [
      { key: 'Invoice No', value: 'INV-2026-088' },
      { key: 'Invoice Date', value: '2026-11-15' },
      { key: 'Vendor', value: 'Metro Rail Systems Pvt Ltd' },
      { key: 'Customer', value: 'City Transit Authority' },
      { key: 'Seller GSTIN', value: '27AABCU9603R1ZM' },
      { key: 'Subtotal', value: '10000' },
      { key: 'CGST', value: '900' },
      { key: 'SGST', value: '900' },
      { key: 'Discount', value: '200' },
      { key: 'Grand Total', value: '11600' },
      { key: 'Amount Paid', value: '5000' },
      { key: 'Balance Due', value: '6600' },
    ],
  });
  assert.equal(meta['Invoice Number'], 'INV-2026-088');
  assert.equal(meta['Supplier GSTIN'], '27AABCU9603R1ZM');
  assert.equal(meta['CGST'], '900');
  assert.equal(meta['SGST'], '900');
  assert.equal(meta['Grand Total'], '11600');
  assert.equal(meta['Balance Due'], '6600');

  const nowIso = new Date().toISOString();

  // 3. Reconciled vs mismatched GST financial validation
  const okQc = validateExtractedDataset({
    records: [
      {
        id: 1,
        document_id: 1,
        session_id: 's1',
        row_group_id: 'r1',
        field_name: 'Amount',
        value: '10000',
        unit: 'INR',
        category: 'financial',
        page_number: 1,
        confidence: 0.99,
        validation_status: 'valid',
        validation_note: '',
        is_approved: false,
        source_ref: 'table_1',
        synced_to_excel: false,
        updated_at: nowIso,
      },
    ],
    tables: [],
    keyValues: [
      { key: 'Subtotal', value: '10000' },
      { key: 'CGST', value: '900' },
      { key: 'SGST', value: '900' },
      { key: 'Discount', value: '200' },
      { key: 'Grand Total', value: '11600' },
      { key: 'Amount Paid', value: '5000' },
      { key: 'Balance Due', value: '6600' },
    ],
  });
  assert.equal(okQc.warnings.length, 0, `Expected 0 reconciliation warnings, got: ${okQc.warnings.join('; ')}`);

  assert.equal(okQc.total_reconciliation_status, 'reconciled');

  const mismatchQc = validateExtractedDataset({
    records: [],
    tables: [],
    keyValues: [
      { key: 'Subtotal', value: '10000' },
      { key: 'CGST', value: '900' },
      { key: 'SGST', value: '900' },
      { key: 'Grand Total', value: '12500' }, // intentional discrepancy vs 11800
    ],
  });
  assert.equal(mismatchQc.total_reconciliation_status, 'mismatch');
  assert.ok(
    mismatchQc.warnings.some((w) => /differs from stated Grand Total/i.test(w)),
    `Expected Grand Total mismatch warning, got: ${mismatchQc.warnings.join('; ')}`
  );

  // 4. Extended Section 2.C formula allowlist & syntax validator
  const extendedFormulas = [
    '=UNIQUE(A2:A20)',
    '=FILTER(A2:D20, C2:C20>100)',
    '=SORT(A2:D20, 2, -1)',
    '=MAXIFS(D2:D20, B2:B20, "Paid")',
    '=MINIFS(D2:D20, B2:B20, "Open")',
    '=TEXTJOIN(", ", TRUE, A2:A5)',
    '=LEFT(TRIM(A2), 4)',
    '=RIGHT(MID(A2, 2, 6), 3)',
    '=LEN(A2)',
    '=YEAR(B2)&"-"&MONTH(B2)&"-"&DAY(B2)',
  ];
  for (const f of extendedFormulas) {
    const chk = validateFormulaSyntax(f);
    assert.equal(chk.valid, true, `Formula should validate cleanly: ${f} (${chk.reason})`);
  }
  assert.equal(validateFormulaSyntax('=EVAL("1+1")').valid, false);

  // 5. Workbook export includes Analytics_Summary with MAX/MIN & Document Metadata
  const xlsxBuf = await buildXlsxBufferFromRecords(
    'Tax_Invoice',
    [
      {
        id: 10,
        document_id: 2,
        session_id: 's1',
        row_group_id: 'row_1',
        field_name: 'Item',
        value: 'Relay Module',
        unit: '',
        category: 'financial',
        page_number: 1,
        confidence: 0.98,
        validation_status: 'approved',
        validation_note: '',
        is_approved: true,
        source_ref: 'table_1',
        synced_to_excel: false,
        updated_at: nowIso,
      },
      {
        id: 11,
        document_id: 2,
        session_id: 's1',
        row_group_id: 'row_1',
        field_name: 'Amount',
        value: '4500',
        unit: 'INR',
        category: 'financial',
        page_number: 1,
        confidence: 0.98,
        validation_status: 'approved',
        validation_note: '',
        is_approved: true,
        source_ref: 'table_1',
        synced_to_excel: false,
        updated_at: nowIso,
      },
      {
        id: 12,
        document_id: 2,
        session_id: 's1',
        row_group_id: 'row_2',
        field_name: 'Item',
        value: 'Signal Mast',
        unit: '',
        category: 'financial',
        page_number: 1,
        confidence: 0.97,
        validation_status: 'approved',
        validation_note: '',
        is_approved: true,
        source_ref: 'table_1',
        synced_to_excel: false,
        updated_at: nowIso,
      },
      {
        id: 13,
        document_id: 2,
        session_id: 's1',
        row_group_id: 'row_2',
        field_name: 'Amount',
        value: '7500',
        unit: 'INR',
        category: 'financial',
        page_number: 1,
        confidence: 0.97,
        validation_status: 'approved',
        validation_note: '',
        is_approved: true,
        source_ref: 'table_1',
        synced_to_excel: false,
        updated_at: nowIso,
      },
    ],
    true,
    meta
  );

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(xlsxBuf as any);
  const summaryWs = wb.getWorksheet('Analytics_Summary');
  assert.ok(summaryWs, 'Analytics_Summary worksheet must exist');
  const summaryText: string[] = [];
  summaryWs!.eachRow((row) => {
    summaryText.push(
      row.values
        ? (Array.isArray(row.values) ? row.values : Object.values(row.values))
            .map((v) => (v && typeof v === 'object' && 'formula' in v ? (v as any).formula : String(v ?? '')))
            .join(' | ')
        : ''
    );
  });
  const joined = summaryText.join('\n');
  assert.ok(/SUM\(/i.test(joined), 'Analytics_Summary must contain SUM formula');
  assert.ok(/AVERAGE\(/i.test(joined), 'Analytics_Summary must contain AVERAGE formula');
  assert.ok(/MAX\(/i.test(joined), 'Analytics_Summary must contain MAX formula');
  assert.ok(/MIN\(/i.test(joined), 'Analytics_Summary must contain MIN formula');
  assert.ok(/INV-2026-088/.test(joined), 'Analytics_Summary must include Invoice Number metadata');
  assert.ok(/27AABCU9603R1ZM/.test(joined), 'Analytics_Summary must include Supplier GSTIN metadata');
});

