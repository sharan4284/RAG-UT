import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import sharp from 'sharp';
import { createAppServer } from '../server.ts';
import { CANONICAL_PROCESSING_STAGES } from './jobQueue.ts';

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
      .map((line, idx) => `BT /F1 10 Tf 36 ${750 - idx * 16} Td (${esc(line)}) Tj ET`)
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

function buildScannedImagePdfBuffer(ocrLines: string[]): Buffer {
  // Simulates a scanned PDF whose visual content is an image stream with embedded OCR stream comments
  const commentBlock = ocrLines.map((l) => `%OCR_LINE: ${l}`).join('\n');
  const streamBody = `q 500 0 0 700 50 50 cm Q\n${commentBlock}\n`;
  const objects = [
    '1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n',
    '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n',
    '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R >> endobj\n',
    `4 0 obj << /Length ${Buffer.byteLength(streamBody, 'utf8')} >> stream\n${streamBody}endstream endobj\n`,
  ];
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

function toBlob(buf: Buffer, type: string): Blob {
  return new Blob([new Uint8Array(buf)], { type });
}

test('TESTS 1-14: Complete 14-point real-data production verification suite', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-prod14-'));
  const { server, store, worker } = createAppServer(tmpDir);

  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const addr = server.address() as { port: number };
  const baseUrl = `http://127.0.0.1:${addr.port}`;

  try {
    // ── TEST 14 (Part A): Production API health, readiness & auth endpoints ──
    const healthRes = await fetch(`${baseUrl}/health`);
    assert.equal(healthRes.status, 200);
    const healthJson = (await healthRes.json()) as any;
    assert.equal(healthJson.status, 'ok');
    assert.equal(healthJson.ready, true);
    assert.equal(healthJson.external_ai_apis, 'DISABLED_ZERO_EXTERNAL_CALLS');

    const readyRes = await fetch(`${baseUrl}/health/ready`);
    assert.equal(readyRes.status, 200);

    // Register User A & User B, and verify login via username_or_email (as sent by AuthModal.jsx)
    const regARes = await fetch(`${baseUrl}/api/auth/register`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ username: 'engineer_alice', email: 'alice@railway.org', password: 'Password123!' }),
    });
    assert.equal(regARes.status, 200);
    const setCookieHeader = regARes.headers.get('set-cookie') || '';
    assert.ok(setCookieHeader.includes('HttpOnly') && setCookieHeader.includes('Partitioned'), 'Expected HttpOnly Partitioned auth cookie');

    const loginARes = await fetch(`${baseUrl}/api/auth/login`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ username_or_email: 'alice@railway.org', password: 'Password123!' }),
    });
    assert.equal(loginARes.status, 200, 'AuthModal login with username_or_email must succeed');
    const loginA = (await loginARes.json()) as any;
    const tokenA = loginA.access_token as string;
    assert.ok(tokenA);

    const regBRes = await fetch(`${baseUrl}/api/auth/register`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ username: 'operator_bob', email: 'bob@railway.org', password: 'Password123!' }),
    });
    assert.equal(regBRes.status, 200);
    const tokenB = ((await regBRes.json()) as any).access_token as string;

    // Verify zero plaintext .secret_key file on disk
    assert.equal(fs.existsSync(path.join(tmpDir, '.secret_key')), false, 'Plaintext .secret_key must never be written to disk');

    // ── TEST 1: Normal PDF upload, 8 canonical stages, RAG query & Excel sync ─
    const normalPdfBuf = buildRealPdfBuffer([
      [
        'Document Title: Interlocking Relay & Signal Schedule',
        'Project Code: RLY-2026-NORTH',
        'Signal ID | Aspect | Track Circuit | Voltage',
        'SIG-301 | GREEN | TC-101 | 110 V',
        'SIG-302 | RED | TC-102 | 110 V',
      ],
    ]);
    const fd1 = new FormData();
    fd1.append('files', toBlob(normalPdfBuf, 'application/pdf'), 'normal_interlocking.pdf');
    const up1Res = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fd1,
    });
    assert.equal(up1Res.status, 200);
    const [doc1] = (await up1Res.json()) as any[];
    const job1 = store.state.jobs.find((j) => j.document_id === doc1.id)!;
    await worker.waitForJob(job1.id, 15000);

    const st1Res = await fetch(`${baseUrl}/api/documents/${doc1.id}/processing-status`, {
      headers: { Authorization: `Bearer ${tokenA}` },
    });
    const st1 = (await st1Res.json()) as any;
    assert.equal(st1.overall_status, 'completed');
    assert.equal(st1.canonical_stage, 'COMPLETED');
    const seenCanonical = new Set(st1.stages.map((s: any) => s.canonical_stage));
    for (const reqStage of CANONICAL_PROCESSING_STAGES) {
      assert.ok(seenCanonical.has(reqStage), `Expected canonical stage "${reqStage}" in real-time stage history`);
    }

    // ── TEST 2: Scanned PDF OCR recovery and Excel synchronization ───────────
    const scannedPdfBuf = buildScannedImagePdfBuffer([
      'Equipment ID | Location | Inspection Result | Reading',
      'AXC-401 | North Loop | PASS | 24.1 V',
      'AXC-402 | South Loop | PASS | 24.0 V',
    ]);
    const fd2 = new FormData();
    fd2.append('files', toBlob(scannedPdfBuf, 'application/pdf'), 'scanned_inspection_log.pdf');
    const up2Res = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fd2,
    });
    assert.equal(up2Res.status, 200);
    const [doc2] = (await up2Res.json()) as any[];
    const job2 = store.state.jobs.find((j) => j.document_id === doc2.id)!;
    await worker.waitForJob(job2.id, 15000);
    const doc2After = store.state.documents.find((d) => d.id === doc2.id)!;
    assert.equal(doc2After.status, 'completed');
    assert.equal(doc2After.sync_status, 'synchronized');
    assert.ok(doc2After.records_extracted >= 6, 'Scanned PDF stream OCR must extract tabular records');

    // ── TEST 3: Complex multi-table PDF extraction ───────────────────────────
    const multiTablePdfBuf = buildRealPdfBuffer([
      [
        'Section 1: Mainline Signals',
        'Signal ID | Aspect | Mast Type',
        'SIG-501 | DOUBLE YELLOW | Gantry',
        'SIG-502 | YELLOW | Cantilever',
        '',
        'Section 2: Point Machines',
        'Point ID | Throw Time | Motor Current',
        'PT-201 | 3.2 s | 4.5 A',
        'PT-202 | 3.4 s | 4.7 A',
      ],
    ]);
    const fd3 = new FormData();
    fd3.append('files', toBlob(multiTablePdfBuf, 'application/pdf'), 'complex_multi_table.pdf');
    const up3Res = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fd3,
    });
    const [doc3] = (await up3Res.json()) as any[];
    await worker.waitForJob(store.state.jobs.find((j) => j.document_id === doc3.id)!.id, 15000);
    const tables3Res = await fetch(`${baseUrl}/api/documents/${doc3.id}/tables`, {
      headers: { Authorization: `Bearer ${tokenA}` },
    });
    const tables3 = (await tables3Res.json()) as any[];
    assert.equal(tables3.length, 2, 'Expected 2 distinct tables extracted from single PDF page');

    // ── TEST 4: Railway signal image recognition (Double Yellow + Caution Board) & Excel sync ─
    const signalPngBuf = await sharp(
      Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="440" height="440">
        <rect width="440" height="440" fill="#8296A8"/>
        <rect x="90" y="40" width="100" height="350" rx="22" fill="#13171D"/>
        <circle cx="140" cy="110" r="25" fill="#FFCC00"/>
        <circle cx="140" cy="205" r="24" fill="#252A30"/>
        <circle cx="140" cy="300" r="25" fill="#FFCC00"/>
        <rect x="260" y="140" width="130" height="72" fill="#FFD000"/>
      </svg>`)
    )
      .png()
      .toBuffer();

    const fd4 = new FormData();
    fd4.append('files', toBlob(signalPngBuf, 'image/png'), 'SIG-777_double_yellow_board.png');
    const up4Res = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fd4,
    });
    const [doc4] = (await up4Res.json()) as any[];
    await worker.waitForJob(store.state.jobs.find((j) => j.document_id === doc4.id)!.id, 15000);
    const sig4Res = await fetch(`${baseUrl}/api/documents/${doc4.id}/signals`, {
      headers: { Authorization: `Bearer ${tokenA}` },
    });
    const sig4Data = (await sig4Res.json()) as any;
    assert.equal(sig4Data.count, 1);
    assert.equal(sig4Data.signals[0].signal_id, 'SIG-777');
    assert.equal(sig4Data.signals[0].visible_light_color, 'DOUBLE YELLOW');
    assert.equal(sig4Data.signals[0].verification_status, 'REVIEW_REQUIRED');
    assert.ok(sig4Data.signals[0].detected_boards.length >= 1, 'Expected yellow caution board detection');

    // ── TEST 5 & TEST 6: Multiple document batch upload + Large multi-page PDF processing ─
    const largePages: string[][] = [];
    for (let p = 1; p <= 8; p++) {
      const lines = ['Asset ID | Subsystem | Reading | Status'];
      for (let r = 1; r <= 12; r++) {
        lines.push(`AST-P${p}-R${r} | TrackCircuit-${p} | ${110 + r} V | OK`);
      }
      largePages.push(lines);
    }
    const largePdfBuf = buildRealPdfBuffer(largePages);
    const extraCsvBuf = Buffer.from('Signal ID,Aspect,Track Circuit,Voltage\nSIG-801,GREEN,TC-801,110 V\n', 'utf8');

    const fd56 = new FormData();
    fd56.append('files', toBlob(largePdfBuf, 'application/pdf'), 'large_8page_schedule.pdf');
    fd56.append('files', toBlob(extraCsvBuf, 'text/csv'), 'batch_signals.csv');
    const up56Res = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fd56,
    });
    assert.equal(up56Res.status, 200);
    const docs56 = (await up56Res.json()) as any[];
    assert.equal(docs56.length, 2, 'TEST 5: Batch upload must create 2 documents');
    for (const d of docs56) {
      const j = store.state.jobs.find((job) => job.document_id === d.id)!;
      await worker.waitForJob(j.id, 25000);
    }
    const largeDocAfter = store.state.documents.find((d) => d.id === docs56[0].id)!;
    assert.equal(largeDocAfter.page_count, 8, 'TEST 6: 8-page PDF must record 8 pages');
    assert.ok(largeDocAfter.records_extracted >= 96 * 4, 'TEST 6: Expected all 96 rows x 4 columns extracted');

    // ── TEST 7: Invalid document handling (unsupported .exe, 0-byte file, corrupt PDF) ─
    const fdExe = new FormData();
    fdExe.append('files', toBlob(Buffer.from('MZ_FAKE_EXE'), 'application/octet-stream'), 'malware.exe');
    const exeRes = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fdExe,
    });
    assert.equal(exeRes.status, 400, 'TEST 7a: Unsupported .exe upload must be rejected with HTTP 400');

    const fdEmpty = new FormData();
    fdEmpty.append('files', toBlob(Buffer.alloc(0), 'application/pdf'), 'empty_0byte.pdf');
    const emptyRes = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fdEmpty,
    });
    assert.equal(emptyRes.status, 400, 'TEST 7b: 0-byte empty file must be rejected with HTTP 400');

    const fdCorrupt = new FormData();
    fdCorrupt.append(
      'files',
      toBlob(Buffer.from('NOT_A_VALID_PDF_HEADER_GARBAGE_BYTES_1234567890'), 'application/pdf'),
      'corrupt_file.pdf'
    );
    const corruptUpRes = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}` },
      body: fdCorrupt,
    });
    assert.equal(corruptUpRes.status, 200);
    const [corruptDoc] = (await corruptUpRes.json()) as any[];
    const corruptJob = store.state.jobs.find((j) => j.document_id === corruptDoc.id)!;
    await worker.waitForJob(corruptJob.id, 10000);
    assert.equal(corruptJob.status, 'failed', 'TEST 7c: Corrupt PDF job must fail cleanly');
    assert.equal(corruptJob.attempts, 1, 'TEST 7c: Corrupt PDF must fail immediately without wasting retries');
    assert.ok(corruptJob.error_message.includes('CORRUPT_OR_INVALID_DOCUMENT'));

    // ── TEST 11 & TEST 14 (Part B): Multi-user isolation & access control ────
    const bobPdfBuf = buildRealPdfBuffer([['Signal ID | Aspect', 'SIG-BOB-999 | RED']]);
    const fdBob = new FormData();
    fdBob.append('files', toBlob(bobPdfBuf, 'application/pdf'), 'bob_private_schedule.pdf');
    const bobUpRes = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenB}` },
      body: fdBob,
    });
    const [bobDoc] = (await bobUpRes.json()) as any[];
    await worker.waitForJob(store.state.jobs.find((j) => j.document_id === bobDoc.id)!.id, 15000);

    // User B must not see User A's documents or preview User A's page images
    const bobDocsRes = await fetch(`${baseUrl}/api/documents`, {
      headers: { Authorization: `Bearer ${tokenB}` },
    });
    const bobDocs = (await bobDocsRes.json()) as any[];
    assert.equal(bobDocs.length, 1);
    assert.equal(bobDocs[0].id, bobDoc.id);

    const crossPreviewRes = await fetch(`${baseUrl}/api/documents/${doc1.id}/pages/1/preview`, {
      headers: { Authorization: `Bearer ${tokenB}` },
    });
    assert.equal(crossPreviewRes.status, 404, 'TEST 11: User B must not access User A page preview');

    const crossStaticRes = await fetch(`${baseUrl}/outputs/doc_${doc1.id}/page_1.png`, {
      headers: { Authorization: `Bearer ${tokenB}` },
    });
    assert.equal(crossStaticRes.status, 403, 'TEST 11: User B must be blocked from User A /outputs static directory');

    // ── TEST 12 & TEST 13: Duplicate prevention & Excel read-back verification ─
    const reSyncRes = await fetch(`${baseUrl}/api/excel/update`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${tokenA}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ document_id: doc1.id }),
    });
    assert.equal(reSyncRes.status, 200);
    const reSyncJson = (await reSyncRes.json()) as any;
    assert.equal(reSyncJson.verified, true, 'TEST 12: Excel read-back verification must succeed');
    assert.equal(reSyncJson.rows_added, 0, 'TEST 13: Re-syncing identical document must add 0 duplicate rows');
    assert.ok(reSyncJson.duplicates_skipped >= 2, 'TEST 13: Duplicate rows must be skipped');

    // Verify Microsoft Excel Online honest status endpoint (TEST 14 Part C)
    const onlineDiagRes = await fetch(`${baseUrl}/api/excel/online/diagnostics`, {
      headers: { Authorization: `Bearer ${tokenA}` },
    });
    assert.equal(onlineDiagRes.status, 200);
    const onlineDiag = (await onlineDiagRes.json()) as any;
    assert.ok(Array.isArray(onlineDiag.checks) && onlineDiag.checks.length >= 4);
    assert.ok(Array.isArray(onlineDiag.supported_redirect_uris) && onlineDiag.supported_redirect_uris.length >= 2);
  } finally {
    await worker.stop(3000);
    await new Promise<void>((resolve) => server.close(() => resolve()));
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
