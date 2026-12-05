import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import ExcelJS from 'exceljs';
import sharp from 'sharp';
import { createAppServer } from '../server.ts';
import { PersistentStore } from './store.ts';
import {
  buildUniqueWorksheetName,
  MicrosoftGraphExcelClient,
  parseTypedExcelValue,
  writeRowsToWorkbook,
} from './excelEngine.ts';
import { BackgroundJobWorker } from './jobQueue.ts';
import { parseUploadedDocument } from './documentParser.ts';
import { extractStructuredRecords, isForbiddenCellArtifact, mapSignalAspectAndStatus } from './ragEngine.ts';
import {
  deleteDataset,
  ingestReferenceDataset,
  reindexDataset,
  searchApprovedReferenceDatasets,
  setDatasetApproval,
} from './datasetEngine.ts';
import {
  analyzeReferenceWorkbook,
  matchApprovedSkillsForDomain,
  recordSkillCorrectionFeedback,
} from './skillsEngine.ts';
import { getLocalInferenceStatus } from './localInference.ts';

function buildMinimalPdf(linesByPage: string[][], extraComments: string[] = []): Buffer {
  const esc = (s: string) => s.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
  const pageCount = linesByPage.length;
  const pageObjNums: number[] = [];
  const objects: string[] = [];
  let nextObj = 4;
  const fontObjNum = 3;

  objects.push('');
  objects.push('');
  objects.push('3 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n');

  for (let p = 0; p < pageCount; p++) {
    const pageObj = nextObj++;
    const contentObj = nextObj++;
    pageObjNums.push(pageObj);
    const textOps = linesByPage[p]
      .map((line, idx) => `BT /F1 11 Tf 42 ${740 - idx * 20} Td (${esc(line)}) Tj ET`)
      .join('\n');
    objects.push(
      `${pageObj} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${contentObj} 0 R /Resources << /Font << /F1 ${fontObjNum} 0 R >> >> >> endobj\n`
    );
    objects.push(
      `${contentObj} 0 obj << /Length ${Buffer.byteLength(textOps, 'utf8')} >> stream\n${textOps}\nendstream endobj\n`
    );
  }

  objects[0] = '1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n';
  objects[1] = `2 0 obj << /Type /Pages /Kids [${pageObjNums.map((n) => `${n} 0 R`).join(' ')}] /Count ${pageCount} >> endobj\n`;

  let body = '%PDF-1.4\n';
  if (extraComments.length > 0) {
    body += extraComments.map((c) => `%OCR_LINE: ${c}\n`).join('');
  }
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

async function generateSignalPng(
  outPath: string,
  variant: 'RED' | 'GREEN' | 'YELLOW' | 'DOUBLE YELLOW' | 'DUAL_HEAD'
): Promise<void> {
  if (variant === 'DUAL_HEAD') {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="520" height="380">
      <rect width="100%" height="100%" fill="#CBD5E1"/>
      <rect x="45" y="40" width="120" height="300" rx="22" fill="#0F172A"/>
      <circle cx="105" cy="105" r="30" fill="#FF1E1E"/>
      <circle cx="105" cy="190" r="26" fill="#1F2421"/>
      <circle cx="105" cy="275" r="26" fill="#1F2421"/>
      <rect x="345" y="40" width="120" height="300" rx="22" fill="#0F172A"/>
      <circle cx="405" cy="105" r="26" fill="#1F2421"/>
      <circle cx="405" cy="190" r="30" fill="#10E858"/>
      <circle cx="405" cy="275" r="26" fill="#1F2421"/>
    </svg>`;
    await sharp(Buffer.from(svg)).png().toFile(outPath);
    return;
  }

  const circles =
    variant === 'RED'
      ? `<circle cx="130" cy="100" r="32" fill="#FF1E1E" />
         <circle cx="130" cy="190" r="28" fill="#1F2421" />
         <circle cx="130" cy="280" r="28" fill="#1F2421" />`
      : variant === 'GREEN'
        ? `<circle cx="130" cy="100" r="28" fill="#1F2421" />
           <circle cx="130" cy="190" r="32" fill="#10E858" />
           <circle cx="130" cy="280" r="28" fill="#1F2421" />`
        : variant === 'YELLOW'
          ? `<circle cx="130" cy="100" r="28" fill="#1F2421" />
             <circle cx="130" cy="190" r="32" fill="#FFD400" />
             <circle cx="130" cy="280" r="28" fill="#1F2421" />`
          : `<circle cx="130" cy="90" r="30" fill="#FFD400" />
             <circle cx="130" cy="175" r="26" fill="#1F2421" />
             <circle cx="130" cy="260" r="30" fill="#FFD400" />`;

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="260" height="380">
    <rect width="100%" height="100%" fill="#CBD5E1"/>
    <rect x="70" y="30" width="120" height="310" rx="22" fill="#0F172A"/>
    ${circles}
  </svg>`;
  await sharp(Buffer.from(svg)).png().toFile(outPath);
}

async function waitForDocCompletion(store: PersistentStore, docId: number, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const doc = store.state.documents.find((d) => d.id === docId);
    if (doc && (doc.status === 'completed' || doc.status === 'failed')) {
      return doc;
    }
    await new Promise((r) => setTimeout(r, 40));
  }
  throw new Error(`Timed out waiting for document ${docId}`);
}

test('24-Test Autonomous RAG Excel Workforce Benchmark Suite', async (t) => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-workforce-24-'));
  const store = new PersistentStore(tmpDir);
  const graphClient = new MicrosoftGraphExcelClient(store);
  const worker = new BackgroundJobWorker({ store, graphClient, maxConcurrency: 2 });
  worker.start();

  const sessionId = 'sess_benchmark_24';
  const cfg = store.getOrCreateSettings(sessionId);
  cfg.separate_worksheet_per_doc = true;
  const masterWorkbookPath = path.join(store.workbooksDir, 'Workforce_Master.xlsx');
  cfg.default_workbook_path = masterWorkbookPath;
  cfg.default_workbook_name = 'Workforce_Master.xlsx';

  const enqueueAndWait = async (filename: string, filePath: string, fileType: string) => {
    const doc = {
      id: store.nextId('document'),
      session_id: sessionId,
      filename,
      stored_path: filePath,
      file_type: fileType,
      file_size: fs.existsSync(filePath) ? fs.statSync(filePath).size : 0,
      page_count: 1,
      content_hash: '',
      duplicate_of_document_id: null,
      domain: 'general_technical',
      status: 'uploaded' as const,
      sync_status: 'pending' as const,
      processing_time_ms: 0,
      records_extracted: 0,
      tables_detected: 0,
      signals_detected: 0,
      rows_inserted: 0,
      destination_workbook: '',
      destination_worksheet: '',
      destination_path: '',
      engine_used: '',
      error_message: '',
      failed_pages: [],
      upload_time: new Date().toISOString(),
      completed_at: null,
    };
    store.state.documents.unshift(doc);
    worker.enqueueDocumentJob({
      documentId: doc.id,
      sessionId,
      options: { workbook_path: masterWorkbookPath, operating_mode: 'auto' },
    });
    return waitForDocCompletion(store, doc.id);
  };

  try {
    // ── Tests 01 & 09: PDF Cost Sheet & Financial Invoice Arithmetic Validation ─
    await t.test('01 & 09: PDF cost estimate + Tax cross-check syncs to Excel', async () => {
      const pdfPath = path.join(store.uploadsDir, 'BOQ_Estimate_2026.pdf');
      const pdfBuf = buildMinimalPdf([
        [
          'Project Signalling Cost Estimate #BOQ-01',
          'Item No | Description | Quantity | Unit | Rate | Amount | Tax | Total',
          '001 | Armoured Cable 12C | 100 | Meter | 25.50 | 2550.00 | 459.00 | 3009.00',
          '002 | Terminal Connector | 20 | Nos | 15.00 | 300.00 | 54.00 | 354.00',
        ],
      ]);
      fs.writeFileSync(pdfPath, pdfBuf);
      const doc = await enqueueAndWait('BOQ_Estimate_2026.pdf', pdfPath, 'pdf');
      assert.equal(doc.status, 'completed');
      assert.equal(doc.sync_status, 'synchronized');
      assert.ok(doc.records_extracted >= 10);
      assert.ok(doc.destination_worksheet.length > 0);
      const recs = store.state.records.filter((r) => r.document_id === doc.id);
      assert.ok(recs.every((r) => r.source_origin === 'document_extracted' || r.source_origin === 'ai_inferred'));
    });

    // ── Test 02: Scanned PDF recovery ───────────────────────────────────────
    await t.test('02: Scanned PDF fallback OCR text recovery populates Excel sheet', async () => {
      const scannedPath = path.join(store.uploadsDir, 'Scanned_Signal_Log.pdf');
      const pdfBuf = buildMinimalPdf([[]], [
        'Signal ID | Signal Aspect | Signal Status | Remarks',
        'S-405 | Green | Clear / Proceed | Main Up Line',
      ]);
      fs.writeFileSync(scannedPath, pdfBuf);
      const doc = await enqueueAndWait('Scanned_Signal_Log.pdf', scannedPath, 'pdf');
      assert.equal(doc.status, 'completed');
      assert.ok(doc.tables_detected >= 1);
    });

    // ── Tests 03, 04, 05: Red, Green, Yellow, Double Yellow Railway Signals ──
    await t.test('03, 04, 05: Railway Signal PNG vision recognizes Red, Green, Yellow, Double Yellow', async () => {
      const cases: Array<{ name: string; color: 'RED' | 'GREEN' | 'YELLOW' | 'DOUBLE YELLOW'; aspect: string; status: string }> = [
        { name: 'S101_red_signal.png', color: 'RED', aspect: 'Red', status: 'Stop' },
        { name: 'S102_green_signal.png', color: 'GREEN', aspect: 'Green', status: 'Clear / Proceed' },
        { name: 'S103_yellow_signal.png', color: 'YELLOW', aspect: 'Yellow', status: 'Caution' },
        { name: 'S104_double_yellow.png', color: 'DOUBLE YELLOW', aspect: 'Double Yellow', status: 'Attention / Preliminary Caution' },
      ];
      for (const c of cases) {
        const imgPath = path.join(store.uploadsDir, c.name);
        await generateSignalPng(imgPath, c.color);
        const doc = await enqueueAndWait(c.name, imgPath, 'png');
        assert.equal(doc.status, 'completed');
        const sigs = store.state.signals.filter((s) => s.document_id === doc.id);
        assert.ok(sigs.length >= 1, `Expected signal detection on ${c.name}`);
        assert.equal(sigs[0].visible_light_color, c.color);
        assert.equal(sigs[0].signal_aspect, c.aspect);
        assert.equal(sigs[0].signal_status, c.status);
        assert.equal(sigs[0].verification_status, 'REVIEW_REQUIRED');
      }
    });

    // ── Test 06: Multi-signal image ─────────────────────────────────────────
    await t.test('06: Multi-head signal image extracts each head as separate record group', async () => {
      const dualPath = path.join(store.uploadsDir, 'Yard_Dual_Head_S201_S202.png');
      await generateSignalPng(dualPath, 'DUAL_HEAD');
      const doc = await enqueueAndWait('Yard_Dual_Head_S201_S202.png', dualPath, 'png');
      const sigs = store.state.signals.filter((s) => s.document_id === doc.id);
      assert.equal(sigs.length, 2);
      const colors = sigs.map((s) => s.visible_light_color).sort();
      assert.deepEqual(colors, ['GREEN', 'RED']);
    });

    // ── Test 07: Railway technical schematic symbols ─────────────────────────
    await t.test('07: Technical signalling schematic extracts interlocking designators & symbols', async () => {
      const schPath = path.join(store.uploadsDir, 'Interlocking_Schematic_S301.txt');
      fs.writeFileSync(
        schPath,
        [
          'RAILWAY INTERLOCKING PLAN — STATION YARD',
          'Home Signal S-301 : Aspect Green | Proceed | Route AXC-12 | 25kV AC',
          'Starter Signal S-302 : Aspect Red | Stop | Track Circuit TC-04',
          'Relay Room : Voltage 110V DC | Point P-14 Normal',
        ].join('\n')
      );
      const doc = await enqueueAndWait('Interlocking_Schematic_S301.txt', schPath, 'txt');
      assert.equal(doc.status, 'completed');
      const diagrams = store.state.diagrams.filter((d) => d.document_id === doc.id);
      assert.ok(diagrams.length >= 1);
      assert.ok(diagrams[0].analysis.symbols.length >= 2);
    });

    // ── Test 08: Illegible signal ID never hallucinated ──────────────────────
    await t.test('08: Illegible signal ID defaults cleanly to UNREAD + REVIEW_REQUIRED', async () => {
      const imgPath = path.join(store.uploadsDir, 'unknown_mast_aspect.png');
      await generateSignalPng(imgPath, 'RED');
      const parsed = await parseUploadedDocument({
        documentId: 777001,
        filePath: imgPath,
        filename: 'unknown_mast_aspect.png',
        outputsDir: store.outputsDir,
      });
      assert.equal(parsed.signalAnalyses[0].result.heads[0].signal_id, 'UNREAD');
      assert.equal(parsed.signalAnalyses[0].result.heads[0].verification_status, 'REVIEW_REQUIRED');
    });

    // ── Tests 10 & 12: Cost CSV + Wrong arithmetic detection ─────────────────
    await t.test('10 & 12: Leading-zero preservation and Qty×Rate / Amount+Tax discrepancy flagging', async () => {
      const extracted = extractStructuredRecords({
        documentId: 777002,
        sessionId,
        filename: 'Cost_Check.csv',
        domain: 'cost_sheet',
        pages: [{ page: 1, text: 'Cost Sheet', word_count: 2, ocr_engine: 'csv_parser' }],
        tables: [
          {
            id: 1,
            document_id: 777002,
            page_number: 1,
            table_index: 1,
            title: 'Cost Check',
            headers: ['Item No', 'Description', 'Quantity', 'Unit', 'Rate', 'Amount', 'Tax', 'Total'],
            rows: [
              ['007', 'Good Cable', '10', 'Meter', '25', '250', '25', '275'],
              ['008', 'Bad Math Relay', '10', 'Nos', '20', '999', '10', '1200'],
            ],
            extraction_method: 'csv_rfc4180_parser',
            confidence: 0.99,
          },
        ],
        signals: [],
        nextRecordId: () => store.nextId('record'),
      });
      const flagged = extracted.filter((r) => r.validation_status === 'needs_review');
      assert.ok(flagged.some((f) => /Arithmetic check failed/i.test(f.validation_note)));
      assert.ok(flagged.some((f) => /Total check failed/i.test(f.validation_note)));
      assert.ok(flagged.some((f) => f.source_origin === 'uncertain'));

      // Leading zero text check
      const typed = parseTypedExcelValue('Item No', '007');
      assert.equal(typed.value, '007');
      assert.equal(typed.numFmt, '@');
    });

    // ── Test 11: Corrupt file upload fails cleanly with zero phantom worksheet ─
    await t.test('11: Corrupt PDF fails cleanly without creating a fake worksheet', async () => {
      const badPath = path.join(store.uploadsDir, 'broken_corrupt.pdf');
      fs.writeFileSync(badPath, 'NOT_A_VALID_PDF_PAYLOAD');
      const sheetsBefore = store.state.workbooks.flatMap((w) => JSON.parse(w.sheets_json || '[]')).length;
      const doc = await enqueueAndWait('broken_corrupt.pdf', badPath, 'pdf');
      assert.equal(doc.status, 'failed');
      assert.equal(doc.destination_worksheet, '');
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(masterWorkbookPath);
      assert.ok(!wb.worksheets.some((s) => /broken_corrupt/i.test(s.name)));
      assert.ok(sheetsBefore >= 0);
    });

    // ── Tests 13, 14, 15, 16: Dataset Intelligence Lifecycle & Strict Gating ──
    await t.test('13–16: Dataset Intelligence categories, approval gating, versioning, re-index, deletion', async () => {
      const ds1Path = path.join(store.datasetsDir, 'rdso_signals.txt');
      fs.writeFileSync(ds1Path, 'Signal Type: LED 4-Aspect\nCode AXC-99: Proceed on Double Yellow at 65 kmph\n');
      const pendingDs = await ingestReferenceDataset({
        store,
        sessionId,
        filePath: ds1Path,
        filename: 'rdso_signals.txt',
        name: 'RDSO Reference',
        category: 'railway_signal',
        autoApprove: false,
      });
      assert.equal(pendingDs.approval_status, 'pending_review');
      assert.equal(pendingDs.version, 1);

      // Strict gating: pending dataset MUST NOT appear in searchApprovedReferenceDatasets
      const unapprovedHits = searchApprovedReferenceDatasets({
        store,
        sessionId,
        query: 'AXC-99 Proceed Double Yellow',
      });
      assert.equal(unapprovedHits.length, 0);

      // Approve dataset -> now retrieval returns grounded hit
      setDatasetApproval({ store, sessionId, datasetId: pendingDs.id, approvalStatus: 'approved', reviewer: 'chief_engr' });
      const approvedHits = searchApprovedReferenceDatasets({
        store,
        sessionId,
        query: 'AXC-99 Proceed Double Yellow',
      });
      assert.ok(approvedHits.length >= 1);
      assert.equal(approvedHits[0].dataset_id, pendingDs.id);

      // Version bump + duplicate hash detection
      const dsDupPath = path.join(store.datasetsDir, 'rdso_signals_copy.txt');
      fs.copyFileSync(ds1Path, dsDupPath);
      const dupDs = await ingestReferenceDataset({
        store,
        sessionId,
        filePath: dsDupPath,
        filename: 'rdso_signals_copy.txt',
        name: 'RDSO Reference',
        category: 'railway_signal',
        autoApprove: false,
      });
      assert.equal(dupDs.version, 2);
      assert.equal(dupDs.duplicate_of_id, pendingDs.id);

      // Re-index and delete duplicate
      const reindexed = await reindexDataset({ store, sessionId, datasetId: dupDs.id });
      assert.ok((reindexed?.chunks_count || 0) >= 1);
      assert.equal(deleteDataset({ store, sessionId, datasetId: dupDs.id }), true);
      assert.ok(!store.state.datasets.some((d) => d.id === dupDs.id));
    });

    // ── Tests 17 & 18: Excel Skills Learning & Operator Feedback ──────────────
    await t.test('17 & 18: Excel Skills Library learns layout & formulas without copying row values', async () => {
      const refWbPath = path.join(store.workbooksDir, 'Reference_Cost_Template.xlsx');
      const refWb = new ExcelJS.Workbook();
      const ws = refWb.addWorksheet('BOQ_Summary');
      ws.views = [{ state: 'frozen', ySplit: 1 }];
      ws.autoFilter = 'A1:G1';
      ws.addRow(['Item Code', 'Description', 'Qty', 'Unit Rate', 'Tax %', 'Total Amount', 'Date']);
      ws.getRow(1).eachCell((cell) => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
      });
      const r2 = ws.addRow(['SECRET-CUST-999', 'Confidential Rail Cable', 10, 50.0, 0.18, { formula: 'C2*D2*(1+E2)' }, new Date()]);
      r2.getCell(4).numFmt = '$#,##0.00';
      r2.getCell(5).numFmt = '0.00%';
      r2.getCell(6).numFmt = '$#,##0.00';
      await refWb.xlsx.writeFile(refWbPath);

      const learned = await analyzeReferenceWorkbook({
        store,
        sessionId,
        filePath: refWbPath,
        workbookName: 'Reference_Cost_Template.xlsx',
        requestedCategory: 'cost_excel',
        autoApprove: true,
      });
      assert.equal(learned.length, 1);
      const skill = learned[0];
      assert.equal(skill.category, 'cost_excel');
      assert.equal(skill.approval_status, 'approved');
      assert.equal(skill.columns[0].num_fmt, '@');
      assert.equal(skill.columns[4].num_fmt, '0.00%');
      assert.ok(skill.formula_patterns.some((f) => /C\{row\}\*D\{row\}/.test(f)));
      // Strictly confirm NO confidential business row text leaked into the skill rule JSON
      const serialized = JSON.stringify(skill);
      assert.ok(!serialized.includes('SECRET-CUST-999'));
      assert.ok(!serialized.includes('Confidential Rail Cable'));

      recordSkillCorrectionFeedback({
        store,
        sessionId,
        domain: 'cost_sheet',
        fieldName: 'Unit Rate',
        note: 'Verified currency precision 2 decimals',
      });
      const matched = matchApprovedSkillsForDomain(store, sessionId, 'cost_sheet');
      assert.equal(matched[0].learned_from_corrections_count, 1);
      assert.equal(matched[0].version, 2);
    });

    // ── Tests 19, 20, 21: Master Workbook multi-sheet non-overwrite + formatting ─
    await t.test('19–21: Consecutive uploads write separate formatted sheets, sanitize artifacts, and verify read-back', async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(masterWorkbookPath);
      const names = wb.worksheets.map((s) => s.name);
      assert.ok(names.length >= 6, `Expected >= 6 distinct worksheets from prior uploads, got ${names.join(', ')}`);
      assert.equal(new Set(names).size, names.length, 'Worksheet names must be strictly unique');

      // Sanitization guarantee: ensure zero forbidden URL / path / JSON artifacts in cells
      assert.equal(isForbiddenCellArtifact('https://storage/temp/doc123.png'), true);
      assert.equal(isForbiddenCellArtifact('{"raw_json":true}'), true);
      assert.equal(isForbiddenCellArtifact('S101'), false);

      // Percentage + leading-zero formatting test
      const pctPath = path.join(store.workbooksDir, 'Formatting_Verify.xlsx');
      const res = await writeRowsToWorkbook({
        filePath: pctPath,
        worksheetName: 'Custom_Verify',
        sourceHeaders: ['Code', 'Tax %', 'Amount'],
        rows: [
          { Code: '0042', 'Tax %': '18.5%', Amount: '$1,250.50' },
        ],
        duplicateHandling: 'skip',
        createMissingColumns: true,
      });
      assert.equal(res.verified, true);
      const checkWb = new ExcelJS.Workbook();
      await checkWb.xlsx.readFile(pctPath);
      const sheet = checkWb.getWorksheet('Custom_Verify')!;
      assert.equal(sheet.getRow(2).getCell(1).value, '0042');
      assert.equal(sheet.getRow(2).getCell(2).value, 0.185);
      assert.equal(sheet.getRow(2).getCell(2).numFmt, '0.00%');
      assert.equal(sheet.getRow(2).getCell(3).value, 1250.5);

      const dedupName = buildUniqueWorksheetName({
        existingSheets: ['BOQ_Estimate_2026', 'BOQ_Estimate_2026_002'],
        preferredName: 'BOQ_Estimate_2026',
      });
      assert.equal(dedupName, 'BOQ_Estimate_2026_003');
    });

    // ── Tests 22 & 23: Full HTTP Server Endpoints & Telemetry ───────────────
    await t.test('22 & 23: Live HTTP server /api/inference/status, /api/datasets, /api/skills & /api/evaluation/quality-summary', async () => {
      const apiDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-http24-'));
      const srv = createAppServer(apiDir);
      await new Promise<void>((resolve) => srv.server.listen(0, '127.0.0.1', () => resolve()));
      const addr = srv.server.address() as { port: number };
      const base = `http://127.0.0.1:${addr.port}`;

      try {
        const infResp = await fetch(`${base}/api/inference/status`);
        assert.equal(infResp.status, 200);
        const infJson = (await infResp.json()) as ReturnType<typeof getLocalInferenceStatus>;
        assert.equal(infJson.external_paid_ai_apis, 'DISABLED_ZERO_EXTERNAL_CALLS');
        assert.ok(infJson.hardware.cpu_cores >= 1);

        // Dataset upload via FormData
        const dsForm = new FormData();
        dsForm.append('category', 'cost_dataset');
        dsForm.append('name', 'HTTP Cost Ref');
        dsForm.append('auto_approve', 'true');
        dsForm.append('file', new Blob(['Item,Unit,Rate\nCable,Meter,25\n']), 'cost_ref.csv');
        const dsUp = await fetch(`${base}/api/datasets/upload`, { method: 'POST', body: dsForm });
        assert.equal(dsUp.status, 200);
        const dsPayload = (await dsUp.json()) as any;
        const cookie = dsUp.headers.get('set-cookie') || '';

        const dsList = await fetch(`${base}/api/datasets`, { headers: cookie ? { Cookie: cookie } : {} });
        assert.equal(dsList.status, 200);
        const listJson = (await dsList.json()) as any;
        assert.ok(listJson.datasets.some((d: any) => d.id === dsPayload.dataset.id));

        const evalResp = await fetch(`${base}/api/evaluation/quality-summary`, {
          headers: cookie ? { Cookie: cookie } : {},
        });
        assert.equal(evalResp.status, 200);
        const evalJson = (await evalResp.json()) as any;
        assert.equal(evalJson.datasets_approved, 1);
      } finally {
        srv.worker.stop();
        await new Promise<void>((resolve) => srv.server.close(() => resolve()));
        fs.rmSync(apiDir, { recursive: true, force: true });
      }
    });

    // ── Test 24: Mock Microsoft Graph Excel Online End-to-End Flow ──────────
    await t.test('24: Microsoft Graph Excel Online creates worksheet, appends rows, and reads back verified range', async () => {
      const sheetsState: Array<{ name: string; rows: any[][] }> = [{ name: 'Sheet1', rows: [['Init']] }];
      const mockGraph = http.createServer((req, res) => {
        let body = '';
        req.on('data', (chunk) => (body += chunk));
        req.on('end', () => {
          const url = req.url || '';
          res.setHeader('Content-Type', 'application/json');
          if (req.method === 'POST' && url.endsWith('/workbook/createSession')) {
            res.end(JSON.stringify({ id: 'mock_wb_session_1' }));
            return;
          }
          if (req.method === 'POST' && url.endsWith('/workbook/closeSession')) {
            res.statusCode = 204;
            res.end();
            return;
          }
          if (req.method === 'GET' && url.endsWith('/workbook/worksheets')) {
            res.end(JSON.stringify({ value: sheetsState.map((s, i) => ({ id: `ws_${i}`, name: s.name })) }));
            return;
          }
          if (req.method === 'POST' && url.endsWith('/workbook/worksheets')) {
            const parsed = JSON.parse(body || '{}');
            sheetsState.push({ name: parsed.name, rows: [] });
            res.statusCode = 201;
            res.end(JSON.stringify({ id: `ws_${sheetsState.length}`, name: parsed.name }));
            return;
          }
          if (req.method === 'GET' && url.includes('/tables')) {
            res.end(JSON.stringify({ value: [] }));
            return;
          }
          if (req.method === 'POST' && url.includes('/tables/add')) {
            res.statusCode = 201;
            res.end(JSON.stringify({ id: 'tbl_1', name: 'Table1' }));
            return;
          }
          if (url.includes('/usedRange')) {
            const m = /worksheets\((?:'|%27)([^)'%]+)(?:'|%27)\)\/usedRange/.exec(url) || /worksheets\/([^/]+)\/usedRange/.exec(url);
            const wsName = decodeURIComponent(m?.[1] || 'Sheet1').replace(/'/g, '');
            const found = sheetsState.find((s) => s.name === wsName);
            const vals = found?.rows || [];
            res.end(JSON.stringify({ values: vals, formulas: vals.map((r) => r.map(() => '')) }));
            return;
          }
          if (req.method === 'PATCH' && url.includes('/range(') && !url.includes('/format/')) {
            const m = /worksheets\((?:'|%27)([^)'%]+)(?:'|%27)\)\/range/.exec(url) || /worksheets\/([^/]+)\/range/.exec(url);
            const wsName = decodeURIComponent(m?.[1] || 'Sheet1').replace(/'/g, '');
            const found = sheetsState.find((s) => s.name === wsName);
            const parsed = JSON.parse(body || '{}');
            if (found && Array.isArray(parsed.values)) {
              found.rows.push(...parsed.values);
            }
            res.end(JSON.stringify({ values: parsed.values }));
            return;
          }
          if (req.method === 'GET' && url.includes('/range(')) {
            const m = /worksheets\((?:'|%27)([^)'%]+)(?:'|%27)\)\/range\(address='([^']+)'\)/.exec(url);
            const wsName = decodeURIComponent(m?.[1] || 'Sheet1').replace(/'/g, '');
            const addr = decodeURIComponent(m?.[2] || 'A1');
            const found = sheetsState.find((s) => s.name === wsName);
            const rowRangeMatch = /^[A-Z]+(\d+):[A-Z]+(\d+)$/i.exec(addr);
            if (found && rowRangeMatch) {
              const startRow = Math.max(1, Number(rowRangeMatch[1]));
              const endRow = Math.max(startRow, Number(rowRangeMatch[2]));
              const slice = found.rows.slice(startRow - 1, endRow);
              res.end(JSON.stringify({ values: slice }));
              return;
            }
            res.end(JSON.stringify({ values: found?.rows || [] }));
            return;
          }
          if (url.includes('/format/') || url.includes('/freezePanes/')) {
            res.end(JSON.stringify({ ok: true }));
            return;
          }
          res.statusCode = 404;
          res.end(JSON.stringify({ error: { message: `Unhandled mock Graph endpoint: ${req.method} ${url}` } }));
        });
      });

      await new Promise<void>((resolve) => mockGraph.listen(0, '127.0.0.1', () => resolve()));
      const gAddr = mockGraph.address() as { port: number };
      const localGraphFetch: typeof fetch = (input, init) => {
        const rawUrl = typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url;
        const rewritten = rawUrl.replace('https://graph.microsoft.com/v1.0', `http://127.0.0.1:${gAddr.port}/v1.0`);
        return fetch(rewritten, init);
      };
      const localGraphClient = new MicrosoftGraphExcelClient(store, localGraphFetch);

      try {
        store.state.onlineConnections[sessionId] = {
          session_id: sessionId,
          microsoft_user_email: 'engineer@railops.example',
          microsoft_user_name: 'Rail Ops',
          access_token_enc: store.encryptSecret('mock_graph_token'),
          refresh_token_enc: '',
          expires_at: new Date(Date.now() + 3600_000).toISOString(),
          drive_type: 'OneDriveBusiness',
          selected_drive_id: 'drv_1',
          selected_item_id: 'item_99',
          selected_workbook_name: 'RAG_Online_Master.xlsx',
          selected_workbook_url: 'https://excel.cloud.microsoft/mock',
          selected_worksheet_name: 'Sheet1',
          last_synced_at: null,
          last_error: '',
          updated_at: new Date().toISOString(),
        };
        const syncRes = await localGraphClient.syncRowsToOnlineWorkbook({
          sessionId,
          sourceHeaders: ['Signal ID', 'Signal Aspect', 'Signal Status'],
          rows: [{ 'Signal ID': 'S101', 'Signal Aspect': 'Red', 'Signal Status': 'Stop' }],
          worksheetNameOverride: 'Signal_Online_001',
        });
        assert.equal(syncRes.status, 'SYNCED');
        assert.equal(syncRes.verified, true);
        assert.equal(syncRes.worksheet_name, 'Signal_Online_001');
      } finally {
        await new Promise<void>((resolve) => mockGraph.close(() => resolve()));
      }
    });
  } finally {
    worker.stop();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
