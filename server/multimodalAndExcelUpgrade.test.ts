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
  syncAppRecordsFromWorkbook,
} from './excelEngine.ts';
import { BackgroundJobWorker } from './jobQueue.ts';
import { parseUploadedDocument } from './documentParser.ts';
import { extractStructuredRecords, isForbiddenCellArtifact, mapSignalAspectAndStatus } from './ragEngine.ts';

function buildMinimalPdf(linesByPage: string[][]): Buffer {
  const esc = (s: string) => s.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
  const pageCount = linesByPage.length;
  const pageObjNums: number[] = [];
  const objects: string[] = [];
  let nextObj = 4;
  const fontObjNum = 3;

  // Placeholder for 1 (Catalog), 2 (Pages), 3 (Font)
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

async function generateSignalPng(outPath: string, color: 'RED' | 'GREEN' | 'DOUBLE YELLOW'): Promise<void> {
  const width = 260;
  const height = 380;
  const circles =
    color === 'RED'
      ? `<circle cx="130" cy="100" r="32" fill="#FF1E1E" />
         <circle cx="130" cy="190" r="28" fill="#1F2421" />
         <circle cx="130" cy="280" r="28" fill="#1F2421" />`
      : color === 'GREEN'
        ? `<circle cx="130" cy="100" r="28" fill="#1F2421" />
           <circle cx="130" cy="190" r="32" fill="#10E858" />
           <circle cx="130" cy="280" r="28" fill="#1F2421" />`
        : `<circle cx="130" cy="90" r="28" fill="#FFD400" />
           <circle cx="130" cy="175" r="28" fill="#1F2421" />
           <circle cx="130" cy="260" r="28" fill="#FFD400" />`;

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">
    <rect width="100%" height="100%" fill="#CBD5E1"/>
    <rect x="70" y="30" width="120" height="310" rx="22" fill="#0F172A"/>
    ${circles}
  </svg>`;
  await sharp(Buffer.from(svg)).png().toFile(outPath);
}

test('Separate worksheet per upload is enabled by default, creates meaningfully named unique sheets without overwriting, and never creates a sheet on failure', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-sheets-'));
  const store = new PersistentStore(tmpDir);
  const graphClient = new MicrosoftGraphExcelClient(store);
  const worker = new BackgroundJobWorker({ store, graphClient, maxConcurrency: 1 });
  worker.start();

  try {
    const cfg = store.getOrCreateSettings('sess_up');
    assert.equal(cfg.separate_worksheet_per_doc, true, 'Default setting must create separate worksheet per upload');

    // Upload 1: Railway Signal PNG
    const sigPath = path.join(store.uploadsDir, 'SIG_201_red.png');
    await generateSignalPng(sigPath, 'RED');
    const doc1 = {
      id: store.nextId('document'),
      session_id: 'sess_up',
      filename: 'SIG_201_red.png',
      stored_path: sigPath,
      file_type: 'png',
      file_size: fs.statSync(sigPath).size,
      page_count: 1,
      domain: 'general',
      status: 'queued' as const,
      sync_status: 'pending' as const,
      content_hash: '',
      duplicate_of_document_id: null,
      records_extracted: 0,
      tables_detected: 0,
      signals_detected: 0,
      rows_inserted: 0,
      processing_time_ms: 0,
      destination_workbook: '',
      destination_worksheet: '',
      destination_path: '',
      engine_used: '',
      upload_time: new Date().toISOString(),
      completed_at: null,
      error_message: '',
      failed_pages: [],
    };
    store.state.documents.push(doc1);
    const job1 = worker.enqueueDocumentJob({ documentId: doc1.id, sessionId: 'sess_up' });
    const done1 = await worker.waitForJob(job1.id);
    assert.equal(done1?.status, 'completed');
    assert.ok(doc1.destination_worksheet.startsWith('Railway_Signals_'), `Expected Railway_Signals_* sheet, got ${doc1.destination_worksheet}`);

    // Upload 2: Cost Sheet CSV (with 1 valid row and 1 arithmetic mismatch row!)
    const csvPath = path.join(store.uploadsDir, 'tract_cost_sheet.csv');
    fs.writeFileSync(
      csvPath,
      [
        'Item No,Description,Specification,Quantity,Unit,Rate,Amount,Tax,Total,Remarks',
        '1,RE Signalling Cable,Armoured 12-Core RE Grade,100,Meter,25.50,2550.00,459.00,3009.00,Approved',
        '2,AXC Sensor Clamp,25 kV Traction Fitment,10,Nos,150.00,999.00,179.82,1178.82,Check Total',
      ].join('\n'),
      'utf8'
    );
    const doc2 = {
      ...doc1,
      id: store.nextId('document'),
      filename: 'tract_cost_sheet.csv',
      stored_path: csvPath,
      file_type: 'csv',
      file_size: fs.statSync(csvPath).size,
      status: 'queued' as const,
      sync_status: 'pending' as const,
      destination_worksheet: '',
      destination_workbook: '',
      destination_path: '',
      error_message: '',
    };
    store.state.documents.push(doc2);
    const job2 = worker.enqueueDocumentJob({ documentId: doc2.id, sessionId: 'sess_up' });
    const done2 = await worker.waitForJob(job2.id);
    assert.equal(done2?.status, 'completed');
    assert.ok(doc2.destination_worksheet.startsWith('Cost_Sheet_'), `Expected Cost_Sheet_* sheet, got ${doc2.destination_worksheet}`);
    assert.notEqual(doc1.destination_worksheet, doc2.destination_worksheet);

    // Check arithmetic validation flagged mismatch row on doc2 while preserving technical abbreviation "RE"
    const doc2Recs = store.state.records.filter((r) => r.document_id === doc2.id);
    const mismatchRec = doc2Recs.find((r) => r.field_name === 'Amount' && r.value === '999.00');
    assert.ok(mismatchRec, 'Expected Amount record for row 2');
    assert.equal(mismatchRec.validation_status, 'needs_review');
    assert.ok(mismatchRec.validation_note.includes('Arithmetic check failed'));
    const reSpecRec = doc2Recs.find((r) => r.field_name === 'Specification' && r.value.includes('RE Grade'));
    assert.ok(reSpecRec, 'Technical abbreviation RE must be preserved verbatim');

    // Upload 3: Corrupt PDF -> MUST FAIL and create ZERO worksheets!
    const badPath = path.join(store.uploadsDir, 'corrupt_file.pdf');
    fs.writeFileSync(badPath, 'NOT_A_VALID_PDF_BYTES');
    const wbBeforeFail = new ExcelJS.Workbook();
    await wbBeforeFail.xlsx.readFile(doc2.destination_path);
    const sheetCountBeforeFail = wbBeforeFail.worksheets.length;

    const doc3 = {
      ...doc1,
      id: store.nextId('document'),
      filename: 'corrupt_file.pdf',
      stored_path: badPath,
      file_type: 'pdf',
      file_size: fs.statSync(badPath).size,
      status: 'queued' as const,
      sync_status: 'pending' as const,
      destination_worksheet: '',
      destination_workbook: '',
      destination_path: '',
      error_message: '',
    };
    store.state.documents.push(doc3);
    const job3 = worker.enqueueDocumentJob({ documentId: doc3.id, sessionId: 'sess_up' });
    const done3 = await worker.waitForJob(job3.id);
    assert.equal(done3?.status, 'failed');
    assert.equal(doc3.destination_worksheet, '', 'Failed upload must not assign or create a worksheet');

    // Inspect generated .xlsx file for both preserved worksheets + professional Excel formatting!
    const verifyWb = new ExcelJS.Workbook();
    await verifyWb.xlsx.readFile(doc2.destination_path);
    assert.equal(verifyWb.worksheets.length, sheetCountBeforeFail, 'Failed upload must leave sheet count untouched');

    const sigSheet = verifyWb.getWorksheet(doc1.destination_worksheet)!;
    const costSheet = verifyWb.getWorksheet(doc2.destination_worksheet)!;
    assert.ok(sigSheet, 'Railway signal worksheet must still exist');
    assert.ok(costSheet, 'Cost sheet worksheet must exist');

    // Corporate Title Banner + Railway Signal Schema verification (Row 1-2 banner, Row 4 headers, Row 5+ data)
    assert.ok(String(sigSheet.getRow(1).getCell(1).value || '').length > 0, 'Signal sheet must include Row 1 Title Banner');
    assert.ok(String(sigSheet.getRow(2).getCell(1).value || '').includes('SIG_201_red.png'), 'Signal sheet Row 2 must name source document');
    const sigHeaders: string[] = [];
    sigSheet.getRow(4).eachCell((cell, col) => {
      sigHeaders[col - 1] = String(cell.value ?? '');
    });
    assert.ok(sigHeaders.includes('Detected Signal Colour'), 'Signal sheet must include Detected Signal Colour');
    assert.ok(sigHeaders.includes('Observed Visual Status'), 'Signal sheet must include Observed Visual Status');
    assert.ok(sigHeaders.includes('Validation Status'), 'Signal sheet must include Validation Status');
    const aspectCol = sigHeaders.indexOf('Detected Signal Colour') + 1;
    const statusCol = sigHeaders.indexOf('Observed Visual Status') + 1;
    assert.equal(String(sigSheet.getRow(5).getCell(aspectCol).value), 'Red');
    assert.equal(String(sigSheet.getRow(5).getCell(statusCol).value), 'Stop');

    // Cost sheet professional formatting checks: Title Banner, freeze panes at row 4, autoFilter, header fill, numeric types, SUM formula, no URLs/paths
    assert.equal((costSheet.views[0] as any)?.ySplit, 4, 'Cost sheet must freeze Title Banner + header row 4');
    assert.ok(costSheet.autoFilter, 'Cost sheet must enable AutoFilter');
    assert.equal(costSheet.getRow(4).getCell(1).font?.bold, true);
    assert.ok((costSheet.getColumn(2).width || 0) >= 12, 'Column width must auto-fit cleanly');

    const costHeaders: string[] = [];
    costSheet.getRow(4).eachCell((c, idx) => {
      costHeaders[idx - 1] = String(c.value ?? '');
    });
    const qtyCol = costHeaders.indexOf('Quantity') + 1;
    const rateCol = costHeaders.indexOf('Rate') + 1;
    const amtCol = costHeaders.indexOf('Amount') + 1;
    assert.equal(typeof costSheet.getRow(5).getCell(qtyCol).value, 'number');
    assert.equal(costSheet.getRow(5).getCell(qtyCol).value, 100);
    assert.equal(typeof costSheet.getRow(5).getCell(rateCol).value, 'number');
    assert.equal(costSheet.getRow(5).getCell(rateCol).value, 25.5);

    const lastRow = costSheet.getRow(costSheet.rowCount);
    const totalFormulaVal = lastRow.getCell(amtCol).value as any;
    assert.ok(
      totalFormulaVal && typeof totalFormulaVal === 'object' && String(totalFormulaVal.formula || '').startsWith('SUM('),
      'Cost sheet must include SUM() formula footer row'
    );

    // Ensure zero forbidden paths / URLs / JSON blobs exist in Excel cells
    costSheet.eachRow((row) => {
      row.eachCell((cell) => {
        const s = String((cell.value as any)?.formula ? '' : cell.value ?? '');
        assert.equal(isForbiddenCellArtifact(s), false, `Forbidden artifact found in cell: ${s}`);
      });
    });

    // Bidirectional Sync test: edit cell in cost sheet (Row 5 first data row) and sync back to app records!
    costSheet.getRow(5).getCell(costHeaders.indexOf('Remarks') + 1).value = 'Verified By Inspector';
    await verifyWb.xlsx.writeFile(doc2.destination_path);
    const biRes = await syncAppRecordsFromWorkbook({
      workbookBufferOrPath: doc2.destination_path,
      worksheetName: doc2.destination_worksheet,
      store,
      sessionId: 'sess_up',
    });
    assert.ok(biRes.rows_scanned >= 2);
    assert.equal(biRes.conflicts_created >= 1 || biRes.records_updated_in_app >= 1, true);
  } finally {
    await worker.stop(1500);
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('Multi-page scanned PDF OCR recovery works beyond page 1 and unique worksheet naming deduplicates properly', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-pdfp2-'));
  const outputsDir = path.join(workDir, 'outputs');
  fs.mkdirSync(outputsDir, { recursive: true });
  try {
    const pdfPath = path.join(workDir, 'scanned_two_page.pdf');
    // Page 1 has minimal digital text, Page 2 has empty text layer + %OCR_LINE comment inside PDF stream
    const rawPdf = buildMinimalPdf([['Cover Page: Traction Substation'], []]);
    const withOcrComment = Buffer.concat([
      rawPdf.subarray(0, rawPdf.length - 7),
      Buffer.from('\n%OCR_LINE: Signal ID: S505 | Aspect: Double Yellow | Status: Preliminary Caution\n%%EOF\n'),
    ]);
    fs.writeFileSync(pdfPath, withOcrComment);

    const parsed = await parseUploadedDocument({
      documentId: 9,
      filePath: pdfPath,
      filename: 'scanned_two_page.pdf',
      outputsDir,
    });
    assert.equal(parsed.pages.length, 2);
    assert.ok(parsed.pages[1].text.includes('S505'), 'Page 2 must run scanned stream OCR recovery (not gated on p === 1)');

    const n1 = buildUniqueWorksheetName({ existingSheets: ['Railway_Signals_001'], domain: 'railway_signalling' });
    assert.equal(n1, 'Railway_Signals_002');
    const n2 = buildUniqueWorksheetName({ existingSheets: [], domain: 'cost_sheet' });
    assert.equal(n2, 'Cost_Sheet_001');
    const mapped = mapSignalAspectAndStatus('DOUBLE YELLOW', 'ILLUMINATED');
    assert.deepEqual(mapped, { signal_aspect: 'Double Yellow', signal_status: 'Preliminary Caution' });

    // Confirm extractStructuredRecords accepts array cleanly
    let rid = 1;
    const recs = extractStructuredRecords({
      documentId: 9,
      sessionId: 's',
      filename: 'scanned_two_page.pdf',
      domain: 'railway_signalling',
      pages: parsed.pages,
      tables: [],
      signals: [],
      nextRecordId: () => rid++,
    });
    assert.ok(recs.some((r) => r.value.includes('S505')));
  } finally {
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('HTTP API /health reflects local zero-external-API upgraded engine state without stubs', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-api2-'));
  const { app, worker } = createAppServer(tmpDir);
  const server = http.createServer(app);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', () => resolve()));
  const addr = server.address() as any;
  const baseUrl = `http://127.0.0.1:${addr.port}`;

  try {
    const h1 = await (await fetch(`${baseUrl}/health`)).json();
    assert.equal(h1.external_ai_apis, 'DISABLED_ZERO_EXTERNAL_CALLS');
    assert.equal(h1.vision_provider, 'local_cv_hsv_sharp');
  } finally {
    await worker.stop(1000);
    await new Promise<void>((resolve) => server.close(() => resolve()));
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
