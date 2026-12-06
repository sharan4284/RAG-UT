import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import zlib from 'node:zlib';
import ExcelJS from 'exceljs';
import sharp from 'sharp';
import { PersistentStore, DocumentRecord } from './store';
import { BackgroundJobWorker } from './jobQueue';
import { MicrosoftGraphExcelClient, writeRowsToWorkbook } from './excelEngine';
import { isForbiddenCellArtifact } from './dataCleaner';
import { terminateOcrWorker } from './ocrEngine';

function buildMinimalPdf(pages: string[][]): Buffer {
  const parts: string[] = ['%PDF-1.4\n'];
  const offsets: number[] = [0];
  let objId = 1;
  const catalogId = objId++;
  const pagesId = objId++;
  const fontId = objId++;
  const pageIds: number[] = [];
  const contentIds: number[] = [];

  for (let i = 0; i < pages.length; i++) {
    pageIds.push(objId++);
    contentIds.push(objId++);
  }

  const pushObj = (id: number, body: string) => {
    offsets[id] = Buffer.byteLength(parts.join(''), 'latin1');
    parts.push(`${id} 0 obj\n${body}\nendobj\n`);
  };

  pushObj(catalogId, `<< /Type /Catalog /Pages ${pagesId} 0 R >>`);
  pushObj(pagesId, `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>`);
  pushObj(fontId, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');

  const escPdf = (s: string) => s.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');

  for (let i = 0; i < pages.length; i++) {
    const lines = pages[i];
    const streamLines = ['BT', '/F1 11 Tf', '50 750 Td', '14 TL'];
    for (let li = 0; li < lines.length; li++) {
      if (li === 0) streamLines.push(`(${escPdf(lines[li])}) Tj`);
      else streamLines.push(`T* (${escPdf(lines[li])}) Tj`);
    }
    streamLines.push('ET');
    const streamBody = streamLines.join('\n');
    const compressed = zlib.deflateSync(Buffer.from(streamBody, 'latin1'));

    pushObj(
      pageIds[i],
      `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 ${fontId} 0 R >> >> /Contents ${contentIds[i]} 0 R >>`
    );
    offsets[contentIds[i]] = Buffer.byteLength(parts.join(''), 'latin1');
    parts.push(`${contentIds[i]} 0 obj\n<< /Length ${compressed.length} /Filter /FlateDecode >>\nstream\n`);
    parts.push(compressed.toString('latin1'));
    parts.push('\nendstream\nendobj\n');
  }

  const xrefOffset = Buffer.byteLength(parts.join(''), 'latin1');
  const maxId = objId - 1;
  const xrefLines = [`xref\n0 ${maxId + 1}\n0000000000 65535 f \n`];
  for (let id = 1; id <= maxId; id++) {
    xrefLines.push(`${String(offsets[id] || 0).padStart(10, '0')} 00000 n \n`);
  }
  parts.push(xrefLines.join(''));
  parts.push(`trailer\n<< /Size ${maxId + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`);
  return Buffer.from(parts.join(''), 'latin1');
}

async function generateSignalPng(outPath: string, aspect: 'RED' | 'GREEN'): Promise<void> {
  const width = 420;
  const height = 260;
  const lit = aspect === 'RED' ? '#ff2424' : '#14f05c';
  const yCenter = aspect === 'RED' ? 75 : 175;
  const svg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">
      <rect width="100%" height="100%" fill="#16202a" />
      <rect x="165" y="25" width="90" height="210" rx="22" fill="#0b0f14" stroke="#475569" stroke-width="4" />
      <circle cx="210" cy="75" r="24" fill="${aspect === 'RED' ? lit : '#2b1b1b'}" />
      <circle cx="210" cy="125" r="24" fill="#2b261b" />
      <circle cx="210" cy="175" r="24" fill="${aspect === 'GREEN' ? lit : '#1b2b20'}" />
      <circle cx="210" cy="${yCenter}" r="18" fill="${lit}" />
    </svg>
  `;
  await sharp(Buffer.from(svg)).png().toFile(outPath);
}

function makeDoc(
  store: PersistentStore,
  sessionId: string,
  filename: string,
  storedPath: string,
  fileType: string
): DocumentRecord {
  const doc: DocumentRecord = {
    id: store.nextId('document'),
    session_id: sessionId,
    filename,
    stored_path: storedPath,
    file_type: fileType,
    file_size: fs.statSync(storedPath).size,
    page_count: 1,
    domain: 'general',
    status: 'queued',
    sync_status: 'pending',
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
  store.state.documents.push(doc);
  return doc;
}

function assertCleanWorksheet(ws: ExcelJS.Worksheet): { headers: string[]; rows: string[][] } {
  const headers: string[] = [];
  ws.getRow(4).eachCell((cell, col) => {
    headers[col - 1] = String(cell.value ?? '').trim();
  });
  assert.ok(headers.length >= 3, `Expected at least 3 corporate headers on Row 4 of ${ws.name}`);
  assert.ok(String(ws.getRow(1).getCell(1).value || '').trim().length > 0, `Row 1 Title Banner missing on ${ws.name}`);
  assert.ok(String(ws.getRow(2).getCell(1).value || '').includes('Category:'), `Row 2 Metadata Subtitle missing on ${ws.name}`);
  assert.equal((ws.views[0] as any)?.ySplit, 4, `Freeze panes must lock rows 1-4 on ${ws.name}`);
  assert.ok(ws.autoFilter, `AutoFilter must be enabled on ${ws.name}`);

  const rows: string[][] = [];
  ws.eachRow((row, rowNum) => {
    const vals: string[] = [];
    row.eachCell((cell) => {
      const valObj = cell.value as any;
      const text =
        valObj && typeof valObj === 'object' && 'formula' in valObj
          ? `=${valObj.formula}`
          : valObj instanceof Date
            ? valObj.toISOString().slice(0, 10)
            : String(valObj ?? '').trim();
      if (!text.startsWith('=')) {
        assert.equal(
          isForbiddenCellArtifact(text),
          false,
          `Forbidden artifact leaked into ${ws.name} row ${rowNum}: "${text}"`
        );
        assert.ok(!/https?:\/\/\S+/i.test(text), `URL leaked into ${ws.name} row ${rowNum}: ${text}`);
        assert.ok(!/\/(tmp|uploads|outputs)\//i.test(text), `Internal path leaked into ${ws.name} row ${rowNum}: ${text}`);
        assert.ok(!/\uFFFD/.test(text), `Broken replacement char leaked into ${ws.name} row ${rowNum}: ${text}`);
      }
      vals.push(text);
    });
    if (rowNum >= 5 && vals.some(Boolean)) {
      rows.push(vals);
    }
  });
  return { headers, rows };
}

test('Enterprise Excel 10-Scenario Real-World Verification Suite', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'enterprise-10-scenarios-'));
  const store = new PersistentStore(tmpDir);
  const graphClient = new MicrosoftGraphExcelClient(store);
  const worker = new BackgroundJobWorker({ store, graphClient, maxConcurrency: 1 });
  worker.start();

  const masterWbPath = path.join(store.workbooksDir, 'Enterprise_Master_Workbook.xlsx');
  const sessionId = 'sess_ent10';
  const runDoc = async (filename: string, filePath: string, fileType: string): Promise<DocumentRecord> => {
    const doc = makeDoc(store, sessionId, filename, filePath, fileType);
    const job = worker.enqueueDocumentJob({
      documentId: doc.id,
      sessionId,
      options: { workbook_path: masterWbPath, operating_mode: 'auto' },
    });
    const done = await worker.waitForJob(job.id);
    assert.equal(done?.status, 'completed', `Job failed for ${filename}: ${doc.error_message}`);
    assert.equal(doc.sync_status, 'synchronized', `Sync failed for ${filename}: ${doc.error_message}`);
    return doc;
  };

  try {
    // ── Scenario 1: Normal PDF (Clean Operational Table) ──────────────────
    const pdf1Path = path.join(store.uploadsDir, '01_Normal_BOQ_Report.pdf');
    fs.writeFileSync(
      pdf1Path,
      buildMinimalPdf([
        [
          'Project Reference: PRJ-0091',
          'Code | Item Description | Unit | Quantity | Unit Price | Amount | Status',
          '0041 | Track Circuit Relay | Nos | 12 | 450.00 | 5400.00 | Verified',
          '0042 | LED Signal Lamp Unit | Nos | 24 | 120.00 | 2880.00 | Verified',
        ],
      ])
    );
    const doc1 = await runDoc('01_Normal_BOQ_Report.pdf', pdf1Path, 'pdf');

    // ── Scenario 2: Complex Scanned PDF (Blank Text Layer + OCR Recovery) ─
    const pdf2Path = path.join(store.uploadsDir, '02_Scanned_Inspection.pdf');
    const rawScan = buildMinimalPdf([[], []]);
    const scanWithOcr = Buffer.concat([
      rawScan.subarray(0, rawScan.length - 7),
      Buffer.from(
        '\n%OCR_LINE: Record Number | Category | Date | Name | Description | Amount | Reference Number | Status\n' +
          '%OCR_LINE: REC-101 | Inspection | 2026-03-14 | Central Yard | Ultrasonic Rail Check | $1,250.00 | REF-9901 | Approved\n' +
          '%%EOF\n'
      ),
    ]);
    fs.writeFileSync(pdf2Path, scanWithOcr);
    const doc2 = await runDoc('02_Scanned_Inspection.pdf', pdf2Path, 'pdf');

    // ── Scenario 3: Multi-Page Invoice (Proper Corporate Invoice Schema) ──
    const pdf3Path = path.join(store.uploadsDir, '03_MultiPage_Vendor_Invoice.pdf');
    fs.writeFileSync(
      pdf3Path,
      buildMinimalPdf([
        [
          'TAX INVOICE',
          'Invoice Number: INV-2026-0441',
          'Invoice Date: 2026-04-02',
          'Vendor Name: Apex Rail Systems Pvt Ltd',
          'Customer Name: Metro Transit Authority',
          'Payment Status: Paid',
          'Item Description | Quantity | Unit Price | Tax Rate | Tax Amount | Subtotal | Total Amount',
          'Axle Counter Assembly | 4 | $1,500.00 | 18% | $1,080.00 | $6,000.00 | $7,080.00',
        ],
        [
          'Page 2 of 2',
          'Item Description | Quantity | Unit Price | Tax Rate | Tax Amount | Subtotal | Total Amount',
          'Point Machine Heater | 10 | $250.00 | 18% | $450.00 | $2,500.00 | $2,950.00',
          'Surge Arrestor Kit | 2 | $400.00 | 18% | $144.00 | $900.00 | $1,044.00',
        ],
      ])
    );
    const doc3 = await runDoc('03_MultiPage_Vendor_Invoice.pdf', pdf3Path, 'pdf');

    // ── Scenario 4: Financial Document / Bank Statement ───────────────────
    const csv4Path = path.join(store.uploadsDir, '04_Corporate_Bank_Statement.csv');
    fs.writeFileSync(
      csv4Path,
      [
        'Transaction Date,Transaction ID,Description,Debit,Credit,Balance,Reference Number,Transaction Category',
        '2026-05-01,TXN-0001,Opening Freight Settlement,,5000.00,15000.00,UTR-88101,Revenue',
        '2026-05-02,TXN-0002,Cloud AWS Hosting Payroll Fee,1200.00,,13800.00,UTR-88102,Infrastructure',
        '2026-05-03,TXN-0003,Vendor Apex Rail Wire Transfer,2500.00,,12000.00,UTR-88103,Procurement',
      ].join('\n'),
      'utf8'
    );
    const doc4 = await runDoc('04_Corporate_Bank_Statement.csv', csv4Path, 'csv');

    // ── Scenario 5: Railway Signal Photo (Zero Paths/URLs/BBox in Excel) ──
    const img5Path = path.join(store.uploadsDir, '05_SIG_707_Red_Aspect.png');
    await generateSignalPng(img5Path, 'RED');
    const doc5 = await runDoc('05_SIG_707_Red_Aspect.png', img5Path, 'png');
    assert.ok(doc5.signals_detected >= 1);

    // ── Scenario 6: Multiple Document Uploads -> Master Workbook Sheet Names ─
    // Already verified progressively below! Now upload Scenario 7 (repeated upload of Scenario 1):
    // ── Scenario 7: Repeated Upload of Same Document ──────────────────────
    const dupPath = path.join(store.uploadsDir, '07_Duplicate_BOQ_Report.pdf');
    fs.copyFileSync(pdf1Path, dupPath);
    const doc7 = await runDoc('07_Duplicate_BOQ_Report.pdf', dupPath, 'pdf');
    assert.equal(doc7.duplicate_of_document_id, doc1.id);

    // ── Scenario 8: Large Multi-Page PDF (30 rows across 3 pages w/ headers) ─
    const pageRows = (start: number, count: number) => [
      `Inspection Log — Page ${Math.ceil(start / 10)} of 3`,
      'Page Header: CONFIDENTIAL ENGINEERING SHEET',
      'Asset ID | Component | Date | Voltage | Status',
      ...Array.from({ length: count }, (_, idx) => {
        const n = start + idx;
        return `AST-${String(n).padStart(4, '0')} |Relay Module ${n} | 2026-06-10 | 24.5 | Operational`;
      }),
    ];
    const pdf8Path = path.join(store.uploadsDir, '08_Large_MultiPage_Log.pdf');
    fs.writeFileSync(pdf8Path, buildMinimalPdf([pageRows(1, 10), pageRows(11, 10), pageRows(21, 10)]));
    const doc8 = await runDoc('08_Large_MultiPage_Log.pdf', pdf8Path, 'pdf');

    // ── Scenario 9: Document Full of Noisy Metadata & Broken Chars ────────
    const csv9Path = path.join(store.uploadsDir, '09_Noisy_Metadata_Dump.csv');
    fs.writeFileSync(
      csv9Path,
      [
        'Item No,Description,File Path,Image URL,OCR Confidence,BBox Coords,Amount,Status',
        `0077,RE Cable Kit [OCR] /tmp/uploads/raw_01.png \uFFFD,C:\\Users\\admin\\scan.png,https://cdn.example.com/p1.png,0.94,"{""x"":10,""y"":20}",1450.00,Approved`,
        '0078,25kV Feeder Relay /outputs/doc_9/page_1.jpg,uploads/temp_img.png,http://localhost:3000/img.png,0.89,"bbox: 12,44,80,90",890.00,Pending',
      ].join('\n'),
      'utf8'
    );
    const doc9 = await runDoc('09_Noisy_Metadata_Dump.csv', csv9Path, 'csv');

    // ── Scenario 10A: Complex Multi-Table + Expense Report Schema ─────────
    const csv10Path = path.join(store.uploadsDir, '10_Employee_Expense_Report.csv');
    fs.writeFileSync(
      csv10Path,
      [
        'Date,Employee Name,Expense Category,Description,Amount,Tax,Payment Method,Approval Status',
        '2026-06-01,Aarav Mehta,Travel,Delta Airline Ticket NYC-BOS,$420.00,$33.60,Corporate Card,Approved',
        '2026-06-02,Aarav Mehta,Meals,Client Dinner Downtown Bistro,$115.50,$9.24,Corporate Card,Approved',
        '2026-06-02,Aarav Mehta,Meals,Client Dinner Downtown Bistro,$115.50,$9.24,Corporate Card,Approved',
      ].join('\n'),
      'utf8'
    );
    const doc10 = await runDoc('10_Employee_Expense_Report.csv', csv10Path, 'csv');

    // ═══════════════════════════════════════════════════════════════════════
    // PROGRAMMATIC EXCELJS VERIFICATION ACROSS ALL GENERATED WORKSHEETS
    // ═══════════════════════════════════════════════════════════════════════
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(masterWbPath);

    // Every single upload created a unique worksheet <= 31 chars, preserving all tabs
    const sheetNames = wb.worksheets.map((w) => w.name);
    assert.ok(sheetNames.length >= 9, `Expected >= 9 distinct sheets in Master Workbook, got: ${sheetNames.join(', ')}`);
    assert.ok(sheetNames.every((n) => n.length <= 31), 'All worksheet names must obey 31-char Excel limit');
    assert.equal(new Set(sheetNames).size, sheetNames.length, 'Every worksheet name must be unique');

    // Verify Scenario 1 (Normal PDF): Leading-zero code '0041' preserved + SUM formula + clean rows
    const ws1 = wb.getWorksheet(doc1.destination_worksheet)!;
    const c1 = assertCleanWorksheet(ws1);
    assert.equal(String(ws1.getRow(5).getCell(1).value), '0041');
    const ws1LastRow = ws1.getRow(ws1.rowCount);
    const amtIdx1 = c1.headers.indexOf('Amount') + 1;
    assert.ok(String((ws1LastRow.getCell(amtIdx1).value as any)?.formula || '').startsWith('SUM('));

    // Verify Scenario 2 (Scanned PDF): OCR recovered record populated cleanly
    const ws2 = wb.getWorksheet(doc2.destination_worksheet)!;
    const c2 = assertCleanWorksheet(ws2);
    assert.ok(c2.rows.some((r) => r.join(' ').includes('Ultrasonic Rail Check')));

    // Verify Scenario 3 (Multi-page Invoice): Corporate columns, no header repetition on line 2, repeated mid-table headers stripped, math discrepancy flagged
    const ws3 = wb.getWorksheet(doc3.destination_worksheet)!;
    const c3 = assertCleanWorksheet(ws3);
    assert.deepEqual(c3.headers, [
      'Invoice Number',
      'Invoice Date',
      'Vendor Name',
      'Customer Name',
      'Item Description',
      'Quantity',
      'Unit Price',
      'Tax Rate',
      'Tax Amount',
      'Subtotal',
      'Total Amount',
      'Payment Status',
      'Validation Status',
    ]);
    // Exactly 3 line items + 1 TOTAL footer row = rows 5,6,7,8 (repeated Page 2 header stripped!)
    assert.equal(ws3.getRow(5).getCell(1).value, 'INV-2026-0441');
    assert.equal(ws3.getRow(6).getCell(1).value || '', '', 'Invoice header fields must not clutter row 2+');
    assert.equal(ws3.getRow(7).getCell(13).value, 'NEEDS_REVIEW', '2 × 400 != 900 must flag Validation Status as NEEDS_REVIEW');

    // Verify Scenario 4 (Bank Statement): Proper banking columns + running balance discrepancy caught
    const ws4 = wb.getWorksheet(doc4.destination_worksheet)!;
    const c4 = assertCleanWorksheet(ws4);
    assert.ok(c4.headers.includes('Transaction Date'));
    assert.ok(c4.headers.includes('Debit'));
    assert.ok(c4.headers.includes('Credit'));
    assert.ok(c4.headers.includes('Balance'));
    assert.equal(ws4.getRow(5).getCell(9).value, 'VERIFIED');
    assert.equal(ws4.getRow(6).getCell(9).value, 'VERIFIED');
    // Row 7: 13800 - 2500 = 11300 != extracted 12000 -> NEEDS_REVIEW!
    assert.equal(ws4.getRow(7).getCell(9).value, 'NEEDS_REVIEW');

    // Verify Scenario 5 (Railway Signal): Clean schema, Red/Stop, ZERO paths/URLs/bboxes, dropdown validation
    const ws5 = wb.getWorksheet(doc5.destination_worksheet)!;
    const c5 = assertCleanWorksheet(ws5);
    assert.deepEqual(c5.headers, [
      'Signal Identifier',
      'Signal Type',
      'Detected Signal Colour',
      'Observed Visual Status',
      'Location',
      'Visible Label',
      'Detection Confidence',
      'Validation Status',
    ]);
    assert.equal(ws5.getRow(5).getCell(3).value, 'Red');
    assert.equal(ws5.getRow(5).getCell(4).value, 'Stop');
    assert.equal(ws5.getRow(5).getCell(8).value, 'NEEDS_REVIEW');
    assert.ok(ws5.getRow(5).getCell(8).dataValidation?.formulae?.[0]?.includes('VERIFIED'));

    // Verify Scenario 8 (Large Multi-Page PDF): All 30 rows present without repeated mid-page headers
    const ws8 = wb.getWorksheet(doc8.destination_worksheet)!;
    assertCleanWorksheet(ws8);
    assert.equal(ws8.rowCount, 4 + 30, 'Expected exact 30 clean data rows from 3-page PDF without mid-page header noise');

    // Verify Scenario 9 (Noisy Metadata Document): Technical metadata columns stripped, noisy paths scrubbed, '0077' and 'RE' kept!
    const ws9 = wb.getWorksheet(doc9.destination_worksheet)!;
    const c9 = assertCleanWorksheet(ws9);
    assert.equal(c9.headers.includes('File Path'), false, 'Technical File Path column must be stripped');
    assert.equal(c9.headers.includes('Image URL'), false, 'Technical Image URL column must be stripped');
    assert.equal(c9.headers.includes('BBox Coords'), false, 'Technical BBox column must be stripped');
    assert.equal(String(ws9.getRow(5).getCell(1).value), '0077', 'Leading-zero ID 0077 must be preserved');
    assert.ok(String(ws9.getRow(5).getCell(2).value).includes('RE Cable Kit'), 'RE abbreviation preserved after stripping noise');
    assert.ok((doc9.cleaning_report?.artifacts_removed_count || 0) >= 2, 'Layer 2 telemetry must record removed artifacts');

    // Verify Scenario 10A (Expense Report): Exact corporate schema + duplicate expense row automatically deduplicated
    const ws10 = wb.getWorksheet(doc10.destination_worksheet)!;
    const c10 = assertCleanWorksheet(ws10);
    assert.deepEqual(c10.headers, [
      'Date',
      'Employee Name',
      'Expense Category',
      'Description',
      'Amount',
      'Tax',
      'Payment Method',
      'Approval Status',
      'Validation Status',
    ]);
    assert.equal(doc10.cleaning_report?.duplicates_removed_count, 1, 'Duplicate expense row must be stripped cleanly');
    assert.equal(ws10.rowCount, 4 + 2 + 1, '2 unique expense rows + 1 TOTAL footer row = 7');

    // ── Scenario 10B: Honest Write Failure Check (Never Reports Synchronized) ─
    const badDirFile = path.join(tmpDir, 'blocking_file');
    fs.writeFileSync(badDirFile, 'not a directory');
    const failWrite = await writeRowsToWorkbook({
      filePath: path.join(badDirFile, 'cannot_write.xlsx'),
      worksheetName: 'Test_Fail',
      sourceHeaders: ['Name', 'Amount'],
      rows: [{ Name: 'Test', Amount: '100' }],
    });
    assert.equal(failWrite.verified, false, 'Unwritable target must fail cell verification honestly');
    assert.equal(failWrite.status, 'failed');
  } finally {
    await worker.stop();
    await terminateOcrWorker();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
