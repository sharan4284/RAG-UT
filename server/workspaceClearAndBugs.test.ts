import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { createAppServer } from '../server.ts';
import {
  previewWorkbook,
  updateWorkbookBuffer,
  writeRowsToWorkbook,
} from './excelEngine.ts';
import { buildEnterpriseRecords } from './dataCleaner.ts';

test('Invoice # without colon is detected and Tax Amount is not misread as Subtotal', () => {
  let rid = 1;
  const { records } = buildEnterpriseRecords({
    documentId: 10,
    sessionId: 'ws_unit',
    filename: 'invoice_probe.txt',
    domain: 'financial_invoice',
    pages: [
      {
        page: 1,
        text: 'INVOICE # INV-2026-991\nDate: 2026-04-12\nVendor: Apex Engineering Ltd\nCustomer: Metro Rail Corp',
        word_count: 14,
        ocr_engine: 'text',
        confidence: 0.99,
      },
    ],
    tables: [
      {
        id: 1,
        document_id: 10,
        page_number: 1,
        table_index: 0,
        title: 'Items',
        headers: ['Item Description', 'Qty', 'Unit Price', 'Tax Rate', 'Tax Amount', 'Total Amount'],
        rows: [
          ['Axle Counter Sensor', '2', '450.00', '10%', '90.00', '990.00'],
          ['Track Relay Module', '5', '120.00', '10%', '60.00', '660.00'],
        ],
        extraction_method: 'table',
        confidence: 0.99,
      },
    ],
    signals: [],
    nextRecordId: () => rid++,
  });

  const invNoRec = records.find((r) => r.field_name === 'Invoice Number' && r.value);
  assert.equal(invNoRec?.value, 'INV-2026-991');

  const subRecs = records.filter((r) => r.field_name === 'Subtotal');
  assert.equal(subRecs.length, 2);
  assert.equal(subRecs[0].value, '900.00');
  assert.equal(subRecs[1].value, '600.00');
  assert.ok(records.every((r) => r.validation_status !== 'needs_review'), 'Consistent invoice math should verify cleanly');
});

test('TOTAL formula row caches numeric result and recalculates cleanly on append without overwriting', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'excelflow-total-'));
  try {
    const wbPath = path.join(dir, 'test_totals.xlsx');
    const headers = ['Item Description', 'Quantity', 'Unit Price', 'Tax Amount', 'Subtotal', 'Total Amount'];

    const res1 = await writeRowsToWorkbook({
      filePath: wbPath,
      worksheetName: 'Invoice_001',
      sourceHeaders: headers,
      rows: [
        { 'Item Description': 'Axle Counter', Quantity: '2', 'Unit Price': '450', 'Tax Amount': '90', Subtotal: '900', 'Total Amount': '990' },
        { 'Item Description': 'Track Relay', Quantity: '5', 'Unit Price': '120', 'Tax Amount': '60', Subtotal: '600', 'Total Amount': '660' },
      ],
      titleBanner: { title: 'INVOICE REPORT — INV-001', documentName: 'inv1.pdf', category: 'Invoice Report' },
    });
    assert.equal(res1.verified, true);

    const prev1 = await previewWorkbook(wbPath, 'Invoice_001');
    const totRow1 = prev1.rows[prev1.rows.length - 1];
    assert.equal(totRow1[0], 'TOTAL');
    assert.equal(totRow1[3], '150');
    assert.equal(totRow1[4], '1500');
    assert.equal(totRow1[5], '1650');
    assert.ok(!totRow1.some((c) => c.startsWith('SUM(')), 'Preview must show cached SUM results instead of formula literal');

    // Append a 3rd row to same sheet: old TOTAL must not be overwritten or duplicated
    const res2 = await writeRowsToWorkbook({
      filePath: wbPath,
      worksheetName: 'Invoice_001',
      sourceHeaders: headers,
      rows: [
        { 'Item Description': 'Signal Cable', Quantity: '1', 'Unit Price': '100', 'Tax Amount': '10', Subtotal: '100', 'Total Amount': '110' },
      ],
      titleBanner: { title: 'INVOICE REPORT — INV-001', documentName: 'inv1.pdf', category: 'Invoice Report' },
    });
    assert.equal(res2.verified, true);

    const prev2 = await previewWorkbook(wbPath, 'Invoice_001');
    const totalRows = prev2.rows.filter((r) => r.some((c) => c === 'TOTAL'));
    assert.equal(totalRows.length, 1, 'Expected exactly one TOTAL footer row after append');
    assert.equal(prev2.rows.length, 4, 'Expected 3 data rows + 1 TOTAL row');
    assert.equal(totalRows[0][3], '160');
    assert.equal(totalRows[0][4], '1600');
    assert.equal(totalRows[0][5], '1760');

    // Verify updateWorkbookBuffer propagates titleBanner
    const blankWb = new ExcelJS.Workbook();
    blankWb.addWorksheet('Extracted_Data');
    const rawBuf = Buffer.from(await blankWb.xlsx.writeBuffer());
    const bufRes = await updateWorkbookBuffer({
      inputBuffer: rawBuf,
      sourceHeaders: headers,
      rows: [
        { 'Item Description': 'Point Machine', Quantity: '1', 'Unit Price': '500', 'Tax Amount': '50', Subtotal: '500', 'Total Amount': '550' },
      ],
      separateWorksheetPerDoc: true,
      domain: 'financial_invoice',
      filename: 'point_inv.pdf',
      titleBanner: { title: 'INVOICE REPORT — POINT INV', documentName: 'point_inv.pdf', category: 'Invoice Report' },
    });
    const checkWb = new ExcelJS.Workbook();
    await checkWb.xlsx.load(bufRes.buffer as any);
    const outWs = checkWb.getWorksheet(bufRes.stats.worksheet_name)!;
    assert.equal(String(outWs.getRow(1).getCell(1).value), 'INVOICE REPORT — POINT INV');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('E2E API: suggest-mapping resolves doc tab, CSV shows numeric TOTAL, and POST /api/workspace/clear is session-isolated', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'excelflow-api-clear-'));
  const { server, store, worker } = createAppServer(tmpDir);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const addr = server.address() as { port: number };
  const baseUrl = `http://127.0.0.1:${addr.port}`;

  const sidA = 'ws_alpha_test_1';
  const sidB = 'ws_beta_test_2';
  const reqAs = async (sid: string, p: string, init: RequestInit = {}) => {
    const res = await fetch(`${baseUrl}${p}`, {
      ...init,
      headers: { 'X-Workspace-Session': sid, ...(init.headers || {}) },
    });
    const ct = res.headers.get('content-type') || '';
    const data = ct.includes('json') ? await res.json() : await res.text();
    return { status: res.status, data };
  };

  try {
    const invText = [
      'INVOICE # INV-2026-991',
      'Date: 2026-04-12',
      'Vendor: Apex Engineering Ltd',
      'Customer: Metro Rail Corp',
      'Item Description | Qty | Unit Price | Tax Rate | Tax Amount | Total Amount',
      'Axle Counter Sensor | 2 | 450.00 | 10% | 90.00 | 990.00',
      'Track Relay Module | 5 | 120.00 | 10% | 60.00 | 660.00',
    ].join('\n');

    const fdA = new FormData();
    fdA.append('files', new Blob([invText], { type: 'text/plain' }), 'invoice_a.txt');
    const upA = await reqAs(sidA, '/api/upload', { method: 'POST', body: fdA });
    assert.equal(upA.status, 200);
    const docAId = upA.data[0].id;

    const fdB = new FormData();
    fdB.append('files', new Blob([invText], { type: 'text/plain' }), 'invoice_b.txt');
    const upB = await reqAs(sidB, '/api/upload', { method: 'POST', body: fdB });
    assert.equal(upB.status, 200);
    const docBId = upB.data[0].id;

    for (let i = 0; i < 40; i++) {
      const [stA, stB] = await Promise.all([
        reqAs(sidA, `/api/documents/${docAId}/processing-status`),
        reqAs(sidB, `/api/documents/${docBId}/processing-status`),
      ]);
      if (stA.data.overall_status === 'completed' && stB.data.overall_status === 'completed') break;
      await new Promise((r) => setTimeout(r, 120));
    }

    const detA = await reqAs(sidA, `/api/documents/${docAId}`);
    assert.equal(detA.data.sync_status, 'synchronized');
    const sheetA = detA.data.destination_worksheet;
    const wbPathA = detA.data.destination_path;
    assert.ok(fs.existsSync(wbPathA), 'Session A workbook should exist on disk');

    // suggest-mapping without worksheet_name should resolve doc's destination_worksheet
    const mapA = await reqAs(sidA, '/api/excel/suggest-mapping', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ document_id: docAId }),
    });
    assert.equal(mapA.status, 200);
    assert.equal(mapA.data.worksheet_name, sheetA);

    // CSV export must contain calculated TOTAL numbers (150, 1500, 1650), NOT SUM(...)
    const csvA = await reqAs(
      sidA,
      `/api/excel/export-csv?file_path=${encodeURIComponent(wbPathA)}&worksheet_name=${encodeURIComponent(sheetA)}`
    );
    assert.equal(csvA.status, 200);
    assert.ok(csvA.data.includes('INV-2026-991'));
    assert.ok(csvA.data.includes('1650'));
    assert.ok(!csvA.data.includes('SUM('), 'CSV export should emit calculated numeric sum instead of formula text');

    // Clear Session A only
    const clr = await reqAs(sidA, '/api/workspace/clear', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ include_workbooks: true }),
    });
    assert.equal(clr.status, 200);
    assert.equal(clr.data.cleared, true);
    assert.equal(clr.data.documents, 1);
    assert.equal(clr.data.workbooks, 1);
    assert.ok(!fs.existsSync(wbPathA), 'Session A workbook file should be removed from disk');

    const docsAAfter = await reqAs(sidA, '/api/documents');
    assert.equal(docsAAfter.data.length, 0);
    const docsBAfter = await reqAs(sidB, '/api/documents');
    assert.equal(docsBAfter.data.length, 1, 'Session B must remain completely isolated and intact');
  } finally {
    worker.stop();
    await new Promise<void>((resolve) => server.close(() => resolve()));
    store.saveNow();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
