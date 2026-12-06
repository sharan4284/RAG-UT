import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { createAppServer } from '../server.ts';
import {
  assertCleanExcelDictionary,
  cleanBusinessText,
  enforceStrictPostExtractionCleaning,
  isTechnicalMetadataHeader,
  sanitizeDocumentMetadata,
  sanitizeExtractedDocumentDictionary,
  sanitizeWideDatasetForExcel,
  sanitizeWorksheetTitleBanner,
  validateExtractedDictionaryEntry,
} from './dataCleaner.ts';
import { extractStructuredRecordsWithTelemetry } from './ragEngine.ts';
import {
  buildXlsxBufferFromRecords,
  formatDocumentDictionaryToXlsxBuffer,
  recordsToWideRows,
  writeRowsToWorkbook,
} from './excelEngine.ts';
import type { ExtractedDataRecord, ExtractedTableRecord } from './store.ts';

function collectWorkbookStrings(wb: ExcelJS.Workbook): string[] {
  const out: string[] = [];
  wb.eachSheet((ws) => {
    ws.eachRow((row) => {
      row.eachCell((cell) => {
        const v = cell.value;
        if (v === null || v === undefined) return;
        if (typeof v === 'object' && 'result' in v) {
          out.push(String((v as any).result ?? ''));
          return;
        }
        out.push(String(v));
      });
    });
  });
  return out;
}

const FORBIDDEN_OUTPUT_PATTERNS: Array<{ label: string; rx: RegExp }> = [
  { label: 'UNIX path', rx: /(?:\/app\/data\/uploads\/|\/Users\/|\/tmp\/)/i },
  { label: 'Windows path', rx: /[A-Za-z]:\\Scans\\/i },
  { label: 'URL or data URI', rx: /(?:https?:\/\/|file:\/\/|data:image\/png;base64)/i },
  { label: 'OCR engine ID', rx: /\b(?:tesseract_js_local_eng|pdfjs_coordinate_extractor|local_cv_hsv_sharp)\b/i },
  { label: 'BBox JSON', rx: /"x"\s*:\s*10/i },
  { label: 'BBox array', rx: /\[\s*10\s*,\s*20\s*,\s*30\s*,\s*40\s*\]/ },
  { label: 'Pixel dims', rx: /\b1024\s*[x×]\s*768\s*px\b/i },
  { label: 'Debug marker', rx: /\[(?:OCR 82%|DEBUG)\]|%OCR_LINE:|DEBUG:\s*frame/i },
  { label: 'Box drawing', rx: /[┌┬┐│└┴┘]/ },
];

test('Post-extraction cleaning layer strips OCR artifacts, paths, URLs, bboxes & technical columns while preserving business/technical tokens', () => {
  const dirtyText =
    '│ %OCR_LINE: SIG-101 [OCR 82%] 25 kV RE Grade /app/data/uploads/scan_01.png D:\\Scans\\2026\\raw.tiff https://internal.blob/assets/img.png data:image/png;base64,AAAABBBB {"x":10,"y":20,"w":30,"h":40} [10, 20, 30, 40] 1024x768px tesseract_js_local_eng ┌──┬──┐';
  const cleaned = cleanBusinessText(dirtyText);
  assert.ok(cleaned.strippedCount >= 5, 'Should strip multiple artifact categories');
  assert.ok(cleaned.text.includes('SIG-101'), 'Must preserve signal identifier');
  assert.ok(cleaned.text.includes('25 kV'), 'Must preserve electrical engineering unit');
  assert.ok(cleaned.text.includes('RE Grade'), 'Must preserve engineering grade');
  for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
    assert.ok(!pat.rx.test(cleaned.text), `Cleaned text must not contain ${pat.label}: ${cleaned.text}`);
  }

  // Technical metadata header distinction: internal DB/OCR keys stripped, legitimate 'Record ID' preserved
  for (const badHdr of [
    'ocr_engine',
    'stored_path',
    'image_url',
    'bbox',
    'row_group_id',
    'extraction_method',
    'sharpness_score',
    'file_size',
    'content_hash',
    'document_id',
    'record_id',
    'source_ref',
  ]) {
    assert.equal(isTechnicalMetadataHeader(badHdr), true, `Must treat "${badHdr}" as technical metadata`);
  }
  assert.equal(isTechnicalMetadataHeader('Record ID'), false, 'Must preserve business column "Record ID"');
  assert.equal(isTechnicalMetadataHeader('Item Description'), false, 'Must preserve business column "Item Description"');

  const dirtyMeta = sanitizeDocumentMetadata({
    vendor_name: 'Apex Rail Systems /Users/dev/tmp/capture.jpg',
    ocr_engine: 'tesseract_js_local_eng',
    stored_path: '/app/data/uploads/doc_99.pdf',
    invoice_date: '2026-04-02 [OCR 82%]',
    bbox: '{"x":10,"y":20,"w":30,"h":40}',
  });
  assert.equal(dirtyMeta.vendor_name, 'Apex Rail Systems');
  assert.equal(dirtyMeta.invoice_date, '2026-04-02');
  assert.equal(dirtyMeta.ocr_engine, undefined);
  assert.equal(dirtyMeta.stored_path, undefined);
  assert.equal(dirtyMeta.bbox, undefined);

  const dirtyBanner = sanitizeWorksheetTitleBanner({
    title: 'Railway Cost Sheet [DEBUG] tesseract_js_local_eng',
    documentName: '/app/data/uploads/SIG_201_red.png',
    category: 'Engineering BOQ',
    subtitle: 'Vendor: Apex Rail file:///tmp/page1.png',
  });
  assert.equal(dirtyBanner?.title, 'Railway Cost Sheet');
  assert.equal(dirtyBanner?.documentName, 'SIG_201_red.png');
  assert.equal(dirtyBanner?.subtitle, 'Vendor: Apex Rail');

  // Strict firewall over mixed records + dirty tables
  const dirtyRecords: ExtractedDataRecord[] = [
    {
      id: 1,
      document_id: 50,
      session_id: 's1',
      row_group_id: 'g1',
      field_name: 'ocr_engine',
      value: 'tesseract_js_local_eng',
      unit: '',
      category: 'general',
      page_number: 1,
      confidence: 0.99,
      validation_status: 'valid',
      validation_note: '',
      is_approved: true,
      source_ref: '/tmp/ocr_log.txt',
      source_origin: 'document_extracted',
      reference_dataset_id: null,
      synced_to_excel: false,
      updated_at: '2026-04-02T00:00:00Z',
    },
    {
      id: 2,
      document_id: 50,
      session_id: 's1',
      row_group_id: 'g1',
      field_name: 'Item Description',
      value: 'Axle Counter Sensor [OCR 82%] /app/data/uploads/inv_01.png',
      unit: '',
      category: 'general',
      page_number: 1,
      confidence: 0.95,
      validation_status: 'valid',
      validation_note: 'file:///tmp/check.png',
      is_approved: true,
      source_ref: 'D:\\Scans\\inv_01.png',
      source_origin: 'document_extracted',
      reference_dataset_id: null,
      synced_to_excel: false,
      updated_at: '2026-04-02T00:00:00Z',
    },
    {
      id: 3,
      document_id: 50,
      session_id: 's1',
      row_group_id: 'g1',
      field_name: 'Amount',
      value: '$1,250.50',
      unit: 'USD',
      category: 'general',
      page_number: 1,
      confidence: 0.98,
      validation_status: 'valid',
      validation_note: '',
      is_approved: true,
      source_ref: 'Table 1',
      source_origin: 'document_extracted',
      reference_dataset_id: null,
      synced_to_excel: false,
      updated_at: '2026-04-02T00:00:00Z',
    },
    // Row group consisting ONLY of technical metadata -> should collapse & drop completely
    {
      id: 4,
      document_id: 50,
      session_id: 's1',
      row_group_id: 'g_noise',
      field_name: 'stored_path',
      value: '/app/data/uploads/raw.png',
      unit: '',
      category: 'general',
      page_number: 1,
      confidence: 0.99,
      validation_status: 'valid',
      validation_note: '',
      is_approved: true,
      source_ref: 'internal',
      source_origin: 'document_extracted',
      reference_dataset_id: null,
      synced_to_excel: false,
      updated_at: '2026-04-02T00:00:00Z',
    },
  ];

  const dirtyTables: ExtractedTableRecord[] = [
    {
      id: 1,
      document_id: 50,
      page_number: 1,
      table_index: 0,
      title: 'BOQ Items',
      headers: ['Record ID', 'Code', 'Description', 'Rate', 'ocr_engine', 'bbox', 'stored_path'],
      rows: [
        ['0042', 'SIG-101', '25 kV Mast 1024x768px https://cdn.local/m.png', '18%', 'tesseract_js_local_eng', '[10, 20, 30, 40]', '/tmp/a.png'],
        ['', '', 'DEBUG: frame ok', '', 'pdfjs_coordinate_extractor', '{"x":10,"y":20,"w":30,"h":40}', 'D:\\Scans\\b.png'],
      ],
      extraction_method: 'table',
      confidence: 0.92,
    },
  ];

  const strict = enforceStrictPostExtractionCleaning({
    records: dirtyRecords,
    metadata: { vendor: 'Metro Rail pdfjs_coordinate_extractor', image_url: 'https://img/1.png' },
    tables: dirtyTables,
  });

  assert.equal(strict.report.technical_columns_stripped, 2);
  assert.equal(strict.records.length, 2, 'Only non-technical business fields of g1 remain');
  assert.equal(strict.records.find((r) => r.field_name === 'Item Description')?.value, 'Axle Counter Sensor');
  assert.equal(strict.records.find((r) => r.field_name === 'Amount')?.value, '$1,250.50');
  assert.equal(strict.metadata.vendor, 'Metro Rail');
  assert.equal(strict.metadata.image_url, undefined);

  assert.equal(strict.tables.length, 1);
  assert.deepEqual(strict.tables[0].headers, ['Record ID', 'Code', 'Description', 'Rate']);
  assert.equal(strict.tables[0].rows.length, 1, 'Debug-only second row should be dropped');
  assert.deepEqual(strict.tables[0].rows[0], ['0042', 'SIG-101', '25 kV Mast', '18%']);

  // Also test extractStructuredRecordsWithTelemetry end-to-end on contaminated raw pages & tables
  let seqId = 100;
  const ext = extractStructuredRecordsWithTelemetry({
    documentId: 77,
    sessionId: 's_ext',
    filename: 'cost_sheet.pdf',
    domain: 'general',
    pages: [
      {
        page: 1,
        text: 'ocr_engine: tesseract_js_local_eng\nstored_path: /app/data/uploads/cost.pdf\nDate: 2026-04-02\nProject Code: SIG-101 [OCR 82%]',
        word_count: 18,
        ocr_engine: 'tesseract_js_local_eng',
        confidence: 0.91,
      },
    ],
    tables: dirtyTables,
    signals: [],
    nextRecordId: () => seqId++,
  });
  const wide = recordsToWideRows(ext.records);
  assert.ok(!wide.headers.some((h) => isTechnicalMetadataHeader(h)), 'Wide headers must exclude all technical columns');
  assert.ok(wide.rows.length >= 1);
  for (const row of wide.rows) {
    for (const v of Object.values(row)) {
      for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
        assert.ok(!pat.rx.test(v), `Extracted wide row value must not leak ${pat.label}: ${v}`);
      }
    }
  }
});

test('ExcelJS generation, workbook updates, and API exports never leak contaminated edits or metadata', async () => {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'post-clean-api-'));
  const { app, store, worker, server } = await createAppServer(dataDir);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', () => resolve()));
  const addr = server.address() as any;
  const baseUrl = `http://127.0.0.1:${addr.port}`;
  const sessionHeader = { 'X-Workspace-Session': 'clean_e2e_session' };

  try {
    // Direct workbook firewall test via sanitizeWideDatasetForExcel + writeRowsToWorkbook + buildXlsxBufferFromRecords
    const directOut = path.join(dataDir, 'Direct_Firewall.xlsx');
    const writeRes = await writeRowsToWorkbook({
      filePath: directOut,
      worksheetName: 'Clean_Sheet',
      sourceHeaders: ['Record ID', 'Description', 'Amount', 'ocr_engine', 'bbox', 'stored_path'],
      rows: [
        {
          'Record ID': '0042',
          Description: '25 kV Isolator [OCR 82%] /app/data/uploads/iso.png {"x":10,"y":20,"w":30,"h":40}',
          Amount: '$1,250.50',
          ocr_engine: 'tesseract_js_local_eng',
          bbox: '[10, 20, 30, 40]',
          stored_path: 'D:\\Scans\\iso.png',
        },
      ],
      titleBanner: {
        title: 'Equipment Schedule tesseract_js_local_eng',
        documentName: '/Users/dev/tmp/equip_list.pdf',
        category: 'Engineering',
        subtitle: 'Date: 2026-04-02 https://internal.blob/assets/img.png',
      },
    });
    assert.equal(writeRes.verified, true);
    const wbDirect = new ExcelJS.Workbook();
    await wbDirect.xlsx.readFile(directOut);
    const directStrings = collectWorkbookStrings(wbDirect);
    assert.ok(directStrings.some((s) => s.includes('25 kV Isolator')));
    assert.ok(directStrings.some((s) => s === '1250.5' || s.includes('1,250.50')));
    assert.ok(directStrings.some((s) => s.includes('0042')));
    assert.ok(!directStrings.includes('ocr_engine'));
    assert.ok(!directStrings.includes('bbox'));
    assert.ok(!directStrings.includes('stored_path'));
    for (const s of directStrings) {
      for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
        assert.ok(!pat.rx.test(s), `Direct workbook cell must not contain ${pat.label}: ${s}`);
      }
    }

    // Upload a real clean CSV business file via HTTP and verify pipeline + contaminated PUT edit + exports
    const csvContent = [
      'Invoice Number,Item Description,Qty,Unit Price,Total Amount',
      'INV-2026-0402,25 kV Axle Counter SIG-101,2,625.25,$1250.50',
    ].join('\n');
    const form = new FormData();
    form.append('files', new Blob([csvContent], { type: 'text/csv' }), 'clean_invoice.csv');

    const upResp = await fetch(`${baseUrl}/api/upload`, {
      method: 'POST',
      headers: sessionHeader,
      body: form,
    });
    assert.equal(upResp.status, 200);
    const upDocs = (await upResp.json()) as any[];
    const docId = upDocs[0].id;

    const job = store.state.jobs.find((j) => j.document_id === docId)!;
    await worker.waitForJob(job.id, 15000);

    // Fetch extracted records and inject contaminated edit via PUT ?sync_excel=true
    const recResp = await fetch(`${baseUrl}/api/documents/${docId}/extracted-data`, { headers: sessionHeader });
    const recs = (await recResp.json()) as any[];
    const descRec = recs.find((r) => /description/i.test(r.field_name));
    assert.ok(descRec, 'Should have Item Description record');

    const putResp = await fetch(`${baseUrl}/api/documents/${docId}/extracted-data/${descRec.id}?sync_excel=true`, {
      method: 'PUT',
      headers: { ...sessionHeader, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        field_name: 'ocr_engine', // Must NOT overwrite business field_name with technical metadata header!
        value: '│ %OCR_LINE: 25 kV Axle Counter SIG-101 RE Grade [DEBUG] /app/data/uploads/raw.png [10, 20, 30, 40] 1024x768px',
      }),
    });
    assert.equal(putResp.status, 200);
    const updatedRec = (await putResp.json()) as any;
    assert.equal(updatedRec.field_name, descRec.field_name, 'Technical metadata field_name must be rejected');
    assert.equal(updatedRec.value, '25 kV Axle Counter SIG-101 RE Grade');

    // Verify Excel export, CSV export, and structured JSON are all 100% clean
    const xlsxResp = await fetch(`${baseUrl}/api/documents/${docId}/export-excel?include_summary=true`, {
      headers: sessionHeader,
    });
    assert.equal(xlsxResp.status, 200);
    const xlsxBuf = Buffer.from(await xlsxResp.arrayBuffer());
    const wbExport = new ExcelJS.Workbook();
    await wbExport.xlsx.load(xlsxBuf as any);
    const exportStrings = collectWorkbookStrings(wbExport);
    assert.ok(exportStrings.some((s) => s.includes('25 kV Axle Counter SIG-101 RE Grade')));
    for (const s of exportStrings) {
      for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
        assert.ok(!pat.rx.test(s), `Exported Excel cell must not contain ${pat.label}: ${s}`);
      }
    }

    const csvResp = await fetch(`${baseUrl}/api/documents/${docId}/export-csv`, { headers: sessionHeader });
    assert.equal(csvResp.status, 200);
    const csvText = await csvResp.text();
    assert.ok(csvText.includes('25 kV Axle Counter SIG-101 RE Grade'));
    for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
      assert.ok(!pat.rx.test(csvText), `Exported CSV must not contain ${pat.label}: ${csvText}`);
    }

    const jsonResp = await fetch(`${baseUrl}/api/documents/${docId}/structured-json`, { headers: sessionHeader });
    assert.equal(jsonResp.status, 200);
    const sJson = (await jsonResp.json()) as any;
    assert.ok(Array.isArray(sJson.wide_rows) && sJson.wide_rows.length >= 1);
    for (const row of sJson.wide_rows) {
      for (const v of Object.values(row)) {
        for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
          assert.ok(!pat.rx.test(String(v)), `Structured JSON wide row must not contain ${pat.label}: ${v}`);
        }
      }
    }

    // Also test buildXlsxBufferFromRecords direct sanitization on Analytics_Summary metadata
    const bufDirect = await buildXlsxBufferFromRecords(
      'Audit_Test',
      [
        {
          id: 901,
          document_id: 90,
          session_id: 'clean_e2e_session',
          row_group_id: 'rg_901',
          field_name: 'Reference Number',
          value: 'REF-0042 https://leak.test/path.png',
          unit: '',
          category: 'general',
          page_number: 1,
          confidence: 0.99,
          validation_status: 'valid',
          validation_note: '',
          is_approved: true,
          source_ref: '/tmp/internal.log',
          source_origin: 'document_extracted',
          reference_dataset_id: null,
          synced_to_excel: false,
          updated_at: '2026-04-02T00:00:00Z',
        },
      ],
      true,
      {
        document_number: 'DOC-2026-18% [OCR 82%]',
        stored_path: '/app/data/uploads/leak.pdf',
      },
      {
        title: 'Summary Check [DEBUG]',
        documentName: 'D:\\Scans\\report.pdf',
      }
    );
    const wbSummary = new ExcelJS.Workbook();
    await wbSummary.xlsx.load(bufDirect as any);
    const sumStrings = collectWorkbookStrings(wbSummary);
    assert.ok(sumStrings.some((s) => s.includes('REF-0042')));
    assert.ok(sumStrings.some((s) => s.includes('DOC-2026-18%')));
    assert.ok(!sumStrings.some((s) => s.includes('/app/data/uploads/leak.pdf')));
    assert.ok(!sumStrings.some((s) => s.includes('stored_path')));
    for (const s of sumStrings) {
      for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
        assert.ok(!pat.rx.test(s), `Summary workbook must not contain ${pat.label}: ${s}`);
      }
    }
  } finally {
    await worker.stop();
    await new Promise<void>((resolve) => server.close(() => resolve()));
    fs.rmSync(dataDir, { recursive: true, force: true });
  }
});

test('Dictionary validation & sanitization functions strip OCR artifacts, image references & technical metadata before Excel formatting', async () => {
  const rejectedImg = validateExtractedDictionaryEntry('thumbnail_url', 'https://cdn.local/thumb_01.png');
  assert.equal(rejectedImg.valid, false);
  assert.equal(rejectedImg.reason, 'image_reference_key');

  const rejectedTech = validateExtractedDictionaryEntry('stage_timings_ms', { ocr: 120 });
  assert.equal(rejectedTech.valid, false);
  assert.equal(rejectedTech.reason, 'technical_metadata_key');

  const acceptedBiz = validateExtractedDictionaryEntry('Vendor Name [OCR 82%]', 'Apex Rail Ltd /app/data/uploads/v.png');
  assert.equal(acceptedBiz.valid, true);
  assert.equal(acceptedBiz.cleanKey, 'Vendor Name');
  assert.equal(acceptedBiz.cleanValue, 'Apex Rail Ltd');

  const contaminatedDocDict: Record<string, unknown> = {
    'Invoice Number': 'INV-2026-505',
    'Invoice Date': '2026-04-02 [OCR 82%]',
    'Vendor Name': 'Metro Signalling Corp D:\\Scans\\2026\\vendor.tiff',
    image_url: 'https://internal.blob/assets/img.png',
    thumbnail_path: '/Users/dev/tmp/capture.jpg',
    page_images: ['page1.png', 'data:image/png;base64,AAAABBBB'],
    ocr_engine: 'tesseract_js_local_eng',
    processing_time_ms: 412,
    detection_meta: { bbox: [10, 20, 30, 40], sharpness_score: 0.91 },
    Line_Items: [
      {
        'Record ID': '0042',
        Description: '│ %OCR_LINE: 25 kV Signal Mast SIG-101 [DEBUG] {"x":10,"y":20,"w":30,"h":40}',
        Amount: '$1,250.50',
        image_path: '/app/data/uploads/scan_01.png',
        bbox: '[10, 20, 30, 40]',
        ocr_engine: 'pdfjs_coordinate_extractor',
      },
      {
        Description: '┌──┬──┐',
        image_url: 'https://internal.blob/assets/img.png',
        stored_path: '/tmp/junk.png',
      },
    ],
  };

  const preCheck = assertCleanExcelDictionary(contaminatedDocDict);
  assert.equal(preCheck.valid, false);
  assert.ok(preCheck.violations.length >= 5);

  const { dictionary: sanitizedDict, telemetry } = sanitizeExtractedDocumentDictionary(contaminatedDocDict);
  assert.ok(telemetry.image_references_stripped >= 2);
  assert.ok(telemetry.technical_metadata_stripped >= 4);
  assert.equal(sanitizedDict['Invoice Number'], 'INV-2026-505');
  assert.equal(sanitizedDict['Invoice Date'], '2026-04-02');
  assert.equal(sanitizedDict['Vendor Name'], 'Metro Signalling Corp');
  assert.equal(sanitizedDict.image_url, undefined);
  assert.equal(sanitizedDict.thumbnail_path, undefined);
  assert.equal(sanitizedDict.page_images, undefined);
  assert.equal(sanitizedDict.ocr_engine, undefined);
  assert.equal(sanitizedDict.processing_time_ms, undefined);

  const lineItems = sanitizedDict.Line_Items as Array<Record<string, unknown>>;
  assert.equal(lineItems.length, 1, 'Artifact-only line item row must be dropped');
  assert.equal(lineItems[0]['Record ID'], '0042');
  assert.equal(lineItems[0].Description, '25 kV Signal Mast SIG-101');
  assert.equal(lineItems[0].Amount, '$1,250.50');
  assert.equal(lineItems[0].image_path, undefined);
  assert.equal(lineItems[0].bbox, undefined);

  const postCheck = assertCleanExcelDictionary(sanitizedDict);
  assert.equal(postCheck.valid, true, `Expected clean dictionary, found: ${postCheck.violations.join(', ')}`);

  const formatted = await formatDocumentDictionaryToXlsxBuffer(contaminatedDocDict, {
    sheetName: 'Invoice_Items',
    titleBanner: {
      title: 'Invoice Summary [DEBUG]',
      documentName: '/app/data/uploads/inv_505.pdf',
      category: 'Invoice',
    },
  });
  const wbDict = new ExcelJS.Workbook();
  await wbDict.xlsx.load(formatted.buffer as any);
  const wbStrings = collectWorkbookStrings(wbDict);
  assert.ok(wbStrings.some((s) => s.includes('25 kV Signal Mast SIG-101')));
  assert.ok(wbStrings.some((s) => s.includes('INV-2026-505')));
  assert.ok(wbStrings.some((s) => s.includes('Metro Signalling Corp')));
  assert.ok(!wbStrings.includes('image_url'));
  assert.ok(!wbStrings.includes('ocr_engine'));
  assert.ok(!wbStrings.includes('bbox'));
  for (const s of wbStrings) {
    for (const pat of FORBIDDEN_OUTPUT_PATTERNS) {
      assert.ok(!pat.rx.test(s), `Dictionary workbook cell must not contain ${pat.label}: ${s}`);
    }
  }
});

