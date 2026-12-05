import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import sharp from 'sharp';
import { createAppServer } from '../server.ts';
import { PersistentStore } from './store.ts';
import { parseUploadedDocument } from './documentParser.ts';
import { terminateOcrWorker } from './ocrEngine.ts';
import {
  extractStructuredRecords,
  validateExtractedDataset,
} from './ragEngine.ts';
import {
  generateExcelFormula,
  parseTypedExcelValue,
  recordsToWideRows,
  renameWorksheetInWorkbook,
  validateFormulaSyntax,
  writeRowsToWorkbook,
} from './excelEngine.ts';
import {
  CORE_EXCEL_SKILLS,
  getApprovedColumnAliases,
  recordSkillCorrectionFeedback,
  runExcelSkillsSelfTest,
  selectSkillsForDocument,
} from './skillsEngine.ts';

function buildImageOnlyPdfWithJpeg(jpegBuf: Buffer, width: number, height: number): Buffer {
  const objects: Array<Buffer | string> = [
    '1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n',
    '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n',
    '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >> endobj\n',
    Buffer.concat([
      Buffer.from(
        `4 0 obj << /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpegBuf.length} >> stream\n`,
        'latin1'
      ),
      jpegBuf,
      Buffer.from('\nendstream endobj\n', 'latin1'),
    ]),
    (() => {
      const contentStream = `q\n560 0 0 360 26 400 cm\n/Im0 Do\nQ\n`;
      return `5 0 obj << /Length ${Buffer.byteLength(contentStream, 'latin1')} >> stream\n${contentStream}endstream endobj\n`;
    })(),
  ];

  const chunks: Buffer[] = [Buffer.from('%PDF-1.4\n', 'latin1')];
  const offsets: number[] = [0];
  let byteOffset = chunks[0].length;
  for (const obj of objects) {
    offsets.push(byteOffset);
    const buf = typeof obj === 'string' ? Buffer.from(obj, 'latin1') : obj;
    chunks.push(buf);
    byteOffset += buf.length;
  }
  const xrefPos = byteOffset;
  let xref = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i < offsets.length; i++) {
    xref += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  xref += `trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  chunks.push(Buffer.from(xref, 'latin1'));
  return Buffer.concat(chunks);
}

async function generateCostTableSvgBuffer(withDiscrepancy = false): Promise<Buffer> {
  const row2Amount = withDiscrepancy ? '999.00' : '1500.00';
  const svg = `
    <svg width="1120" height="440" xmlns="http://www.w3.org/2000/svg">
      <rect width="100%" height="100%" fill="#ffffff"/>
      <text x="40" y="54" font-family="DejaVu Sans, Arial, sans-serif" font-size="26" font-weight="bold" fill="#0f172a">COST ESTIMATION SCHEDULE</text>
      <rect x="36" y="78" width="1048" height="44" fill="#f1f5f9"/>
      <text x="48" y="108" font-family="DejaVu Sans Mono, monospace" font-size="20" font-weight="bold" fill="#0f172a">Code</text>
      <text x="210" y="108" font-family="DejaVu Sans Mono, monospace" font-size="20" font-weight="bold" fill="#0f172a">Description</text>
      <text x="640" y="108" font-family="DejaVu Sans Mono, monospace" font-size="20" font-weight="bold" fill="#0f172a">Qty</text>
      <text x="760" y="108" font-family="DejaVu Sans Mono, monospace" font-size="20" font-weight="bold" fill="#0f172a">Rate</text>
      <text x="920" y="108" font-family="DejaVu Sans Mono, monospace" font-size="20" font-weight="bold" fill="#0f172a">Amount</text>

      <text x="48" y="160" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">0041</text>
      <text x="210" y="160" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">Signal Cable Assembly</text>
      <text x="640" y="160" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">10</text>
      <text x="760" y="160" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">250.00</text>
      <text x="920" y="160" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">2500.00</text>

      <text x="48" y="216" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">0089</text>
      <text x="210" y="216" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">Track Relay Module</text>
      <text x="640" y="216" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">5</text>
      <text x="760" y="216" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">300.00</text>
      <text x="920" y="216" font-family="DejaVu Sans Mono, monospace" font-size="19" fill="#0f172a">${row2Amount}</text>
    </svg>
  `;
  return Buffer.from(svg, 'utf8');
}

test('End-to-End Local OCR, Scanned PDF, Signal Spatial Matching, Excel Formulas, Rename, Correction Aliases & Skills Benchmark', async (t) => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-ocr-excel-e2e-'));
  const outputsDir = path.join(tmpDir, 'outputs');
  fs.mkdirSync(outputsDir, { recursive: true });

  t.after(async () => {
    await terminateOcrWorker().catch(() => {});
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  // 1. PNG Table Image -> Local Preprocessing + OCR + Spatial Layout Reconstruction + Qty*Rate Audit + Excel Read-back
  {
    const tablePng = path.join(tmpDir, 'cost_table_scan.png');
    const svgBuf = await generateCostTableSvgBuffer(true);
    await sharp(svgBuf).png().toFile(tablePng);

    const parsed = await parseUploadedDocument({
      documentId: 501,
      filePath: tablePng,
      filename: 'cost_table_scan.png',
      outputsDir,
    });

    assert.ok(
      parsed.imageQuality &&
        parsed.imageQuality.original_width === 1120 &&
        parsed.imageQuality.processed_width >= 1120,
      'Should report preprocessed image dimensions'
    );
    assert.ok(parsed.pages[0]?.text.includes('Signal Cable'), 'Local OCR must read rendered PNG text');
    assert.ok(parsed.tables.length >= 1, 'Spatial OCR reconstruction should detect structured table');
    assert.ok(parsed.timings.preprocessing_ms >= 0 && parsed.timings.ocr_ms > 0, 'Stage timings should be recorded');

    const tablesWithIds = parsed.tables.map((tbl, idx) => ({
      id: idx + 1,
      document_id: 501,
      ...tbl,
    }));
    let recSeq = 1;
    const recordsWithIds = extractStructuredRecords({
      documentId: 501,
      sessionId: 'e2e_sess',
      filename: 'cost_table_scan.png',
      domain: 'cost_sheet',
      pages: parsed.pages,
      tables: tablesWithIds,
      signals: [],
      targetFields: '',
      referenceHits: [],
      keyValues: parsed.keyValues,
      nextRecordId: () => recSeq++,
    });

    assert.ok(
      recordsWithIds.some((r) => r.value === '0041'),
      'Leading-zero identifier 0041 must be preserved intact after OCR extraction'
    );

    const qc = validateExtractedDataset({
      records: recordsWithIds,
      tables: tablesWithIds,
      keyValues: parsed.keyValues,
    });
    assert.ok(qc.arithmetic_discrepancies_count >= 1, 'Qty*Rate audit must detect 5 * 300 != 999 discrepancy');

    const rowGroupOrder: string[] = [];
    for (const r of recordsWithIds) {
      if (r.validation_status === 'rejected') continue;
      const gid = r.row_group_id || `rec_${r.id}`;
      if (!rowGroupOrder.includes(gid)) rowGroupOrder.push(gid);
    }
    const cellWarnings: Record<string, string> = {};
    for (const r of recordsWithIds) {
      if (r.validation_status === 'needs_review' && r.validation_note) {
        const gid = r.row_group_id || `rec_${r.id}`;
        const rowIdx = rowGroupOrder.indexOf(gid);
        if (rowIdx >= 0) {
          cellWarnings[`${rowIdx}:${r.field_name.trim() || 'Field'}`] = r.validation_note;
        }
      }
    }

    const { headers, rows } = recordsToWideRows(recordsWithIds);
    const outXlsx = path.join(tmpDir, 'cost_e2e.xlsx');
    const writeRes = await writeRowsToWorkbook({
      filePath: outXlsx,
      worksheetName: 'Cost_Estimate_OCR',
      sourceHeaders: headers,
      rows,
      cellWarnings,
    });

    assert.equal(writeRes.verified, true);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(outXlsx);
    const ws = wb.getWorksheet('Cost_Estimate_OCR');
    assert.ok(ws, 'Output Excel worksheet should exist');
    assert.ok(ws.autoFilter, 'AutoFilter must be enabled');
    assert.ok(ws.pageSetup?.fitToPage, 'Professional print setup must be applied');

    const codeColIdx = headers.findIndex((h) => /code/i.test(h)) + 1;
    assert.ok(codeColIdx > 0, 'Code column should exist');
    const firstCodeCell = ws.getRow(2).getCell(codeColIdx);
    assert.equal(String(firstCodeCell.value), '0041');
    assert.equal(firstCodeCell.numFmt, '@', 'Leading-zero code must use Excel "@" text format');

    // Verify worksheet rename helper
    const renamed = await renameWorksheetInWorkbook(outXlsx, 'Cost_Estimate_OCR', 'BOQ_Verified_2026');
    assert.ok(renamed.sheets.some((s) => s.sheet_name === 'BOQ_Verified_2026'));
  }

  // 2. Scanned Image-Only PDF (zero text operators, embedded JPEG stream) -> OCR + Table -> Excel
  {
    const svgBuf = await generateCostTableSvgBuffer(false);
    const jpegBuf = await sharp(svgBuf).jpeg({ quality: 95 }).toBuffer();
    const pdfBuf = buildImageOnlyPdfWithJpeg(jpegBuf, 1120, 440);
    const pdfPath = path.join(tmpDir, 'scanned_image_only.pdf');
    fs.writeFileSync(pdfPath, pdfBuf);

    const parsed = await parseUploadedDocument({
      documentId: 502,
      filePath: pdfPath,
      filename: 'scanned_image_only.pdf',
      outputsDir,
    });

    assert.ok(parsed.pages.length === 1);
    assert.ok(parsed.pages[0].ocr_engine.includes('tesseract'), 'Scanned PDF with zero text stream must trigger local Tesseract OCR');
    assert.ok(parsed.pages[0].text.includes('Signal Cable'), 'Scanned PDF OCR should extract embedded JPEG text');
    assert.ok(parsed.tables.length >= 1, 'Scanned PDF OCR should reconstruct structured table');
  }

  // 3. Railway Signal PNG with Red Lens + Spatial OCR Label "SIG-408" -> Excel + REVIEW_REQUIRED
  {
    const sigPng = path.join(tmpDir, 'signal_408.png');
    const svg = `
      <svg width="640" height="480" xmlns="http://www.w3.org/2000/svg">
        <rect width="100%" height="100%" fill="#cbd5e1"/>
        <rect x="260" y="70" width="120" height="260" rx="18" fill="#111827"/>
        <circle cx="320" cy="135" r="30" fill="#ef4444"/>
        <circle cx="320" cy="215" r="24" fill="#374151"/>
        <rect x="255" y="340" width="130" height="48" fill="#ffffff" stroke="#0f172a" stroke-width="3"/>
        <text x="274" y="372" font-family="DejaVu Sans Mono, monospace" font-size="24" font-weight="bold" fill="#0f172a">SIG-408</text>
      </svg>
    `;
    await sharp(Buffer.from(svg)).png().toFile(sigPng);

    const parsed = await parseUploadedDocument({
      documentId: 503,
      filePath: sigPng,
      filename: 'signal_408.png',
      outputsDir,
    });

    const heads = parsed.signalAnalyses[0]?.result.heads || [];
    assert.ok(heads.length >= 1, 'Should detect railway signal head');
    assert.ok(heads.some((h) => h.visible_light_color.includes('RED')), 'Should classify illuminated red signal lens');
    assert.ok(
      heads.some((h) => /SIG[-_\s]?408/i.test(h.signal_id || h.extracted_text)),
      'Spatial OCR should associate SIG-408 label plate with signal head'
    );
    assert.ok(
      heads.every((h) => h.verification_status === 'REVIEW_REQUIRED'),
      'Safety guardrail must enforce REVIEW_REQUIRED on automated CV readings'
    );
  }

  // 4. Typed Values, Formulas, Autonomous Skill Selection, Correction Alias Learning, & Self-Test Benchmark
  {
    assert.equal(parseTypedExcelValue('Active Flag', 'TRUE').value, true);
    assert.equal(parseTypedExcelValue('Valid Status', 'false').value, false);
    assert.equal(parseTypedExcelValue('Invoice Date', '15/08/2026').numFmt, 'yyyy-mm-dd');
    assert.equal(parseTypedExcelValue('Recorded Time', '14:35:00').value, '14:35:00');
    assert.equal(parseTypedExcelValue('Part Code', '000456').numFmt, '@');
    assert.equal(parseTypedExcelValue('Part Code', '000456').value, '000456');

    const formulaSamples = [
      generateExcelFormula('SUM', ['E2:E10']),
      generateExcelFormula('SUBTOTAL', ['9', 'E2:E10']),
      generateExcelFormula('IF', ['E2>500', '"HIGH"', '"OK"']),
      generateExcelFormula('XLOOKUP', ['A2', 'Rates!A:A', 'Rates!B:B', '0']),
      generateExcelFormula('INDEX_MATCH', ['Rates!B2:B20', 'A2', 'Rates!A2:A20']),
      generateExcelFormula('TAX', ['E2', '0.18']),
      generateExcelFormula('QTY_RATE', ['C2', 'D2']),
      generateExcelFormula('RUNNING_TOTAL', ['E', '4']),
    ];
    for (const f of formulaSamples) {
      const chk = validateFormulaSyntax(f);
      assert.equal(chk.valid, true, `Formula ${f} should pass syntax check (${chk.reason || ''})`);
    }
    assert.equal(validateFormulaSyntax('=SUM(E2:E10').valid, false, 'Unbalanced parenthesis should fail');
    assert.equal(validateFormulaSyntax('=EVILFUNC(A1)').valid, false, 'Unknown function should fail');

    const store = new PersistentStore(path.join(tmpDir, 'skills_store'));
    const picked = selectSkillsForDocument({
      store,
      sessionId: 's_learn',
      fileType: 'png',
      domain: 'cost_sheet',
      tablesCount: 1,
      signalsCount: 0,
      usedOcr: true,
      referenceHitsCount: 2,
    });
    assert.ok(picked.selected_skill_ids.includes('ocr_to_excel'));
    assert.ok(picked.selected_skill_ids.includes('table_reconstruction'));
    assert.ok(picked.selected_skill_ids.includes('formula_intelligence'));
    assert.ok(CORE_EXCEL_SKILLS.length >= 13);

    // Verify human column-rename feedback creates/updates correction_mappings & applies on next extraction
    recordSkillCorrectionFeedback({
      store,
      sessionId: 's_learn',
      domain: 'cost_sheet',
      fieldName: 'Unit_Rate_USD',
      previousFieldName: 'Rate',
      note: 'Standardize Rate column name to Unit_Rate_USD',
    });
    const aliases = getApprovedColumnAliases(store, 's_learn', 'cost_sheet');
    assert.equal(aliases['Rate'], 'Unit_Rate_USD');

    const bench = await runExcelSkillsSelfTest(store, 's_learn');
    assert.equal(bench.all_passed, true, `Self-test benchmark failed: ${JSON.stringify(bench.fixtures)}`);
    assert.equal(bench.fixtures_run, 3);
    assert.equal(bench.fixtures_passed, 3);
  }

  // 5. HTTP Server Endpoint Smoke Test (/api/skills/catalog, /api/skills/evaluate, /api/excel/rename-worksheet)
  {
    const srvDataDir = path.join(tmpDir, 'http_srv_data');
    const appInstance = createAppServer(srvDataDir);
    await new Promise<void>((resolve) => appInstance.server.listen(0, '127.0.0.1', resolve));
    const addr = appInstance.server.address() as any;
    const baseUrl = `http://127.0.0.1:${addr.port}`;

    try {
      const catResp = await fetch(`${baseUrl}/api/skills/catalog`);
      assert.equal(catResp.status, 200);
      const catJson = (await catResp.json()) as any;
      assert.ok(catJson.total >= 13 && Array.isArray(catJson.skills));

      const evalResp = await fetch(`${baseUrl}/api/skills/evaluate`, {
        method: 'POST',
        headers: { 'X-Workspace-Session': 'e2e_http_ws' },
      });
      assert.equal(evalResp.status, 200);
      const evalJson = (await evalResp.json()) as any;
      assert.equal(evalJson.all_passed, true);

      // Create workbook and rename worksheet via API
      const wbPath = path.join(appInstance.store.workbooksDir, 'RenameTest.xlsx');
      await writeRowsToWorkbook({
        filePath: wbPath,
        worksheetName: 'InitialSheet',
        sourceHeaders: ['Code', 'Amount'],
        rows: [{ Code: '0012', Amount: '100' }],
      });
      const renResp = await fetch(`${baseUrl}/api/excel/rename-worksheet`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-Workspace-Session': 'e2e_http_ws',
        },
        body: JSON.stringify({
          file_path: wbPath,
          old_name: 'InitialSheet',
          new_name: 'Renamed_OCR_Tab',
        }),
      });
      assert.equal(renResp.status, 200);
      const renJson = (await renResp.json()) as any;
      assert.equal(renJson.active_worksheet, 'Renamed_OCR_Tab');
    } finally {
      await appInstance.worker.stop(2000).catch(() => {});
      await new Promise<void>((resolve) => appInstance.server.close(() => resolve()));
    }
  }
});
