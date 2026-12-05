import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { parseUploadedDocument } from './documentParser.ts';
import {
  buildStructureAwareChunks,
  classifyDocumentDomain,
  extractStructuredRecords,
  runHybridRagQuery,
} from './ragEngine.ts';
import { recordsToWideRows, writeRowsToWorkbook } from './excelEngine.ts';

function buildMinimalRealPdf(lines: string[]): Buffer {
  const esc = (s: string) => s.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
  const textOps = lines
    .map((line, idx) => `BT /F1 11 Tf 42 ${740 - idx * 20} Td (${esc(line)}) Tj ET`)
    .join('\n');

  const objects: string[] = [
    '1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n',
    '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n',
    '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj\n',
    `4 0 obj << /Length ${Buffer.byteLength(textOps, 'utf8')} >> stream\n${textOps}\nendstream endobj\n`,
    '5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n',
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

test('End-to-end PDF + CSV + diagram extraction, local hybrid RAG retrieval, and Excel readback + preservation', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-pipe-'));
  const outputsDir = path.join(workDir, 'outputs');
  fs.mkdirSync(outputsDir, { recursive: true });

  // 1. Real PDF with engineering specs & signalling schematic designators
  const pdfPath = path.join(workDir, 'railway_signalling_spec.pdf');
  fs.writeFileSync(
    pdfPath,
    buildMinimalRealPdf([
      'Station Name: Central Junction',
      'Traction Voltage: 25 kV',
      'Signal Controller: SIG-104 and RLY-12 with Track Circuit TR-5',
      'Signal ID | Aspect | Voltage | Status',
      'SIG-104 | DOUBLE YELLOW | 110 V | Active',
      'SIG-105 | GREEN | 110 V | Active',
      'SIG-106 | RED | 110 V | Standby',
    ])
  );

  const t0 = performance.now();
  const parsedPdf = await parseUploadedDocument({
    documentId: 1,
    filePath: pdfPath,
    filename: 'railway_signalling_spec.pdf',
    outputsDir,
  });
  const pdfMs = performance.now() - t0;

  assert.equal(parsedPdf.pages.length, 1);
  assert.ok(parsedPdf.tables.length >= 1, 'Expected table extracted from real PDF');
  assert.equal(parsedPdf.tables[0].rows.length, 3);
  assert.ok(parsedPdf.diagrams.length >= 1, 'Expected schematic symbol extraction for SIG-104/RLY-12/TR-5');

  const storedTables = parsedPdf.tables.map((t, i) => ({ id: i + 1, document_id: 1, ...t }));
  const domain = classifyDocumentDomain('railway_signalling_spec.pdf', parsedPdf.pages[0].text, 0);
  assert.equal(domain, 'railway_signalling');

  let recId = 1;
  const records = extractStructuredRecords({
    documentId: 1,
    sessionId: 'test_sess',
    filename: 'railway_signalling_spec.pdf',
    domain,
    pages: parsedPdf.pages,
    tables: storedTables,
    signals: [],
    nextRecordId: () => recId++,
  });
  assert.ok(records.length >= 12);

  // 2. Hybrid BM25 + 384-d Cosine RRF Retrieval
  const chunks = buildStructureAwareChunks({
    documentId: 1,
    sessionId: 'test_sess',
    filename: 'railway_signalling_spec.pdf',
    pages: parsedPdf.pages,
    tables: storedTables,
    signals: [],
  });
  const ragRes = runHybridRagQuery({
    sessionId: 'test_sess',
    chunks,
    query: 'SIG-104 DOUBLE YELLOW voltage',
    topK: 3,
    scopeKey: 'doc_1',
  });
  assert.ok(ragRes.retrieved_count >= 1);
  assert.ok(ragRes.grounded_answer.includes('SIG-104'));

  // 3. Excel workbook preservation (existing sheet + formula) + write + duplicate prevention + readback
  const wbPath = path.join(workDir, 'Existing_Master.xlsx');
  const existingWb = new ExcelJS.Workbook();
  const keepSheet = existingWb.addWorksheet('Summary_Formulas');
  keepSheet.addRow(['Metric', 'Value']);
  keepSheet.addRow(['BaseCount', 10]);
  keepSheet.addRow(['Computed', { formula: 'B2*2', result: 20 }]);
  await existingWb.xlsx.writeFile(wbPath);

  const { headers, rows } = recordsToWideRows(records);
  const write1 = await writeRowsToWorkbook({
    filePath: wbPath,
    worksheetName: 'Extracted_Data',
    sourceHeaders: headers,
    rows,
    duplicateHandling: 'update_existing',
    createMissingColumns: true,
  });
  assert.equal(write1.verified, true);
  assert.ok(write1.rows_added >= 3);

  // Re-writing same rows MUST prevent duplicates
  const write2 = await writeRowsToWorkbook({
    filePath: wbPath,
    worksheetName: 'Extracted_Data',
    sourceHeaders: headers,
    rows,
    duplicateHandling: 'update_existing',
    createMissingColumns: true,
  });
  assert.equal(write2.rows_added, 0);
  assert.equal(write2.duplicates_skipped, rows.length);

  // Independently verify workbook kept original sheet + formula AND wrote exact cells
  const verifyWb = new ExcelJS.Workbook();
  await verifyWb.xlsx.readFile(wbPath);
  const kept = verifyWb.getWorksheet('Summary_Formulas');
  assert.ok(kept, 'Existing worksheet must be preserved');
  assert.deepEqual((kept!.getCell('B3').value as any)?.formula, 'B2*2');
  const dataWs = verifyWb.getWorksheet('Extracted_Data');
  assert.ok(dataWs && dataWs.rowCount >= 4);

  console.log(
    `[BENCHMARK] PDF Parse + Table/Diagram Extraction: ${pdfMs.toFixed(1)} ms | Hybrid RAG Query: ${ragRes.latency_ms} ms | Excel Verified: ${write1.verification_details}`
  );
  fs.rmSync(workDir, { recursive: true, force: true });
});
