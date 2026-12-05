import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { PersistentStore, type DocumentRecord } from './store.ts';
import { MicrosoftGraphExcelClient } from './excelEngine.ts';
import { BackgroundJobWorker } from './jobQueue.ts';

test('Background queue handles concurrent uploads, transient retries, and server restart recovery', async () => {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-queue-'));
  const store1 = new PersistentStore(dataDir);
  const graph1 = new MicrosoftGraphExcelClient(store1);

  const csvA = path.join(store1.uploadsDir, 'batch_a.csv');
  const csvB = path.join(store1.uploadsDir, 'batch_b.csv');
  const csvC = path.join(store1.uploadsDir, 'crash_recovery.csv');
  fs.writeFileSync(csvA, 'Signal ID,Visible Light Color,Station\nSIG-1,RED,North\nSIG-2,GREEN,South\n');
  fs.writeFileSync(csvB, 'Signal ID,Visible Light Color,Station\nSIG-3,YELLOW,East\nSIG-4,DOUBLE YELLOW,West\n');
  fs.writeFileSync(csvC, 'Signal ID,Visible Light Color,Station\nSIG-9,GREEN,Depot\n');

  const mkDoc = (filename: string, storedPath: string): DocumentRecord => {
    const doc = {
      id: store1.nextId('document'),
      session_id: 'sess_queue',
      filename,
      stored_path: storedPath,
      file_type: 'csv',
      file_size: fs.statSync(storedPath).size,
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
    store1.state.documents.unshift(doc);
    return doc;
  };

  const docA = mkDoc('batch_a.csv', csvA);
  const docB = mkDoc('batch_b.csv', csvB);
  const docC = mkDoc('crash_recovery.csv', csvC);
  store1.saveNow();

  // Simulate transient error on docA attempt 1 -> should retry & succeed on attempt 2
  let failedOnce = false;
  const worker1 = new BackgroundJobWorker({
    store: store1,
    graphClient: graph1,
    maxConcurrency: 2,
    customStepHook: async (job) => {
      if (job.document_id === docA.id && !failedOnce) {
        failedOnce = true;
        throw new Error('Simulated transient DB connection hiccup');
      }
    },
  });
  worker1.start();

  const jobA = worker1.enqueueDocumentJob({ documentId: docA.id, sessionId: 'sess_queue' });
  const jobB = worker1.enqueueDocumentJob({ documentId: docB.id, sessionId: 'sess_queue' });

  const [doneA, doneB] = await Promise.all([worker1.waitForJob(jobA.id), worker1.waitForJob(jobB.id)]);
  assert.equal(doneA?.status, 'completed');
  assert.equal(doneA?.attempts, 2, 'Expected transient retry to succeed on attempt 2');
  assert.equal(doneB?.status, 'completed');
  await worker1.stop();

  // Simulate sudden process crash while docC job was mid-processing
  store1.state.jobs.unshift({
    id: 'job_interrupted_sim',
    document_id: docC.id,
    session_id: 'sess_queue',
    status: 'processing',
    current_stage: 'ocr',
    sync_status: 'processing',
    progress_percent: 35,
    attempts: 1,
    max_attempts: 3,
    idempotency_key: 'sim_crash_key',
    options: {},
    stages: [],
    error_message: '',
    created_at: new Date().toISOString(),
    started_at: new Date().toISOString(),
    heartbeat_at: new Date().toISOString(),
    completed_at: null,
  });
  docC.status = 'processing';
  store1.saveNow();

  // Boot fresh store + worker instance (simulating Render restart)
  const store2 = new PersistentStore(dataDir);
  const graph2 = new MicrosoftGraphExcelClient(store2);
  const worker2 = new BackgroundJobWorker({ store: store2, graphClient: graph2, maxConcurrency: 2 });
  worker2.start();
  assert.equal(worker2.getTelemetry().recovered_jobs, 1, 'Expected 1 interrupted job recovered after restart');
  const doneC = await worker2.waitForJob('job_interrupted_sim');
  assert.equal(doneC?.status, 'completed');
  await worker2.stop();

  fs.rmSync(dataDir, { recursive: true, force: true });
});

test('Microsoft Graph API client refreshes expired tokens, retries 429, maps columns dynamically, updates PK rows, and verifies readback', async () => {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-graph-'));
  const store = new PersistentStore(dataDir);

  process.env.MICROSOFT_CLIENT_ID = 'test-client-id';
  process.env.MICROSOFT_CLIENT_SECRET = 'test-client-secret';

  // Store an EXPIRED encrypted access token to verify automatic refresh
  store.state.onlineConnections['sess_graph'] = {
    session_id: 'sess_graph',
    microsoft_user_name: 'Signalling Engineer',
    microsoft_user_email: 'engineer@rail.example',
    drive_type: 'sharepoint',
    access_token_enc: store.encryptSecret('expired-access-token'),
    refresh_token_enc: store.encryptSecret('valid-refresh-token'),
    expires_at: new Date(Date.now() - 60_000).toISOString(),
    selected_item_id: 'ITEM_42',
    selected_drive_id: 'DRIVE_SP_9',
    selected_workbook_name: 'Railway_Master.xlsx',
    selected_worksheet_name: 'Signals',
    last_synced_at: null,
    last_error: '',
    updated_at: new Date().toISOString(),
  };
  store.saveNow();

  // In-memory simulated Microsoft Graph workbook grid
  const sheetGrid: string[][] = [
    ['Signal ID', 'Signal Color', 'Status'],
    ['SIG-101', 'YELLOW', 'REVIEW_REQUIRED'],
  ];
  let refreshedCount = 0;
  let rateLimitedOnce = false;
  let patchCalls = 0;
  let readbackCalls = 0;

  const mockFetch: typeof fetch = (async (input: RequestInfo | URL, init?: RequestInit) => {
    const url = String(input);
    const method = (init?.method || 'GET').toUpperCase();

    if (url.includes('/oauth2/v2.0/token')) {
      refreshedCount += 1;
      return new Response(
        JSON.stringify({ access_token: 'fresh-access-token', refresh_token: 'rotated-refresh', expires_in: 3600 }),
        { status: 200, headers: { 'Content-Type': 'application/json' } }
      );
    }

    const auth = (init?.headers as Record<string, string>)?.Authorization || '';
    assert.equal(auth, 'Bearer fresh-access-token', 'Graph request must use refreshed token');

    if (url.endsWith('/createSession')) {
      return new Response(JSON.stringify({ id: 'wb-sess-1' }), { status: 201 });
    }
    if (url.endsWith('/closeSession')) {
      return new Response('', { status: 204 });
    }
    if (url.endsWith('/workbook/worksheets') && method === 'GET') {
      return new Response(JSON.stringify({ value: [{ id: 'ws-1', name: 'Signals' }] }), { status: 200 });
    }
    if (url.includes('/usedRange')) {
      if (!rateLimitedOnce) {
        rateLimitedOnce = true;
        return new Response('Rate limited', { status: 429, headers: { 'retry-after': '0' } });
      }
      return new Response(JSON.stringify({ rowIndex: 0, values: sheetGrid, formulas: sheetGrid }), { status: 200 });
    }
    if (url.includes('/range(address=') && method === 'PATCH') {
      patchCalls += 1;
      const body = JSON.parse(String(init?.body || '{}'));
      const m = /address='A(\d+):[A-Z]+(\d+)'/.exec(url);
      if (m) {
        const startR = Number(m[1]) - 1;
        body.values.forEach((row: string[], i: number) => {
          sheetGrid[startR + i] = row;
        });
      }
      return new Response(JSON.stringify({ values: body.values }), { status: 200 });
    }
    if (url.includes('/range(address=') && method === 'GET') {
      readbackCalls += 1;
      const m = /address='A(\d+):[A-Z]+(\d+)'/.exec(url);
      const startR = m ? Number(m[1]) - 1 : 0;
      const endR = m ? Number(m[2]) - 1 : sheetGrid.length - 1;
      return new Response(JSON.stringify({ values: sheetGrid.slice(startR, endR + 1) }), { status: 200 });
    }
    return new Response(JSON.stringify({ value: [] }), { status: 200 });
  }) as typeof fetch;

  const client = new MicrosoftGraphExcelClient(store, mockFetch);
  const res = await client.syncRowsToOnlineWorkbook({
    sessionId: 'sess_graph',
    sourceHeaders: ['Signal ID', 'Visible Light Color', 'Verification Status'],
    rows: [
      // Same PK SIG-101 with updated color -> should update row 2 in-place!
      { 'Signal ID': 'SIG-101', 'Visible Light Color': 'RED', 'Verification Status': 'VERIFIED' },
      // Brand new PK SIG-102 -> should append row 3!
      { 'Signal ID': 'SIG-102', 'Visible Light Color': 'GREEN', 'Verification Status': 'REVIEW_REQUIRED' },
    ],
    duplicateHandling: 'update_existing',
  });

  assert.equal(refreshedCount, 1, 'Expired OAuth token must auto-refresh');
  assert.equal(rateLimitedOnce, true, '429 rate limit must retry transparently');
  assert.equal(res.status, 'SYNCED');
  assert.equal(res.verified, true);
  assert.equal(res.rows_updated, 1, 'Existing SIG-101 row must be updated in place');
  assert.equal(res.rows_synced, 1, 'New SIG-102 row must be appended');
  assert.ok(patchCalls >= 2);
  assert.equal(readbackCalls, 2, 'Must verify BOTH the updated row and the appended row via Graph read-back');
  assert.deepEqual(sheetGrid[1], ['SIG-101', 'RED', 'VERIFIED']);
  assert.deepEqual(sheetGrid[2], ['SIG-102', 'GREEN', 'REVIEW_REQUIRED']);

  delete process.env.MICROSOFT_CLIENT_ID;
  delete process.env.MICROSOFT_CLIENT_SECRET;
  fs.rmSync(dataDir, { recursive: true, force: true });
});

test('Excel Engineer audits Qty*Rate mismatches, builds Executive_KPI_Summary & Formula_Audit_Blueprint tabs, and exports Complex Signal Master workbook', async () => {
  const {
    applyExcelEngineeringPack,
    auditWorkbookEngineering,
    buildSignalMasterWorkbookBuffer,
    writeRowsToWorkbook,
  } = await import('./excelEngine.ts');
  const { createAppServer } = await import('../server.ts');
  const ExcelJS = (await import('exceljs')).default;

  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-excel-eng-'));
  const wbPath = path.join(dataDir, 'BOQ_Audit.xlsx');

  await writeRowsToWorkbook({
    filePath: wbPath,
    worksheetName: 'BOQ_Items',
    sourceHeaders: ['Item Code', 'Description', 'Qty', 'Rate', 'Amount', 'Status'],
    rows: [
      { 'Item Code': '0011', Description: 'Point Machine', Qty: '2', Rate: '1500', Amount: '3000', Status: 'Approved' },
      { 'Item Code': '0012', Description: 'Track Circuit Relay', Qty: '4', Rate: '250', Amount: '1200', Status: 'Needs Review' }, // mismatch: 4*250=1000 != 1200
    ],
    createMissingColumns: true,
  });

  const auditBefore = await auditWorkbookEngineering(wbPath, 'BOQ_Items');
  assert.ok(auditBefore.findings.some((f) => f.id === 'qty_rate_mismatch'), 'Must flag Qty * Rate discrepancy');
  assert.ok(
    auditBefore.recommendations.some((r) => r.valid && r.formula.includes('SUBTOTAL(109')),
    'Must generate valid SUBTOTAL(109) recommendation'
  );
  assert.ok(
    auditBefore.recommendations.some((r) => r.valid && r.formula.includes('ABS(ROUND(')),
    'Must generate valid Qty*Rate reconciliation formula'
  );

  const packRes = await applyExcelEngineeringPack(wbPath, 'BOQ_Items');
  assert.deepEqual(packRes.sheets_generated, ['Executive_KPI_Summary', 'Formula_Audit_Blueprint']);
  assert.ok(packRes.inspection.sheets.some((s) => s.sheet_name === 'Executive_KPI_Summary'));
  assert.ok(packRes.inspection.sheets.some((s) => s.sheet_name === 'Formula_Audit_Blueprint'));

  const masterBuf = await buildSignalMasterWorkbookBuffer(
    [
      {
        id: 1,
        session_id: 's1',
        station_code: 'BPL_JN',
        signal_id: 'JN-401',
        track_circuit: 'TC-12',
        signal_type: 'FOUR_ASPECT_COLOUR_LIGHT',
        visible_light_color: 'DOUBLE YELLOW',
        illumination_status: 'ILLUMINATED',
        signal_aspect: 'Double Yellow',
        signal_status: 'Preliminary Caution',
        speed_limit_kmh: 45,
        route_indication: 'FEATHER_LEFT_45',
        confidence_score: 0.91,
        source_mode: 'camera_frame',
        alert_level: 'CAUTION',
        previous_aspect: 'Red',
        aspect_changed: true,
        verification_status: 'REVIEW_REQUIRED',
        safety_notice: 'Human verification mandatory',
        excel_synced: false,
        excel_worksheet: 'Signal_Telemetry_Log',
        captured_at: new Date().toISOString(),
      },
    ],
    {
      documentSignals: [
        {
          id: 99,
          document_id: 5,
          session_id: 's1',
          signal_head_number: 1,
          signal_id: 'JN-401',
          signal_type: 'FOUR_ASPECT_COLOUR_LIGHT',
          signal_aspect: 'Double Yellow',
          signal_status: 'Preliminary Caution',
          route_indication: 'FEATHER_LEFT_45 (4 white lamps)',
          subsidiary_signal: 'NONE',
          recommended_speed_kmh: 45,
          alert_level: 'CAUTION',
          marker_plates: ['G'],
          visible_light_color: 'DOUBLE YELLOW',
          illumination_status: 'ILLUMINATED',
          light_position: 'TOP + MIDDLE-BOTTOM',
          number_of_visible_aspects: 2,
          confidence_score: 0.91,
          verification_status: 'REVIEW_REQUIRED',
          extracted_text: 'JN-401',
          image_url: '/api/documents/5/pages/1/preview',
          image_width: 640,
          image_height: 480,
          bbox: { x: 100, y: 100, w: 80, h: 160 },
          detected_lenses: [],
          detected_boards: [],
          safety_notice: 'Verify required',
          created_at: new Date().toISOString(),
        },
      ],
    }
  );
  const parsedMaster = new ExcelJS.Workbook();
  await parsedMaster.xlsx.load(masterBuf as any);
  assert.ok(parsedMaster.getWorksheet('Executive_KPI_Dashboard'));
  assert.ok(parsedMaster.getWorksheet('Signal_Telemetry_Log'));
  assert.ok(parsedMaster.getWorksheet('Latest_Signal_Matrix'));
  assert.ok(parsedMaster.getWorksheet('Complex_Signal_Heads'));

  // Test HTTP routes cleanly via ephemeral server
  const srvDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-http-eng-'));
  const { server, store, worker } = createAppServer(srvDir);
  await new Promise<void>((resolve) => server.listen(0, resolve));
  const addr: any = server.address();
  const baseUrl = `http://127.0.0.1:${addr.port}`;
  try {
    const targetWb = path.join(store.workbooksDir, 'test_eng.xlsx');
    await writeRowsToWorkbook({
      filePath: targetWb,
      worksheetName: 'Data',
      sourceHeaders: ['Code', 'Qty', 'Rate', 'Amount'],
      rows: [{ Code: '0099', Qty: '3', Rate: '100', Amount: '300' }],
    });
    const rAudit = await fetch(
      `${baseUrl}/api/excel/formula-audit?file_path=${encodeURIComponent(targetWb)}&worksheet_name=Data`
    );
    assert.equal(rAudit.status, 200);
    const jAudit: any = await rAudit.json();
    assert.ok(jAudit.health_score >= 70);

    const rPack = await fetch(`${baseUrl}/api/excel/apply-engineering-pack`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ file_path: targetWb, worksheet_name: 'Data' }),
    });
    assert.equal(rPack.status, 200);

    const rSigXlsx = await fetch(`${baseUrl}/api/signals/export-master-workbook`);
    assert.equal(rSigXlsx.status, 200);
    assert.ok(
      rSigXlsx.headers.get('content-type')?.includes('spreadsheetml.sheet'),
      'Expected .xlsx response header'
    );
  } finally {
    await worker.stop();
    await new Promise<void>((resolve) => server.close(() => resolve()));
    fs.rmSync(srvDir, { recursive: true, force: true });
  }

  fs.rmSync(dataDir, { recursive: true, force: true });
});

test('Backend stability: Cloud Run keep-alive timeouts, no-store health headers, /api 404 JSON, and WS ping/pong resilience', async () => {
  const { createAppServer } = await import('../server.ts');
  const { WebSocket } = await import('ws');

  const srvDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rag-ut-ws-stability-'));
  const { server, worker } = createAppServer(srvDir);
  assert.ok(server.keepAliveTimeout >= 65_000, 'keepAliveTimeout must exceed L7 LB 60s timeout');
  assert.ok(server.headersTimeout > server.keepAliveTimeout, 'headersTimeout must exceed keepAliveTimeout');

  await new Promise<void>((resolve) => server.listen(0, resolve));
  const addr: any = server.address();
  const baseUrl = `http://127.0.0.1:${addr.port}`;
  const wsBase = `ws://127.0.0.1:${addr.port}`;

  try {
    const rHealth = await fetch(`${baseUrl}/health`);
    assert.equal(rHealth.status, 200);
    assert.ok(String(rHealth.headers.get('cache-control') || '').includes('no-store'));

    const r404 = await fetch(`${baseUrl}/api/does-not-exist-check`);
    assert.equal(r404.status, 404);
    const j404: any = await r404.json();
    assert.ok(j404.detail);

    // Check /api/ws/events ping/pong + abrupt terminate resilience
    await new Promise<void>((resolve, reject) => {
      const ws = new WebSocket(`${wsBase}/api/ws/events`);
      const timer = setTimeout(() => reject(new Error('WS events pong timeout')), 3000);
      ws.on('open', () => ws.send('ping'));
      ws.on('message', (data) => {
        if (String(data) === 'pong') {
          clearTimeout(timer);
          ws.terminate();
          resolve();
        }
      });
      ws.on('error', reject);
    });

    // Check /api/ws/processing/:docId ping/pong + abrupt terminate resilience
    await new Promise<void>((resolve, reject) => {
      const ws = new WebSocket(`${wsBase}/api/ws/processing/1`);
      const timer = setTimeout(() => reject(new Error('WS processing pong timeout')), 3000);
      ws.on('open', () => ws.send('ping'));
      ws.on('message', (data) => {
        if (String(data) === 'pong') {
          clearTimeout(timer);
          ws.terminate();
          resolve();
        }
      });
      ws.on('error', reject);
    });

    // Server remains healthy immediately after abrupt WebSocket terminations
    const rAfter = await fetch(`${baseUrl}/health`);
    assert.equal(rAfter.status, 200);
  } finally {
    await worker.stop();
    await new Promise<void>((resolve) => server.close(() => resolve()));
    fs.rmSync(srvDir, { recursive: true, force: true });
  }
});
