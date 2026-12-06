import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import sharp from 'sharp';
import { PersistentStore, type DocumentRecord } from './store.ts';
import {
  generatePkcePair,
  MicrosoftGraphExcelClient,
  classifyMicrosoftOAuthOrGraphError,
  validateWorkbookFormatCompatibility,
  validateMicrosoftIdToken,
} from './excelEngine.ts';
import { BackgroundJobWorker } from './jobQueue.ts';

interface TableState {
  id: string;
  name: string;
  sheetName: string;
  columns: string[];
}

interface SheetState {
  name: string;
  rowOffset: number; // 0-based rowIndex where values start in usedRange
  values: string[][];
  formulas: string[][];
}

interface WorkbookState {
  item_id: string;
  drive_id: string;
  name: string;
  webUrl: string;
  sheets: Map<string, SheetState>;
  tables?: Map<string, TableState>;
}

/**
 * Stateful in-memory Microsoft Graph v1.0 protocol harness for isolated integration tests.
 * Validates OAuth PKCE token exchange, refresh rotation, workbook sessions, worksheet creation,
 * Excel table identification/creation, batched POST .../tables/{table-id}/rows/add,
 * formula preservation, range PATCH/GET readback, and injected transient/auth failures.
 * Never used in production server code.
 */
class GraphProtocolTestServer {
  public workbooks = new Map<string, WorkbookState>();
  public validAccessToken = 'graph-access-v1';
  public validRefreshToken = 'graph-refresh-v1';
  public refreshCount = 0;
  public patchCallCount = 0;
  public tableRowsAddCallCount = 0;
  public readbackCallCount = 0;
  public injectedStatusQueue: Array<{ match: string; status: number; body?: any; headers?: Record<string, string> }> = [];
  public corruptReadbackOnce = false;
  public failRefresh = false;

  public addWorkbook(wb: WorkbookState) {
    if (!wb.tables) wb.tables = new Map();
    this.workbooks.set(wb.item_id, wb);
  }

  private getWorkbookByUrl(url: string): WorkbookState | undefined {
    const m = /\/items\/([^/?]+)/.exec(url);
    if (!m) return undefined;
    return this.workbooks.get(decodeURIComponent(m[1]));
  }

  private getSheetNameFromUrl(url: string): string {
    const m = /worksheets\('([^']+)'\)/.exec(url);
    return m ? decodeURIComponent(m[1]).replace(/''/g, "'") : '';
  }

  private parseRangeRows(url: string): { startRow1: number; endRow1: number } {
    const m = /address='[A-Z]+(\d+):[A-Z]+(\d+)'/.exec(url);
    if (!m) return { startRow1: 1, endRow1: 1 };
    return { startRow1: Number(m[1]), endRow1: Number(m[2]) };
  }

  public createFetch(): typeof fetch {
    return (async (input: RequestInfo | URL, init?: RequestInit) => {
      const url = String(input);
      const method = (init?.method || 'GET').toUpperCase();

      // 1. OAuth 2.0 token endpoint
      if (url.includes('/oauth2/v2.0/token')) {
        const params = new URLSearchParams(String(init?.body || ''));
        const grantType = params.get('grant_type');
        if (grantType === 'authorization_code') {
          assert.ok(params.get('code_verifier'), 'PKCE code_verifier must be sent during code exchange');
          return new Response(
            JSON.stringify({
              access_token: this.validAccessToken,
              refresh_token: this.validRefreshToken,
              expires_in: 3600,
              scope: 'openid profile email offline_access User.Read Files.ReadWrite',
            }),
            { status: 200, headers: { 'Content-Type': 'application/json' } }
          );
        }
        if (grantType === 'refresh_token') {
          if (this.failRefresh) {
            return new Response(
              JSON.stringify({ error: 'invalid_grant', error_description: 'AADSTS70000: Refresh token revoked' }),
              { status: 400, headers: { 'Content-Type': 'application/json' } }
            );
          }
          this.refreshCount += 1;
          this.validAccessToken = `graph-access-refreshed-${this.refreshCount}`;
          this.validRefreshToken = `graph-refresh-rotated-${this.refreshCount}`;
          return new Response(
            JSON.stringify({
              access_token: this.validAccessToken,
              refresh_token: this.validRefreshToken,
              expires_in: 3600,
            }),
            { status: 200, headers: { 'Content-Type': 'application/json' } }
          );
        }
        if (grantType === 'urn:ietf:params:oauth:grant-type:device_code') {
          const dc = params.get('device_code') || '';
          if (dc === 'DEV-ALREADY-USED') {
            return new Response(
              JSON.stringify({
                error: 'invalid_grant',
                error_description:
                  "AADSTS70000: The provided value for the input parameter 'device_code' has already been used.",
              }),
              { status: 400, headers: { 'Content-Type': 'application/json' } }
            );
          }
          (this as any).redeemedCodes = (this as any).redeemedCodes || new Set<string>();
          if ((this as any).redeemedCodes.has(dc)) {
            return new Response(
              JSON.stringify({
                error: 'invalid_grant',
                error_description:
                  "AADSTS70000: The provided value for the input parameter 'device_code' has already been used.",
              }),
              { status: 400, headers: { 'Content-Type': 'application/json' } }
            );
          }
          (this as any).redeemedCodes.add(dc);
          const realWorldIat = 1712000000;
          const idPayload = Buffer.from(
            JSON.stringify({
              aud: params.get('client_id'),
              iat: realWorldIat,
              exp: realWorldIat + 3600,
              preferred_username: 'sharanpachai23@gmail.com',
              name: 'Sharan',
            })
          ).toString('base64url');
          return new Response(
            JSON.stringify({
              access_token: this.validAccessToken,
              refresh_token: this.validRefreshToken,
              expires_in: 3600,
              scope: 'openid profile email offline_access User.Read Files.ReadWrite',
              id_token: `eyJhbGciOiJSUzI1NiJ9.${idPayload}.sig`,
            }),
            { status: 200, headers: { 'Content-Type': 'application/json' } }
          );
        }
      }

      // 2. Injected transient/auth error queue
      const injIdx = this.injectedStatusQueue.findIndex((item) => url.includes(item.match));
      if (injIdx !== -1) {
        const inj = this.injectedStatusQueue.splice(injIdx, 1)[0];
        return new Response(
          JSON.stringify(inj.body || { error: { code: `HTTP_${inj.status}`, message: `Injected HTTP ${inj.status}` } }),
          { status: inj.status, headers: { 'Content-Type': 'application/json', ...(inj.headers || {}) } }
        );
      }

      // 3. Enforce Bearer access token on every Graph API call
      const headers = (init?.headers || {}) as Record<string, string>;
      const auth = headers.Authorization || headers.authorization || '';
      if (auth !== `Bearer ${this.validAccessToken}`) {
        return new Response(
          JSON.stringify({ error: { code: 'InvalidAuthenticationToken', message: 'Access token is expired or invalid.' } }),
          { status: 401, headers: { 'Content-Type': 'application/json' } }
        );
      }

      // 4. Profile & Drive endpoints
      if (url.endsWith('/v1.0/me')) {
        return new Response(
          JSON.stringify({ displayName: 'Rail Automation User', mail: 'operator@rail.example' }),
          { status: 200 }
        );
      }
      if (url.endsWith('/v1.0/me/drive')) {
        return new Response(JSON.stringify({ id: 'DRIVE_001', driveType: 'business' }), { status: 200 });
      }

      // 5. Workbook creation PUT /me/drive/root:/{name}:/content
      if (url.includes('/me/drive/root:/') && method === 'PUT') {
        const m = /root:\/([^:]+):\/content/.exec(url);
        const name = m ? decodeURIComponent(m[1]) : 'NewBook.xlsx';
        const itemId = `ITEM_CREATED_${this.workbooks.size + 1}`;
        const wb: WorkbookState = {
          item_id: itemId,
          drive_id: 'DRIVE_001',
          name,
          webUrl: `https://onedrive.live.com/edit.aspx?resid=${itemId}`,
          sheets: new Map([
            ['Extracted_Data', { name: 'Extracted_Data', rowOffset: 0, values: [], formulas: [] }],
          ]),
        };
        this.workbooks.set(itemId, wb);
        return new Response(
          JSON.stringify({
            id: wb.item_id,
            name: wb.name,
            webUrl: wb.webUrl,
            parentReference: { driveId: wb.drive_id },
          }),
          { status: 201 }
        );
      }

      // 6. List workbooks
      if (url.includes("/search(q='.xlsx')")) {
        const value = Array.from(this.workbooks.values()).map((wb) => ({
          id: wb.item_id,
          name: wb.name,
          webUrl: wb.webUrl,
          parentReference: { driveId: wb.drive_id },
        }));
        return new Response(JSON.stringify({ value }), { status: 200 });
      }
      if (url.includes('/sharedWithMe')) {
        return new Response(JSON.stringify({ value: [] }), { status: 200 });
      }

      const wb = this.getWorkbookByUrl(url);
      if (!wb) {
        return new Response(JSON.stringify({ error: { code: 'itemNotFound', message: 'Workbook not found' } }), { status: 404 });
      }

      // 7. Workbook session lifecycle
      if (url.endsWith('/workbook/createSession')) {
        return new Response(JSON.stringify({ id: 'persist-sess-123' }), { status: 201 });
      }
      if (url.endsWith('/workbook/closeSession')) {
        return new Response('', { status: 204 });
      }

      // 8. List / Add worksheets
      if (url.endsWith('/workbook/worksheets') && method === 'GET') {
        const value = Array.from(wb.sheets.values()).map((s, idx) => ({ id: `ws_${idx}`, name: s.name, position: idx }));
        return new Response(JSON.stringify({ value }), { status: 200 });
      }
      if (url.endsWith('/workbook/worksheets/add') && method === 'POST') {
        const body = JSON.parse(String(init?.body || '{}'));
        const name = String(body.name || 'Sheet1');
        wb.sheets.set(name, { name, rowOffset: 0, values: [], formulas: [] });
        return new Response(JSON.stringify({ id: `ws_${wb.sheets.size}`, name }), { status: 201 });
      }

      // 9. Worksheet usedRange
      if (url.includes('/usedRange')) {
        const sName = this.getSheetNameFromUrl(url);
        const sheet = wb.sheets.get(sName);
        if (!sheet) {
          return new Response(JSON.stringify({ error: { code: 'ItemNotFound', message: `Worksheet ${sName} missing` } }), { status: 404 });
        }
        return new Response(
          JSON.stringify({
            rowIndex: sheet.rowOffset,
            rowCount: sheet.values.length,
            values: sheet.values,
            formulas: sheet.formulas,
          }),
          { status: 200 }
        );
      }

      // 9b. Worksheet Tables: GET .../worksheets('{sheet}')/tables & POST .../worksheets('{sheet}')/tables/add
      if (!wb.tables) wb.tables = new Map();
      if (url.includes('/workbook/worksheets(') && url.endsWith('/tables') && method === 'GET') {
        const sName = this.getSheetNameFromUrl(url);
        const list = Array.from(wb.tables.values()).filter((t) => t.sheetName === sName);
        return new Response(JSON.stringify({ value: list }), { status: 200 });
      }
      if (url.includes('/workbook/worksheets(') && url.endsWith('/tables/add') && method === 'POST') {
        const sName = this.getSheetNameFromUrl(url);
        const sheet = wb.sheets.get(sName);
        const tblId = `Table_${wb.tables.size + 1}`;
        const tbl: TableState = {
          id: tblId,
          name: `ExcelFlow_${tblId}`,
          sheetName: sName,
          columns: [...(sheet?.values[0] || [])],
        };
        wb.tables.set(tblId, tbl);
        return new Response(JSON.stringify(tbl), { status: 201 });
      }
      if (url.includes('/workbook/tables/') && url.endsWith('/columns/add') && method === 'POST') {
        const m = /\/workbook\/tables\/([^/]+)\/columns\/add/.exec(url);
        const tblId = m ? decodeURIComponent(m[1]) : '';
        const body = JSON.parse(String(init?.body || '{}'));
        const tbl = wb.tables.get(tblId);
        if (tbl && body.name) {
          tbl.columns.push(String(body.name));
        }
        return new Response(JSON.stringify({ name: body.name }), { status: 201 });
      }
      if (url.includes('/workbook/tables/') && url.endsWith('/rows/add') && method === 'POST') {
        const m = /\/workbook\/tables\/([^/]+)\/rows\/add/.exec(url);
        const tblId = m ? decodeURIComponent(m[1]) : '';
        const tbl = wb.tables.get(tblId);
        const sheet = (tbl ? wb.sheets.get(tbl.sheetName) : undefined) || Array.from(wb.sheets.values())[0];
        if (!sheet) {
          return new Response(JSON.stringify({ error: { code: 'ItemNotFound', message: 'Target table worksheet missing' } }), { status: 404 });
        }
        this.tableRowsAddCallCount += 1;
        this.patchCallCount += 1;
        const body = JSON.parse(String(init?.body || '{}'));
        const incoming: any[][] = body.values || [];
        incoming.forEach((row) => {
          sheet.formulas.push(row.map((c) => String(c ?? '')));
          sheet.values.push(
            row.map((c) => {
              const s = String(c ?? '');
              if (s.startsWith('=')) return 'COMPUTED_FORMULA_RESULT';
              return s;
            })
          );
        });
        return new Response(JSON.stringify({ index: sheet.values.length - incoming.length, values: incoming }), { status: 201 });
      }

      // 10. Worksheet range PATCH & GET read-back
      if (url.includes('/range(address=')) {
        const sName = this.getSheetNameFromUrl(url);
        const sheet = wb.sheets.get(sName);
        if (!sheet) {
          return new Response(JSON.stringify({ error: { code: 'ItemNotFound', message: `Worksheet ${sName} missing` } }), { status: 404 });
        }
        const { startRow1, endRow1 } = this.parseRangeRows(url);

        if (method === 'PATCH') {
          this.patchCallCount += 1;
          const body = JSON.parse(String(init?.body || '{}'));
          const incoming: any[][] = body.values || [];
          incoming.forEach((row, idx) => {
            const targetExcelRow1 = startRow1 + idx;
            const localIdx = targetExcelRow1 - 1 - sheet.rowOffset;
            while (sheet.values.length <= localIdx) {
              sheet.values.push([]);
              sheet.formulas.push([]);
            }
            // Simulate Excel evaluating formulas while preserving raw formula string
            sheet.formulas[localIdx] = row.map((c) => String(c ?? ''));
            sheet.values[localIdx] = row.map((c) => {
              const s = String(c ?? '');
              if (s.startsWith('=')) return 'COMPUTED_FORMULA_RESULT';
              return s;
            });
          });
          return new Response(JSON.stringify({ values: incoming }), { status: 200 });
        }

        if (method === 'GET') {
          this.readbackCallCount += 1;
          const out: string[][] = [];
          for (let r1 = startRow1; r1 <= endRow1; r1++) {
            const localIdx = r1 - 1 - sheet.rowOffset;
            const row = [...(sheet.values[localIdx] || [])];
            out.push(row);
          }
          if (this.corruptReadbackOnce && out.length > 0 && out[0].length > 0) {
            this.corruptReadbackOnce = false;
            out[0][0] = 'CORRUPTED_VALUE';
          }
          return new Response(JSON.stringify({ values: out }), { status: 200 });
        }
      }

      return new Response(JSON.stringify({ error: { code: 'NotFound', message: `Unhandled URL ${url}` } }), { status: 404 });
    }) as typeof fetch;
  }
}

function buildMinimalPdf(lines: string[]): Buffer {
  const esc = (s: string) => s.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
  const textOps = lines.map((line, i) => `1 0 0 1 48 ${740 - i * 18} Tm (${esc(line)}) Tj`).join('\n');
  const stream = `BT\n/F1 11 Tf\n${textOps}\nET\n`;
  const objs = [
    '1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n',
    '2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n',
    '3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj\n',
    `4 0 obj << /Length ${Buffer.byteLength(stream)} >> stream\n${stream}endstream endobj\n`,
    '5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n',
  ];
  let pdf = '%PDF-1.4\n';
  const offsets: number[] = [0];
  for (const obj of objs) {
    offsets.push(Buffer.byteLength(pdf));
    pdf += obj;
  }
  const xrefPos = Buffer.byteLength(pdf);
  pdf += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objs.length; i++) {
    pdf += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  pdf += `trailer << /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return Buffer.from(pdf, 'utf-8');
}

async function generateSyntheticRailwaySignalPng(outPath: string, color: 'RED' | 'GREEN'): Promise<void> {
  const lampColor = color === 'RED' ? '#ff2020' : '#18e048';
  const lampCy = color === 'RED' ? 72 : 178;
  const svg = `<svg width="220" height="260" xmlns="http://www.w3.org/2000/svg">
    <rect width="220" height="260" fill="#d8e0ea"/>
    <rect x="65" y="25" width="90" height="205" rx="18" fill="#181b20"/>
    <circle cx="110" cy="72" r="24" fill="${color === 'RED' ? lampColor : '#252930'}"/>
    <circle cx="110" cy="125" r="24" fill="#252930"/>
    <circle cx="110" cy="178" r="24" fill="${color === 'GREEN' ? lampColor : '#252930'}"/>
    <circle cx="110" cy="${lampCy}" r="14" fill="${lampColor}"/>
  </svg>`;
  await sharp(Buffer.from(svg)).png().toFile(outPath);
}

function createDocRecord(store: PersistentStore, sessionId: string, filename: string, storedPath: string, fileType: string): DocumentRecord {
  const doc: DocumentRecord = {
    id: store.nextId('document'),
    session_id: sessionId,
    filename,
    stored_path: storedPath,
    file_type: fileType,
    file_size: fs.statSync(storedPath).size,
    page_count: 1,
    content_hash: '',
    duplicate_of_document_id: null,
    domain: 'general_technical',
    status: 'uploaded',
    sync_status: 'pending',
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
  return doc;
}

test('Microsoft Excel Online: OAuth PKCE, encrypted tokens, new/existing workbooks, formula preservation, and missing sheet auto-creation', async () => {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ms-excel-pkce-'));
  const store = new PersistentStore(dataDir);
  const graphServer = new GraphProtocolTestServer();
  const client = new MicrosoftGraphExcelClient(store, graphServer.createFetch());

  process.env.MICROSOFT_CLIENT_ID = 'entra-app-id';
  process.env.MICROSOFT_CLIENT_SECRET = 'entra-app-secret';

  // 1. OAuth PKCE S256 authorize URL + token exchange
  const { codeVerifier, codeChallenge } = generatePkcePair();
  const authUrl = client.buildAuthorizeUrl('state_123', 'https://app.example/api/excel/online/callback', codeChallenge);
  assert.ok(authUrl.includes('code_challenge_method=S256'));
  assert.ok(authUrl.includes(`code_challenge=${encodeURIComponent(codeChallenge)}`));
  assert.ok(authUrl.includes('Files.ReadWrite'));

  const tokens = await client.exchangeCodeForTokens('auth_code_xyz', 'https://app.example/api/excel/online/callback', codeVerifier);
  const profile = await client.getUserProfileAndDrive(tokens.access_token);
  assert.equal(profile.email, 'operator@rail.example');

  store.state.onlineConnections['user_a'] = {
    session_id: 'user_a',
    microsoft_user_name: profile.displayName,
    microsoft_user_email: profile.email,
    drive_type: profile.driveType,
    scopes: tokens.scope,
    access_token_enc: store.encryptSecret(tokens.access_token),
    refresh_token_enc: store.encryptSecret(tokens.refresh_token),
    expires_at: new Date(Date.now() + 3600_000).toISOString(),
    selected_item_id: '',
    selected_drive_id: profile.driveId,
    selected_workbook_name: '',
    selected_worksheet_name: 'Extracted_Data',
    last_synced_at: null,
    last_error: '',
    updated_at: new Date().toISOString(),
  };
  store.saveNow();

  // Verify tokens are encrypted at rest (no plaintext in app_state.json)
  const rawDiskState = fs.readFileSync(path.join(dataDir, 'app_state.json'), 'utf-8');
  assert.equal(rawDiskState.includes(tokens.access_token), false, 'Plaintext access token must NEVER appear on disk');
  assert.equal(rawDiskState.includes(tokens.refresh_token), false, 'Plaintext refresh token must NEVER appear on disk');

  // 2. New workbook creation & sync
  const createdWb = await client.createOnlineWorkbook('user_a', 'Created_Live_Test.xlsx', 'Extracted_Data');
  assert.equal(createdWb.name, 'Created_Live_Test.xlsx');
  assert.equal(store.getOrCreateSettings('user_a').auto_sync_online, true);

  const newWbSync = await client.syncRowsToOnlineWorkbook({
    sessionId: 'user_a',
    sourceHeaders: ['Invoice No', 'Vendor', 'Total'],
    rows: [{ 'Invoice No': 'INV-9001', Vendor: 'RailCorp', Total: '1250.00' }],
  });
  assert.equal(newWbSync.status, 'SYNCED');
  assert.equal(newWbSync.verified, true);
  assert.equal(newWbSync.rows_synced, 1);
  assert.ok(newWbSync.table_id, 'Excel Table must be identified or created automatically');
  assert.ok(graphServer.tableRowsAddCallCount >= 1, 'Batched rows must be inserted via POST /workbook/tables/{table-id}/rows/add');

  // 3. Existing workbook with leading blank rows (rowOffset=2 -> Excel row 3 header), formula cell, and missing worksheet auto-creation
  graphServer.addWorkbook({
    item_id: 'ITEM_EXISTING',
    drive_id: 'DRIVE_001',
    name: 'Existing_Finance.xlsx',
    webUrl: 'https://onedrive.live.com/edit.aspx?resid=ITEM_EXISTING',
    sheets: new Map([
      [
        'Ledger',
        {
          name: 'Ledger',
          rowOffset: 2, // Header starts on Excel row 3!
          values: [
            ['Reference', 'Amount', 'Tax_Computed'],
            ['INV-100', '500', '50'],
          ],
          formulas: [
            ['Reference', 'Amount', 'Tax_Computed'],
            ['INV-100', '500', '=B4*0.1'],
          ],
        },
      ],
    ]),
  });

  const conn = store.state.onlineConnections['user_a'];
  conn.selected_item_id = 'ITEM_EXISTING';
  conn.selected_workbook_name = 'Existing_Finance.xlsx';
  conn.selected_worksheet_name = 'Ledger';

  // Update existing INV-100 (preserving formula =B4*0.1!) AND append INV-101 at Excel row 5
  const existingSync = await client.syncRowsToOnlineWorkbook({
    sessionId: 'user_a',
    sourceHeaders: ['Reference', 'Amount', 'Tax_Computed'],
    rows: [
      { Reference: 'INV-100', Amount: '600', Tax_Computed: '60' },
      { Reference: 'INV-101', Amount: '900', Tax_Computed: '90' },
    ],
    duplicateHandling: 'update_existing',
  });

  assert.equal(existingSync.status, 'SYNCED');
  assert.equal(existingSync.verified, true);
  assert.equal(existingSync.rows_updated, 1);
  assert.equal(existingSync.rows_synced, 1);

  const ledgerSheet = graphServer.workbooks.get('ITEM_EXISTING')!.sheets.get('Ledger')!;
  assert.equal(ledgerSheet.formulas[1][2], '=B4*0.1', 'Existing Excel formula must be preserved on in-place PK update');
  assert.equal(ledgerSheet.values[1][1], '600', 'Updated amount must be written to row 4');
  assert.equal(ledgerSheet.values[2][0], 'INV-101', 'New row must be appended cleanly after row 4 (at row 5)');

  // Sync to a brand-new worksheet name that does NOT exist yet -> auto-created without 404!
  const missingSheetSync = await client.syncRowsToOnlineWorkbook({
    sessionId: 'user_a',
    sourceHeaders: ['Code', 'Status'],
    rows: [{ Code: 'CHK-1', Status: 'OK' }],
    worksheetNameOverride: 'AutoCreated_Sheet',
  });
  assert.equal(missingSheetSync.status, 'SYNCED');
  assert.equal(missingSheetSync.verified, true);
  assert.ok(graphServer.workbooks.get('ITEM_EXISTING')!.sheets.has('AutoCreated_Sheet'));

  delete process.env.MICROSOFT_CLIENT_ID;
  delete process.env.MICROSOFT_CLIENT_SECRET;
  fs.rmSync(dataDir, { recursive: true, force: true });
});

test('Real-time pipeline: Multiple PDFs + Railway Signal Image -> Automatic Microsoft Excel Online sync, duplicate prevention & restart persistence', async () => {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ms-excel-e2e-'));
  const store = new PersistentStore(dataDir);
  const graphServer = new GraphProtocolTestServer();
  const client = new MicrosoftGraphExcelClient(store, graphServer.createFetch());

  process.env.MICROSOFT_CLIENT_ID = 'entra-app-id';
  process.env.MICROSOFT_CLIENT_SECRET = 'entra-app-secret';

  graphServer.addWorkbook({
    item_id: 'ITEM_PIPELINE',
    drive_id: 'DRIVE_001',
    name: 'Live_Operations.xlsx',
    webUrl: 'https://onedrive.live.com/edit.aspx?resid=ITEM_PIPELINE',
    sheets: new Map([
      ['Extracted_Data', { name: 'Extracted_Data', rowOffset: 0, values: [], formulas: [] }],
    ]),
  });

  store.state.onlineConnections['sess_live'] = {
    session_id: 'sess_live',
    microsoft_user_name: 'Live Tester',
    microsoft_user_email: 'live@rail.example',
    drive_type: 'business',
    access_token_enc: store.encryptSecret(graphServer.validAccessToken),
    refresh_token_enc: store.encryptSecret(graphServer.validRefreshToken),
    expires_at: new Date(Date.now() + 3600_000).toISOString(),
    selected_item_id: 'ITEM_PIPELINE',
    selected_drive_id: 'DRIVE_001',
    selected_workbook_name: 'Live_Operations.xlsx',
    selected_worksheet_name: 'Extracted_Data',
    last_synced_at: null,
    last_error: '',
    updated_at: new Date().toISOString(),
  };
  const cfg = store.getOrCreateSettings('sess_live');
  cfg.auto_sync_online = true;
  cfg.auto_sync_desktop = false; // Prove sync works purely through Microsoft Graph API (no local .xlsx substitute!)
  cfg.separate_worksheet_per_doc = false; // Explicit Mode 1 same-sheet append & duplicate prevention test
  store.saveNow();

  const worker = new BackgroundJobWorker({ store, graphClient: client, maxConcurrency: 1 });
  worker.start();

  try {
    // 1. Upload real PDF #1
    const pdf1Path = path.join(store.uploadsDir, 'inspection_report_1.pdf');
    fs.writeFileSync(
      pdf1Path,
      buildMinimalPdf([
        'Invoice Number: INV-2026-001',
        'Vendor Name: Apex Rail Systems',
        'Total Amount: 4850.00',
        'Inspection Status: APPROVED',
      ])
    );
    const doc1 = createDocRecord(store, 'sess_live', 'inspection_report_1.pdf', pdf1Path, 'pdf');
    const job1 = worker.enqueueDocumentJob({ documentId: doc1.id, sessionId: 'sess_live' });
    const done1 = await worker.waitForJob(job1.id);
    assert.equal(done1?.status, 'completed');
    assert.equal(doc1.sync_status, 'synchronized');
    assert.equal(doc1.engine_used, 'microsoft_graph_excel_online');

    const sheetAfterPdf1 = graphServer.workbooks.get('ITEM_PIPELINE')!.sheets.get('Extracted_Data')!;
    const rowsAfterPdf1 = sheetAfterPdf1.values.length;
    assert.ok(rowsAfterPdf1 >= 2, 'PDF #1 rows must be written directly to OneDrive workbook');

    // 2. Upload real PDF #2 -> must append without losing PDF #1 data
    const pdf2Path = path.join(store.uploadsDir, 'inspection_report_2.pdf');
    fs.writeFileSync(
      pdf2Path,
      buildMinimalPdf([
        'Invoice Number: INV-2026-002',
        'Vendor Name: Metro Track Works',
        'Total Amount: 7200.00',
        'Inspection Status: VERIFIED',
      ])
    );
    const doc2 = createDocRecord(store, 'sess_live', 'inspection_report_2.pdf', pdf2Path, 'pdf');
    const job2 = worker.enqueueDocumentJob({ documentId: doc2.id, sessionId: 'sess_live' });
    const done2 = await worker.waitForJob(job2.id);
    assert.equal(done2?.status, 'completed');
    assert.equal(doc2.sync_status, 'synchronized');
    assert.ok(sheetAfterPdf1.values.length > rowsAfterPdf1, 'PDF #2 must append new rows while preserving PDF #1');

    // 3. Re-upload identical PDF #1 -> duplicate prevention!
    const rowsBeforeDup = sheetAfterPdf1.values.length;
    const doc1Dup = createDocRecord(store, 'sess_live', 'inspection_report_1_copy.pdf', pdf1Path, 'pdf');
    const jobDup = worker.enqueueDocumentJob({ documentId: doc1Dup.id, sessionId: 'sess_live' });
    const doneDup = await worker.waitForJob(jobDup.id);
    assert.equal(doneDup?.status, 'completed');
    assert.equal(sheetAfterPdf1.values.length, rowsBeforeDup, 'Duplicate document upload must not add duplicate rows');

    // 4. Upload real Railway Signal PNG image (RED aspect) -> local HSV CV -> automatic Microsoft Graph sync!
    const sigPngPath = path.join(store.uploadsDir, 'SIG-404_red_signal.png');
    await generateSyntheticRailwaySignalPng(sigPngPath, 'RED');
    const docSig = createDocRecord(store, 'sess_live', 'SIG-404_red_signal.png', sigPngPath, 'png');
    const jobSig = worker.enqueueDocumentJob({
      documentId: docSig.id,
      sessionId: 'sess_live',
      options: { worksheet_name: 'Railway_Signals' },
    });
    const doneSig = await worker.waitForJob(jobSig.id);
    assert.equal(doneSig?.status, 'completed');
    assert.equal(docSig.sync_status, 'synchronized');
    assert.ok(docSig.signals_detected >= 1, 'Local CV must detect the railway signal head');

    const sigSheet = graphServer.workbooks.get('ITEM_PIPELINE')!.sheets.get('Railway_Signals')!;
    assert.ok(sigSheet, 'Railway_Signals worksheet must be auto-created in OneDrive workbook');
    assert.ok(sigSheet.values.length >= 2, 'Railway signal row must be written to OneDrive workbook');
    const flatSignalRow = sigSheet.values[1].join(' | ');
    assert.ok(/\bRED\b/i.test(flatSignalRow), `Expected Red railway colour in synced Excel row, got: ${flatSignalRow}`);
    assert.ok(flatSignalRow.includes('NEEDS_REVIEW'), `Signal row must preserve human safety NEEDS_REVIEW status, got: ${flatSignalRow}`);

    // 5. Live preview read-back from Microsoft Graph
    const livePreview = await client.previewOnlineWorkbook('sess_live', 'Railway_Signals');
    assert.equal(livePreview.source, 'microsoft_graph_live');
    assert.ok(livePreview.rows.length >= 1);
  } finally {
    await worker.stop();
  }

  // 6. Restart persistence check: reload PersistentStore from disk
  const reloadedStore = new PersistentStore(dataDir);
  assert.equal(reloadedStore.state.onlineConnections['sess_live']?.selected_workbook_name, 'Live_Operations.xlsx');
  const persistedOnlineSyncs = reloadedStore.state.syncStatuses.filter(
    (s) => s.session_id === 'sess_live' && s.destination === 'online'
  );
  assert.ok(persistedOnlineSyncs.length >= 4, 'All online sync history entries must persist across server restart');
  assert.ok(persistedOnlineSyncs.every((s) => s.status === 'SYNCED' && s.verified));

  delete process.env.MICROSOFT_CLIENT_ID;
  delete process.env.MICROSOFT_CLIENT_SECRET;
  fs.rmSync(dataDir, { recursive: true, force: true });
});

test('Large extraction (235 rows), transient 423/429/503 retries, mid-flight 401 refresh, readback mismatch detection, and multi-user isolation', async () => {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ms-excel-stress-'));
  const store = new PersistentStore(dataDir);
  const graphServer = new GraphProtocolTestServer();
  const client = new MicrosoftGraphExcelClient(store, graphServer.createFetch());

  process.env.MICROSOFT_CLIENT_ID = 'entra-app-id';
  process.env.MICROSOFT_CLIENT_SECRET = 'entra-app-secret';

  graphServer.addWorkbook({
    item_id: 'ITEM_LARGE',
    drive_id: 'DRIVE_001',
    name: 'Large_Dataset.xlsx',
    webUrl: 'https://onedrive.live.com/edit.aspx?resid=ITEM_LARGE',
    sheets: new Map([['Bulk', { name: 'Bulk', rowOffset: 0, values: [], formulas: [] }]]),
  });
  graphServer.addWorkbook({
    item_id: 'ITEM_USER_B',
    drive_id: 'DRIVE_002',
    name: 'UserB_Private.xlsx',
    webUrl: 'https://onedrive.live.com/edit.aspx?resid=ITEM_USER_B',
    sheets: new Map([['Extracted_Data', { name: 'Extracted_Data', rowOffset: 0, values: [], formulas: [] }]]),
  });

  store.state.onlineConnections['user_alpha'] = {
    session_id: 'user_alpha',
    microsoft_user_name: 'Alpha User',
    microsoft_user_email: 'alpha@example.com',
    drive_type: 'business',
    access_token_enc: store.encryptSecret('stale-token-causing-midflight-401'),
    refresh_token_enc: store.encryptSecret(graphServer.validRefreshToken),
    // Not locally expired yet, so it hits Graph first and triggers mid-flight HTTP 401 recovery!
    expires_at: new Date(Date.now() + 3600_000).toISOString(),
    selected_item_id: 'ITEM_LARGE',
    selected_drive_id: 'DRIVE_001',
    selected_workbook_name: 'Large_Dataset.xlsx',
    selected_worksheet_name: 'Bulk',
    last_synced_at: null,
    last_error: '',
    updated_at: new Date().toISOString(),
  };

  store.state.onlineConnections['user_beta'] = {
    session_id: 'user_beta',
    microsoft_user_name: 'Beta User',
    microsoft_user_email: 'beta@example.com',
    drive_type: 'personal',
    access_token_enc: store.encryptSecret(graphServer.validAccessToken),
    refresh_token_enc: store.encryptSecret(graphServer.validRefreshToken),
    expires_at: new Date(Date.now() + 3600_000).toISOString(),
    selected_item_id: 'ITEM_USER_B',
    selected_drive_id: 'DRIVE_002',
    selected_workbook_name: 'UserB_Private.xlsx',
    selected_worksheet_name: 'Extracted_Data',
    last_synced_at: null,
    last_error: '',
    updated_at: new Date().toISOString(),
  };

  // Inject transient failures: 423 Workbook Locked, 429 Too Many Requests, 503 Service Unavailable
  graphServer.injectedStatusQueue.push(
    { match: '/usedRange', status: 423, body: { error: { code: 'EditModeCannotAcquireLock', message: 'Workbook locked by Excel Online' } } },
    { match: '/rows/add', status: 429, headers: { 'retry-after': '0' } },
    { match: '/rows/add', status: 503 }
  );

  // Build 235 structured rows across 6 columns -> must chunk into 3 batched table rows/add calls (100 + 100 + 35)
  const bigRows = Array.from({ length: 235 }, (_, i) => ({
    'Record ID': `REC-${String(i + 1).padStart(4, '0')}`,
    Station: `ST-${(i % 12) + 1}`,
    Signal: `SIG-${i + 1}`,
    Aspect: i % 3 === 0 ? 'RED' : i % 3 === 1 ? 'GREEN' : 'YELLOW',
    Voltage: `${(110 + (i % 7) * 0.5).toFixed(1)}`,
    Status: 'VERIFIED',
  }));

  const bigRes = await client.syncRowsToOnlineWorkbook({
    sessionId: 'user_alpha',
    sourceHeaders: ['Record ID', 'Station', 'Signal', 'Aspect', 'Voltage', 'Status'],
    rows: bigRows,
  });

  assert.equal(graphServer.refreshCount, 1, 'Mid-flight HTTP 401 must automatically refresh OAuth token and retry');
  assert.equal(bigRes.status, 'SYNCED');
  assert.equal(bigRes.verified, true);
  assert.equal(bigRes.rows_synced, 235);
  assert.equal(bigRes.verified_cells, 235 * 6, 'All 1,410 written cells must pass read-back verification');
  // 1 header PATCH + 3 data batch POST /tables/{table-id}/rows/add = 4 write calls
  assert.equal(graphServer.tableRowsAddCallCount, 3, '235 rows must be chunked cleanly into 3 POST /tables/{table-id}/rows/add batches (100+100+35)');
  assert.equal(graphServer.patchCallCount, 4, 'Total write calls must equal 1 header PATCH + 3 batched table rows/add calls');
  assert.equal(graphServer.readbackCallCount, 3, 'All 3 data batches must be read back and verified');

  // Verify User Beta's workbook is completely isolated (still 0 rows!)
  const userBSheet = graphServer.workbooks.get('ITEM_USER_B')!.sheets.get('Extracted_Data')!;
  assert.equal(userBSheet.values.length, 0, 'Multi-user isolation: User Alpha sync must never touch User Beta workbook');

  // Verify read-back mismatch honestly FAILS verification (never fakes SYNCED!)
  graphServer.corruptReadbackOnce = true;
  const badReadback = await client.syncRowsToOnlineWorkbook({
    sessionId: 'user_alpha',
    sourceHeaders: ['Record ID', 'Station', 'Signal', 'Aspect', 'Voltage', 'Status'],
    rows: [{ 'Record ID': 'REC-9999', Station: 'ST-99', Signal: 'SIG-9999', Aspect: 'RED', Voltage: '112.0', Status: 'VERIFIED' }],
  });
  assert.equal(badReadback.status, 'FAILED');
  assert.equal(badReadback.verified, false);
  assert.ok((badReadback.error || '').includes('mismatch'));

  // Verify unrecoverable OAuth revocation honestly FAILS (never fakes SYNCED!)
  store.state.onlineConnections['user_alpha'].expires_at = new Date(Date.now() - 60_000).toISOString();
  graphServer.failRefresh = true;
  const revokedRes = await client.syncRowsToOnlineWorkbook({
    sessionId: 'user_alpha',
    sourceHeaders: ['Record ID'],
    rows: [{ 'Record ID': 'REC-REVOKED' }],
  });
  assert.equal(revokedRes.status, 'FAILED');
  assert.equal(revokedRes.verified, false);
  assert.ok((revokedRes.error || '').toLowerCase().includes('refresh failed'));

  // Verify workbook format compatibility validation (.xlsx/.xlsm allowed, legacy .xls/.csv/.ods rejected)
  assert.equal(validateWorkbookFormatCompatibility('Operations_2026.xlsx').compatible, true);
  assert.equal(validateWorkbookFormatCompatibility('Macro_Report.xlsm').compatible, true);
  assert.equal(validateWorkbookFormatCompatibility('Legacy_97.xls').compatible, false);
  assert.equal(validateWorkbookFormatCompatibility('Export.csv').compatible, false);

  // Verify all OAuth & Graph error classifications produce actionable remediation
  assert.equal(classifyMicrosoftOAuthOrGraphError('AADSTS50011: The redirect URI does not match').code, 'invalid_redirect_uri');
  assert.equal(classifyMicrosoftOAuthOrGraphError('AADSTS7000215: Invalid client secret provided').code, 'invalid_client');
  assert.equal(classifyMicrosoftOAuthOrGraphError('AADSTS700016: Application with identifier was not found').code, 'unauthorized_client');
  assert.equal(classifyMicrosoftOAuthOrGraphError('Authorization_RequestDenied: Insufficient privileges').code, 'insufficient_privileges');
  assert.equal(classifyMicrosoftOAuthOrGraphError('AADSTS65001: The user or administrator has not consented').code, 'consent_required');
  assert.equal(classifyMicrosoftOAuthOrGraphError('AADSTS700082: The refresh token has expired').code, 'invalid_grant');
  assert.equal(classifyMicrosoftOAuthOrGraphError('InvalidAuthenticationToken', 401).code, 'graph_401_unauthorized');
  assert.equal(classifyMicrosoftOAuthOrGraphError('Forbidden', 403).code, 'graph_403_forbidden');
  assert.equal(classifyMicrosoftOAuthOrGraphError('EditModeCannotAcquireLock', 423).code, 'graph_429_throttled');
  assert.equal(classifyMicrosoftOAuthOrGraphError('activityLimitReached', 429).code, 'graph_429_throttled');
  assert.equal(classifyMicrosoftOAuthOrGraphError('ItemNotFound: Worksheet or table missing').code, 'workbook_compatibility_or_access_failure');

  // Verify Microsoft ID token validation
  const fakePayload = Buffer.from(
    JSON.stringify({
      aud: 'entra-app-id',
      iss: 'https://login.microsoftonline.com/common/v2.0',
      sub: 'ms-user-123',
      tid: '9188040d-6c67-4c5b-b112-36a304b66dad',
      exp: Math.floor(Date.now() / 1000) + 3600,
      preferred_username: 'sharanpachai23@gmail.com',
      name: 'Sharan',
    })
  ).toString('base64url');
  const idTokenCheck = validateMicrosoftIdToken(`eyJhbGciOiJSUzI1NiJ9.${fakePayload}.sig`, 'entra-app-id');
  assert.equal(idTokenCheck.valid, true);
  assert.equal(idTokenCheck.preferredUsername, 'sharanpachai23@gmail.com');

  // Verify HMAC-signed OAuth state token & structured OAuth trace logs
  const signedState = client.createSignedOAuthState({
    sid: 'user_alpha',
    ru: 'https://ais-dev-crfdsdjw2faaou3bsi6kbl-425226032887.asia-southeast1.run.app/api/excel/online/callback',
    cv: 'pkce-verifier-12345',
    co: 'https://ais-dev-crfdsdjw2faaou3bsi6kbl-425226032887.asia-southeast1.run.app',
    ts: Date.now(),
  });
  const verifiedState = client.verifySignedOAuthState(signedState);
  assert.ok(verifiedState, 'Signed OAuth state must verify cleanly across server restarts');
  assert.equal(verifiedState?.sid, 'user_alpha');
  assert.equal(verifiedState?.cv, 'pkce-verifier-12345');
  assert.equal(client.verifySignedOAuthState(`${signedState}tampered`), null);

  client.recordOAuthTrace('callback_received', 'info', 'Verified callback trace logging');
  const diagReport = await client.runDiagnostics('user_alpha', verifiedState!.ru, false);
  assert.ok(Array.isArray(diagReport.oauth_trace_logs) && diagReport.oauth_trace_logs.length > 0);
  const preAuthDiag = await client.runDiagnostics('unconnected_session', verifiedState!.ru, false);
  assert.equal(preAuthDiag.overall_status, 'READY');
  assert.ok(
    preAuthDiag.checks.every((c) => c.status === 'pass'),
    'All Microsoft Graph Readiness Diagnostics checks must pass'
  );

  // Verify concurrent & repeated device_code polls never trigger AADSTS70000 'device_code has already been used'
  const [poll1, poll2] = await Promise.all([
    client.pollDeviceCodeToken('DEV-CODE-ONCE-123', 'consumers'),
    client.pollDeviceCodeToken('DEV-CODE-ONCE-123', 'consumers'),
  ]);
  const poll3 = await client.pollDeviceCodeToken('DEV-CODE-ONCE-123', 'consumers');
  assert.equal(poll1.status, 'completed');
  assert.equal(poll2.status, 'completed');
  assert.equal(poll3.status, 'completed');
  assert.equal(poll3.tokens?.id_token_claims?.preferred_username, 'sharanpachai23@gmail.com');

  delete process.env.MICROSOFT_CLIENT_ID;
  delete process.env.MICROSOFT_CLIENT_SECRET;
  fs.rmSync(dataDir, { recursive: true, force: true });
});
