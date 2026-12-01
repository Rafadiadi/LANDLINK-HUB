import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import path from 'node:path';
import test from 'node:test';

const cwd = process.cwd();
const require = createRequire(path.join(cwd, 'package.json'));
const esbuild = require('esbuild');
const XLSX = require('xlsx');

const bundle = esbuild.buildSync({
  stdin: {
    contents: `
      export * from './src/engine/contactValidator.ts';
      export * from './src/engine/broadcastStudio.ts';
      export * from './src/engine/waBridgeClient.ts';
    `,
    resolveDir: cwd,
    loader: 'ts',
  },
  bundle: true,
  platform: 'node',
  format: 'cjs',
  write: false,
});

const mod = { exports: {} };
new Function('require', 'module', 'exports', bundle.outputFiles[0].text)(require, mod, mod.exports);

const {
  normalizePhoneId,
  inspectPhoneCell,
  detectColumnsFromHeaders,
  parseContactSheetFromBuffer,
  runContactValidation,
  compareTwoContactFiles,
  buildContactTemplateWorkbook,
  buildValidationExcelWorkbook,
  buildCleanedOriginalWorkbook,
  buildSummaryReportWorkbook,
  LANDLINK_LEM_STANDARD_COLUMNS,
  buildRenewalNameLookup,
  buildSiapImportWorkbook,
  buildBroadcastQueue,
  buildBroadcastLogWorkbook,
  extractUniquePhonesToCheck,
  LANDLINK_TARGET_COLUMNS,
  MESSAGE_PRESETS,
} = mod.exports;

test('Phone normalization & Indonesian WA format validation', () => {
  assert.equal(normalizePhoneId('0812-3456-7890'), '6281234567890');
  assert.equal(normalizePhoneId('https://wa.me/6281312345678'), '6281312345678');
  assert.equal(normalizePhoneId('8123456789.0'), '628123456789');

  assert.equal(inspectPhoneCell('').kind, 'empty');
  assert.equal(inspectPhoneCell('-').kind, 'empty');
  assert.equal(inspectPhoneCell('08123456').kind, 'format'); // < 9 digits
  assert.equal(inspectPhoneCell('08123456789 / 081345').kind, 'format'); // multi number
  assert.equal(inspectPhoneCell('0211234567').kind, 'format'); // non-mobile prefix
  assert.equal(inspectPhoneCell('081234567890').kind, 'valid');
  assert.equal(inspectPhoneCell('6281234567890').normalized, '6281234567890');
});

test('Contact validation, within-file conflicts, and 3-sheet Excel export', () => {
  const tpl = buildContactTemplateWorkbook();
  const buf = XLSX.write(tpl, { type: 'array', bookType: 'xlsx' });
  const parsed = parseContactSheetFromBuffer(buf, 'sample.xlsx');
  const cols = detectColumnsFromHeaders(parsed.headers);
  assert.equal(cols.phoneCol, 'Phone Number');
  assert.equal(cols.landlordCol, 'New Landlord Name');
  assert.equal(cols.siteCol, 'Site Name');

  const rep = runContactValidation(parsed, cols);
  assert.equal(rep.totalRows, 3);
  assert.equal(rep.validCount, 2);
  assert.equal(rep.formatAnomalyCount, 1);
  assert.equal(rep.conflicts.length, 1);
  assert.equal(rep.conflicts[0].kodeKasus, 'PHONE_SAMA_SEMUA_LAIN_BEDA');
  assert.equal(rep.conflicts[0].urgensi, 'TINGGI');

  const outWb = buildValidationExcelWorkbook(parsed, rep);
  assert.deepEqual(outWb.SheetNames, [
    'VALID',
    'MERAH_FORMAT_SALAH',
    'BIRU_KOSONG',
    'Konflik_Nomor_Sama',
  ]);
});

test('Compare two contact workbooks distinguishes multi-site vs landlord mismatch', () => {
  const makeTable = (rows, name) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([['Phone Number', 'Landlord Name', 'Site Name'], ...rows]),
      'Sheet1',
    );
    return parseContactSheetFromBuffer(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), name);
  };

  const t1 = makeTable(
    [
      ['081211112222', 'Budi', 'Site A'],
      ['081399998888', 'Sari', 'Site X'],
    ],
    'f1.xlsx',
  );
  const t2 = makeTable(
    [
      ['6281211112222', 'Budi', 'Site B'], // same landlord, diff site -> INFO
      ['6281399998888', 'Andi', 'Site X'], // diff landlord, same site -> SEDANG
    ],
    'f2.xlsx',
  );
  const c1 = detectColumnsFromHeaders(t1.headers);
  const c2 = detectColumnsFromHeaders(t2.headers);
  const cases = compareTwoContactFiles(t1, c1, t2, c2);
  assert.equal(cases.length, 2);
  assert.equal(cases[0].kodeKasus, 'PHONE_SAMA_SITE_BEDA');
  assert.equal(cases[1].kodeKasus, 'PHONE_SAMA_LANDLORD_BEDA');
});

test('18-column SIAP_IMPORT formatter, RENEWAL Name lookup, and multi-sheet batch splitter', () => {
  const refWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    refWb,
    XLSX.utils.aoa_to_sheet([
      ['Name', 'Project ID Reference', 'Site Name'],
      ['RENEWAL-25-001', '21TS08B0001', 'CONTOH SITE SUMEDANG'],
    ]),
    'Ref',
  );
  const refTbl = parseContactSheetFromBuffer(XLSX.write(refWb, { type: 'array', bookType: 'xlsx' }), 'ref.xlsx');
  const lookup = buildRenewalNameLookup([refTbl]);

  const tpl = buildContactTemplateWorkbook();
  const mainTbl = parseContactSheetFromBuffer(XLSX.write(tpl, { type: 'array', bookType: 'xlsx' }), 'main.xlsx');

  const out = buildSiapImportWorkbook(mainTbl, {
    lookup,
    splitBatchSize: 2,
    batchPrefix: 'Batch 2.',
    normalizePhonesTo62: true,
  });

  assert.equal(out.sheetCount, 2);
  assert.equal(out.matchedNameCount, 1);
  assert.deepEqual(out.workbook.SheetNames, ['Batch 2.1', 'Batch 2.2']);
  const s1 = XLSX.utils.sheet_to_json(out.workbook.Sheets['Batch 2.1'], { header: 1 });
  assert.deepEqual(s1[0], [...LANDLINK_TARGET_COLUMNS]);
  assert.equal(s1[1][2], 'RENEWAL-25-001');
  assert.equal(s1[1][17], 'Batch 2.1');
});

test('Broadcast queue rendering and wa.me URL generation', () => {
  const tpl = buildContactTemplateWorkbook();
  const parsed = parseContactSheetFromBuffer(XLSX.write(tpl, { type: 'array', bookType: 'xlsx' }), 'sample.xlsx');
  const rep = runContactValidation(parsed, detectColumnsFromHeaders(parsed.headers));
  const queue = buildBroadcastQueue(rep.rows, MESSAGE_PRESETS[0].body);
  assert.equal(queue.length, 3);
  assert.equal(queue[0].validPhone, true);
  assert.ok(queue[0].waUrl.startsWith('https://wa.me/6281234567890?text='));
  assert.ok(queue[0].messageText.includes('CONTOH SITE SUMEDANG'));
  assert.equal(queue[1].validPhone, false);
  const logWb = buildBroadcastLogWorkbook(queue);
  assert.deepEqual(logWb.SheetNames, ['Laporan_Broadcast_WA']);
});

test('WA registration status deduplication, Excel export separation, and Broadcast queue gating', () => {
  const tpl = buildContactTemplateWorkbook();
  const parsed = parseContactSheetFromBuffer(XLSX.write(tpl, { type: 'array', bookType: 'xlsx' }), 'sample.xlsx');
  const rep = runContactValidation(parsed, detectColumnsFromHeaders(parsed.headers));

  // Sample has 2 valid rows with same normalized phone 6281234567890
  const toCheck = extractUniquePhonesToCheck(rep.rows, {});
  assert.deepEqual(toCheck, ['6281234567890']);

  const alreadyChecked = extractUniquePhonesToCheck(rep.rows, { '6281234567890': 'registered' });
  assert.deepEqual(alreadyChecked, []);

  const recheckAll = extractUniquePhonesToCheck(rep.rows, { '6281234567890': 'registered' }, true);
  assert.deepEqual(recheckAll, ['6281234567890']);

  const outWb = buildValidationExcelWorkbook(parsed, rep, { '6281234567890': 'unregistered' });
  assert.ok(outWb.SheetNames.includes('WA_TIDAK_TERDAFTAR'));
  const unregRows = XLSX.utils.sheet_to_json(outWb.Sheets.WA_TIDAK_TERDAFTAR, { header: 1 });
  assert.equal(unregRows.length, 3); // header + 2 rows sharing 6281234567890

  const queue = buildBroadcastQueue(rep.rows, MESSAGE_PRESETS[0].body, {
    '6281234567890': 'unregistered',
  });
  assert.equal(queue[0].waStatus, 'unregistered');
  assert.equal(queue[0].validPhone, false);
  assert.equal(queue[0].deliveryState, 'GAGAL_NOMOR');
});

test('Two-output Excel export: Output 1 matches 18-col LEM 1.0 schema with Excel date cells & removes unregistered WA rows', () => {
  const wbIn = XLSX.utils.book_new();
  const wsIn = XLSX.utils.aoa_to_sheet([
    ['PIC Area', 'OneFlux', 'OneFlux', 'OneFlux', 'OneFlux', 'OneFlux', 'OneFlux', 'OneFlux', 'OneFlux'],
    ['Project ID Reference', 'Name', 'Site Name', 'New Landlord Name', 'Phone Number', 'Renewal Start Date', 'Renewal End Date', 'New Lease Price/DPP', 'NIK', 'Date of Birthday', 'Batch'],
    ['PID-1', 'RENEWAL-26-001', 'Site A', 'Pak Budi', '081211112222', 46344, 49997, ' 265,000,000 ', '3578105011700001', '', ''],
    ['PID-2', 'RENEWAL-26-002', 'Site B', 'Ibu Sari', '081399998888', 46510, 49066, '150,000,000', '3275126104690001', 25314, 'Batch Existing'],
    ['PID-3', 'RENEWAL-26-003', 'Site C', 'Pak Andi', '021123456', 46346, 50728, '100,000,000', '3301150206760001', 27913, 'Batch 9'],
  ]);
  wsIn['F3'].z = 'd-mmm-yy';
  wsIn['G3'].z = 'd-mmm-yy';
  wsIn['F4'].z = 'd-mmm-yy';
  wsIn['G4'].z = 'd-mmm-yy';
  wsIn['J4'].z = 'd-mmm-yy';
  wsIn['F5'].z = 'd-mmm-yy';
  wsIn['G5'].z = 'd-mmm-yy';
  wsIn['J5'].z = 'd-mmm-yy';
  XLSX.utils.book_append_sheet(wbIn, wsIn, 'List 30 Nov');

  const parsed = parseContactSheetFromBuffer(XLSX.write(wbIn, { type: 'array', bookType: 'xlsx' }), 'data.xlsx');
  assert.equal(parsed.rows[0]['Renewal Start Date'], '2026-11-18');
  assert.equal(parsed.rows[1]['Date of Birthday'], '1969-04-21');

  const rep = runContactValidation(parsed, detectColumnsFromHeaders(parsed.headers));
  const waMap = {
    '6281211112222': 'registered',
    '6281399998888': 'unregistered',
  };

  // Output 1: 18-col LEM 1.0 schema without unregistered WA row (PID-2 removed)
  const out1 = buildCleanedOriginalWorkbook(parsed, rep, waMap, 'Pasca Pembayaran 30 Nov');
  assert.equal(out1.keptCount, 2);
  assert.equal(out1.removedCount, 1);
  assert.deepEqual(out1.workbook.SheetNames, ['Sheet1']);
  const out1Sheet = out1.workbook.Sheets.Sheet1;
  const out1Rows = XLSX.utils.sheet_to_json(out1Sheet, { header: 1 });
  assert.deepEqual(out1Rows[0], [...LANDLINK_LEM_STANDARD_COLUMNS]);
  assert.equal(out1Rows.length, 3); // header + PID-1 + PID-3
  assert.equal(out1Rows[1][1], 'RENEWAL-26-001');
  assert.equal(out1Rows[1][2], 'PID-1');
  assert.equal(out1Rows[1][17], 'Pasca Pembayaran 30 Nov'); // empty Batch filled from default
  assert.equal(out1Rows[2][2], 'PID-3');
  assert.equal(out1Rows[2][17], 'Batch 9'); // non-empty Batch preserved untouched
  // Verify comma price format #,##0 & true Excel date serial cells & NIK DOB recovery
  assert.equal(out1Sheet.I2.t, 'n');
  assert.equal(out1Sheet.I2.v, 265000000);
  assert.equal(out1Sheet.I2.z, '#,##0');
  assert.equal(out1Sheet.G2.t, 'n');
  assert.equal(out1Sheet.G2.z, 'yyyy-mm-dd');
  assert.equal(out1Sheet.G2.v, 46344);
  assert.equal(out1Sheet.O2.t, 'n');
  assert.equal(out1Sheet.O2.z, 'yyyy-mm-dd');
  assert.equal(out1Sheet.O2.v, 25882);

  // Output 2: full summary of all numbers valid or invalid
  const out2 = buildSummaryReportWorkbook(parsed, rep, waMap);
  assert.equal(out2.SheetNames[0], 'Ringkasan_Statistik');
  assert.equal(out2.SheetNames[1], 'Semua_Nomor_Ringkasan');
  const summaryRows = XLSX.utils.sheet_to_json(out2.Sheets.Semua_Nomor_Ringkasan, { header: 1 });
  assert.equal(summaryRows.length, 4); // header + all 3 rows
  assert.equal(summaryRows[1][8], 'VALID & TERDAFTAR WA');
  assert.equal(summaryRows[2][8], 'TIDAK TERDAFTAR WA');
  assert.equal(summaryRows[3][8], 'TIDAK VALID (FORMAT SALAH)');
});
