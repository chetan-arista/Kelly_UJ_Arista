// Run:  node tests/run-tests.mjs [pickTicket.xlsx exportByUpc.xlsx] [outDir]
// Exercises the exact modules the extension ships with (no mocks).

import { readFile, writeFile, mkdir } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';

import { readSpreadsheet } from '../lib/xlsx-read.js';
import { detectReport, buildLabelData, REPORT, parseUpc, validCheckDigit, cleanPartnerName, excelDateSerial, num } from '../lib/mapper.js';
import { buildWorkbook, outputFileName } from '../lib/xlsx-write.js';

const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '..');
const samples = resolve(root, '..');

const ptPath = process.argv[2] || join(samples, 'PTInquiryForm_20261105_1657121.xlsx');
const exPath = process.argv[3] || join(samples, 'Export By UPC1.xlsx');
const outDir = process.argv[4] || join(here, 'out');

let passed = 0;
const test = async (name, fn) => {
  try { await fn(); passed++; console.log(`  ok  ${name}`); }
  catch (e) { console.error(`  FAIL ${name}\n       ${e.stack || e}`); process.exitCode = 1; }
};

const load = async (p) => detectReport(await readSpreadsheet(await readFile(p), p));
const PT_H = ['PT #', 'Cust Name', 'Customer PO', 'Division Name', 'PT Qty', 'Style', 'Color', 'Size', 'UPC #'];
const EX_H = ['Style', 'Style Description', 'Color', 'ColorDescription', 'Size', 'UPC Code', 'MSRP', 'Customer PO', "MSRP in the Customer's Currency"];

console.log('Unit tests');
await test('parseUpc handles text, numbers, totals', () => {
  assert.deepEqual(parseUpc('198932330460'), { display: '198932330460', key: '198932330460' });
  assert.deepEqual(parseUpc(198932330460), { display: '198932330460', key: '198932330460' });
  assert.deepEqual(parseUpc(12345678905), { display: '012345678905', key: '12345678905' });
  assert.deepEqual(parseUpc("'012345678905"), { display: '012345678905', key: '12345678905' });
  assert.equal(parseUpc('1.9893233046E+11').display, '198932330460');
  assert.equal(parseUpc('*** TOTAL ***'), null);
  assert.equal(parseUpc(''), null);
  assert.equal(parseUpc(null), null);
});
await test('check digit', () => {
  assert.ok(validCheckDigit('198932330460'));
  assert.ok(validCheckDigit('036000291452'));
  assert.ok(!validCheckDigit('198932330461'));
});
await test('partner name cleanup', () => {
  assert.equal(cleanPartnerName('SAKS GLOBAL - SAKS9502 -'), 'SAKS GLOBAL - SAKS9502');
  assert.equal(cleanPartnerName('  NORDSTROM  '), 'NORDSTROM');
});
await test('excel date serial', () => {
  assert.equal(excelDateSerial(new Date(2026, 10, 3)), 46329); // value in the sample template
  assert.equal(excelDateSerial(new Date(2026, 10, 5)), 46331);
});
await test('num parsing', () => {
  assert.equal(num('$1,250.50'), 1250.5);
  assert.equal(num(' 250 '), 250);
  assert.equal(num('abc'), null);
  assert.equal(num(''), null);
});

console.log('\nSample files');
const pt = await load(ptPath);
const ex = await load(exPath);
const today = new Date(2026, 10, 5);
const data = buildLabelData(pt, ex, { today });

await test('reports are auto-detected', () => {
  assert.equal(pt.type, REPORT.PICK_TICKET);
  assert.equal(ex.type, REPORT.EXPORT_UPC);
});
await test('detection is order-independent', async () => {
  const [a, b] = [await load(exPath), await load(ptPath)];
  assert.equal(a.type, REPORT.EXPORT_UPC);
  assert.equal(b.type, REPORT.PICK_TICKET);
});
await test('header fields', () => {
  assert.equal(data.header.company, 'ULLA JOHNSON');
  assert.equal(data.header.tradingPartner, 'SAKS GLOBAL - SAKS9502');
  assert.equal(data.header.po, '0008963250');
});
await test('item rows', () => {
  assert.deepEqual(data.rows.map((r) => [r.style, r.color, r.size, r.upc, r.qty, r.msrp, r.priceAfterSavings, r.savingsPct, r.styleDesc, r.dept]), [
    ['PS270900', 'TITLE', 'OS', '198932330460', 5, 250, '', '', 'Chiara Silk Square Scarf', ''],
    ['PS270901', 'AMRTH', 'OS', '198932330477', 5, 250, '', '', 'Chiara Silk Square Scarf', ''],
    ['PS270901', 'JSM', 'OS', '198932330484', 5, 250, '', '', 'Chiara Silk Square Scarf', ''],
  ]);
});
await test('totals reconcile, no errors/warnings', () => {
  assert.equal(data.stats.units, 15);
  assert.equal(data.stats.reportedTotal, 15);
  assert.deepEqual(data.issues, []);
});
await test('COLOR is always the color code, never the description', () => {
  assert.deepEqual(data.rows.map((r) => r.color), ['TITLE', 'AMRTH', 'JSM']);
  // an old saved "description" preference must not change the output
  assert.deepEqual(buildLabelData(pt, ex, { today, colorSource: 'description' }).rows.map((r) => r.color), ['TITLE', 'AMRTH', 'JSM']);
});

console.log('\nEdge cases (synthetic)');
const mk = (type, header, rows) => detectReport([{ name: type, rows: [header, ...rows] }]);

await test('numeric UPCs w/ lost leading zero, duplicates summed, missing UPC flagged, PO zeros kept', () => {
  const p = mk('pt', PT_H, [
    ['1', 'NORDSTROM -', 8919692, 'ULLA JOHNSON', 3, 'A1', 'RED', 'S', 36000291452],
    ['2', 'NORDSTROM -', 8919692, 'ULLA JOHNSON', '2', 'A1', 'RED', 'S', '036000291452'],
    ['2', 'NORDSTROM -', 8919692, 'ULLA JOHNSON', 4, 'B2', 'BLU', 'M', '198932330477'],
    [null, null, null, null, 9],
  ]);
  const e = mk('ex', EX_H, [
    ['A1', 'Alpha Dress', 'RED', 'Red', 'S', '036000291452', 300, '0008919692', '1,300.00'],
    ['Z9', 'Not picked', 'GRN', 'Green', 'L', '198932330460', 10, '0008919692', 10],
    [null, null, null, null, null, '*** TOTAL ***', null, null, null],
  ]);
  const d = buildLabelData(p, e, { today });
  assert.equal(d.header.po, '0008919692');
  assert.equal(d.header.tradingPartner, 'NORDSTROM');
  assert.equal(d.rows.length, 2);
  assert.deepEqual([d.rows[0].upc, d.rows[0].qty, d.rows[0].msrp], ['036000291452', 5, 1300]);
  assert.equal(d.rows[0].status, 'warning'); // summed duplicate
  assert.equal(d.rows[1].status, 'error');   // not in export -> no MSRP
  assert.equal(d.rows[1].msrp, null);
  assert.equal(d.rows[1].style, 'B2');
  assert.equal(d.stats.units, 9);
  assert.ok(d.issues.some((i) => i.level === 'info' && /not on the pick ticket/.test(i.message)));
});
await test('different POs in the two files: blocked, nothing built', () => {
  const p = mk('pt', PT_H, [['1', 'X', '111', 'DIV', 3, 'A1', 'RED', 'S', '036000291452']]);
  const e = mk('ex', EX_H, [['A1', 'Alpha', 'RED', 'Red', 'S', '036000291452', 1, '222', 1]]);
  const d = buildLabelData(p, e, { today });
  assert.ok(d.blocked, 'must be blocked');
  assert.equal(d.blocked.title, 'These two files are for different orders');
  assert.equal(d.rows.length, 0);
  assert.equal(d.stats.errors, 1);
  assert.match(d.blocked.fix, /Export by UPC for PO 111/);
});
await test('total row that does not match the lines is an error', () => {
  const p = mk('pt', PT_H, [['1', 'X', '111', 'DIV', 3, 'A1', 'RED', 'S', '036000291452'], [null, null, null, null, 4]]);
  const e = mk('ex', EX_H, [['A1', 'Alpha', 'RED', 'Red', 'S', '036000291452', 1, '111', 1]]);
  const d = buildLabelData(p, e, { today });
  assert.ok(!d.blocked);
  assert.ok(d.issues.some((i) => i.level === 'error' && /Total check failed/.test(i.message)));
});
await test('pick ticket with two POs: blocked (never merged, never silently trimmed)', () => {
  const p = mk('pt', PT_H, [
    ['605160', 'SAKS -', '0008949988', 'ULLA JOHNSON', 1, 'A1', 'PAT', 'S', '036000291452'],
    ['605182', 'SAKS -', '0008949998', 'ULLA JOHNSON', 3, 'A1', 'PAT', 'S', '036000291452'],
    ['605182', 'SAKS -', '0008949998', 'ULLA JOHNSON', 1, 'A1', 'PAT', 'L', '198932330477'],
  ]);
  const e = mk('ex', EX_H, [['A1', 'Alpha', 'PAT', 'Pat', 'S', '036000291452', 650, '0008949988', 650]]);
  const d = buildLabelData(p, e, { today });
  assert.ok(d.blocked);
  assert.equal(d.rows.length, 0);
  assert.equal(d.blocked.title, 'The Pick Ticket Inquiry has 2 different POs');
  assert.deepEqual(d.blocked.lines, [
    'Pick Ticket Inquiry PO 0008949988 (PT# 605160): 1 line, 1 unit',
    'Pick Ticket Inquiry PO 0008949998 (PT# 605182): 2 lines, 4 units',
    'Export by UPC: PO 0008949988',
  ]);
  assert.match(d.blocked.fix, /for PO 0008949988 only/);
});
await test('same PO written with and without leading zeros is still the same order', () => {
  const p = mk('pt', PT_H, [['1', 'X', 8949988, 'DIV', 1, 'A1', 'PAT', 'S', '036000291452']]);
  const e = mk('ex', EX_H, [['A1', 'Alpha', 'PAT', 'Pat', 'S', '036000291452', 1, '0008949988', 1]]);
  const d = buildLabelData(p, e, { today });
  assert.ok(!d.blocked);
  assert.equal(d.header.po, '0008949988');
});
await test('real files: PTInquiryForm_20261106_2251331 + Export By UPC4 are blocked with a clear reason', async () => {
  const p = await load(join(samples, 'PTInquiryForm_20261106_2251331.xlsx'));
  const e = await load(join(samples, 'Export By UPC4.xlsx'));
  const d = buildLabelData(p, e, { today });
  assert.ok(d.blocked);
  assert.equal(d.rows.length, 0);
  assert.deepEqual(d.blocked.lines, [
    'Pick Ticket Inquiry PO 0008949988 (PT# 605160): 7 lines, 7 units',
    'Pick Ticket Inquiry PO 0008949998 (PT# 605182): 10 lines, 17 units',
    'Export by UPC: PO 0008949988',
  ]);
});
await test('real files: first pick ticket + Export By UPC4 (different orders) are blocked', async () => {
  const d = buildLabelData(await load(ptPath), await load(join(samples, 'Export By UPC4.xlsx')), { today });
  assert.equal(d.blocked?.title, 'These two files are for different orders');
});
await test('unrecognised file gives a helpful error', () => {
  assert.throws(() => detectReport([{ name: 'x', rows: [['Style', 'UPC Code', 'Size', 'Color']] }]), /missing column/);
});
await test('header row can be below a title block', () => {
  const r = detectReport([{ name: 'x', rows: [['Report title'], [], ['PT #', 'UPC #', 'PT Qty', 'Division Name'], ['1', '036000291452', 2, 'D']] }]);
  assert.equal(r.headerRow, 2);
});

console.log('\nWorkbook output');
const template = await readFile(join(root, 'assets', 'template.xlsx'));
const header = {
  ...data.header,
  contact: 'KATE ZENG KOLB , MICHELLE ESTRELLA',
  phone: '',
  rush: '',
  email: 'kate@ullajohnson.com, michelle.estrella@ullajohnson.com',
};
const out = await buildWorkbook(template, { header, rows: data.rows });
await mkdir(outDir, { recursive: true });
const name = outputFileName(header.po, today);
await writeFile(join(outDir, name), out);
await test('output file name', () => assert.equal(name, 'UPC REQ 0008963250 11.5.2026.xlsx'));
await test('output round-trips through the reader', async () => {
  const [sheet] = await readSpreadsheet(out, name);
  const r = sheet.rows;
  assert.equal(sheet.name, 'EDI Ticket and Label Template');
  assert.equal(r[1][1], 'ULLA JOHNSON');
  assert.equal(r[1][5], 46331);
  assert.equal(r[2][1], 'SAKS GLOBAL - SAKS9502');
  assert.equal(r[3][1], '0008963250');
  assert.deepEqual(r[6], ['* STYLE', '* COLOR', '* SIZE', 'UPC NUMBER', '* QTY', '* MSRP', 'Price After Savings ', 'Savings %', 'STYLE DESCRIPTION', '*DEPT']);
  assert.deepEqual(Array.from({ length: 10 }, (_, i) => r[7][i] ?? null), ['PS270900', 'TITLE', 'OS', '198932330460', 5, 250, null, null, 'Chiara Silk Square Scarf', null]);
  assert.equal(r.length, 10);
});

await test('special characters (& < > " \' and accents) survive the round trip', async () => {
  const nasty = 'Rock & Roll <Mini> "Dress" – Crème brûlée\'s';
  const wb = await buildWorkbook(template, {
    header: { ...header, company: 'A&B <Co>', email: '' },
    rows: [{ ...data.rows[0], styleDesc: nasty, color: 'R&D' }],
  });
  const [sheet] = await readSpreadsheet(wb, 'x.xlsx');
  assert.equal(sheet.rows[1][1], 'A&B <Co>');
  assert.equal(sheet.rows[7][8], nasty);
  assert.equal(sheet.rows[7][1], 'R&D');
});
await test('blank email removes the mailto link cleanly', async () => {
  const wb = await buildWorkbook(template, { header: { ...header, email: '' }, rows: data.rows });
  const { openZip } = await import('../lib/zip.js');
  const z = openZip(wb);
  assert.ok(!/<hyperlinks>/.test(await z.text('xl/worksheets/sheet1.xml')));
  assert.ok(!/mailto:/.test(await z.text('xl/worksheets/_rels/sheet1.xml.rels')));
});
await test('zero data rows still produces a valid template', async () => {
  const wb = await buildWorkbook(template, { header, rows: [] });
  const [sheet] = await readSpreadsheet(wb, 'x.xlsx');
  assert.equal(sheet.rows[6][0], '* STYLE');
});

console.log('\nInput robustness');
await test('per-pick-ticket subtotals + grand total do not raise a false total error', () => {
  const p = mk('pt', PT_H, [
    ['1', 'X -', '0008963250', 'DIV', 3, 'A1', 'RED', 'S', '036000291452'],
    [null, null, null, null, 3],
    ['2', 'X -', '0008963250', 'DIV', 4, 'B2', 'BLU', 'M', '198932330477'],
    [null, null, null, null, 4],
    [null, null, null, null, 7],
  ]);
  const e = mk('ex', EX_H, [
    ['A1', 'Alpha', 'RED', 'Red', 'S', '036000291452', 1, '0008963250', 1],
    ['B2', 'Beta', 'BLU', 'Blue', 'M', '198932330477', 1, '0008963250', 1],
  ]);
  const d = buildLabelData(p, e, { today });
  assert.equal(d.stats.units, 7);
  assert.ok(!d.issues.some((i) => /Total check/.test(i.message)), JSON.stringify(d.issues));
});
await test('CSV versions of both reports work', async () => {
  const toCsv = (rows) => rows.map((r) => r.map((v) => `"${String(v ?? '').replace(/"/g, '""')}"`).join(',')).join('\r\n');
  const ptCsv = toCsv(pt.rows), exCsv = toCsv(ex.rows);
  const p = detectReport(await readSpreadsheet(new TextEncoder().encode(ptCsv), 'pt.csv'));
  const e = detectReport(await readSpreadsheet(new TextEncoder().encode(exCsv), 'ex.csv'));
  const d = buildLabelData(p, e, { today });
  assert.deepEqual(d.rows.map((r) => [r.upc, r.qty, r.msrp, r.color]), data.rows.map((r) => [r.upc, r.qty, r.msrp, r.color]));
  assert.equal(d.header.po, '0008963250');
});
await test('bad files are rejected with clear messages', async () => {
  await assert.rejects(readSpreadsheet(new Uint8Array(0), 'empty.xlsx'), /Unsupported/);
  await assert.rejects(readSpreadsheet(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0, 0, 0, 0]), 'old.xls'), /old-format \.xls/);
  await assert.rejects(readSpreadsheet(new TextEncoder().encode('<html><table></table></html>'), 'fake.xls'), /HTML/);
  await assert.rejects(readSpreadsheet(new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3]), 'broken.xlsx'), /valid \.xlsx|zip/i);
  const { buildZip } = await import('../lib/zip.js');
  await assert.rejects(readSpreadsheet(await buildZip([{ name: 'hello.txt', data: 'hi' }]), 'notexcel.xlsx'), /not an Excel workbook/);
});
await test('the template is never mistaken for an input report', async () => {
  assert.throws(() => detectReport([{ name: 'x', rows: [['* STYLE', '* COLOR', '* SIZE', 'UPC NUMBER', '* QTY', '* MSRP']] }]), /Could not recognise/);
});

console.log('\nPerformance (full pipeline: read → match → write)');
{
  const { buildZip } = await import('../lib/zip.js');
  const esc = (v) => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const col = (i) => String.fromCharCode(65 + i);
  const xlsxFrom = (rows) => buildZip([
    { name: '[Content_Types].xml', data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>' },
    { name: 'xl/workbook.xml', data: '<workbook xmlns:r="r"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>' },
    { name: 'xl/_rels/workbook.xml.rels', data: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>' },
    { name: 'xl/worksheets/sheet1.xml', data: `<worksheet><sheetData>${rows.map((r, ri) => `<row r="${ri + 1}">${r.map((v, ci) => (typeof v === 'number' ? `<c r="${col(ci)}${ri + 1}"><v>${v}</v></c>` : `<c r="${col(ci)}${ri + 1}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`)).join('')}</row>`).join('')}</sheetData></worksheet>` },
  ]);
  const N = 5000;
  const upc = (i) => { const b = String(198932000000 + i * 10).slice(0, 11); let s = 0; for (let k = 0; k < 11; k++) s += +b[k] * (k % 2 ? 1 : 3); return b + ((10 - (s % 10)) % 10); };
  const ptRows = [PT_H, ...Array.from({ length: N }, (_, i) => ['1', 'SAKS -', '0008963250', 'ULLA JOHNSON', 1 + (i % 9), `S${i}`, 'RED', 'M', upc(i)])];
  const exRows = [EX_H, ...Array.from({ length: N }, (_, i) => [`S${i}`, 'Desc', 'RED', 'Red', 'M', upc(i), 100, '0008963250', 100])];
  const [ptX, exX] = await Promise.all([xlsxFrom(ptRows), xlsxFrom(exRows)]);
  const t1 = performance.now();
  const p = detectReport(await readSpreadsheet(ptX, 'pt.xlsx'));
  const e = detectReport(await readSpreadsheet(exX, 'ex.xlsx'));
  const d = buildLabelData(p, e, { today });
  const outBig = await buildWorkbook(template, { header, rows: d.rows });
  const ms = Math.round(performance.now() - t1);
  await test(`${N.toLocaleString()}-line order end to end in ${ms} ms (${(outBig.length / 1024).toFixed(0)} KiB output)`, () => {
    assert.equal(d.rows.length, N);
    assert.equal(d.stats.errors, 0, JSON.stringify(d.issues.slice(0, 3)));
    assert.ok(ms < 3000);
  });
}

const big = { header, rows: Array.from({ length: 20000 }, (_, i) => ({ ...data.rows[i % 3], style: `S${i}` })) };
await buildWorkbook(template, big); // warm-up (JIT)
const t0 = performance.now();
const bigOut = await buildWorkbook(template, big);
await test(`20,000-row workbook builds fast (${Math.round(performance.now() - t0)} ms, ${(bigOut.length / 1024).toFixed(0)} KiB)`, () => {
  assert.ok(performance.now() - t0 < 5000);
});

console.log(`\n${passed} passed${process.exitCode ? ', some FAILED' : ''}. Output: ${join(outDir, name)}`);
