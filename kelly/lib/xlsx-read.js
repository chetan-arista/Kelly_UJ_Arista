// Fast spreadsheet reader: .xlsx (via native zip inflate + streaming regex scan) and .csv.
// Returns plain 2-D arrays of cell values (string | number | boolean | null).

import { openZip, ZipError } from './zip.js';

export class ReadError extends Error {}

const XML_ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

export function decodeXml(s) {
  if (s.indexOf('&') !== -1) {
    s = s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e) => {
      if (e[0] === '#') {
        const cp = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
        return Number.isFinite(cp) ? String.fromCodePoint(cp) : m;
      }
      return XML_ENTITIES[e] ?? m;
    });
  }
  // Excel escapes control characters as _xHHHH_
  if (s.indexOf('_x') !== -1) {
    s = s.replace(/_x([0-9a-fA-F]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
  }
  return s;
}

/** Concatenates all <t> runs of a string item, ignoring phonetic (<rPh>) runs. */
function richText(xml) {
  if (xml.indexOf('<rPh') !== -1) xml = xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
  let out = '';
  const re = /<(?:\w+:)?t\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?t>)/g;
  let m;
  while ((m = re.exec(xml))) if (m[1]) out += m[1];
  return decodeXml(out);
}

function parseSharedStrings(xml) {
  if (!xml) return [];
  const out = [];
  const re = /<(?:\w+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g;
  let m;
  while ((m = re.exec(xml))) out.push(m[1] ? richText(m[1]) : '');
  return out;
}

function colIndex(ref) {
  let n = 0;
  for (let i = 0; i < ref.length; i++) {
    const c = ref.charCodeAt(i);
    if (c < 65 || c > 90) break;
    n = n * 26 + (c - 64);
  }
  return n - 1;
}

function attr(attrs, name) {
  const m = new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(attrs);
  return m ? m[1] : null;
}

function parseSheet(xml, sst) {
  const rows = [];
  const rowRe = /<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g;
  const cellRe = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
  let rm;
  let nextRow = 0;
  while ((rm = rowRe.exec(xml))) {
    const rAttr = attr(rm[1], 'r');
    const rowIdx = rAttr ? parseInt(rAttr, 10) - 1 : nextRow;
    nextRow = rowIdx + 1;
    const row = [];
    if (rm[2]) {
      let cm;
      let nextCol = 0;
      cellRe.lastIndex = 0;
      while ((cm = cellRe.exec(rm[2]))) {
        const ref = attr(cm[1], 'r');
        const col = ref ? colIndex(ref) : nextCol;
        nextCol = col + 1;
        const body = cm[2];
        if (!body) continue;
        const t = attr(cm[1], 't');
        let value = null;
        if (t === 'inlineStr') {
          const is = /<(?:\w+:)?is\b[^>]*>([\s\S]*?)<\/(?:\w+:)?is>/.exec(body);
          value = is ? richText(is[1]) : '';
        } else {
          const v = /<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body);
          if (!v) continue;
          const raw = v[1];
          if (t === 's') value = sst[parseInt(raw, 10)] ?? '';
          else if (t === 'str' || t === 'e') value = decodeXml(raw);
          else if (t === 'b') value = raw === '1';
          else {
            const n = Number(raw);
            value = Number.isFinite(n) ? n : decodeXml(raw);
          }
        }
        row[col] = value;
      }
    }
    rows[rowIdx] = row;
  }
  // Densify (holes -> empty arrays / nulls) so consumers can iterate safely.
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i] || [];
    for (let j = 0; j < r.length; j++) if (r[j] === undefined) r[j] = null;
    rows[i] = r;
  }
  return rows;
}

function resolvePath(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/');
  parts.pop();
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

async function readXlsx(buffer) {
  let zip;
  try {
    zip = openZip(buffer);
  } catch (e) {
    throw new ReadError(e instanceof ZipError ? e.message : 'Could not open the workbook.');
  }
  const wbXml = await zip.text('xl/workbook.xml');
  if (!wbXml) throw new ReadError('This file is not an Excel workbook (xl/workbook.xml missing).');
  const relsXml = (await zip.text('xl/_rels/workbook.xml.rels')) || '';
  const rels = new Map();
  for (const m of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    rels.set(attr(m[1], 'Id'), attr(m[1], 'Target'));
  }
  let sstPath = 'xl/sharedStrings.xml';
  for (const m of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    if (/sharedStrings$/.test(attr(m[1], 'Type') || '')) sstPath = resolvePath('xl/workbook.xml', attr(m[1], 'Target'));
  }
  const sst = parseSharedStrings(await zip.text(sstPath));

  const sheets = [];
  for (const m of wbXml.matchAll(/<(?:\w+:)?sheet\b([^>]*)\/?>/g)) {
    const name = decodeXml(attr(m[1], 'name') || 'Sheet');
    const rid = attr(m[1], 'r:id') || attr(m[1], 'id');
    const target = rels.get(rid);
    if (!target) continue;
    const path = resolvePath('xl/workbook.xml', target);
    const xml = await zip.text(path);
    if (xml) sheets.push({ name, rows: parseSheet(xml, sst) });
  }
  if (!sheets.length) throw new ReadError('The workbook contains no readable worksheets.');
  return sheets;
}

/** RFC-4180 CSV with delimiter auto-detection (comma, tab, semicolon). */
export function parseCsv(text) {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const firstLine = text.slice(0, text.indexOf('\n') >>> 0);
  const delim = [',', '\t', ';'].reduce((best, d) =>
    firstLine.split(d).length > firstLine.split(best).length ? d : best, ',');
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else quoted = false;
      } else field += ch;
    } else if (ch === '"' && field === '') quoted = true;
    else if (ch === delim) { row.push(field); field = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = '';
    } else field += ch;
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows;
}

/**
 * Reads a File/Blob/ArrayBuffer and returns [{ name, rows }] for every worksheet.
 */
export async function readSpreadsheet(input, fileName = '') {
  const buffer = input instanceof ArrayBuffer ? input
    : ArrayBuffer.isView(input) ? input.buffer.slice(input.byteOffset, input.byteOffset + input.byteLength)
    : await input.arrayBuffer();
  const head = new Uint8Array(buffer, 0, Math.min(8, buffer.byteLength));

  if (head[0] === 0x50 && head[1] === 0x4b) return readXlsx(buffer); // "PK" zip
  if (head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0) {
    throw new ReadError('This is an old-format .xls file. Open it in Excel and use "Save As → Excel Workbook (.xlsx)", then try again.');
  }
  const text = new TextDecoder('utf-8').decode(buffer);
  if (/^\s*</.test(text)) {
    throw new ReadError('This file is HTML/XML disguised as a spreadsheet. Open it in Excel and "Save As → Excel Workbook (.xlsx)".');
  }
  if (/\.(csv|txt|tsv)$/i.test(fileName) || text.includes(',') || text.includes('\t')) {
    return [{ name: fileName || 'CSV', rows: parseCsv(text) }];
  }
  throw new ReadError('Unsupported file type. Please use .xlsx or .csv.');
}
