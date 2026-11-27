// Fills the bundled "EDI Ticket and Label Template" workbook.
// Only the worksheet, shared strings, hyperlink rels and doc properties are rewritten;
// every other part (styles, theme, comments, print settings…) is copied byte-for-byte,
// so the output keeps the exact formatting of the original template.

import { openZip, buildZip } from './zip.js';
import { decodeXml } from './xlsx-read.js';
import { excelDateSerial } from './mapper.js';

const SHEET = 'xl/worksheets/sheet1.xml';
const SST = 'xl/sharedStrings.xml';
const SHEET_RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
const CORE = 'docProps/core.xml';

const FIRST_DATA_ROW = 8;

// Output columns, left to right (A..J) – must match the template's row 7 headings.
export const COLUMNS = [
  { col: 'A', key: 'style', label: '* STYLE', type: 'text' },
  { col: 'B', key: 'color', label: '* COLOR', type: 'text' },
  { col: 'C', key: 'size', label: '* SIZE', type: 'text' },
  { col: 'D', key: 'upc', label: 'UPC NUMBER', type: 'text' },
  { col: 'E', key: 'qty', label: '* QTY', type: 'number' },
  { col: 'F', key: 'msrp', label: '* MSRP', type: 'number' },
  { col: 'G', key: 'priceAfterSavings', label: 'Price After Savings', type: 'text' },
  { col: 'H', key: 'savingsPct', label: 'Savings %', type: 'text' },
  { col: 'I', key: 'styleDesc', label: 'STYLE DESCRIPTION', type: 'text' },
  { col: 'J', key: 'dept', label: '*DEPT', type: 'text' },
];

// Header cells (value cells next to the labels in rows 2-5).
const HEADER_CELLS = {
  company: 'B2',
  date: 'F2',
  tradingPartner: 'B3',
  contact: 'F3',
  po: 'B4',
  phone: 'F4',
  rush: 'B5',
  email: 'F5',
};

// Strip characters that are illegal in XML 1.0.
// eslint-disable-next-line no-control-regex
const INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

export function escapeXml(s) {
  return String(s)
    .replace(INVALID_XML, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

class SharedStrings {
  constructor(existingXml) {
    this.list = [];
    this.index = new Map();
    this.refs = 0;
    const re = /<si>([\s\S]*?)<\/si>/g;
    let m;
    while ((m = re.exec(existingXml || ''))) {
      const s = decodeXml(m[1].replace(/<[^>]+>/g, ''));
      this.index.set(s, this.list.length);
      this.list.push(s);
    }
  }

  add(s) {
    this.refs++;
    let i = this.index.get(s);
    if (i === undefined) {
      i = this.list.length;
      this.list.push(s);
      this.index.set(s, i);
    }
    return i;
  }

  toXml(templateRefs) {
    const items = this.list.map((s) => {
      const t = escapeXml(s);
      return s !== s.trim() || /\n/.test(s) ? `<si><t xml:space="preserve">${t}</t></si>` : `<si><t>${t}</t></si>`;
    }).join('');
    const count = templateRefs + this.refs;
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      + `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${count}" uniqueCount="${this.list.length}">${items}</sst>`;
  }
}

/** Replaces an existing (possibly empty) cell in the sheet XML, preserving its style. */
function setCell(xml, ref, build) {
  const re = new RegExp(`<c r="${ref}"([^>]*?)(?:/>|>[\\s\\S]*?</c>)`);
  const m = re.exec(xml);
  if (!m) throw new Error(`Template is missing cell ${ref}.`);
  const style = /\ss="(\d+)"/.exec(m[1]);
  const s = style ? ` s="${style[1]}"` : '';
  return xml.slice(0, m.index) + build(ref, s) + xml.slice(m.index + m[0].length);
}

const strCell = (sst, value) => (ref, s) => (value === '' || value == null
  ? `<c r="${ref}"${s}/>`
  : `<c r="${ref}"${s} t="s"><v>${sst.add(String(value))}</v></c>`);

const numCell = (value) => (ref, s) => (value == null || !Number.isFinite(value)
  ? `<c r="${ref}"${s}/>`
  : `<c r="${ref}"${s}><v>${value}</v></c>`);

function formatFileDate(d) {
  return `${d.getMonth() + 1}.${d.getDate()}.${d.getFullYear()}`;
}

/** "UPC REQ 0008963250 11.5.2026.xlsx" – same naming as the existing files. */
export function outputFileName(po, date) {
  const safePo = String(po || 'NO-PO').replace(/[\\/:*?"<>|]+/g, '-').trim();
  return `UPC REQ ${safePo} ${formatFileDate(date)}.xlsx`;
}

/**
 * @param {ArrayBuffer|Uint8Array} templateBuffer  bundled template.xlsx
 * @param {{ header: object, rows: object[] }} data
 * @returns {Promise<Uint8Array>} the .xlsx bytes
 */
export async function buildWorkbook(templateBuffer, data) {
  const zip = openZip(templateBuffer);
  let sheet = await zip.text(SHEET);
  const sst = new SharedStrings(await zip.text(SST));
  let rels = await zip.text(SHEET_RELS);
  let core = await zip.text(CORE);

  const templateRefs = (sheet.match(/t="s"/g) || []).length;
  const h = data.header;

  // ---- header block
  sheet = setCell(sheet, HEADER_CELLS.company, strCell(sst, h.company));
  sheet = setCell(sheet, HEADER_CELLS.date, numCell(h.date ? excelDateSerial(h.date) : null));
  sheet = setCell(sheet, HEADER_CELLS.tradingPartner, strCell(sst, h.tradingPartner));
  sheet = setCell(sheet, HEADER_CELLS.contact, strCell(sst, h.contact));
  sheet = setCell(sheet, HEADER_CELLS.po, strCell(sst, h.po));
  sheet = setCell(sheet, HEADER_CELLS.phone, strCell(sst, h.phone));
  sheet = setCell(sheet, HEADER_CELLS.rush, strCell(sst, h.rush));
  sheet = setCell(sheet, HEADER_CELLS.email, strCell(sst, h.email));

  // ---- e-mail hyperlink (F5)
  const firstEmail = String(h.email || '').split(/[,;\s]+/).find((e) => /@/.test(e));
  if (firstEmail) {
    rels = rels.replace(/(Target=")mailto:[^"]*(")/, `$1mailto:${escapeXml(firstEmail)}$2`);
    sheet = sheet.replace(/(<hyperlink ref="F5"[^>]*display=")[^"]*(")/, `$1${escapeXml(firstEmail)}$2`);
  } else {
    sheet = sheet.replace(/<hyperlinks>[\s\S]*?<\/hyperlinks>/, '');
    rels = rels.replace(/<Relationship [^>]*mailto:[^>]*\/>/, '');
  }

  // ---- data rows, styled from the template's prototype row 8
  const protoMatch = new RegExp(`<row r="${FIRST_DATA_ROW}"([^>]*)>([\\s\\S]*?)</row>`).exec(sheet);
  if (!protoMatch) throw new Error('Template is missing its prototype data row.');
  const rowAttrs = protoMatch[1].replace(/\s(ht|customHeight)="[^"]*"/g, '');
  const styleOf = {};
  for (const m of protoMatch[2].matchAll(/<c r="([A-Z]+)\d+"([^>]*?)\/?>/g)) {
    const s = /\ss="(\d+)"/.exec(m[2]);
    styleOf[m[1]] = s ? ` s="${s[1]}"` : '';
  }

  const parts = [];
  const rows = data.rows.length ? data.rows : [{}];
  rows.forEach((row, i) => {
    const r = FIRST_DATA_ROW + i;
    let cells = '';
    for (const c of COLUMNS) {
      const ref = `${c.col}${r}`;
      const s = styleOf[c.col];
      const v = row[c.key];
      const empty = v == null || v === '' || (c.type === 'number' && !Number.isFinite(v));
      if (empty) {
        if (s !== undefined) cells += `<c r="${ref}"${s}/>`; // keep column formatting
      } else if (c.type === 'number') {
        cells += `<c r="${ref}"${s ?? ''}><v>${v}</v></c>`;
      } else {
        cells += `<c r="${ref}"${s ?? ''} t="s"><v>${sst.add(String(v))}</v></c>`;
      }
    }
    parts.push(`<row r="${r}"${rowAttrs}>${cells}</row>`);
  });
  sheet = sheet.slice(0, protoMatch.index) + parts.join('') + sheet.slice(protoMatch.index + protoMatch[0].length);

  const lastRow = FIRST_DATA_ROW + rows.length - 1;
  sheet = sheet
    .replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:J${lastRow}"/>`)
    .replace(/(<ignoredError sqref=")[^"]*(")/, `$1J${FIRST_DATA_ROW}:J${lastRow} G${FIRST_DATA_ROW}:H${lastRow}$2`);

  // ---- document properties
  const iso = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
  core = core.replace(/(<dcterms:modified[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${iso}$2`);

  const replaced = new Map([
    [SHEET, sheet],
    [SST, sst.toXml(templateRefs)],
    [SHEET_RELS, rels],
    [CORE, core],
  ]);
  const files = zip.names().map((name) => (replaced.has(name)
    ? { name, data: replaced.get(name) }
    : { name, passthrough: zip.entry(name) }));
  return buildZip(files);
}
