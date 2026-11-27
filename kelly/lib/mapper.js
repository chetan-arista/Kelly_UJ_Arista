// Core business logic: detect the two source reports, map their columns,
// join them on UPC and produce the rows for the "EDI Ticket and Label Template".
//
// Field sources (output column  <-  source):
//   Company Name        <- Pick Ticket Inquiry : Division Name
//   Trading Partner     <- Pick Ticket Inquiry : Cust Name (trailing " -" removed)
//   PO#                 <- Export by UPC       : Customer PO
//   Date                <- today
//   * STYLE             <- Export by UPC       : Style
//   * COLOR             <- Export by UPC       : Color  (the code, e.g. TITLE — verified against the reference template)
//   * SIZE              <- Export by UPC       : Size
//   UPC NUMBER          <- Export by UPC       : UPC Code   (joined with Pick Ticket : UPC #)
//   * QTY               <- Pick Ticket Inquiry : PT Qty
//   * MSRP              <- Export by UPC       : MSRP in the Customer's Currency
//   Price After Savings, Savings %, *DEPT  <- left empty
//   STYLE DESCRIPTION   <- Export by UPC       : Style Description

export const REPORT = { PICK_TICKET: 'pickTicket', EXPORT_UPC: 'exportUpc' };

export const REPORT_LABEL = {
  [REPORT.PICK_TICKET]: 'Pick Ticket Inquiry',
  [REPORT.EXPORT_UPC]: 'Export by UPC',
};

/** Normalised header key: lower-case, apostrophes dropped, punctuation -> space. */
export function headerKey(h) {
  return String(h ?? '')
    .toLowerCase()
    .replace(/['’`]/g, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

const SCHEMAS = {
  [REPORT.PICK_TICKET]: {
    // required fields must all be found for the sheet to be recognised
    required: {
      upc: ['upc', 'upc code', 'upc no', 'upc number'],
      qty: ['pt qty', 'pick ticket qty', 'pt quantity'],
      division: ['division name', 'division'],
    },
    optional: {
      ptNo: ['pt', 'pt no', 'pick ticket'],
      custName: ['cust name', 'customer name'],
      custPo: ['customer po', 'cust po', 'po'],
      style: ['style'],
      styleDesc: ['style desc', 'style description'],
      color: ['color'],
      size: ['size'],
    },
  },
  [REPORT.EXPORT_UPC]: {
    required: {
      upc: ['upc code', 'upc', 'upc no', 'upc number'],
      style: ['style'],
      styleDesc: ['style description', 'style desc'],
      color: ['color'],
      size: ['size'],
      custPo: ['customer po', 'cust po'],
    },
    optional: {
      msrpCust: ['msrp in the customers currency', 'msrp in customers currency', 'msrp customer currency'],
      msrp: ['msrp'],
      bookedUnits: ['booked units'],
    },
    // at least one of these must be present
    oneOf: [['msrpCust', 'msrp']],
  },
};

const HEADER_SCAN_ROWS = 30;

function matchColumns(headerRow, schema) {
  const keys = headerRow.map(headerKey);
  const find = (aliases) => {
    for (const a of aliases) {
      const i = keys.indexOf(a);
      if (i !== -1) return i;
    }
    return -1;
  };
  const cols = {};
  const missing = [];
  for (const [field, aliases] of Object.entries(schema.required)) {
    cols[field] = find(aliases);
    if (cols[field] === -1) missing.push(aliases[0]);
  }
  for (const [field, aliases] of Object.entries(schema.optional)) cols[field] = find(aliases);
  for (const group of schema.oneOf || []) {
    if (group.every((f) => cols[f] === -1)) missing.push(schema.optional[group[0]][0]);
  }
  return { cols, missing };
}

/**
 * Identifies which report a workbook is. Returns
 * { type, sheetName, headerRow, cols, rows } or throws with a helpful message.
 */
export function detectReport(sheets) {
  let best = null;
  for (const sheet of sheets) {
    const limit = Math.min(sheet.rows.length, HEADER_SCAN_ROWS);
    for (let r = 0; r < limit; r++) {
      const row = sheet.rows[r];
      if (!row || row.length < 3) continue;
      for (const type of [REPORT.PICK_TICKET, REPORT.EXPORT_UPC]) {
        const { cols, missing } = matchColumns(row, SCHEMAS[type]);
        if (!missing.length) {
          return { type, sheetName: sheet.name, headerRow: r, cols, rows: sheet.rows };
        }
        const score = Object.keys(SCHEMAS[type].required).length - missing.length;
        if (!best || score > best.score) best = { type, score, missing };
      }
    }
  }
  const hint = best && best.score >= 2
    ? ` It looks like "${REPORT_LABEL[best.type]}" but is missing column(s): ${best.missing.join(', ')}.`
    : '';
  throw new Error(`Could not recognise this file as a Pick Ticket Inquiry or Export by UPC report.${hint}`);
}

// ---------------------------------------------------------------- value helpers

export function text(v) {
  if (v == null) return '';
  if (typeof v === 'number') {
    if (Number.isInteger(v)) return BigInt(v).toString(); // no exponent / ".0"
    return String(v);
  }
  return String(v).replace(/\s+/g, ' ').trim();
}

/** Parses a number from a cell; tolerates "$1,250.00", "250 ", etc. Returns null if not numeric. */
export function num(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const s = String(v).replace(/[$,\s]/g, '').replace(/^\((.*)\)$/, '-$1');
  if (!/^-?\d*\.?\d+(e[+-]?\d+)?$/i.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

/**
 * Normalises a UPC cell. Returns { display, key } or null when the cell is not a UPC
 * (blank, "*** TOTAL ***", etc). key ignores leading zeros so "012345..." matches 12345....
 */
export function parseUpc(v) {
  let s;
  if (typeof v === 'number') {
    if (!Number.isFinite(v) || v <= 0) return null;
    s = BigInt(Math.round(v)).toString();
    if (s.length < 12) s = s.padStart(12, '0'); // leading zeros lost by numeric storage
  } else {
    s = String(v ?? '').trim().replace(/^'/, '').replace(/[\s-]/g, '');
    if (/^\d+(\.\d+)?e\+?\d+$/i.test(s)) s = BigInt(Math.round(Number(s))).toString().padStart(12, '0');
    else if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
  }
  if (!/^\d{6,14}$/.test(s)) return null;
  const key = s.replace(/^0+/, '') || '0';
  return { display: s, key };
}

/** GS1 check digit validation for UPC-A / EAN-13 / GTIN-14 / EAN-8. */
export function validCheckDigit(digits) {
  if (![8, 12, 13, 14].includes(digits.length)) return false;
  let sum = 0;
  for (let i = digits.length - 2, w = 3; i >= 0; i--, w = w === 3 ? 1 : 3) sum += (digits.charCodeAt(i) - 48) * w;
  return (10 - (sum % 10)) % 10 === digits.charCodeAt(digits.length - 1) - 48;
}

const stripLeadingZeros = (s) => s.replace(/^0+/, '');
const sameLoose = (a, b) => headerKey(a) === headerKey(b);

/** "SAKS GLOBAL - SAKS9502 -"  ->  "SAKS GLOBAL - SAKS9502" */
export function cleanPartnerName(s) {
  return text(s).replace(/[\s\-–—,;:]+$/, '').trim();
}

/** Days since 1899-12-30 (Excel serial date, 1900 date system). */
export function excelDateSerial(d) {
  return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
}

function uniqueValues(list) {
  const counts = new Map();
  for (const v of list) if (v) counts.set(v, (counts.get(v) || 0) + 1);
  return [...counts.entries()].sort((a, b) => b[1] - a[1]).map(([v]) => v);
}

// ---------------------------------------------------------------- extraction

function extractPickTicket(report, issues) {
  const { rows, headerRow, cols } = report;
  const lines = [];
  const totalRows = []; // footer / subtotal rows: no UPC, numeric qty, nothing identifying
  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || !row.length) continue;
    const get = (f) => (cols[f] >= 0 ? row[cols[f]] : null);
    const upc = parseUpc(get('upc'));
    const qty = num(get('qty'));
    if (!upc) {
      // Footer total row: no UPC, numeric qty, and nothing identifying in it.
      if (qty != null && !text(get('style')) && !text(get('ptNo'))) totalRows.push(qty);
      else if (text(get('style')) || text(get('ptNo'))) {
        issues.push({ level: 'error', message: `Pick Ticket row ${r + 1}: missing or invalid UPC "${text(get('upc'))}" — line skipped.` });
      }
      continue;
    }
    lines.push({
      rowNumber: r + 1,
      upc,
      qty,
      rawQty: text(get('qty')),
      ptNo: text(get('ptNo')),
      division: text(get('division')),
      custName: text(get('custName')),
      custPo: text(get('custPo')),
      style: text(get('style')),
      styleDesc: text(get('styleDesc')),
      color: text(get('color')),
      size: text(get('size')),
    });
  }
  return { lines, totalRows };
}

function extractExport(report) {
  const { rows, headerRow, cols } = report;
  const byKey = new Map();
  const order = [];
  const duplicates = [];
  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || !row.length) continue;
    const get = (f) => (cols[f] >= 0 ? row[cols[f]] : null);
    const upc = parseUpc(get('upc'));
    if (!upc) continue; // blank / "*** TOTAL ***" rows
    const msrpCell = cols.msrpCust >= 0 ? get('msrpCust') : get('msrp');
    const item = {
      rowNumber: r + 1,
      upc,
      style: text(get('style')),
      styleDesc: text(get('styleDesc')),
      color: text(get('color')),
      size: text(get('size')),
      msrp: num(msrpCell),
      rawMsrp: text(msrpCell),
      custPo: text(get('custPo')),
    };
    if (byKey.has(upc.key)) duplicates.push(item);
    else { byKey.set(upc.key, item); order.push(item); }
  }
  return { byKey, order, duplicates };
}

// ---------------------------------------------------------------- build

/**
 * @param {object} pickTicket  result of detectReport() for the Pick Ticket Inquiry
 * @param {object} exportUpc   result of detectReport() for the Export by UPC
 * @param {object} options     { today: Date }
 * @returns {{ header, rows, issues, stats }}
 */
export function buildLabelData(pickTicket, exportUpc, options = {}) {
  const today = options.today || new Date();
  const issues = [];

  if (exportUpc.cols.msrpCust < 0) {
    issues.push({ level: 'warning', message: 'Export by UPC has no "MSRP in the Customer\'s Currency" column — using "MSRP" instead.' });
  }

  const pt = extractPickTicket(pickTicket, issues);
  const ex = extractExport(exportUpc);

  if (!pt.lines.length) issues.push({ level: 'error', message: 'Pick Ticket Inquiry contains no item lines with a UPC.' });
  if (!ex.order.length) issues.push({ level: 'error', message: 'Export by UPC contains no item lines with a UPC.' });

  for (const d of ex.duplicates) {
    const first = ex.byKey.get(d.upc.key);
    const conflict = first.msrp !== d.msrp || !sameLoose(first.style, d.style) || !sameLoose(first.size, d.size) || !sameLoose(first.color, d.color);
    issues.push({
      level: conflict ? 'warning' : 'info',
      message: `UPC ${d.upc.display} is listed more than once in Export by UPC (rows ${first.rowNumber} & ${d.rowNumber})${conflict ? ' with different values — the first row was used' : ''}.`,
    });
  }

  // One EDI sheet = one order (PO). If the two files are not for exactly the same single PO,
  // stop: nothing is built, and the user is told exactly what each file contains and what to do.
  const lines = pt.lines;
  const ptPoGroups = new Map(); // PO key -> { po, pts, lines, units }
  for (const l of lines) {
    if (!l.custPo) continue;
    const key = stripLeadingZeros(l.custPo);
    const g = ptPoGroups.get(key) || { po: l.custPo, pts: new Set(), lines: 0, units: 0 };
    if (l.custPo.length > g.po.length) g.po = l.custPo;
    if (l.ptNo) g.pts.add(l.ptNo);
    g.lines++; g.units += l.qty || 0;
    ptPoGroups.set(key, g);
  }
  const exPoGroups = new Map(); // PO key -> { po, lines }
  for (const i of ex.order) {
    if (!i.custPo) continue;
    const key = stripLeadingZeros(i.custPo);
    const g = exPoGroups.get(key) || { po: i.custPo, lines: 0 };
    if (i.custPo.length > g.po.length) g.po = i.custPo;
    g.lines++;
    exPoGroups.set(key, g);
  }
  if (ptPoGroups.size && exPoGroups.size) {
    const plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;
    const ptLine = (g) => `PO ${g.po}${g.pts.size ? ` (PT# ${[...g.pts].join(', ')})` : ''}: ${plural(g.lines, 'line')}, ${plural(g.units, 'unit')}`;
    const exList = [...exPoGroups.values()].map((g) => g.po).join(', ');
    let blocked = null;
    if (ptPoGroups.size > 1) {
      const pos = [...ptPoGroups.values()];
      const match = pos.find((g) => exPoGroups.has(stripLeadingZeros(g.po)));
      blocked = {
        title: `The Pick Ticket Inquiry has ${pos.length} different POs`,
        lines: [
          ...pos.map((g) => `Pick Ticket Inquiry ${ptLine(g)}`),
          `Export by UPC: PO ${exList}`,
        ],
        fix: `Kelly makes one sheet per PO. Export the Pick Ticket Inquiry for ${match ? `PO ${match.po} only` : 'one PO only'}, the same PO as the Export by UPC, then load both files again.`,
      };
    } else {
      const g = [...ptPoGroups.values()][0];
      if (!exPoGroups.has(stripLeadingZeros(g.po))) {
        blocked = {
          title: 'These two files are for different orders',
          lines: [`Pick Ticket Inquiry ${ptLine(g)}`, `Export by UPC: PO ${exList}`],
          fix: `Load the Export by UPC for PO ${g.po}, or the Pick Ticket Inquiry for PO ${exList}, so both files are for the same PO.`,
        };
      }
    }
    if (blocked) {
      return {
        header: { company: '', tradingPartner: '', po: '', date: today },
        rows: [],
        issues: [{ level: 'error', message: `${blocked.title}. ${blocked.lines.join('. ')}. ${blocked.fix}` }],
        stats: { lines: 0, units: 0, reportedTotal: null, totalCheck: null, notPicked: 0, errors: 1, warnings: 0 },
        blocked,
      };
    }
  }

  // Aggregate pick-ticket lines per UPC (first-appearance order).
  const grouped = new Map();
  for (const line of lines) {
    const g = grouped.get(line.upc.key);
    if (g) g.push(line); else grouped.set(line.upc.key, [line]);
  }

  const rows = [];
  for (const [key, lines] of grouped) {
    const first = lines[0];
    const src = ex.byKey.get(key);
    const notes = [];
    let status = 'ok';
    const flag = (level, msg) => {
      notes.push(msg);
      if (level === 'error') status = 'error';
      else if (level === 'warning' && status === 'ok') status = 'warning';
      issues.push({ level, message: `UPC ${first.upc.display}: ${msg}` });
    };

    // Quantity
    let qty = 0;
    let qtyValid = true;
    for (const l of lines) {
      if (l.qty == null) { qtyValid = false; flag('error', `PT Qty "${l.rawQty}" on pick ticket row ${l.rowNumber} is not a number.`); }
      else qty += l.qty;
    }
    if (lines.length > 1) {
      const pts = [...new Set(lines.map((l) => l.ptNo).filter(Boolean))];
      flag('warning', `appears on ${lines.length} pick ticket lines (rows ${lines.map((l) => l.rowNumber).join(', ')}${pts.length ? `; PT# ${pts.join(', ')}` : ''}) — quantities were added together (${qty}).`);
    }
    if (qtyValid && qty <= 0) flag('warning', `quantity is ${qty}.`);
    if (qtyValid && !Number.isInteger(qty)) flag('warning', `quantity ${qty} is not a whole number.`);

    let style; let color; let size; let styleDesc; let msrp; let upcDisplay;
    if (src) {
      style = src.style;
      color = src.color;
      size = src.size;
      styleDesc = src.styleDesc;
      msrp = src.msrp;
      upcDisplay = src.upc.display;
      if (msrp == null) flag('error', `MSRP is missing or not a number ("${src.rawMsrp}") in Export by UPC row ${src.rowNumber}.`);
      // Cross-check the two reports against each other.
      if (first.style && !sameLoose(first.style, src.style)) flag('warning', `style differs between reports (Pick Ticket "${first.style}" vs Export "${src.style}"). Export value used.`);
      if (first.size && !sameLoose(first.size, src.size)) flag('warning', `size differs between reports (Pick Ticket "${first.size}" vs Export "${src.size}"). Export value used.`);
      if (first.color && !sameLoose(first.color, src.color)) flag('warning', `color differs between reports (Pick Ticket "${first.color}" vs Export "${src.color}"). Export value used.`);
    } else {
      // Not on the order export: fall back to pick-ticket item data, MSRP unknown.
      style = first.style;
      color = first.color;
      size = first.size;
      styleDesc = first.styleDesc;
      msrp = null;
      upcDisplay = first.upc.display;
      flag('error', 'not found in Export by UPC — MSRP could not be filled (style/color/size taken from the pick ticket).');
    }
    if (!validCheckDigit(upcDisplay)) flag('warning', 'UPC check digit is not valid — please double-check this barcode.');

    rows.push({
      style, color, size, upc: upcDisplay,
      qty: qtyValid ? qty : null,
      msrp,
      priceAfterSavings: '', savingsPct: '', dept: '',
      styleDesc,
      status, notes,
    });
  }

  // Order lines that were not picked.
  const notPicked = ex.order.filter((i) => !grouped.has(i.upc.key));
  if (notPicked.length) {
    issues.push({
      level: 'info',
      message: `${notPicked.length} UPC(s) on Export by UPC are not on the pick ticket and were not included: ${notPicked.slice(0, 8).map((i) => i.upc.display).join(', ')}${notPicked.length > 8 ? '…' : ''}.`,
    });
  }

  // Header values
  const divisions = uniqueValues(lines.map((l) => l.division));
  const partners = uniqueValues(lines.map((l) => cleanPartnerName(l.custName)));
  const exportPos = uniqueValues(ex.order.map((i) => i.custPo));
  const ptPos = uniqueValues(lines.map((l) => l.custPo));

  if (divisions.length > 1) issues.push({ level: 'warning', message: `Pick Ticket has more than one Division Name (${divisions.join(', ')}). Using "${divisions[0]}".` });
  if (partners.length > 1) issues.push({ level: 'warning', message: `Pick Ticket has more than one customer (${partners.join(', ')}). Using "${partners[0]}".` });
  if (exportPos.length > 1 && !ptPos.length) issues.push({ level: 'warning', message: `Export by UPC has more than one Customer PO (${exportPos.join(', ')}). Using "${exportPos[0]}".` });
  if (exportPos.length > 1 && ptPos.length) issues.push({ level: 'info', message: `Export by UPC lists several POs (${exportPos.join(', ')}); only the pick ticket's PO ${ptPos[0]} is used.` });
  if (!divisions.length) issues.push({ level: 'error', message: 'Division Name (Company Name) is empty in the Pick Ticket Inquiry.' });
  if (!exportPos.length) issues.push({ level: 'error', message: 'Customer PO is empty in Export by UPC.' });

  // The sheet's PO is the pick ticket's (single, already checked against the export). Prefer the
  // longest spelling so leading zeros lost by one report are kept.
  let po = exportPos[0] || '';
  if (ptPos.length) {
    const key = stripLeadingZeros(ptPos[0]);
    po = [ptPos[0], ...exportPos.filter((p) => stripLeadingZeros(p) === key)].sort((a, b) => b.length - a.length)[0];
  }

  const units = rows.reduce((s, r) => s + (r.qty || 0), 0);
  // The total row(s) describe the whole pick-ticket file: check them against every line in it.
  const fileUnits = pt.lines.reduce((s, l) => s + (l.qty || 0), 0);
  // The report may end with one grand total, or carry a subtotal per pick ticket (or both).
  let reportedTotal = null;
  let totalCheck = null;
  if (pt.totalRows.length) {
    const eq = (a, b) => Math.abs(a - b) < 1e-9;
    const grand = pt.totalRows[pt.totalRows.length - 1];
    const sumAll = pt.totalRows.reduce((a, b) => a + b, 0);
    const sumSubs = sumAll - grand;
    reportedTotal = grand;
    if (pt.totalRows.some((t) => eq(t, fileUnits)) || eq(sumAll, fileUnits) || (pt.totalRows.length > 1 && eq(sumSubs, fileUnits))) {
      totalCheck = 'ok';
    } else {
      totalCheck = 'fail';
      issues.push({ level: 'error', message: `Total check failed: the pick ticket's total row says ${grand} units but its item lines add up to ${fileUnits}.` });
    }
  }

  const order = { error: 0, warning: 1, info: 2 };
  issues.sort((a, b) => order[a.level] - order[b.level]);

  return {
    header: {
      company: divisions[0] || '',
      tradingPartner: partners[0] || '',
      po,
      date: today,
    },
    rows,
    issues,
    stats: {
      lines: rows.length,
      units,
      reportedTotal,
      totalCheck,
      fileUnits,
      notPicked: notPicked.length,
      errors: issues.filter((i) => i.level === 'error').length,
      warnings: issues.filter((i) => i.level === 'warning').length,
    },
  };
}
