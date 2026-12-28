// Reads and edits one worksheet inside an .xlsx without rebuilding the workbook, so in-cell images,
// comments, styles and every other sheet survive. Only that sheet's XML (and its table range) change.
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { columnLetter, parseAddress } from './public/logic.js';

const unescape = (s) => s
  .replace(/&(lt|gt|quot|apos|amp|#(\d+)|#x([0-9a-f]+));/gi, (m, name, dec, hex) =>
    dec ? String.fromCodePoint(Number(dec)) : hex ? String.fromCodePoint(parseInt(hex, 16)) : { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[name])
  .replace(/_x([0-9A-F]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
const escape = (s) => s
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
  .replace(/_x(?=[0-9A-Fa-f]{4}_)/g, '_x005F_x')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const attr = (tag, name) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1];
const textOf = (xml) => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => unescape(m[1])).join('');

const ROW = /<row(?=[\s>/])[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;
const CELL = /<c(?=[\s/>])[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;

function relTarget(files, from, predicate) {
  const slash = from.lastIndexOf('/');
  const rels = strFromU8(files[`${from.slice(0, slash)}/_rels/${from.slice(slash + 1)}.rels`]);
  return (rels.match(/<Relationship\b[^>]*>/g) ?? []).filter(predicate)
    .map((r) => new URL(attr(r, 'Target'), `file:///${from}`).pathname.slice(1));
}

function open(buffer, sheetName, tableName) {
  const files = unzipSync(new Uint8Array(buffer));
  const workbook = strFromU8(files['xl/workbook.xml']);
  const sheetTag = (workbook.match(/<sheet\b[^>]*>/g) ?? []).find((t) => unescape(attr(t, 'name') ?? '') === sheetName);
  if (!sheetTag) throw new Error(`The workbook has no worksheet named "${sheetName}".`);
  const [sheetPath] = relTarget(files, 'xl/workbook.xml', (r) => attr(r, 'Id') === attr(sheetTag, 'r:id'));
  const tables = relTarget(files, sheetPath, (r) => attr(r, 'Type').endsWith('/table'))
    .map((path) => ({ path, xml: strFromU8(files[path]) }))
    .filter((t) => !tableName || attr(/<table\b[^>]*>/.exec(t.xml)[0], 'name') === tableName);
  if (tables.length !== 1) throw new Error(`Expected one Excel table on "${sheetName}", found ${tables.length}.`);
  const table = tables[0];
  const ref = attr(/<table\b[^>]*>/.exec(table.xml)[0], 'ref');
  const start = parseAddress(ref.split(':')[0]);
  const end = parseAddress(ref.split(':')[1]);
  return { files, sheetPath, sheet: strFromU8(files[sheetPath]), table, ref, start, end };
}

function readCell(xml, shared) {
  const head = /^<c[^>]*?\/?>/.exec(xml)[0];
  const t = attr(head, 't');
  const v = /<v>([\s\S]*?)<\/v>/.exec(xml)?.[1];
  const f = /<f\b[^>]*?(?:\/>|>([\s\S]*?)<\/f>)/.exec(xml);
  let value = '';
  let type = 'Empty';
  if (t === 'inlineStr') [value, type] = [textOf(xml), 'String'];
  else if (v !== undefined) {
    if (t === 's') [value, type] = [shared[Number(v)], 'String'];
    else if (t === 'str') [value, type] = [unescape(v), 'String'];
    else if (t === 'e') [value, type] = [unescape(v), 'Error'];
    else if (t === 'b') [value, type] = [v === '1', 'Boolean'];
    else [value, type] = [Number(v), 'Double'];
  }
  if (attr(head, 'vm')) type = 'RichValue'; // in-cell image or linked data
  return { value, type, formula: f ? `=${unescape(f[1] ?? '')}` : value };
}

function rowsOf(sheet) {
  const rows = new Map();
  for (const [xml] of sheet.matchAll(ROW)) rows.set(Number(attr(/^<row[^>]*>/.exec(xml)[0], 'r')), xml);
  return rows;
}
const cellsOf = (rowXml) => new Map((rowXml.match(CELL) ?? []).map((c) => [parseAddress(attr(/^<c[^>]*>/.exec(c)[0], 'r')).column, c]));

/** Returns the table's address, values, formulas and value types (header row first). */
export function readTable(buffer, sheetName, tableName) {
  const book = open(buffer, sheetName, tableName);
  const sst = book.files['xl/sharedStrings.xml'];
  const shared = sst ? (strFromU8(sst).match(/<si>[\s\S]*?<\/si>|<si\/>/g) ?? []).map(textOf) : [];
  const rows = rowsOf(book.sheet);
  const out = { address: `'${sheetName}'!${book.ref}`, values: [], formulas: [], valueTypes: [] };
  for (let r = book.start.row; r <= book.end.row; r++) {
    const cells = cellsOf(rows.get(r) ?? '');
    const line = [];
    for (let c = book.start.column; c <= book.end.column; c++) line.push(cells.has(c) ? readCell(cells.get(c), shared) : { value: '', type: 'Empty', formula: '' });
    out.values.push(line.map((x) => x.value));
    out.formulas.push(line.map((x) => x.formula));
    out.valueTypes.push(line.map((x) => x.type));
  }
  return out;
}

function makeCell(reference, style, value) {
  const s = style ? ` s="${style}"` : '';
  if (value === '') return `<c r="${reference}"${s}/>`;
  if (typeof value === 'number') return `<c r="${reference}"${s}><v>${value}</v></c>`;
  // A leading apostrophe only means "keep as text"; Excel does not store it as part of the value.
  const text = String(value).replace(/^'(?=[=+\-@])/, '');
  return `<c r="${reference}"${s} t="inlineStr"><is><t xml:space="preserve">${escape(text)}</t></is></c>`;
}

/** values: one entry per table column; null leaves that cell exactly as it is. */
function writeRow(book, rowNumber, values, styleRow) {
  const rows = rowsOf(book.sheet);
  const existing = rows.get(rowNumber);
  const cells = cellsOf(existing ?? '');
  const styles = cellsOf(rows.get(styleRow) ?? '');
  values.forEach((value, i) => {
    if (value === null) return;
    const column = book.start.column + i;
    const old = cells.get(column);
    if (old && /<f\b|\svm="/.test(old)) throw new Error('Refusing to overwrite a formula or in-cell image.');
    const source = old ?? styles.get(column);
    cells.set(column, makeCell(`${columnLetter(column)}${rowNumber}`, source && attr(/^<c[^>]*>/.exec(source)[0], 's'), value));
  });
  const open = existing ? /^<row[^>]*?(?=\/?>)/.exec(existing)[0] : `<row r="${rowNumber}"`;
  const body = [...cells].sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('');
  const xml = `${open.replace(/\sspans="[^"]*"/, '')}>${body}</row>`;
  if (existing) book.sheet = book.sheet.replace(existing, () => xml);
  else {
    const next = [...rows.keys()].find((n) => n > rowNumber);
    const before = next ? rows.get(next) : '</sheetData>';
    book.sheet = book.sheet.replace(before, () => xml + before);
  }
}

function save(book) {
  book.files[book.sheetPath] = strToU8(book.sheet);
  return Buffer.from(zipSync(book.files, { level: 6 }));
}

const width = (book) => book.end.column - book.start.column + 1;

export function updateRow(buffer, sheetName, tableName, rowNumber, values) {
  const book = open(buffer, sheetName, tableName);
  if (!(rowNumber > book.start.row && rowNumber <= book.end.row) || values.length !== width(book)) throw new Error('Row is outside the table.');
  writeRow(book, rowNumber, values, rowNumber);
  return save(book);
}

export function addRow(buffer, sheetName, tableName, values) {
  const book = open(buffer, sheetName, tableName);
  if (values.length !== width(book)) throw new Error('Column count does not match the table.');
  if (/totalsRowCount="[1-9]/.test(book.table.xml)) throw new Error('The table has a totals row; remove it before adding records.');
  const rowNumber = book.end.row + 1;
  const below = cellsOf(rowsOf(book.sheet).get(rowNumber) ?? '');
  for (let c = book.start.column; c <= book.end.column; c++) {
    if (/<v>|<is>|<f\b/.test(below.get(c) ?? '')) throw new Error(`Excel row ${rowNumber}, directly below the table, is not empty.`);
  }
  writeRow(book, rowNumber, values.map((v) => v ?? ''), book.end.row);
  const ref = `${book.ref.split(':')[0]}:${columnLetter(book.end.column)}${rowNumber}`;
  book.files[book.table.path] = strToU8(book.table.xml.replaceAll(`ref="${book.ref}"`, `ref="${ref}"`));
  book.sheet = book.sheet.replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)(\d+)"\/>/, (m, a, col, row) => `<dimension ref="${a}:${col}${Math.max(Number(row), rowNumber)}"/>`);
  return save(book);
}
