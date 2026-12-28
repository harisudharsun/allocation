// Pure data rules (no DOM, no network).

/** Display/compare form of a cell: the sheet uses non-breaking spaces as blanks and has stray trailing spaces. */
export const clean = (v) => String(v ?? '').replace(/\u00a0/g, ' ').trim();
const key = (v) => clean(v).replace(/\s+/g, ' ').toLowerCase();

export function columnLetter(n) { // 1 -> A, 27 -> AA
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

export function parseAddress(address) {
  const m = /!?\$?([A-Z]+)\$?(\d+)(?::\$?[A-Z]+\$?\d+)?$/.exec(address);
  if (!m) throw new Error(`Unrecognised range address: ${address}`);
  const column = [...m[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  return { column, row: Number(m[2]) };
}

const WRITABLE_TYPES = ['String', 'Double', 'Integer', 'Boolean', 'Empty', 'Error'];

/** Turns a table range into headers + records. */
export function parseTable(range) {
  const start = parseAddress(range.address);
  const headers = range.values[0].map(String);
  const records = [];
  range.values.slice(1).forEach((values, i) => {
    if (values.every((v) => clean(v) === '')) return;
    // Formulas, in-cell images and other rich values must never be overwritten.
    const locked = values.map((v, c) =>
      String(range.formulas?.[i + 1]?.[c] ?? '').startsWith('=') ||
      v === '#VALUE!' ||
      !WRITABLE_TYPES.includes(range.valueTypes?.[i + 1]?.[c] ?? 'String'));
    records.push({ rowNumber: start.row + i + 1, values, locked });
  });
  return { headers, records, startColumn: start.column };
}

export const columnIndex = (headers, name) => headers.findIndex((h) => key(h) === key(name));

export function distinctValues(records, index) {
  const seen = new Map();
  for (const r of records) {
    const v = clean(r.values[index]);
    if (v && !r.locked[index] && !seen.has(key(v))) seen.set(key(v), v);
  }
  return [...seen.values()].sort((a, b) => a.localeCompare(b));
}

const SERVICE_TIERS = ['Platinum', 'Gold', 'Silver', 'Bronze', 'Copper'];

/**
 * form: array of strings, one per column. original: the record being edited, or null for a new one.
 * Returns { errors: {columnIndex: message}, warnings: [message] }.
 */
export function validate(headers, records, form, original, config) {
  const errors = {};
  const warnings = [];
  const changed = (i) => !original || clean(form[i]) !== clean(original.values[i]);
  const others = records.filter((r) => r.rowNumber !== original?.rowNumber);

  for (const name of config.requiredFields) {
    const i = columnIndex(headers, name);
    // Older rows with gaps stay editable; a required value just cannot be removed.
    if (i >= 0 && !original?.locked[i] && !clean(form[i]) && changed(i)) errors[i] = `${clean(headers[i])} is required.`;
  }
  form.forEach((v, i) => {
    if (!changed(i)) return;
    if (clean(v).startsWith('=')) errors[i] = 'Formulas are not allowed.';
    else if (clean(v).length > 32767) errors[i] = 'Text is too long for an Excel cell.';
  });

  const u = columnIndex(headers, config.uniqueField);
  if (u >= 0 && clean(form[u]) && changed(u)) {
    const hit = others.find((r) => key(r.values[u]) === key(form[u]));
    if (hit) errors[u] = `"${clean(form[u])}" already exists (Excel row ${hit.rowNumber}).`;
  }
  const d = columnIndex(headers, config.warnDuplicateField);
  if (d >= 0 && clean(form[d]) && changed(d)) {
    if (!/^\d+$/.test(clean(form[d]))) errors[d] = `${clean(headers[d])} must contain digits only.`;
    else {
      const hit = others.find((r) => clean(r.values[d]) === clean(form[d]));
      if (hit) warnings.push(`${clean(headers[d])} ${clean(form[d])} is already used by "${clean(hit.values[u])}" (Excel row ${hit.rowNumber}).`);
    }
  }
  const tier = columnIndex(headers, 'Client Service Classification');
  if (tier >= 0 && clean(form[tier]) && changed(tier)) {
    const allowed = [...SERVICE_TIERS, ...distinctValues(records, tier)];
    if (!allowed.some((a) => key(a) === key(form[tier]))) errors[tier] = `Choose one of: ${SERVICE_TIERS.join(', ')}.`;
  }
  return { errors, warnings };
}

/** Value to send to Excel. Digits become numbers; leading operators are kept as text, not evaluated. */
export function toCell(text) {
  const v = clean(text);
  if (/^(0|[1-9]\d{0,14})$/.test(v)) return Number(v);
  return /^[=+\-@]/.test(v) ? `'${v}` : v;
}

/** Only edited cells get a value; null means leave a cell exactly as it is. */
export function buildPatch(original, form) {
  const changes = [];
  const row = original.values.map((old, i) => {
    if (original.locked[i] || clean(form[i]) === clean(old)) return null;
    changes.push({ index: i, from: clean(old), to: clean(form[i]) });
    return toCell(form[i]);
  });
  return { row, changes };
}

const fingerprint = (r) => JSON.stringify(r.values.map(clean));

/**
 * Finds the row the user was editing in freshly loaded data, even if rows were inserted or sorted.
 * Returns null when it was changed or removed by someone else, or cannot be identified uniquely.
 */
export function findRow(records, original) {
  const print = fingerprint(original);
  const matches = records.filter((r) => fingerprint(r) === print);
  return matches.find((r) => r.rowNumber === original.rowNumber) ?? (matches.length === 1 ? matches[0] : null);
}

export function parseRecipients(text) {
  const valid = [];
  const invalid = [];
  for (const part of String(text).split(/[;,\n]/).map((s) => s.trim()).filter(Boolean)) {
    const address = (/<([^<>]*)>\s*$/.exec(part)?.[1] ?? part).trim();
    (/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(address) ? valid : invalid).push(address);
  }
  return { valid, invalid };
}

/** action: 'new' | 'update' */
export function buildEmail({ action, headers, values, changes = [], user, config, date = new Date() }) {
  const at = (name) => clean(values[columnIndex(headers, name)]);
  const account = at(config.uniqueField) || 'Unnamed account';
  const country = at('Country');
  const label = action === 'new' ? 'New account allocation' : 'Account allocation updated';
  const lines = ['Hello,', '', `${label} by ${user} on ${date.toLocaleDateString('en-GB', { dateStyle: 'long' })}.`, ''];
  if (action === 'update') {
    lines.push('What changed:');
    for (const c of changes) lines.push(`- ${clean(headers[c.index])}: ${c.from || '(blank)'} -> ${c.to || '(blank)'}`);
    lines.push('');
  }
  lines.push('Account details:');
  headers.forEach((h, i) => {
    const v = clean(values[i]);
    if (v && v !== '#VALUE!') lines.push(`- ${clean(h)}: ${v}`);
  });
  lines.push('', 'Regards,', user);
  return { subject: `${label}: ${account}${country ? ` (${country})` : ''}`, body: lines.join('\n') };
}
