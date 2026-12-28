import test from 'node:test';
import assert from 'node:assert/strict';
import * as L from '../public/logic.js';

const headers = ['Segment', 'Account Name', 'Location', 'MDM ID', 'Client Service Classification ', 'Country'];
const config = { requiredFields: ['Segment', 'Account Name'], uniqueField: 'Account Name', warnDuplicateField: 'MDM ID' };
const parsed = L.parseTable({
  address: "'2026 Account Allocation'!A1:F4",
  values: [headers, ['Pharma', 'Alpha', '#VALUE!', 111, 'Silver ', '\u00a0'], ['', '', '', '', '', ''], ['', 'Beta', 'Melbourne', 222, 'Gold', 'AU']],
});
const [alpha, beta] = parsed.records;
const form = (r, over = {}) => r.values.map((v, i) => over[i] ?? L.clean(v));

test('parses rows, skips blank ones, keeps Excel row numbers, locks images', () => {
  assert.deepEqual(parsed.records.map((r) => r.rowNumber), [2, 4]);
  assert.equal(alpha.locked[2], true);
  assert.equal(L.columnLetter(31), 'AE');
});
test('only edited cells are written', () => {
  const p = L.buildPatch(alpha, form(alpha, { 3: '333' }));
  assert.deepEqual(p.row, [null, null, null, 333, null, null]);
  assert.equal(L.buildPatch(alpha, form(alpha, { 2: 'x' })).changes.length, 0);
});
test('operators are stored as text, formulas rejected', () => {
  assert.equal(L.toCell('+1'), "'+1");
  assert.equal(L.toCell('007'), '007');
  assert.ok(L.validate(headers, parsed.records, ['Pharma', '=1+1', '', '', '', ''], null, config).errors[1]);
});
test('required, duplicate and format validation', () => {
  const add = (values) => L.validate(headers, parsed.records, values, null, config);
  assert.deepEqual(Object.keys(add(['', '', '', '', '', '']).errors), ['0', '1']);
  assert.match(add(['Pharma', ' ALPHA ', '', '', '', '']).errors[1], /already exists/);
  assert.ok(add(['Pharma', 'New', '', '12a', 'Diamond', '']).errors[3]);
  assert.ok(add(['Pharma', 'New', '', '', 'Diamond', '']).errors[4]);
  assert.equal(add(['Pharma', 'New', '', '222', 'Copper', '']).warnings.length, 1);
});
test('old rows with gaps stay editable', () => {
  assert.deepEqual(L.validate(headers, parsed.records, form(beta, { 5: 'NZ' }), beta, config).errors, {});
  assert.ok(L.validate(headers, parsed.records, form(alpha, { 0: '' }), alpha, config).errors[0]);
});
test('finds a moved row, refuses a changed one', () => {
  assert.equal(L.findRow([{ ...alpha, rowNumber: 9 }], alpha).rowNumber, 9);
  assert.equal(L.findRow([{ ...alpha, values: beta.values }], alpha), null);
});
test('recipients and email content', () => {
  assert.deepEqual(L.parseRecipients('A <a@x.com>; bad, b@y.org'), { valid: ['a@x.com', 'b@y.org'], invalid: ['bad'] });
  const mail = L.buildEmail({ action: 'update', headers, values: form(beta), changes: [{ index: 5, from: 'AU', to: 'NZ' }], user: 'Sam', config });
  assert.equal(mail.subject, 'Account allocation updated: Beta (AU)');
  assert.match(mail.body, /Country: AU -> NZ/);
});
