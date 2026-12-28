// Round-trips a temporary COPY of the real workbook; skipped when it is not present.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync } from 'node:fs';
import { unzipSync } from 'fflate';
import { readTable, updateRow, addRow } from '../xlsx.js';

const SHEET = '2026 Account Allocation';
const source = new URL('../Copy of Client Account Allocation_2026.xlsx', import.meta.url);

test('edits only the 2026 sheet and keeps everything else intact', { skip: !existsSync(source) }, () => {
  const original = readFileSync(source);
  const before = readTable(original, SHEET);
  const nulls = before.values[0].map(() => null);
  const text = 'Tést & <Co> "x"';
  const edited = updateRow(original, SHEET, '', 2, nulls.map((_, i) => (i === 7 ? text : null)));
  const added = addRow(edited, SHEET, '', nulls.map((_, i) => ({ 0: 'Pharma', 1: 'Zz New [AU]', 3: 123456, 9: "'+kept as text" })[i] ?? ''));
  const after = readTable(added, SHEET);

  assert.equal(after.values.length, before.values.length + 1);
  assert.equal(after.values[1][7], text);
  assert.deepEqual(after.values[1].filter((_, i) => i !== 7), before.values[1].filter((_, i) => i !== 7));
  assert.deepEqual(after.values.slice(2, -1), before.values.slice(2));
  assert.deepEqual([after.values.at(-1)[1], after.values.at(-1)[3], after.values.at(-1)[9]], ['Zz New [AU]', 123456, '+kept as text']);
  assert.equal(after.valueTypes[1][2], 'RichValue');

  const a = unzipSync(original);
  const b = unzipSync(added);
  const changed = Object.keys(a).filter((n) => !Buffer.from(a[n]).equals(Buffer.from(b[n] ?? [])));
  assert.deepEqual(changed.sort(), ['xl/tables/table1.xml', 'xl/worksheets/sheet1.xml']);
  assert.deepEqual(Object.keys(b).sort(), Object.keys(a).sort());
  assert.throws(() => updateRow(original, SHEET, '', 2, nulls.map((_, i) => (i === 2 ? 'x' : null))), /image/);
});
