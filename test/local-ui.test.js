// Browser flow run against a temporary copy of the workbook.
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { chromium } from 'playwright-core';

const source = new URL('../Copy of Client Account Allocation_2026.xlsx', import.meta.url);
if (!existsSync(source)) { console.log('Skipped: workbook not present'); process.exit(0); }
const dir = mkdtempSync(path.join(os.tmpdir(), 'alloc-'));
const copy = path.join(dir, 'book.xlsx');
copyFileSync(source, copy);
process.env.WORKBOOK = copy;
delete process.env.SMTP_HOST;
const { server } = await import('../server.js');
const { readTable, updateRow } = await import('../xlsx.js');
const sheet = () => readTable(readFileSync(copy), '2026 Account Allocation');

await new Promise((r) => server.listen(0, 'localhost', r));
const base = `http://localhost:${server.address().port}`;
const browser = await chromium.launch({ channel: 'msedge' });
const page = await browser.newPage({ acceptDownloads: true });
const pageErrors = [];
page.on('pageerror', (e) => pageErrors.push(e.message));
const click = (name) => page.getByRole('button', { name, exact: true }).click();
const field = (i) => page.locator(`form:visible .fields [name=c${i}]`);
const text = (s) => page.getByText(s).first().waitFor();
try {
  await page.goto(base);
  await text(/of \d+ records/);
  const count = sheet().values.length;
  // incomplete and duplicate entries are blocked
  await click('Add New');
  await field(1).fill(String(sheet().values[1][1]).toUpperCase());
  await click('Save');
  await text(/already exists/);
  await text(/Segment is required/);
  assert.equal(sheet().values.length, count);
  for (const [i, v] of [[0, 'Pharma'], [1, 'Zeta Local [AU]'], [5, 'Gold'], [7, 'Sam'], [9, 'Alex']]) await field(i).fill(v);
  // typed input survives switching modules
  await click('Existing');
  await click('Add New');
  assert.equal(await field(1).inputValue(), 'Zeta Local [AU]');
  await click('Save');
  await click('Send Email');
  await page.locator('#mail[open]').waitFor();
  await page.fill('#mail [name=to]', 'a@example.com');
  await page.fill('#mail [name=bcc]', 'c@example.com');
  await page.fill('#mail [name=to]', '');
  await click('Review');
  await text(/at least one "To"/);
  await page.fill('#mail [name=to]', 'a@example.com');
  await click('Review');
  const [download] = await Promise.all([page.waitForEvent('download'), click('Confirm & Create draft')]);
  const eml = readFileSync(await download.path(), 'utf8');
  assert.match(eml, /X-Unsent: 1/);
  assert.match(eml, /Bcc: c@example.com/);
  assert.equal(sheet().values.length, count + 1);

  await page.fill('#search', 'Zeta Local');
  await page.locator('#grid tbody tr').first().getByRole('button', { name: 'Edit' }).click();
  await field(9).fill('Jordan');
  await click('Save');
  await click('Skip');
  assert.equal(sheet().values.at(-1)[9], 'Jordan');
  assert.equal(readdirSync(path.join(dir, 'backups')).length, 2);

  // the row changes on disk while the form is open: nothing is overwritten
  await page.locator('#grid tbody tr').first().getByRole('button', { name: 'Edit' }).click();
  const range = sheet();
  writeFileSync(copy, updateRow(readFileSync(copy), '2026 Account Allocation', '', range.values.length,
    range.values[0].map((_, i) => (i === 7 ? 'Someone Else' : null))));
  await field(9).fill('Mine');
  await click('Save');
  await page.locator('#editor .error').getByText(/changed or removed/).waitFor();
  assert.equal(sheet().values.at(-1)[9], 'Jordan');
  await click('Cancel');
  await click('Discard');

  // a lock file (workbook open in Excel) blocks saving
  writeFileSync(path.join(dir, '~$book.xlsx'), '');
  await page.locator('#grid tbody tr').first().getByRole('button', { name: 'Edit' }).click();
  await field(9).fill('Blocked');
  await click('Save');
  await page.locator('#editor .error').getByText(/open in Excel/).waitFor();
  assert.equal(sheet().values.at(-1)[9], 'Jordan');

  const cross = await fetch(`${base}/api/rows`, { method: 'POST', headers: { Origin: 'https://evil.example', 'Content-Type': 'application/json' }, body: '{}' });
  assert.equal(cross.status, 403);
  assert.equal((await fetch(`${base}/Copy%20of%20Client%20Account%20Allocation_2026.xlsx`)).status, 404);
  await click('Cancel');
  await click('Discard');
  await click('Add New');
  await click('Cancel');
  assert.equal(await page.locator('#workspace').isVisible(), true);
  if (process.env.SHOTS) {
    await click('Add New');
    await page.screenshot({ path: `${process.env.SHOTS}/add.png` });
  }
  assert.deepEqual(pageErrors, []);
  console.log(`Local UI test passed (${count - 1} rows in the sheet before adding)`);
} finally {
  await browser.close();
  server.close();
  rmSync(dir, { recursive: true, force: true });
}
