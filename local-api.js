// Local-file data source: the workbook on disk is the database.
import { readFile, writeFile, rename, copyFile, mkdir, readdir, unlink, access } from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import nodemailer from 'nodemailer';
import MailComposer from 'nodemailer/lib/mail-composer/index.js';
import * as xlsx from './xlsx.js';
import { clean } from './public/logic.js';

const SHEET = '2026 Account Allocation';
const KEEP_BACKUPS = 50;

export function createLocalApi(root) {
  const file = path.resolve(root, process.env.WORKBOOK || 'Copy of Client Account Allocation_2026.xlsx');
  const backups = path.join(path.dirname(file), 'backups');
  const table = process.env.TABLE || '';
  const smtp = process.env.SMTP_HOST && {
    host: process.env.SMTP_HOST, port: Number(process.env.SMTP_PORT) || 587, secure: process.env.SMTP_PORT === '465',
    auth: { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS },
  };
  let queue = Promise.resolve(); // one write at a time

  const fail = (status, message) => Object.assign(new Error(message), { status });

  async function write(change) {
    const lock = path.join(path.dirname(file), `~$${path.basename(file)}`);
    if (await access(lock).then(() => true, () => false)) throw fail(423, 'The workbook is open in Excel. Close it and try again.');
    const before = await readFile(file);
    const after = change(before);
    await mkdir(backups, { recursive: true });
    await copyFile(file, path.join(backups, `${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`));
    const temp = `${file}.saving`;
    await writeFile(temp, after);
    try {
      await rename(temp, file);
    } catch (e) {
      await unlink(temp).catch(() => {});
      throw ['EPERM', 'EBUSY', 'EACCES'].includes(e.code) ? fail(423, 'The workbook is locked by another program. Close it and try again.') : e;
    }
    const old = (await readdir(backups)).filter((n) => n.endsWith('.xlsx')).sort().slice(0, -KEEP_BACKUPS);
    await Promise.all(old.map((n) => unlink(path.join(backups, n))));
  }
  const serial = (change) => (queue = queue.catch(() => {}).then(() => write(change)));

  return async function handle(route, body) {
    if (route === 'GET /api/table') {
      return { ...xlsx.readTable(await readFile(file), SHEET, table), source: path.basename(file), user: os.userInfo().username, canSend: Boolean(smtp) };
    }
    if (route === 'POST /api/rows') {
      await serial((buffer) => xlsx.addRow(buffer, SHEET, table, body.values));
      return {};
    }
    if (route === 'PATCH /api/rows') {
      await serial((buffer) => {
        const range = xlsx.readTable(buffer, SHEET, table);
        const header = Number(/!\D+(\d+)/.exec(range.address)[1]);
        const current = range.values[body.rowNumber - header];
        if (!current || JSON.stringify(current.map(clean)) !== JSON.stringify(body.expected.map(clean))) {
          throw fail(409, 'This row changed in the workbook. Nothing was saved.');
        }
        return xlsx.updateRow(buffer, SHEET, table, body.rowNumber, body.values);
      });
      return {};
    }
    if (route === 'POST /api/mail') {
      const message = { from: process.env.SMTP_FROM || process.env.SMTP_USER, to: body.to, cc: body.cc, bcc: body.bcc, subject: body.subject, text: body.body };
      if (smtp) {
        await nodemailer.createTransport(smtp).sendMail(message);
        return { sent: true };
      }
      // No mail server configured: return a draft for the user's mail program. X-Unsent opens it ready to send.
      const composer = new MailComposer({ ...message, from: undefined, headers: { 'X-Unsent': '1' } }).compile();
      composer.keepBcc = true;
      return { sent: false, eml: (await composer.build()).toString() };
    }
    throw fail(404, 'Not found');
  };
}
