import { clean, parseTable, columnIndex, distinctValues, validate, toCell, buildPatch, findRow, parseRecipients, buildEmail } from './logic.js';
import { createLocalClient } from './local.js';

const config = window.APP_CONFIG;
const PAGE_SIZE = 50;
const $ = (s) => document.querySelector(s);
const el = (tag, props = {}, ...children) => {
  const node = Object.assign(document.createElement(tag), props);
  node.append(...children);
  return node;
};

const client = createLocalClient();
let data = { headers: [], records: [], address: '' };
let view = { page: 0, sort: null, dir: 1 };
let loading = null;

// ---------- notifications and dialogs ----------
function toast(message, bad = false) {
  const t = el('div', { className: `toast${bad ? ' bad' : ''}`, textContent: message, role: bad ? 'alert' : 'status' });
  t.onclick = () => t.remove();
  // Inside an open modal the toast must be a child of it, otherwise it is hidden behind the backdrop.
  const host = $('#toasts');
  ([...document.querySelectorAll('dialog[open]')].pop() ?? document.body).append(host);
  host.append(t);
  setTimeout(() => t.remove(), bad ? 12000 : 5000);
}

function ask(title, text, yes, no) {
  const d = $('#ask');
  $('#ask-title').textContent = title;
  $('#ask-text').textContent = text;
  $('#ask-yes').textContent = yes;
  $('#ask-no').textContent = no;
  return new Promise((resolve) => {
    let answer = false;
    $('#ask-yes').onclick = () => { answer = true; d.close(); };
    $('#ask-no').onclick = () => d.close();
    d.onclose = () => { document.body.append($('#toasts')); resolve(answer); };
    d.showModal();
  });
}

function showNotice(title, text) {
  $('#notice').replaceChildren(el('h2', { textContent: title }), el('p', { textContent: text }));
  $('#notice').hidden = false;
}

// ---------- data ----------
async function load() {
  loading ??= (async () => {
    $('#sync').textContent = 'Reading the workbook…';
    try {
      const range = await client.readTable();
      data = { ...parseTable(range), address: range.address };
      $('#sync').textContent = `Synced with ${client.info.source} at ${new Date().toLocaleTimeString()}`;
      renderFilters();
      render();
    } catch (e) {
      $('#sync').textContent = 'Sync failed — data on screen may be out of date';
      throw e;
    } finally {
      loading = null;
    }
  })();
  return loading;
}

/** Reads the sheet as it is now, not an older in-flight request. */
async function reload() {
  await loading?.catch(() => {});
  await load();
}

const refresh = () => load().catch((e) => toast(`Refresh failed: ${e.message}`, true));

// ---------- table ----------
function renderFilters() {
  const box = $('#filters');
  const current = Object.fromEntries([...box.children].map((s) => [s.dataset.column, s.value]));
  box.replaceChildren(...config.filterFields.map((name) => {
    const i = columnIndex(data.headers, name);
    if (i < 0) return '';
    const label = clean(data.headers[i]);
    const select = el('select', { ariaLabel: `Filter by ${label}` }, new Option(`${label}: All`, ''),
      ...distinctValues(data.records, i).map((v) => new Option(v, v.toLowerCase())));
    select.dataset.column = i;
    select.value = current[i] ?? '';
    if (select.selectedIndex < 0) select.value = '';
    select.onchange = () => { view.page = 0; render(); };
    return select;
  }));
}

const show = (record, i) => (record.values[i] === '#VALUE!' ? '🖼 in Excel' : clean(record.values[i]));

function visibleRecords() {
  const words = $('#search').value.toLowerCase().split(/\s+/).filter(Boolean);
  const filters = [...$('#filters').children].filter((s) => s.value);
  const rows = data.records.filter((r) => {
    const text = r.values.map(clean).join(' ').toLowerCase();
    return words.every((w) => text.includes(w)) && filters.every((s) => clean(r.values[s.dataset.column]).toLowerCase() === s.value);
  });
  if (view.sort !== null) rows.sort((a, b) => view.dir * clean(a.values[view.sort]).localeCompare(clean(b.values[view.sort]), undefined, { numeric: true }));
  return rows;
}

function render() {
  const rows = visibleRecords();
  const pages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
  view.page = Math.min(view.page, pages - 1);
  $('#grid thead').replaceChildren(el('tr', {}, el('th', { textContent: 'Actions' }), ...data.headers.map((h, i) => {
    const button = el('button', { textContent: clean(h) + (view.sort === i ? (view.dir > 0 ? ' ▲' : ' ▼') : '') });
    button.onclick = () => { view.dir = view.sort === i ? -view.dir : 1; view.sort = i; render(); };
    return el('th', {}, button);
  })));
  const body = rows.slice(view.page * PAGE_SIZE, (view.page + 1) * PAGE_SIZE).map((r) => {
    const edit = el('button', { textContent: 'Edit' });
    edit.onclick = () => openEditor(r);
    return el('tr', {}, el('td', {}, edit), ...data.headers.map((_, i) => el('td', { textContent: show(r, i), title: show(r, i) })));
  });
  if (!body.length) body.push(el('tr', {}, el('td', { colSpan: data.headers.length + 1, textContent: 'No matching records.' })));
  $('#grid tbody').replaceChildren(...body);
  $('#count').textContent = `${rows.length} of ${data.records.length} records`;
  $('#page').textContent = `Page ${view.page + 1} of ${pages}`;
  $('#prev').disabled = view.page === 0;
  $('#next').disabled = view.page >= pages - 1;
}

// ---------- add / edit ----------
let editing = null; // { form, original, headers, dirty }: the open Edit dialog
let adding = null;  // the Add New module's form

/** Builds one input per Excel column inside the given form. */
function buildForm(formElement, headers, original) {
  const prefix = formElement.closest('[id]:not(form)')?.id ?? formElement.id;
  formElement.querySelector('.error').textContent = '';
  formElement.querySelector('.fields').replaceChildren(...headers.map((header, i) => {
    const locked = original?.locked[i];
    const input = el('input', { name: `c${i}`, disabled: Boolean(locked), autocomplete: 'off' });
    input.value = original ? (locked ? show(original, i) : clean(original.values[i])) : '';
    const required = config.requiredFields.some((n) => columnIndex(headers, n) === i);
    const label = el('label', {}, clean(header) + (required ? ' *' : ''), input);
    const options = distinctValues(data.records, i);
    // Suggestions for columns that behave like pick-lists; free text is still allowed.
    if (options.length && options.length <= 40) {
      input.setAttribute('list', `${prefix}-list${i}`);
      label.append(el('datalist', { id: `${prefix}-list${i}` }, ...options.map((v) => new Option(v))));
    }
    label.append(el('span', { className: 'field-error' }));
    return label;
  }));
  return { form: formElement, original, headers, dirty: false };
}

function openEditor(original) {
  editing = buildForm($('#editor form'), data.headers, original);
  $('#editor-title').textContent = `Edit record — Excel row ${original.rowNumber}`;
  $('#editor').showModal();
  $('#editor').scrollTop = 0;
}

const discard = () => ask('Discard changes?', 'Your unsaved changes will be lost.', 'Discard', 'Keep editing');

async function closeEditor() {
  if (editing.dirty && !(await discard())) return;
  $('#editor').close();
}

function showModule(name) {
  const add = name === 'add';
  // Typed input survives switching tabs; an untouched form is rebuilt from the latest columns.
  if (add && !adding?.dirty) adding = buildForm($('#add-form'), data.headers, null);
  $('#workspace').hidden = add;
  $('#add-module').hidden = !add;
  $(add ? '#tab-existing' : '#tab-add').removeAttribute('aria-current');
  $(add ? '#tab-add' : '#tab-existing').setAttribute('aria-current', 'page');
}

async function cancelAdd() {
  if (adding.dirty && !(await discard())) return;
  adding = null;
  showModule('existing');
}

async function save(event) {
  event.preventDefault();
  const state = event.target === adding?.form ? adding : editing;
  const { form: formElement, original, headers } = state;
  const button = formElement.querySelector('[type=submit]');
  if (button.disabled) return;
  const inputs = headers.map((_, i) => formElement.elements[`c${i}`]);
  const form = inputs.map((input, i) => (original?.locked[i] ? clean(original.values[i]) : input.value));
  const fail = (message) => {
    formElement.querySelector('.error').textContent = message;
    formElement.querySelector('.error').scrollIntoView({ block: 'center' });
    toast(message, true);
  };

  button.disabled = true;
  try {
    // Validate and locate the row against what is in the workbook right now.
    await reload();
    if (JSON.stringify(data.headers) !== JSON.stringify(headers)) return fail('The columns in Excel changed. Press Cancel and open the form again.');
    const target = original && findRow(data.records, original);
    if (original && !target) return fail('This row was changed or removed in Excel while you were editing. Nothing was saved. Close the form, review the latest data and edit again.');

    const { errors, warnings } = validate(headers, data.records, form, target, config);
    inputs.forEach((input, i) => {
      input.parentElement.querySelector('.field-error').textContent = errors[i] ?? '';
      input.setAttribute('aria-invalid', Boolean(errors[i]));
    });
    if (Object.keys(errors).length) return fail(`Please fix: ${Object.values(errors).join(' ')}`);
    if (!original && form.every((v) => !clean(v))) return fail('The record is empty.');

    const patch = target && buildPatch(target, form);
    if (patch && !patch.changes.length) return fail('Nothing has changed.');
    if (warnings.length && !(await ask('Possible duplicate', warnings.join(' '), 'Save anyway', 'Go back'))) return;

    const written = target ? patch.row : form.map(toCell);
    try {
      if (target) await client.updateRow(data.address, target.rowNumber, written);
      else await client.addRow(written);
    } catch (e) {
      await reload().catch(() => {});
      return fail(`Save failed: ${e.message} Check the table for this account before trying again.`);
    }

    if (original) $('#editor').close();
    else {
      adding = null;
      showModule('existing');
    }
    toast(original ? 'Record updated in the workbook.' : 'Record added to the workbook.');
    await reload().catch((e) => toast(`Saved, but refreshing failed: ${e.message}`, true));
    await offerEmail(original ? 'update' : 'new', headers, form, patch?.changes);
  } catch (e) {
    fail(`Nothing was saved: ${e.message}`);
  } finally {
    button.disabled = false;
  }
}

// ---------- email ----------
const RECIPIENTS_KEY = 'allocation.recipients';

async function offerEmail(action, headers, values, changes) {
  if (!(await ask('Send notification', 'Would you like to send an email notification?', 'Send Email', 'Skip'))) return;
  const f = $('#mail form');
  f.reset();
  const saved = JSON.parse(localStorage.getItem(RECIPIENTS_KEY) || '{}');
  const { subject, body } = buildEmail({ action, headers, values, changes, user: client.info.user, config });
  for (const [name, value] of Object.entries({ to: saved.to ?? '', cc: saved.cc ?? '', bcc: saved.bcc ?? '', subject, body })) f.elements[name].value = value;
  showStep('compose');
  $('#mail').showModal();
}

function showStep(step) {
  $('#compose').hidden = step !== 'compose';
  $('#review').hidden = step !== 'review';
  $('#mail-title').textContent = step === 'compose' ? 'Compose notification' : 'Review before sending';
  $('#mail-error').textContent = '';
  $('#send').textContent = !client.info.canSend ? 'Confirm & Create draft' : 'Confirm & Send';
}

let draft = null;

function review(event) {
  event.preventDefault();
  if ($('#compose').hidden) return;
  const f = $('#mail form').elements;
  const lists = ['to', 'cc', 'bcc'].map((n) => parseRecipients(f[n].value));
  const invalid = lists.flatMap((l) => l.invalid);
  const problem = invalid.length ? `Invalid email address: ${invalid.join(', ')}`
    : !lists[0].valid.length ? 'Add at least one "To" recipient.'
    : !f.subject.value.trim() || !f.body.value.trim() ? 'Subject and message cannot be empty.' : '';
  if (problem) { $('#mail-error').textContent = problem; return; }
  draft = { to: lists[0].valid, cc: lists[1].valid, bcc: lists[2].valid, subject: f.subject.value.trim(), body: f.body.value };
  $('#summary').replaceChildren(...[['To', draft.to], ['CC', draft.cc], ['BCC', draft.bcc], ['Subject', [draft.subject]]]
    .flatMap(([k, v]) => [el('dt', { textContent: k }), el('dd', { textContent: v.join('; ') || '—' })]));
  $('#preview').textContent = draft.body;
  showStep('review');
}

async function send() {
  $('#send').disabled = true;
  try {
    const result = await client.sendMail(draft);
    localStorage.setItem(RECIPIENTS_KEY, JSON.stringify({ to: draft.to.join('; '), cc: draft.cc.join('; '), bcc: draft.bcc.join('; ') }));
    $('#mail').close();
    toast(result?.sent === false ? 'Draft downloaded. Open it in Outlook and press Send — it has not been sent yet.' : 'Email sent.');
  } catch (e) {
    $('#mail-error').textContent = `Email was not confirmed as sent: ${e.message} Check your Sent Items before retrying.`;
    toast('Sending the email failed. The record is still saved.', true);
  } finally {
    $('#send').disabled = false;
  }
}

// ---------- wiring ----------
$('#search').oninput = () => { view.page = 0; render(); };
$('#clear').onclick = () => { $('#search').value = ''; for (const s of $('#filters').children) s.value = ''; view = { page: 0, sort: null, dir: 1 }; render(); };
$('#refresh').onclick = refresh;
$('#tab-add').onclick = () => { if (data.headers.length) showModule('add'); };
$('#tab-existing').onclick = () => { if (data.headers.length) showModule('existing'); };
$('#add-form').onsubmit = save;
$('#add-form').oninput = () => { adding.dirty = true; };
$('#add-form [data-close]').onclick = cancelAdd;
$('#prev').onclick = () => { view.page--; render(); };
$('#next').onclick = () => { view.page++; render(); };
$('#editor form').onsubmit = save;
$('#editor form').oninput = () => { editing.dirty = true; };
$('#editor [data-close]').onclick = closeEditor;
$('#editor').addEventListener('cancel', (e) => { e.preventDefault(); closeEditor(); });
$('#mail form').onsubmit = review;
$('#mail [data-close]').onclick = () => $('#mail').close();
$('#back').onclick = () => showStep('compose');
$('#send').onclick = send;
for (const d of document.querySelectorAll('#editor, #mail')) d.addEventListener('close', () => document.body.append($('#toasts')));

const autoRefresh = () => { if (!document.hidden && data.headers.length && !document.querySelector('dialog[open]')) refresh(); };
document.addEventListener('visibilitychange', autoRefresh);
setInterval(autoRefresh, Math.max(15, config.refreshSeconds) * 1000);

load()
  .then(() => { $('#workspace').hidden = false; })
  .catch((e) => showNotice('Could not open the workbook', `${e.message} — check that the workbook is in the app folder, then reload.`));
