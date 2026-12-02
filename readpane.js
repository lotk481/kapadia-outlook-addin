// Read-mode task pane: Matter sidebar + File to Matter. Reads the open email through Office.js only
// (no Mail.Read scope, and nothing here changes the message's read/unread state).
import { createAuth } from './auth.js?v=1.3.3';
import { createGraph } from './graph.js?v=1.3.3';
import { createPpClient } from './pp.js?v=1.3.3';
import { humanSize } from './logic.js?v=1.3.3';
import {
  rankMatters, autoPick, listRowToMatter, mergePp, keyDates, dateOnly, daysBetween, suggestSubfolder, STANDARD_SUBFOLDERS,
  findExistingSubfolder, emailFileName, containsSensitive, isSensitiveAttachmentName, isBlockedFolderName, safeFileName,
  GENERIC_DATE_LABELS, isEstateProbateSite, telHref, hasDocket,
} from './matter.js?v=1.3.3';
import { emailToPdf } from './emailpdf.js?v=1.3.3';
import { fileToMatter } from './fileflow.js?v=1.3.3';

/* global Office, PDFLib */
const cfg = window.ADDIN_CONFIG;
const $ = (id) => document.getElementById(id);
const state = { email: null, matters: [], ranked: [], current: null, sensitive: false, subfolders: [] };
let graph;
let ppClient;

const setStatus = (msg, cls = '') => { const s = $('status'); s.textContent = msg; s.className = cls; };
const asyncCall = (fn) => new Promise((res, rej) => fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error.message)))));
const el = (tag, props = {}, ...kids) => { const e = document.createElement(tag); Object.assign(e, props); e.append(...kids.filter((k) => k != null)); return e; };
const today = () => dateOnly(new Date().toISOString());
const fmtYmd = (ymd) => (ymd ? new Date(`${ymd}T12:00:00Z`).toLocaleDateString('en-US', { timeZone: 'UTC', weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' }) : '');
const b64ToBytes = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
const fmtAddr = (a) => (a ? (a.displayName && a.displayName !== a.emailAddress ? `${a.displayName} <${a.emailAddress}>` : a.emailAddress) : '');

function showTab(which) {
  $('tabMatter').setAttribute('aria-selected', String(which === 'matter'));
  $('tabFile').setAttribute('aria-selected', String(which === 'file'));
  $('paneMatter').hidden = which !== 'matter';
  $('paneFile').hidden = which !== 'file';
  $('title').textContent = which === 'file' ? 'File to Matter' : 'Matter';
  if (which === 'file' && state.current) loadSubfolders();
}

/** Snapshot of the open message (read mode). */
async function readEmail() {
  const it = Office.context.mailbox.item;
  if (!it) throw new Error('Open an email first.');
  const body = await asyncCall((cb) => it.body.getAsync(Office.CoercionType.Text, cb)).catch(() => '');
  const atts = (it.attachments || []).map((a) => ({ id: a.id, name: a.name, size: a.size, type: a.attachmentType, inline: !!a.isInline, contentType: a.contentType }));
  const from = it.from || it.sender;
  const participants = [from, ...(it.to || []), ...(it.cc || [])].filter(Boolean).map((a) => a.emailAddress);
  return {
    itemId: it.itemId,
    subject: it.subject || '',
    body,
    from: fmtAddr(from),
    to: (it.to || []).map(fmtAddr).join('; '),
    cc: (it.cc || []).map(fmtAddr).join('; '),
    sentIso: (it.dateTimeCreated instanceof Date ? it.dateTimeCreated : new Date()).toISOString(),
    participants,
    attachments: atts,
    attachmentNames: atts.filter((a) => !a.inline).map((a) => a.name),
  };
}

/** Matter folders across every configured site, merged with that site's tracking list (Case Milestones on Real Estate). */
async function loadMatters() {
  const [folders, tracking] = await Promise.all([
    graph.listMatterFolders(),
    graph.readTrackingLists().catch((e) => { console.warn('Tracking lists unavailable', e); return {}; }),
  ]);
  return folders.map((f) => {
    const pack = tracking[f.siteKey] || {};
    let m = null;
    for (const r of pack.items || []) {
      const row = listRowToMatter(r, { kind: pack.kind || f.trackingKind || 'generic', extra: cfg.milestoneExtraFields || {} });
      if (row.number && row.number === f.number) { m = row; break; }
    }
    return {
      ...f,
      uid: `${f.driveId}:${f.id}`,
      milestone: m || null,
      address: m?.address || '',
      emails: m?.emails || {},
      tokens: [...new Set([...(f.tokens || []), ...(m?.tokens || [])])],
    };
  });
}

function fillMatterSelect(filter = '') {
  const sel = $('matterSel'); sel.replaceChildren();
  const q = filter.trim().toLowerCase();
  const rankedIds = new Set(state.ranked.map((r) => r.matter.id));
  const opts = [];
  if (!q) {
    opts.push(el('option', { value: '', textContent: state.ranked.length ? '— suggested matters —' : '— pick a matter —', disabled: true }));
    state.ranked.slice(0, 8).forEach((r) => opts.push(el('option', { value: r.matter.uid || r.matter.id, textContent: `${r.matter.name}${r.matter.siteLabel ? `  · ${r.matter.siteLabel}` : ''}  (${r.reasons[0]})` })));
    opts.push(el('option', { value: '', textContent: '— all matters (newest first) —', disabled: true }));
  }
  const all = [...state.matters].sort((a, b) => Number(b.number) - Number(a.number))
    .filter((m) => !q || m.name.toLowerCase().includes(q) || (m.address || '').toLowerCase().includes(q) || (m.siteLabel || '').toLowerCase().includes(q))
    .filter((m) => q || !rankedIds.has(m.id));
  all.slice(0, 400).forEach((m) => opts.push(el('option', { value: m.uid || m.id, textContent: m.siteLabel ? `${m.name}  · ${m.siteLabel}` : m.name })));
  sel.append(...opts);
  if (state.current && [...sel.options].some((o) => o.value === (state.current.uid || state.current.id))) sel.value = state.current.uid || state.current.id;
  else sel.selectedIndex = -1;
}

function selectMatter(id) {
  state.current = state.matters.find((m) => (m.uid || m.id) === id || m.id === id) || null;
  if (state.current) $('matterSel').value = state.current.uid || state.current.id;
  const r = state.ranked.find((x) => (x.matter.uid || x.matter.id) === id || x.matter.id === id);
  $('why').textContent = r ? `Matched by ${r.reasons.join('; ')}` : state.current ? 'Picked manually' : '';
  renderDetails();
  if (!$('paneFile').hidden) loadSubfolders();
}

/* ---------------- Matter sidebar ---------------- */

function kv(dl, label, value, placeholderNote) {
  dl.append(el('dt', { textContent: label }));
  dl.append(value ? el('dd', { textContent: value }) : el('dd', { className: 'ph', textContent: placeholderNote || 'not recorded' }));
}

/** Client Phone row: tel: link when the number is usable; "not on file" when blank or invalid. */
function kvTel(dl, label, phone) {
  const href = telHref(phone);
  dl.append(el('dt', { textContent: label }));
  if (!href) {
    dl.append(el('dd', { className: 'ph', textContent: 'not on file' }));
    return;
  }
  const dd = el('dd');
  dd.append(el('a', { href, textContent: String(phone).trim() }));
  dl.append(dd);
}

let detailsSeq = 0;
async function renderDetails() {
  const seq = ++detailsSeq;
  const m = state.current;
  let pp = { summary: null, reason: 'disabled' };
  if (m && ppClient?.enabled()) {
    $('details').replaceChildren(el('p', { className: 'meta', textContent: 'Loading from PracticePanther…' }));
    pp = await ppClient.getMatter(m.number);
    if (seq !== detailsSeq) return; // user switched matter/email meanwhile
  }
  drawDetails(m, pp);
}

function drawDetails(m, pp) {
  const box = $('details'); box.replaceChildren();
  if (!m) { box.append(el('p', { className: 'meta', textContent: 'No matter detected. Pick one above.' })); return; }
  const isRe = (m.siteKey === 'realestate' || m.trackingKind === 'milestones' || m.milestone?.listKind === 'milestones');
  const ms = (m.milestone || pp.summary) ? mergePp(m.milestone, pp.summary) : null;
  const card = el('div', { className: 'card' }, el('h2', { textContent: m.name }));
  if (m.siteLabel) card.append(el('p', { className: 'meta', textContent: `Site: ${m.siteLabel}` }));
  if (m.webUrl) card.append(el('a', { href: m.webUrl, target: '_blank', rel: 'noopener', textContent: 'Open SharePoint folder' }));
  box.append(card);
  if (pp.reason && pp.reason !== 'disabled') box.append(el('p', { className: 'meta', textContent: `${pp.reason} Showing the SharePoint list only.` }));

  if (!isRe) {
    if (!ms) {
      box.append(el('p', { className: 'meta', textContent: m.siteLabel
        ? `This matter is on the ${m.siteLabel} site. No tracking-list row was found, so only the folder is shown.`
        : 'No tracking-list row was found, so only the folder is shown.' }));
      return;
    }
    const dl = el('dl', { className: 'kv' });
    kv(dl, 'Type', ms.caseType);
    kv(dl, 'Client', ms.client);
    kvTel(dl, 'Client Phone', ms.clientPhone);
    // Filed matters only: Court, Docket Number, Judge, Judge Phone (Judge Phone uses the same "not on file" placeholder as Client Phone).
    if (hasDocket(ms.docket)) {
      kv(dl, 'Court', ms.court, 'not on file');
      kv(dl, 'Docket Number', ms.docket, 'not on file');
      kv(dl, 'Judge', ms.judge, 'not on file');
      kvTel(dl, 'Judge Phone', ms.judgePhone);
    }
    // Estate & Probate list has no Property or Other Attorney columns; omit those labels there only.
    if (!isEstateProbateSite(m)) {
      kv(dl, 'Property', ms.address);
      kv(dl, 'Other attorney', (ms.otherAttorney || ms.otherAttorneyEmail) && `${ms.otherAttorney || ms.otherAttorneyEmail}${ms.otherAttorney && ms.otherAttorneyEmail ? ` <${ms.otherAttorneyEmail}>` : ''}`);
    }
    kv(dl, 'Status', ms.status?.list);
    kv(dl, 'Notes', ms.notes);
    for (const x of ms.extra || []) kv(dl, x.label, x.value);
    card.append(dl);
    drawParties(box, m, ms);
    const dateRows = Object.entries(GENERIC_DATE_LABELS).map(([key, label]) => ({ key, label, date: dateOnly(ms.dates?.[key]) })).filter((r) => r.date);
    if (dateRows.length) {
      const tbl = el('table', { className: 'dates' });
      for (const r of dateRows) {
        const tr = el('tr');
        tr.append(el('td', { textContent: r.label }));
        tr.append(el('td', { textContent: fmtYmd(r.date) }));
        tbl.append(tr);
      }
      box.append(el('div', { className: 'card' }, tbl));
    }
    const listName = m.trackingList || 'SharePoint list';
    box.append(el('p', { className: 'meta', textContent: `Source: ${m.siteLabel || 'SharePoint'} · ${listName} (read-only). Dates in Eastern time.` }));
    return;
  }

  if (!ms) { box.append(el('p', { className: 'meta', textContent: 'This matter is not in the Case Milestones list, so no dates or parties are available here yet.' })); return; }
  const missing = pp.summary ? 'not recorded in PracticePanther' : 'not in Case Milestones yet (PracticePanther not connected)';
  const src = (k) => (ms.sources?.[k] ? ` (${ms.sources[k] === 'PracticePanther' ? 'PP' : 'CM'})` : '');
  const dl = el('dl', { className: 'kv' });
  kv(dl, 'Type', ms.caseType);
  kv(dl, 'Client', ms.client && ms.client + src('client'));
  kvTel(dl, 'Client Phone', ms.clientPhone);
  kv(dl, 'Property', ms.address && ms.address + src('address'), missing);
  kv(dl, 'Other attorney', (ms.otherAttorney || ms.otherAttorneyEmail) && `${ms.otherAttorney || ms.otherAttorneyEmail}${ms.otherAttorney && ms.otherAttorneyEmail ? ` <${ms.otherAttorneyEmail}>` : ''}${src('otherAttorney')}`, missing);
  kv(dl, 'Title company', ms.titleCompany && ms.titleCompany + src('titleCompany'), missing);
  kv(dl, 'Lender', ms.lender && ms.lender + src('lender'), missing);
  card.append(dl);

  const t = today();
  const kd = keyDates(ms, t);
  if (kd.next) {
    const n = daysBetween(t, kd.next.date);
    box.append(el('div', { className: 'next', textContent: `Next deadline: ${kd.next.label} — ${fmtYmd(kd.next.date)} (${n === 0 ? 'today' : n === 1 ? 'tomorrow' : `in ${n} days`})` }));
  } else {
    box.append(el('div', { className: 'next', textContent: 'Next deadline: none dated in Case Milestones' }));
  }
  if (kd.overdue.length) box.append(el('div', { className: 'next overdue', textContent: `Past date, not marked done: ${kd.overdue.map((r) => `${r.label} (${fmtYmd(r.date)})`).join('; ')}` }));
  const tbl = el('table', { className: 'dates' });
  const statusOf = { ar: ms.status.ar, inspection: ms.status.inspection, deposit: ms.status.deposit, mortgage: '', closing: ms.status.closing };
  for (const r of kd.rows) {
    const tr = el('tr', { className: r.done ? 'done' : r.overdue ? 'overdue' : '' });
    tr.append(el('td', { textContent: r.label }));
    tr.append(r.date ? el('td', { textContent: fmtYmd(r.date) + src(`date:${r.key}`) }) : el('td', { className: 'ph', textContent: r.key === 'mortgage' && !pp.summary ? 'needs PracticePanther' : 'no date' }));
    tr.append(el('td', { textContent: statusOf[r.key] || '' }));
    tbl.append(tr);
  }
  box.append(el('div', { className: 'card' }, tbl));
  box.append(el('p', { className: 'meta', textContent: pp.summary ? 'Sources: PracticePanther (PP) first, SharePoint Case Milestones (CM) for the rest. Read-only. Dates in Eastern time.' : 'Source: SharePoint Case Milestones list (read-only). Dates in Eastern time.' }));
}

const fmtEt = (iso) => {
  const d = iso ? new Date(iso) : null;
  if (!d || Number.isNaN(d.getTime())) return '';
  return `${d.toLocaleString('en-US', { timeZone: 'America/New_York', weekday: 'short', month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' })} ET`;
};

function personLi(p, withRole) {
  const li = el('li');
  li.append(el('span', { textContent: `${withRole && p.role ? `${p.role}: ` : ''}${p.name}` }));
  if (p.email && p.email !== p.name) li.append(' ', el('a', { href: `mailto:${p.email}`, textContent: `<${p.email}>` }));
  else if (p.email) li.firstChild.replaceWith(el('a', { href: `mailto:${p.email}`, textContent: `${withRole && p.role ? `${p.role}: ` : ''}${p.email}` }));
  if (p.phone) li.append(el('span', { className: 'meta', textContent: ` · ${p.phone}` }));
  return li;
}

/** Clients, contacts and the last email sent to a client (columns on Litigation Matters; any list that adds them shows them too). */
function drawParties(box, m, ms) {
  const clients = ms.clients || [];
  const contacts = ms.contacts || [];
  const last = ms.lastClientEmail;
  const expect = m.siteKey === 'litigation';
  if (!expect && !clients.length && !contacts.length && !last) return;
  const card = el('div', { className: 'card parties' });
  card.append(el('h3', { textContent: `Clients (${clients.length})` }));
  if (clients.length) card.append(el('ul', { className: 'people' }, ...clients.map((p) => personLi(p, false))));
  else card.append(el('p', { className: 'ph', textContent: 'No clients recorded on the list yet.' }));
  card.append(el('h3', { textContent: `Contacts (${contacts.length})` }));
  if (contacts.length) card.append(el('ul', { className: 'people' }, ...contacts.map((p) => personLi(p, true))));
  else card.append(el('p', { className: 'ph', textContent: 'No other contacts recorded on the list yet.' }));
  card.append(el('h3', { textContent: 'Last email to client' }));
  if (last && (last.url || last.date)) {
    const p = el('p', { className: 'lastmail' });
    const label = last.subject || '(no subject)';
    p.append(last.url ? el('a', { href: last.url, target: '_blank', rel: 'noopener', textContent: label }) : el('span', { textContent: label }));
    const bits = [fmtEt(last.date), last.to && `to ${last.to}`, last.mailbox && `from ${last.mailbox}`].filter(Boolean);
    if (bits.length) p.append(el('br'), el('span', { className: 'meta', textContent: bits.join(' · ') }));
    card.append(p);
  } else {
    card.append(el('p', { className: 'ph', textContent: clients.length ? 'None found yet (Power Automate fills this in).' : 'Add client emails to the list first.' }));
  }
  box.append(card);
}

/* ---------------- File to Matter ---------------- */

async function loadSubfolders() {
  const m = state.current; const sel = $('subSel'); sel.replaceChildren();
  if (!m) { sel.append(el('option', { textContent: 'Pick a matter first', value: '' })); return; }
  sel.append(el('option', { textContent: 'Loading…', value: '' }));
  try {
    const kids = await graph.listFolderRaw(m.driveId, m.id);
    state.subfolders = kids.filter((k) => k.isFolder && !isBlockedFolderName(k.name)).map((k) => k.name).sort((a, b) => a.localeCompare(b));
  } catch (e) { state.subfolders = []; setStatus(e.message, 'error'); }
  sel.replaceChildren();
  sel.append(el('option', { value: '', textContent: '(matter folder itself)' }));
  state.subfolders.forEach((n) => sel.append(el('option', { value: n, textContent: n })));
  STANDARD_SUBFOLDERS.filter((s) => !findExistingSubfolder(state.subfolders, s)).forEach((s) => sel.append(el('option', { value: s, textContent: `${s} (new)` })));
  const want = suggestSubfolder(state.email.subject, state.email.attachmentNames, state.email.body);
  sel.value = findExistingSubfolder(state.subfolders, want) || want;
}

function renderAttachments() {
  const ul = $('attList'); ul.replaceChildren();
  for (const a of state.email.attachments) {
    const blocked = state.sensitive || isSensitiveAttachmentName(a.name);
    const cb = el('input', { type: 'checkbox', checked: !a.inline && !blocked && a.type !== 'cloud', disabled: blocked || a.type === 'cloud' });
    cb.dataset.id = a.id;
    const note = blocked ? ' — not saved (wire/bank/SSN rule)' : a.type === 'cloud' ? ' — cloud link, not a file' : a.inline ? ' — inline image' : '';
    ul.append(el('li', {}, el('label', { className: 'opt' }, cb, ` ${a.name} ${humanSize(a.size) ? `(${humanSize(a.size)})` : ''}${note}`)));
  }
  if (state.sensitive) {
    $('optPdf').checked = false; $('optEml').checked = false; $('optPdf').disabled = true; $('optEml').disabled = true; $('saveBtn').disabled = true;
    setStatus('This email appears to contain bank/wire numbers or an SSN. Per office rules it is not saved to SharePoint. Wire instructions are confirmed by phone only.', 'error');
  }
}

async function attachmentBytes(a) {
  const c = await asyncCall((cb) => Office.context.mailbox.item.getAttachmentContentAsync(a.id, cb));
  const F = Office.MailboxEnums.AttachmentContentFormat;
  if (c.format === F.Base64) return b64ToBytes(c.content);
  if (c.format === F.Eml || c.format === F.ICalendar) return new TextEncoder().encode(c.content);
  return null; // Url (cloud attachment)
}

async function save() {
  const m = state.current;
  if (!m) return setStatus('Pick a matter first.', 'error');
  if (state.sensitive) return;
  const sub = ($('subNew').value.trim() || $('subSel').value || '').trim();
  if (isBlockedFolderName(sub)) return setStatus('Wire/bank folders are not used.', 'error');
  const e = state.email;
  const files = [];
  if ($('optPdf').checked) {
    files.push({ name: emailFileName(e.subject, e.sentIso, 'pdf'), getBytes: () => emailToPdf(PDFLib, { ...e, sent: new Date(e.sentIso).toLocaleString('en-US', { timeZone: 'America/New_York', dateStyle: 'full', timeStyle: 'short' }) + ' ET' }) });
  }
  if ($('optEml').checked) {
    files.push({
      name: emailFileName(e.subject, e.sentIso, 'eml'),
      getBytes: async () => {
        if (!Office.context.requirements.isSetSupported('Mailbox', '1.14')) throw new Error('This Outlook version cannot export the original .eml (needs Mailbox 1.14); the PDF still works.');
        return b64ToBytes(await asyncCall((cb) => Office.context.mailbox.item.getAsFileAsync(cb)));
      },
    });
  }
  for (const cb of $('attList').querySelectorAll('input[type=checkbox]:checked')) {
    const a = e.attachments.find((x) => x.id === cb.dataset.id);
    if (!a) continue;
    const name = a.type === 'item' && !/\.(eml|msg)$/i.test(a.name) ? `${a.name}.eml` : a.name;
    files.push({ name: safeFileName(name), size: a.size, getBytes: () => attachmentBytes(a), skipReason: 'cloud attachment (link only)' });
  }
  if (!files.length) return setStatus('Nothing selected to save.', 'error');
  $('saveBtn').disabled = true; $('results').replaceChildren();
  try {
    const { folder, results } = await fileToMatter({ graph, matter: m, subfolderName: sub, files, onProgress: (t) => setStatus(t) });
    const ul = $('results');
    for (const r of results) {
      const li = el('li', { className: `res ${r.status}` }, el('span', { className: 'st', textContent: r.status === 'saved' ? 'Saved' : r.status === 'skipped' ? 'Skipped' : 'Error' }));
      if (r.webUrl) li.append(el('a', { href: r.webUrl, target: '_blank', rel: 'noopener', textContent: r.name })); else li.append(r.name);
      if (r.reason) li.append(el('div', { className: 'meta', textContent: r.reason }));
      ul.append(li);
    }
    const saved = results.filter((r) => r.status === 'saved').length; const skipped = results.filter((r) => r.status === 'skipped').length; const errs = results.length - saved - skipped;
    setStatus(`${folder.created ? `Created ${folder.name}. ` : ''}${saved} saved, ${skipped} skipped${errs ? `, ${errs} error(s)` : ''} → ${m.name}${sub ? ` / ${folder.name}` : ''}`, errs ? 'error' : 'ok');
    if (folder.created) loadSubfolders();
  } catch (err) {
    setStatus(err.consent ? err.message : `Not saved: ${err.message}`, 'error');
  } finally { $('saveBtn').disabled = state.sensitive; }
}

/* ---------------- Startup / item change (pinned pane) ---------------- */

async function refreshForItem() {
  state.current = null; $('results').replaceChildren(); $('subNew').value = '';
  ['optPdf', 'optEml'].forEach((id) => { $(id).disabled = false; }); $('optPdf').checked = true; $('optEml').checked = false; $('saveBtn').disabled = false;
  try {
    setStatus('Reading email…');
    state.email = await readEmail();
    state.sensitive = containsSensitive(`${state.email.subject}\n${state.email.body}`);
    renderAttachments();
    if (!state.sensitive) setStatus('Finding the matter…');
    if (!state.matters.length) state.matters = await loadMatters();
    state.ranked = rankMatters(state.email, state.matters);
    const pick = autoPick(state.ranked);
    fillMatterSelect();
    selectMatter(pick ? (pick.matter.uid || pick.matter.id) : null);
    if (!state.sensitive) setStatus(pick ? '' : state.ranked.length ? 'Several possible matters — pick one.' : 'No matter detected — pick one.');
  } catch (e) { setStatus(e.message, 'error'); }
}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Outlook) return;
  const sub = document.querySelector('header .sub');
  if (sub) sub.textContent = 'SharePoint · all matter sites · v1.3.3';
  const auth = createAuth(cfg);
  graph = createGraph({ getToken: auth.getToken, config: cfg, storage: sessionStorage });
  ppClient = createPpClient({ getToken: () => auth.getToken(), config: cfg });
  $('tabMatter').onclick = () => showTab('matter');
  $('tabFile').onclick = () => showTab('file');
  $('matterSel').onchange = () => selectMatter($('matterSel').value);
  $('matterFind').oninput = () => fillMatterSelect($('matterFind').value);
  $('saveBtn').onclick = save;
  await auth.init();
  showTab(new URLSearchParams(location.search).get('tab') === 'file' ? 'file' : 'matter');
  await refreshForItem();
  try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => refreshForItem()); } catch { /* not pinnable here */ }
});
