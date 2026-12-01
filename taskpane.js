import { extractMatterNumbers, humanSize, fmtDate, MAX_ATTACH_BYTES, isSelectable, enterFolder, goBack, jumpToCrumb, currentFolder, statusCounts } from './logic.js?v=1.3.2';
import { createAuth } from './auth.js?v=1.3.2';
import { createGraph } from './graph.js?v=1.3.2';

/* global Office */
const cfg = window.ADDIN_CONFIG;
const $ = (id) => document.getElementById(id);
const state = { items: [], selected: new Map(), attachedNames: new Set(), crumbs: [], searchItems: [], searchNote: '' };
let graph;

const FOLDER_ICON = '<svg class="icon-folder" viewBox="0 0 16 16" aria-hidden="true"><path fill="currentColor" d="M1.75 3.5A1.25 1.25 0 0 1 3 2.25h2.3c.3 0 .58.11.8.31l.9.84h5.75A1.25 1.25 0 0 1 14 4.65v7.6A1.25 1.25 0 0 1 12.75 13.5h-9.5A1.25 1.25 0 0 1 2 12.25v-8.5c0-.14.11-.25.25-.25Z"/></svg>';

function setStatus(msg, cls = '') { const s = $('status'); s.textContent = msg; s.className = cls; }
const officeItem = () => Office.context.mailbox.item; // works in new-message, reply, and forward compose
const asyncCall = (fn) => new Promise((res, rej) => fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error.message)))));

async function loadAttached() {
  try { state.attachedNames = new Set((await asyncCall((cb) => officeItem().getAttachmentsAsync(cb))).map((a) => a.name.toLowerCase())); } catch { /* optional */ }
}

async function prefillFromSubject() {
  try {
    const subject = await asyncCall((cb) => officeItem().subject.getAsync(cb));
    const nums = extractMatterNumbers(subject);
    const chips = $('chips'); chips.replaceChildren();
    nums.forEach((n) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'chip'; b.textContent = `Matter ${n}`; b.onclick = () => { $('q').value = n; runSearch(); }; chips.append(b); });
    if (nums.length) { $('q').value = nums[0]; runSearch(); }
  } catch { /* not in compose or no subject */ }
}

function renderCrumbs() {
  const nav = $('nav');
  const crumbsEl = $('crumbs');
  crumbsEl.replaceChildren();
  if (!state.crumbs.length) { nav.hidden = true; return; }
  nav.hidden = false;
  const addCrumb = (label, onClick, current) => {
    if (onClick) {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'link'; b.textContent = label; b.onclick = onClick;
      crumbsEl.append(b);
    } else {
      const s = document.createElement('span'); s.className = 'here'; s.textContent = label; crumbsEl.append(s);
    }
    if (!current) {
      const sep = document.createElement('span'); sep.className = 'sep'; sep.textContent = '/'; sep.setAttribute('aria-hidden', 'true'); crumbsEl.append(sep);
    }
  };
  addCrumb('Search results', () => goTo(-1), false);
  state.crumbs.forEach((c, i) => addCrumb(c.name, i === state.crumbs.length - 1 ? null : () => goTo(i), i === state.crumbs.length - 1));
}

function folderMeta(it) {
  const bits = [];
  if (it.siteLabel) bits.push(it.siteLabel);
  if (typeof it.childCount === 'number' && it.childCount > 0) bits.push(`${it.childCount} item${it.childCount === 1 ? '' : 's'}`);
  if (it.folderPath && it.folderPath !== '/') bits.push(it.folderPath);
  return bits.join(' · ');
}

function render() {
  const ul = $('results'); ul.replaceChildren();
  state.items.forEach((it) => {
    const li = document.createElement('li');
    li.className = `row${it.isFolder ? ' folder' : it.isLatest ? '' : ' old'}`;
    let lead;
    if (it.isFolder) {
      lead = document.createElement('span'); lead.className = 'icon-wrap'; lead.innerHTML = FOLDER_ICON;
    } else {
      lead = document.createElement('input'); lead.type = 'checkbox'; lead.checked = state.selected.has(it.id); lead.setAttribute('aria-label', `Select ${it.name}`);
      lead.onchange = () => { if (lead.checked) state.selected.set(it.id, it); else state.selected.delete(it.id); updateBar(); };
    }
    const info = document.createElement('div');
    const name = document.createElement('div'); name.className = 'name';
    if (it.isFolder) {
      const btn = document.createElement('button'); btn.type = 'button'; btn.className = 'link name-btn'; btn.textContent = it.name;
      btn.onclick = () => openFolder(it);
      name.append(btn);
      li.onclick = (e) => { if (!e.target.closest('a, button')) openFolder(it); };
    } else {
      name.textContent = it.name;
    }
    const badges = document.createElement('div');
    const mk = (t, c) => { const s = document.createElement('span'); s.className = `badge ${c || ''}`; s.textContent = t; badges.append(s); };
    if (it.siteLabel) mk(it.siteLabel, 'site');
    if (it.isFolder) mk('Folder', 'folder');
    else {
      if (it.isLatest && it.familyCount > 1) mk('Latest', 'latest');
      mk(it.tag);
      if (state.attachedNames.has(it.name.toLowerCase())) mk('Already attached', 'attached');
    }
    const meta = document.createElement('div'); meta.className = 'meta';
    meta.textContent = it.isFolder ? folderMeta(it) : `${fmtDate(it.modified)} · ${humanSize(it.size)} · ${it.folderPath}${it.siteLabel ? ` · ${it.siteLabel}` : ''}`;
    info.append(name, badges, meta);
    const act = document.createElement('div'); act.className = 'actions';
    if (!it.isFolder) {
      const btn = document.createElement('button'); btn.textContent = 'Attach'; btn.onclick = () => attach([it], btn);
      act.append(btn);
    }
    if (it.webUrl) {
      const open = document.createElement('a'); open.href = it.webUrl; open.target = '_blank'; open.rel = 'noopener'; open.textContent = 'Open';
      act.append(open);
    }
    li.append(lead, info, act); ul.append(li);
  });
  $('bar').hidden = !state.items.length && !state.selected.size; updateBar();
  renderCrumbs();
}
function updateBar() { const n = state.selected.size; const b = $('attachSel'); b.disabled = !n; b.textContent = `Attach selected (${n})`; }

async function attach(items, btn) {
  let ok = 0; const errs = [];
  items = items.filter(isSelectable);
  if (btn) btn.disabled = true;
  for (const it of items) {
    try {
      if (it.size > MAX_ATTACH_BYTES) throw new Error(`${it.name} is ${humanSize(it.size)} (over the 25 MB limit)`);
      setStatus(`Attaching ${it.name}…`);
      const b64 = await graph.downloadBase64(it);
      await asyncCall((cb) => officeItem().addFileAttachmentFromBase64Async(b64, it.name, { isInline: false }, cb));
      state.attachedNames.add(it.name.toLowerCase()); state.selected.delete(it.id); ok++;
    } catch (e) { errs.push(`${it.name}: ${e.message}`); }
  }
  if (btn) btn.disabled = false;
  render();
  setStatus(errs.length ? `${ok} attached. Problems: ${errs.join('; ')}` : `${ok} file${ok === 1 ? '' : 's'} attached.`, errs.length ? 'error' : 'ok');
}

async function loadFolder(folder) {
  setStatus(`Opening ${folder.name}…`);
  const { items, note } = await graph.listChildren(folder, { allTypes: $('allTypes').checked });
  state.items = items; render();
  setStatus(statusCounts(items, { folderName: note || folder.name }));
}

async function openFolder(folder) {
  state.crumbs = enterFolder(state.crumbs, folder);
  try { await loadFolder(folder); }
  catch (e) { state.crumbs = goBack(state.crumbs); renderCrumbs(); setStatus(e.message, 'error'); }
}

async function goTo(index) {
  state.crumbs = jumpToCrumb(state.crumbs, index);
  const cur = currentFolder(state.crumbs);
  if (!cur) {
    state.items = state.searchItems; render();
    setStatus(state.searchItems.length ? statusCounts(state.searchItems, { note: state.searchNote }) : `No files found. ${state.searchNote}`);
    return;
  }
  try { await loadFolder(cur); }
  catch (e) { setStatus(e.message, 'error'); }
}

async function runSearch() {
  const q = $('q').value.trim();
  if (!q) return;
  setStatus('Searching…'); $('go').disabled = true; state.selected.clear(); state.crumbs = [];
  try {
    await loadAttached();
    const { items, note } = await graph.search(q, { allTypes: $('allTypes').checked });
    state.items = items; state.searchItems = items; state.searchNote = note; render();
    setStatus(items.length ? statusCounts(items, { note }) : `No files found. ${note}`);
  } catch (e) { setStatus(e.message, 'error'); }
  finally { $('go').disabled = false; }
}

async function onAllTypesChange() {
  const cur = currentFolder(state.crumbs);
  if (cur) {
    try { await loadFolder(cur); } catch (e) { setStatus(e.message, 'error'); }
  } else if ($('q').value.trim()) {
    runSearch();
  }
}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Outlook) return;
  const auth = createAuth(cfg);
  graph = createGraph({ getToken: auth.getToken, config: cfg, storage: sessionStorage });
  $('searchForm').addEventListener('submit', (e) => { e.preventDefault(); runSearch(); });
  $('allTypes').addEventListener('change', onAllTypesChange);
  $('back').addEventListener('click', () => goTo(state.crumbs.length - 2));
  $('attachSel').addEventListener('click', () => attach([...state.selected.values()], $('attachSel')));
  if (/__CLIENT_ID__|__TENANT_ID__/.test(cfg.clientId + cfg.tenantId)) { setStatus('Not configured: run scripts/configure.mjs (see README).', 'error'); return; }
  await auth.init();
  prefillFromSubject();
});
