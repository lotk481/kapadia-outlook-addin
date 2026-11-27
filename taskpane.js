import { extractMatterNumbers, humanSize, fmtDate, MAX_ATTACH_BYTES } from './logic.js';
import { createAuth } from './auth.js';
import { createGraph } from './graph.js';

/* global Office */
const cfg = window.ADDIN_CONFIG;
const $ = (id) => document.getElementById(id);
const state = { items: [], selected: new Set(), attachedNames: new Set() };
let graph;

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

function render() {
  const ul = $('results'); ul.replaceChildren();
  state.items.forEach((it) => {
    const li = document.createElement('li'); li.className = `row${it.isLatest ? '' : ' old'}`;
    const cb = document.createElement('input'); cb.type = 'checkbox'; cb.checked = state.selected.has(it.id); cb.setAttribute('aria-label', `Select ${it.name}`);
    cb.onchange = () => { cb.checked ? state.selected.add(it.id) : state.selected.delete(it.id); updateBar(); };
    const info = document.createElement('div');
    const name = document.createElement('div'); name.className = 'name'; name.textContent = it.name;
    const badges = document.createElement('div');
    const mk = (t, c) => { const s = document.createElement('span'); s.className = `badge ${c || ''}`; s.textContent = t; badges.append(s); };
    if (it.isLatest && it.familyCount > 1) mk('Latest', 'latest');
    mk(it.tag);
    if (state.attachedNames.has(it.name.toLowerCase())) mk('Already attached', 'attached');
    const meta = document.createElement('div'); meta.className = 'meta';
    meta.textContent = `${fmtDate(it.modified)} · ${humanSize(it.size)} · ${it.folderPath}`;
    info.append(name, badges, meta);
    const act = document.createElement('div'); act.className = 'actions';
    const btn = document.createElement('button'); btn.textContent = 'Attach'; btn.onclick = () => attach([it], btn);
    const open = document.createElement('a'); open.href = it.webUrl; open.target = '_blank'; open.rel = 'noopener'; open.textContent = 'Open'; 
    act.append(btn, open);
    li.append(cb, info, act); ul.append(li);
  });
  $('bar').hidden = !state.items.length; updateBar();
}
function updateBar() { const n = state.selected.size; const b = $('attachSel'); b.disabled = !n; b.textContent = `Attach selected (${n})`; }

async function attach(items, btn) {
  let ok = 0; const errs = [];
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

async function runSearch() {
  const q = $('q').value.trim();
  if (!q) return;
  setStatus('Searching…'); $('go').disabled = true; state.selected.clear();
  try {
    await loadAttached();
    const { items, note } = await graph.search(q, { allTypes: $('allTypes').checked });
    state.items = items; render();
    setStatus(items.length ? `${items.length} file${items.length === 1 ? '' : 's'}, newest first. ${note}` : `No files found. ${note}`);
  } catch (e) { setStatus(e.message, 'error'); }
  finally { $('go').disabled = false; }
}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Outlook) return;
  const auth = createAuth(cfg);
  graph = createGraph({ getToken: auth.getToken, config: cfg, storage: sessionStorage });
  $('searchForm').addEventListener('submit', (e) => { e.preventDefault(); runSearch(); });
  $('allTypes').addEventListener('change', runSearch);
  $('attachSel').addEventListener('click', () => attach(state.items.filter((i) => state.selected.has(i.id)), $('attachSel')));
  if (/__CLIENT_ID__|__TENANT_ID__/.test(cfg.clientId + cfg.tenantId)) { setStatus('Not configured: run scripts/configure.mjs (see README).', 'error'); return; }
  await auth.init();
  prefillFromSubject();
});
