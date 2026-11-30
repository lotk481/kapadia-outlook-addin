// Pure helpers (no DOM, no Office, no network) so they can be unit-tested in Node.
export const ATTACHABLE_EXT = ['pdf', 'doc', 'docx'];
export const MAX_ATTACH_BYTES = 25 * 1024 * 1024; // keep under Exchange's per-message limit

/** Matter-number candidates from a subject/body: 3–5 digit numbers, skipping years 1900-2099 and street/unit numbers. */
export function extractMatterNumbers(text) {
  if (!text) return [];
  const out = [];
  const s = String(text);
  for (const m of s.matchAll(/(?<![\d$.,])(\d{3,5})(?![\d,]|\.\d)/g)) {
    const n = Number(m[1]);
    if (n >= 1900 && n <= 2099) continue;
    const after = s.slice(m.index + m[1].length, m.index + m[1].length + 48);
    // "500 Central Ave" / "Unit 610" are addresses, not matter numbers.
    if (/^\s+(?:[nsew]\.?\s+)?[a-z0-9][a-z0-9'.-]*(?:\s+[a-z][a-z'.-]*){0,3}?\s+(?:street|st|avenue|ave|av|road|rd|drive|dr|lane|ln|place|pl|court|ct|boulevard|blvd|terrace|ter|way|circle|cir|parkway|pkwy|highway|hwy|square|sq|trail|trl|plaza)\b/i.test(after)) continue;
    if (/^\s*(?:unit|apt|apartment|suite|ste\.?)\b/i.test(after)) continue;
    const before = s.slice(Math.max(0, m.index - 12), m.index);
    if (/(?:unit|apt|apartment|suite|ste\.?)\s*$/i.test(before)) continue;
    if (!out.includes(m[1])) out.push(m[1]);
  }
  return out;
}

/** Classify what the user typed: a matter number (3-5 digits, optional #) or free text. */
export function parseQuery(q) {
  const t = String(q || '').trim();
  const m = t.match(/^#?\s*(\d{3,5})$/);
  if (m) return { type: 'matter', number: m[1], text: m[1] };
  return { type: 'text', number: null, text: t };
}

export function extOf(name) {
  const i = String(name).lastIndexOf('.');
  return i < 0 ? '' : name.slice(i + 1).toLowerCase();
}

export function isAttachable(name, allTypes = false) {
  const e = extOf(name);
  return allTypes ? e !== '' : ATTACHABLE_EXT.includes(e);
}

/** Does a folder name belong to this matter? e.g. "4748 Ingenito", "4748 - 12 Main St", "#4748". */
export function folderMatchesMatter(folderName, number) {
  return new RegExp(`(^|[^\\d])#?${number}([^\\d]|$)`).test(String(folderName));
}

const TAGS = [
  ['Rider', /rider|redline|red-line/i],
  ['Contract', /contract|agreement of sale|\bpsa\b/i],
  ['Inspection', /inspection/i],
  ['Deed', /deed|quitclaim/i],
  ['Title', /title|survey|binder|policy|commitment/i],
  ['Closing', /closing|settlement|\bcd\b|\bhud\b|\balta\b/i],
  ['Mortgage', /mortgage|commitment|payoff|lender/i],
];
export function classify(name) {
  for (const [tag, re] of TAGS) if (re.test(name)) return tag;
  return 'Other';
}

/** Key grouping versions of one document: strips version/draft/date noise. */
export function familyKey(name, folder = '') {
  const base = String(name).replace(/\.[^.]+$/, '').toLowerCase()
    .replace(/\b\d{1,2}[-_.\/]\d{1,2}([-_.\/]\d{2,4})?\b/g, ' ')
    .replace(/\bv(er(sion)?)?\s*\d+\b/g, ' ')
    .replace(/\(\d+\)/g, ' ')
    .replace(/\b(final|draft|signed|executed|revised|rev\d*|copy|updated|new|scan(ned)?)\b/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ').trim();
  return `${String(folder).toLowerCase()}|${base}`;
}

/** Map a Graph driveItem to the row model the UI uses. */
export function mapDriveItem(item, driveId, site = null) {
  const parent = item.parentReference || {};
  const path = (parent.path || '').replace(/^.*root:/, '') || '/';
  const isFolder = !!item.folder;
  const row = {
    id: item.id,
    driveId: parent.driveId || driveId,
    parentId: parent.id || '',
    name: item.name,
    modified: item.lastModifiedDateTime || item.createdDateTime || '',
    size: item.size || 0,
    childCount: typeof item.folder?.childCount === 'number' ? item.folder.childCount : undefined,
    folderPath: path,
    webUrl: item.webUrl || '',
    isFolder,
    isFile: !!item.file,
    tag: isFolder ? 'Folder' : classify(item.name || ''),
  };
  if (site) {
    row.siteKey = site.key || '';
    row.siteLabel = site.label || '';
  }
  return row;
}

/** Newest first; ties by name. Invalid/missing dates sort last. */
export function sortNewestFirst(items) {
  const t = (x) => { const v = Date.parse(x.modified); return Number.isNaN(v) ? -Infinity : v; };
  return [...items].sort((a, b) => (t(b) - t(a)) || a.name.localeCompare(b.name));
}

/** Adds isLatest=true to the newest file of each family (same folder + same base name). */
export function markLatest(items) {
  const best = new Map();
  const t = (x) => { const v = Date.parse(x.modified); return Number.isNaN(v) ? -Infinity : v; };
  for (const it of items) {
    const k = familyKey(it.name, it.folderPath);
    if (!best.has(k) || t(it) > t(best.get(k))) best.set(k, it);
  }
  return items.map((it) => ({ ...it, isLatest: best.get(familyKey(it.name, it.folderPath)) === it, familyCount: items.filter((o) => familyKey(o.name, o.folderPath) === familyKey(it.name, it.folderPath)).length }));
}

/** Unique across drives: item ids are not unique across SharePoint libraries. */
export function itemKey(item) {
  return `${item?.driveId || ''}:${item?.id || ''}`;
}

export function dedupeById(items) {
  const seen = new Set();
  return items.filter((i) => {
    const k = itemKey(i);
    if (seen.has(k)) return false;
    seen.add(k);
    return true;
  });
}

export function humanSize(n) {
  if (!n) return '';
  if (n < 1024) return `${n} B`;
  if (n < 1048576) return `${Math.round(n / 1024)} KB`;
  return `${(n / 1048576).toFixed(1)} MB`;
}

export function fmtDate(iso, locale = 'en-US', timeZone = 'America/New_York') {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return '';
  return d.toLocaleString(locale, { timeZone, month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' });
}

/** Escape a value for Graph's search(q='...') path segment. */
export function escapeSearchTerm(q) {
  return encodeURIComponent(String(q).replace(/'/g, "''").replace(/[\\"]/g, ' '));
}

export function toBase64(bytes) {
  let s = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) s += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  return btoa(s);
}

/** Folders A–Z (case-insensitive), then attachable files newest first with isLatest flags. */
export function sortFolders(folders) {
  return [...folders].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
}

export function presentItems(items, allTypes = false) {
  const folders = sortFolders(items.filter((i) => i.isFolder));
  const files = markLatest(sortNewestFirst(items.filter((i) => i.isFile && isAttachable(i.name, allTypes))));
  return [...folders, ...files];
}

export function countFoldersAndFiles(items) {
  return {
    folders: items.filter((i) => i.isFolder).length,
    files: items.filter((i) => i.isFile).length,
  };
}

/** Status line for search results or a browsed folder. */
export function statusCounts(items, { note = '', folderName = '' } = {}) {
  const { folders, files } = countFoldersAndFiles(items);
  const f = `${folders} folder${folders === 1 ? '' : 's'}`;
  const n = `${files} file${files === 1 ? '' : 's'}`;
  if (folderName) return `${f}, ${n} in ${folderName}.`;
  const newest = files ? ', newest first' : '';
  return `${f}, ${n}${newest}. ${note}`.trim();
}

/** Only files can be selected or attached. */
export function isSelectable(item) {
  return !!(item && item.isFile && !item.isFolder);
}

/** Breadcrumb stack: each entry is { id, name, driveId }. Empty stack = search results. */
export function enterFolder(crumbs, folder) {
  return [...crumbs, { id: folder.id, name: folder.name, driveId: folder.driveId, siteKey: folder.siteKey, siteLabel: folder.siteLabel }];
}

export function goBack(crumbs) {
  return crumbs.length ? crumbs.slice(0, -1) : crumbs;
}

export function jumpToCrumb(crumbs, index) {
  if (index < 0) return [];
  return crumbs.slice(0, index + 1);
}

export function currentFolder(crumbs) {
  return crumbs.length ? crumbs[crumbs.length - 1] : null;
}
