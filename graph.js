import { parseQuery, folderMatchesMatter, mapDriveItem, dedupeById, presentItems, escapeSearchTerm, toBase64 } from './logic.js';
import { parseMatterFolder, isBlockedFolderName, findExistingSubfolder } from './matter.js';

const GRAPH = 'https://graph.microsoft.com/v1.0';
const SELECT = '$select=id,name,size,webUrl,lastModifiedDateTime,createdDateTime,file,folder,parentReference';

/**
 * Graph client. `getToken()` returns a delegated access token; `fetchImpl` is injectable for tests.
 * Delegated permissions mean each signed-in user only ever sees what SharePoint already lets them see.
 */
export function createGraph({ getToken, config, fetchImpl = (...a) => fetch(...a), base = GRAPH, storage = null }) {
  /**
   * One Graph request with retry on 429/503. `write: true` asks for the write scopes (config.writeScopes),
   * which need admin consent for Sites.ReadWrite.All; reads keep using the read-only scopes.
   */
  async function call(url, { raw = false, method = 'GET', body, headers = {}, write = false } = {}) {
    const full = url.startsWith('http') ? url : base + url;
    for (let attempt = 0; attempt < 3; attempt++) {
      const token = await getToken(write ? (config.writeScopes || ['Sites.ReadWrite.All']) : undefined);
      const h = { Authorization: `Bearer ${token}`, ...headers };
      let payload = body;
      if (body && !(body instanceof Uint8Array) && !(body instanceof ArrayBuffer) && typeof body === 'object') { payload = JSON.stringify(body); h['Content-Type'] = 'application/json'; }
      const res = await fetchImpl(full, { method, headers: h, body: payload });
      if (res.status === 429 || res.status === 503) {
        const wait = Number(res.headers?.get?.('Retry-After') || 1) * 1000;
        await new Promise((r) => setTimeout(r, Math.min(wait, 5000)));
        continue;
      }
      if (!res.ok) {
        let detail = '';
        try { detail = (await res.json())?.error?.message || ''; } catch { /* ignore */ }
        const err = new Error(`Graph ${res.status}${detail ? `: ${detail}` : ''}`);
        err.status = res.status;
        throw err;
      }
      if (raw) return res;
      if (res.status === 204) return {};
      return res.json();
    }
    throw new Error('Graph is throttling requests; try again in a moment.');
  }

  async function pages(url, limit = 1000) {
    const out = [];
    let next = url;
    while (next && out.length < limit) {
      const j = await call(next);
      out.push(...(j.value || []));
      next = j['@odata.nextLink'];
    }
    return out;
  }

  let drivePromise = null;
  function resolveDrive() {
    if (!drivePromise) {
      drivePromise = (async () => {
        const key = `addin.drive.${config.siteHostname}${config.sitePath}.${config.libraryName}`;
        const cached = storage?.getItem(key);
        if (cached) return cached;
        const site = await call(`/sites/${config.siteHostname}:${config.sitePath}?$select=id`);
        const drives = (await call(`/sites/${site.id}/drives?$select=id,name,driveType`)).value || [];
        const libs = drives.filter((d) => d.driveType === 'documentLibrary');
        const want = (config.libraryName || '').toLowerCase();
        const pick = (want && libs.find((d) => d.name.toLowerCase() === want))
          || libs.find((d) => /^(documents|shared documents)$/i.test(d.name)) || libs[0];
        if (!pick) throw new Error('No document library found on the site.');
        storage?.setItem(key, pick.id);
        return pick.id;
      })().catch((e) => { drivePromise = null; throw e; });
    }
    return drivePromise;
  }

  /** Breadth-first listing of files and subfolders under a folder, bounded by depth and file count. */
  async function listUnder(driveId, folderId, { maxDepth, maxFiles }) {
    const files = [];
    const folders = [];
    let level = [folderId];
    for (let depth = 0; depth <= maxDepth && level.length && files.length < maxFiles; depth++) {
      const nextLevel = [];
      const batches = await Promise.all(level.map((id) => pages(`/drives/${driveId}/items/${id}/children?$top=200&${SELECT}`)));
      for (const kids of batches) {
        for (const k of kids) {
          if (k.folder) {
            nextLevel.push(k.id);
            folders.push(mapDriveItem(k, driveId));
          } else if (k.file) files.push(mapDriveItem(k, driveId));
        }
      }
      level = nextLevel;
    }
    return { files: files.slice(0, maxFiles), folders };
  }

  async function listFilesUnder(driveId, folderId, opts) {
    return (await listUnder(driveId, folderId, opts)).files;
  }

  /** Immediate children of a folder: folders first, then attachable files. */
  async function listChildren(folder, { allTypes = false } = {}) {
    const driveId = folder.driveId;
    const kids = await pages(`/drives/${driveId}/items/${folder.id}/children?$top=200&${SELECT}`);
    return { items: presentItems(kids.map((k) => mapDriveItem(k, driveId)), allTypes), note: folder.name || '' };
  }

  /**
   * Search by matter number or free text. Returns { items, note }: folders first, then files newest first with isLatest flags.
   * Matter number: find folders whose name contains the number (anywhere in the library), include those folders
   * and their subfolders, list their files, plus any files matching the number by name. Text: Graph drive search.
   */
  async function search(rawQuery, { allTypes = false } = {}) {
    const q = parseQuery(rawQuery);
    if (!q.text) return { items: [], note: 'Enter a matter number or file name.' };
    const driveId = await resolveDrive();
    const hits = await pages(`/drives/${driveId}/root/search(q='${escapeSearchTerm(q.text)}')?$top=200&${SELECT}`, 400);
    let collected = hits.map((h) => mapDriveItem(h, driveId));
    let note = '';
    if (q.type === 'matter') {
      let folders = hits.filter((h) => h.folder && folderMatchesMatter(h.name, q.number));
      if (!folders.length) {
        // Search index can lag behind new folders: fall back to scanning the library root and one level down.
        const root = await pages(`/drives/${driveId}/root/children?$top=999&${SELECT}`, 3000);
        folders = root.filter((h) => h.folder && folderMatchesMatter(h.name, q.number));
        if (!folders.length) {
          const subs = await Promise.all(root.filter((h) => h.folder && !/\d{4}/.test(h.name)).slice(0, 15).map((h) => pages(`/drives/${driveId}/items/${h.id}/children?$top=999&${SELECT}`, 3000).catch(() => [])));
          folders = subs.flat().filter((h) => h.folder && folderMatchesMatter(h.name, q.number));
        }
      }
      // Prefer top-most matter folders (a subfolder called "4748 deed" is already inside the matter folder).
      const tops = folders.filter((f) => !folders.some((o) => o.id !== f.id && (f.parentReference?.path || '').includes(`/${o.name}`) && folderMatchesMatter(o.name, q.number)));
      const lists = await Promise.all(tops.map((f) => listUnder(driveId, f.id, { maxDepth: config.maxFolderDepth ?? 4, maxFiles: config.maxFilesPerMatter ?? 400 })));
      collected = collected.concat(
        tops.map((f) => mapDriveItem(f, driveId)),
        ...lists.map((l) => l.folders),
        ...lists.map((l) => l.files),
      );
      note = tops.length ? `Matter folder${tops.length > 1 ? 's' : ''}: ${tops.map((f) => f.name).join(' | ')}` : 'No folder named with that matter number was found; showing file-name matches.';
    }
    return { items: presentItems(dedupeById(collected), allTypes), note };
  }

  /** Download a file as base64 (Graph /content follows its redirect to a pre-authenticated URL). */
  async function downloadBase64(item) {
    const res = await call(`/drives/${item.driveId}/items/${item.id}/content`, { raw: true });
    return toBase64(new Uint8Array(await res.arrayBuffer()));
  }

  /* ---------- Read-mode features: matter folders, filing, Case Milestones ---------- */

  /** Root matter folders of the library ("4772 - Dodeja ..."), parsed. Wire/bank folders are never returned. */
  async function listMatterFolders() {
    const driveId = await resolveDrive();
    const key = `addin.matterFolders.${driveId}`;
    const cached = storage && JSON.parse(storage.getItem(key) || 'null');
    if (cached && Date.now() - cached.at < 10 * 60 * 1000) return cached.list;
    const root = await pages(`/drives/${driveId}/root/children?$top=999&$select=id,name,folder,webUrl`, 5000);
    const list = root.filter((r) => r.folder && !isBlockedFolderName(r.name)).map((r) => {
      const p = parseMatterFolder(r.name);
      return p ? { ...p, id: r.id, driveId, webUrl: r.webUrl } : null;
    }).filter(Boolean);
    storage?.setItem(key, JSON.stringify({ at: Date.now(), list }));
    return list;
  }

  /** Immediate children (files and folders) of a folder with name + size, for the duplicate check. */
  async function listFolderRaw(driveId, folderId) {
    const kids = await pages(`/drives/${driveId}/items/${folderId}/children?$top=999&$select=id,name,size,folder,file,webUrl`, 5000);
    return kids.map((k) => ({ id: k.id, name: k.name, size: k.size || 0, isFolder: !!k.folder, webUrl: k.webUrl }));
  }

  /** Return the subfolder `name` under parent (reusing "Inspections" for "Inspection" etc.); create it if missing. */
  async function ensureSubfolder(driveId, parentId, name) {
    if (isBlockedFolderName(name)) throw new Error('Wire/bank folders are not used by this add-in.');
    const kids = await listFolderRaw(driveId, parentId);
    const existing = findExistingSubfolder(kids.filter((k) => k.isFolder).map((k) => k.name), name);
    if (existing) return { ...kids.find((k) => k.isFolder && k.name === existing), driveId, created: false };
    try {
      const made = await call(`/drives/${driveId}/items/${parentId}/children`, { method: 'POST', write: true, body: { name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' } });
      return { id: made.id, name: made.name, webUrl: made.webUrl, driveId, isFolder: true, created: true };
    } catch (e) {
      if (e.status !== 409) throw e;
      const again = (await listFolderRaw(driveId, parentId)).find((k) => k.isFolder && k.name.toLowerCase() === name.toLowerCase());
      if (!again) throw e;
      return { ...again, driveId, created: false };
    }
  }

  /** Upload bytes as a new file; never overwrites (conflictBehavior=fail). Large files use an upload session. */
  async function uploadNew(driveId, parentId, name, bytes, { chunkSize = 320 * 1024 * 12 } = {}) {
    const enc = encodeURIComponent(name);
    if (bytes.length <= 4 * 1024 * 1024) {
      return call(`/drives/${driveId}/items/${parentId}:/${enc}:/content?@microsoft.graph.conflictBehavior=fail`, {
        method: 'PUT', write: true, body: bytes, headers: { 'Content-Type': 'application/octet-stream' },
      });
    }
    const session = await call(`/drives/${driveId}/items/${parentId}:/${enc}:/createUploadSession`, {
      method: 'POST', write: true, body: { item: { '@microsoft.graph.conflictBehavior': 'fail', name } },
    });
    let last = null;
    for (let start = 0; start < bytes.length; start += chunkSize) {
      const end = Math.min(start + chunkSize, bytes.length);
      // The upload URL is pre-authenticated: no Authorization header may be sent to it.
      const res = await fetchImpl(session.uploadUrl, {
        method: 'PUT', body: bytes.subarray(start, end),
        headers: { 'Content-Range': `bytes ${start}-${end - 1}/${bytes.length}`, 'Content-Length': String(end - start) },
      });
      if (!res.ok && res.status !== 202) { const err = new Error(`Upload failed (${res.status})`); err.status = res.status; throw err; }
      last = res.status === 202 ? null : await res.json().catch(() => null);
    }
    return last || {};
  }

  /** Case Milestones (or another list on the same site) items as plain field objects. Cached 10 minutes. */
  let sitePromise = null;
  const siteId = () => (sitePromise ||= call(`/sites/${config.siteHostname}:${config.sitePath}?$select=id`).then((s) => s.id).catch((e) => { sitePromise = null; throw e; }));
  async function readList(displayName) {
    const key = `addin.list.${displayName}`;
    const cached = storage && JSON.parse(storage.getItem(key) || 'null');
    if (cached && Date.now() - cached.at < 10 * 60 * 1000) return cached.items;
    const sid = await siteId();
    const lists = (await call(`/sites/${sid}/lists?$select=id,displayName&$top=200`)).value || [];
    const list = lists.find((l) => l.displayName.toLowerCase() === displayName.toLowerCase());
    if (!list) throw new Error(`SharePoint list "${displayName}" not found.`);
    const items = (await pages(`/sites/${sid}/lists/${list.id}/items?$expand=fields&$top=500`, 5000)).map((i) => i.fields || {});
    storage?.setItem(key, JSON.stringify({ at: Date.now(), items }));
    return items;
  }

  return { call, search, resolveDrive, downloadBase64, listFilesUnder, listChildren, listMatterFolders, listFolderRaw, ensureSubfolder, uploadNew, readList };
}
