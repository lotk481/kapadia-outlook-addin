import { parseQuery, folderMatchesMatter, mapDriveItem, dedupeById, presentItems, escapeSearchTerm, toBase64 } from './logic.js';

const GRAPH = 'https://graph.microsoft.com/v1.0';
const SELECT = '$select=id,name,size,webUrl,lastModifiedDateTime,createdDateTime,file,folder,parentReference';

/**
 * Graph client. `getToken()` returns a delegated access token; `fetchImpl` is injectable for tests.
 * Delegated permissions mean each signed-in user only ever sees what SharePoint already lets them see.
 */
export function createGraph({ getToken, config, fetchImpl = (...a) => fetch(...a), base = GRAPH, storage = null }) {
  async function call(url, { raw = false } = {}) {
    const full = url.startsWith('http') ? url : base + url;
    for (let attempt = 0; attempt < 3; attempt++) {
      const res = await fetchImpl(full, { headers: { Authorization: `Bearer ${await getToken()}` } });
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
      return raw ? res : res.json();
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

  return { call, search, resolveDrive, downloadBase64, listFilesUnder, listChildren };
}
