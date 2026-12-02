import { parseQuery, folderMatchesMatter, mapDriveItem, dedupeById, presentItems, escapeSearchTerm, toBase64 } from './logic.js?v=1.3.3';
import { parseMatterFolder, isBlockedFolderName, findExistingSubfolder } from './matter.js?v=1.3.3';
import { configuredSites, isSkippedSite, siteFromWebUrl, FIRM_HOSTNAME } from './sites.js?v=1.3.3';

const GRAPH = 'https://graph.microsoft.com/v1.0';
const SELECT = '$select=id,name,size,webUrl,lastModifiedDateTime,createdDateTime,file,folder,parentReference';

function tag(item, site) {
  if (!site) return item;
  return { ...item, siteKey: item.siteKey || site.key, siteLabel: item.siteLabel || site.label };
}

/**
 * Graph client. `getToken()` returns a delegated access token; `fetchImpl` is injectable for tests.
 * Delegated permissions mean each signed-in user only ever sees what SharePoint already lets them see.
 * Search, browse, matter lookup and filing walk every site in config.sites (with a legacy single-site fallback).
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

  const siteDefs = configuredSites(config);
  const resolvedCache = new Map();

  async function resolveOne(def) {
    const key = def.key;
    if (resolvedCache.has(key)) return resolvedCache.get(key);
    const promise = (async () => {
      const cacheKey = `addin.site.${def.hostname}${def.path}.${def.libraryName}`;
      const cached = storage && JSON.parse(storage.getItem(cacheKey) || 'null');
      if (cached?.driveId && cached?.siteId) {
        return { ...def, siteId: cached.siteId, driveId: cached.driveId, displayName: cached.displayName || def.label, webUrl: cached.webUrl || '' };
      }
      const site = await call(`/sites/${def.hostname}:${def.path}?$select=id,displayName,webUrl`);
      const drives = (await call(`/sites/${site.id}/drives?$select=id,name,driveType,webUrl`)).value || [];
      const libs = drives.filter((d) => d.driveType === 'documentLibrary');
      const want = (def.libraryName || '').toLowerCase();
      const pick = (want && libs.find((d) => d.name.toLowerCase() === want))
        || libs.find((d) => /^(documents|shared documents)$/i.test(d.name)) || libs[0];
      if (!pick) throw new Error(`No document library found on ${def.label}.`);
      storage?.setItem(cacheKey, JSON.stringify({ at: Date.now(), siteId: site.id, driveId: pick.id, displayName: site.displayName, webUrl: site.webUrl }));
      return { ...def, siteId: site.id, driveId: pick.id, displayName: site.displayName || def.label, webUrl: site.webUrl, driveWebUrl: pick.webUrl };
    })().catch((e) => { resolvedCache.delete(key); throw e; });
    resolvedCache.set(key, promise);
    return promise;
  }

  /** Sites the signed-in user can actually open. A single 403 does not fail the whole add-in. */
  async function resolveSites() {
    const settled = await Promise.all(siteDefs.map((d) => resolveOne(d).then((s) => ({ ok: true, site: s })).catch((error) => ({ ok: false, def: d, error }))));
    return {
      sites: settled.filter((x) => x.ok).map((x) => x.site),
      skipped: settled.filter((x) => !x.ok).map((x) => ({ label: x.def.label, error: x.error })),
    };
  }

  /** Backward-compatible: first configured site's Documents drive (the Real Estate library in production). */
  let drivePromise = null;
  function resolveDrive() {
    if (!drivePromise) {
      drivePromise = (async () => {
        const { sites, skipped } = await resolveSites();
        if (!sites.length) {
          const first = skipped[0]?.error || new Error('No document library found on the site.');
          throw first;
        }
        return sites[0].driveId;
      })().catch((e) => { drivePromise = null; throw e; });
    }
    return drivePromise;
  }

  /** Breadth-first listing of files and subfolders under a folder, bounded by depth and file count. */
  async function listUnder(driveId, folderId, { maxDepth, maxFiles }, site = null) {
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
            folders.push(tag(mapDriveItem(k, driveId, site), site));
          } else if (k.file) files.push(tag(mapDriveItem(k, driveId, site), site));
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
    const site = folder.siteKey ? { key: folder.siteKey, label: folder.siteLabel } : null;
    const kids = await pages(`/drives/${driveId}/items/${folder.id}/children?$top=200&${SELECT}`);
    return { items: presentItems(kids.map((k) => tag(mapDriveItem(k, driveId, site), site)), allTypes), note: folder.name || '' };
  }

  async function searchOneSite(site, q) {
    const driveId = site.driveId;
    const hits = await pages(`/drives/${driveId}/root/search(q='${escapeSearchTerm(q.text)}')?$top=200&${SELECT}`, 400);
    let collected = hits.map((h) => tag(mapDriveItem(h, driveId, site), site));
    let note = '';
    let tops = [];
    if (q.type === 'matter') {
      let folders = hits.filter((h) => h.folder && folderMatchesMatter(h.name, q.number));
      if (!folders.length) {
        const root = await pages(`/drives/${driveId}/root/children?$top=999&${SELECT}`, 3000);
        folders = root.filter((h) => h.folder && folderMatchesMatter(h.name, q.number));
        if (!folders.length) {
          const subs = await Promise.all(root.filter((h) => h.folder && !/\d{3,5}/.test(h.name)).slice(0, 15).map((h) => pages(`/drives/${driveId}/items/${h.id}/children?$top=999&${SELECT}`, 3000).catch(() => [])));
          folders = subs.flat().filter((h) => h.folder && folderMatchesMatter(h.name, q.number));
        }
      }
      if (site.kind === 'matterSite') {
        const parsed = parseMatterFolder(site.displayName || site.label || '');
        if (parsed && parsed.number === q.number) {
          // The Documents root *is* the matter folder.
          const rootMeta = await call(`/drives/${driveId}/root?$select=id,name,webUrl,folder,parentReference`);
          folders = [{ ...rootMeta, name: rootMeta.name || site.displayName || site.label, folder: rootMeta.folder || {}, parentReference: { ...(rootMeta.parentReference || {}), driveId } }];
        }
      }
      tops = folders.filter((f) => !folders.some((o) => o.id !== f.id && (f.parentReference?.path || '').includes(`/${o.name}`) && folderMatchesMatter(o.name, q.number)));
      const lists = await Promise.all(tops.map((f) => listUnder(driveId, f.id, { maxDepth: config.maxFolderDepth ?? 4, maxFiles: config.maxFilesPerMatter ?? 400 }, site)));
      collected = collected.concat(
        tops.map((f) => tag(mapDriveItem(f, driveId, site), site)),
        ...lists.map((l) => l.folders),
        ...lists.map((l) => l.files),
      );
      if (tops.length) note = `Matter folder${tops.length > 1 ? 's' : ''} on ${site.label}: ${tops.map((f) => f.name).join(' | ')}`;
    }
    return { items: collected, note, tops, site };
  }

  /** Discover a leftover single-matter site (title or URL path contains the matter number) not already in config. */
  async function discoverMatterSites(number, already) {
    const known = new Set(already.map((s) => `${s.hostname}:${s.path}`.toLowerCase()));
    let hits = [];
    try {
      hits = await pages(`/sites?search=${encodeURIComponent(number)}&$select=id,name,displayName,webUrl`, 50);
    } catch { return []; }
    const out = [];
    for (const s of hits) {
      if (isSkippedSite(s.webUrl)) continue;
      const parsed = siteFromWebUrl(s.webUrl);
      if (!parsed || parsed.hostname !== (config.siteHostname || FIRM_HOSTNAME)) continue;
      if (known.has(`${parsed.hostname}:${parsed.path}`.toLowerCase())) continue;
      const title = s.displayName || s.name || parsed.path;
      if (!folderMatchesMatter(title, number) && !folderMatchesMatter(parsed.path, number)) continue;
      try {
        const drives = (await call(`/sites/${s.id}/drives?$select=id,name,driveType,webUrl`)).value || [];
        const libs = drives.filter((d) => d.driveType === 'documentLibrary');
        const pick = libs.find((d) => /^(documents|shared documents)$/i.test(d.name)) || libs[0];
        if (!pick) continue;
        const rootMeta = await call(`/drives/${pick.id}/root?$select=id,name,webUrl,folder,parentReference`);
        out.push({
          site: { key: `discovered-${number}`, label: title, hostname: parsed.hostname, path: parsed.path, kind: 'matterSite', driveId: pick.id, siteId: s.id, displayName: title, webUrl: s.webUrl, driveWebUrl: pick.webUrl },
          root: rootMeta,
        });
      } catch { /* no access */ }
    }
    return out;
  }

  /** Graph Search across the firm's SharePoint (not OneDrive). Best-effort; ignored if the API is unavailable. */
  async function tenantSearch(text) {
    try {
      const res = await call('/search/query', {
        method: 'POST',
        body: {
          requests: [{
            entityTypes: ['driveItem'],
            query: { queryString: `${text} path:"https://${config.siteHostname || FIRM_HOSTNAME}"` },
            from: 0,
            size: 100,
          }],
        },
      });
      const hits = res.value?.[0]?.hitsContainers?.[0]?.hits || [];
      const items = [];
      for (const h of hits) {
        const r = h.resource || {};
        if (isSkippedSite(r.webUrl)) continue;
        const driveId = r.parentReference?.driveId;
        if (!r.id || !driveId) continue;
        const item = {
          id: r.id,
          name: r.name,
          size: r.size || 0,
          webUrl: r.webUrl || '',
          lastModifiedDateTime: r.lastModifiedDateTime,
          file: r.file || (r.folder ? undefined : {}),
          folder: r.folder,
          parentReference: r.parentReference,
        };
        // If Graph didn't flag file vs folder, treat a name with an extension as a file.
        if (!item.folder && !item.file) item.file = {};
        if (item.folder) item.file = undefined;
        const loc = siteFromWebUrl(r.webUrl);
        const site = loc ? { key: loc.path, label: loc.path.replace(/^\/sites\//, '') } : null;
        items.push(tag(mapDriveItem(item, driveId, site), site));
      }
      return items;
    } catch {
      return [];
    }
  }

  /**
   * Search by matter number or free text across every configured site (and, for a matter number,
   * any leftover single-matter site Graph can see). Returns { items, note }.
   */
  async function search(rawQuery, { allTypes = false } = {}) {
    const q = parseQuery(rawQuery);
    if (!q.text) return { items: [], note: 'Enter a matter number or file name.' };
    const { sites, skipped } = await resolveSites();
    if (!sites.length) {
      const first = skipped[0]?.error || new Error('No SharePoint site could be opened.');
      throw first;
    }
    const parts = await Promise.all(sites.map((s) => searchOneSite(s, q).catch((error) => ({ items: [], note: '', tops: [], site: s, error }))));
    let collected = parts.flatMap((p) => p.items);
    const notes = parts.filter((p) => p.note).map((p) => p.note);
    const failed = parts.filter((p) => p.error).map((p) => p.site.label);

    if (q.type === 'matter') {
      const already = sites;
      const discovered = await discoverMatterSites(q.number, already);
      for (const d of discovered) {
        const lists = await listUnder(d.site.driveId, d.root.id, { maxDepth: config.maxFolderDepth ?? 4, maxFiles: config.maxFilesPerMatter ?? 400 }, d.site);
        collected = collected.concat(
          tag(mapDriveItem({ ...d.root, folder: d.root.folder || {}, parentReference: { ...(d.root.parentReference || {}), driveId: d.site.driveId } }, d.site.driveId, d.site), d.site),
          lists.folders,
          lists.files,
        );
        notes.push(`Matter folder on ${d.site.label}: ${d.root.name || d.site.label}`);
      }
    }

    // Tenant-wide search fills in files on sites we didn't walk (and helps when the drive search index lags).
    const extras = await tenantSearch(q.text);
    collected = collected.concat(extras);

    const skipNote = skipped.length ? ` Could not open: ${skipped.map((s) => s.label).join(', ')}.` : '';
    const failNote = failed.length ? ` Search failed on: ${failed.join(', ')}.` : '';
    let note = notes.join(' · ');
    if (!note && q.type === 'matter') note = 'No folder named with that matter number was found; showing file-name matches.';
    note = `${note}${skipNote}${failNote}`.trim();
    return { items: presentItems(dedupeById(collected), allTypes), note };
  }

  /** Download a file as base64 (Graph /content follows its redirect to a pre-authenticated URL). */
  async function downloadBase64(item) {
    const res = await call(`/drives/${item.driveId}/items/${item.id}/content`, { raw: true });
    return toBase64(new Uint8Array(await res.arrayBuffer()));
  }

  /* ---------- Read-mode features: matter folders, filing, tracking lists ---------- */

  /**
   * Matter folders across every configured site. Practice sites: numbered folders at the library root.
   * matterSite entries: the Documents root itself is the matter. Wire/bank folders are never returned.
   */
  async function listMatterFolders() {
    const { sites } = await resolveSites();
    const cacheKey = `addin.matterFolders.${sites.map((s) => s.driveId).join(',')}`;
    const cached = storage && JSON.parse(storage.getItem(cacheKey) || 'null');
    if (cached && Date.now() - cached.at < 10 * 60 * 1000) return cached.list;

    const chunks = await Promise.all(sites.map(async (site) => {
      if (site.kind === 'matterSite') {
        try {
          const root = await call(`/drives/${site.driveId}/root?$select=id,name,webUrl,folder`);
          const title = site.displayName || site.label || root.name;
          const p = parseMatterFolder(title);
          if (!p || isBlockedFolderName(title)) return [];
          return [{ ...p, name: title, id: root.id, driveId: site.driveId, webUrl: root.webUrl || site.webUrl, siteKey: site.key, siteLabel: site.label, sitePath: site.path, trackingKind: site.trackingKind || null, trackingList: site.trackingList || null, kind: 'matterSite' }];
        } catch { return []; }
      }
      try {
        const root = await pages(`/drives/${site.driveId}/root/children?$top=999&$select=id,name,folder,webUrl`, 5000);
        return root.filter((r) => r.folder && !isBlockedFolderName(r.name)).map((r) => {
          const p = parseMatterFolder(r.name);
          return p ? { ...p, id: r.id, driveId: site.driveId, webUrl: r.webUrl, siteKey: site.key, siteLabel: site.label, sitePath: site.path, trackingKind: site.trackingKind || null, trackingList: site.trackingList || null, kind: 'practice' } : null;
        }).filter(Boolean);
      } catch { return []; }
    }));
    const list = chunks.flat();
    storage?.setItem(cacheKey, JSON.stringify({ at: Date.now(), list }));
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

  /** Read a list on a resolved site. displayName is the SharePoint list title. Cached 10 minutes. */
  async function readList(displayName, site = null) {
    const resolved = site?.siteId ? site : (site ? await resolveOne(site) : (await resolveSites()).sites[0]);
    if (!resolved?.siteId) throw new Error(`SharePoint list "${displayName}" not found.`);
    const key = `addin.list.${resolved.key || resolved.path}.${displayName}`;
    const cached = storage && JSON.parse(storage.getItem(key) || 'null');
    if (cached && Date.now() - cached.at < 10 * 60 * 1000) return cached.items;
    const lists = (await call(`/sites/${resolved.siteId}/lists?$select=id,displayName&$top=200`)).value || [];
    const list = lists.find((l) => l.displayName.toLowerCase() === displayName.toLowerCase());
    if (!list) throw new Error(`SharePoint list "${displayName}" not found.`);
    const items = (await pages(`/sites/${resolved.siteId}/lists/${list.id}/items?$expand=fields&$top=500`, 5000)).map((i) => i.fields || {});
    storage?.setItem(key, JSON.stringify({ at: Date.now(), items }));
    return items;
  }

  /** Every configured tracking list, keyed by site key. Missing lists are omitted (empty array). */
  async function readTrackingLists() {
    const { sites } = await resolveSites();
    const out = {};
    await Promise.all(sites.filter((s) => s.trackingList).map(async (s) => {
      try {
        out[s.key] = { kind: s.trackingKind || 'generic', items: await readList(s.trackingList, s) };
      } catch {
        out[s.key] = { kind: s.trackingKind || 'generic', items: [] };
      }
    }));
    return out;
  }

  return { call, search, resolveDrive, resolveSites, downloadBase64, listFilesUnder, listChildren, listMatterFolders, listFolderRaw, ensureSubfolder, uploadNew, readList, readTrackingLists };
}
