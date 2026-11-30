// Site list + URL helpers for the multi-site add-in. Pure (no DOM, no network).

/** SharePoint host of the firm; personal OneDrives live on the -my host. */
export const FIRM_HOSTNAME = 'kapadialaw.sharepoint.com';

const SKIP_PATH = /\/(contentstorage|appcatalog|contentTypeHub|search)(\/|$)/i;
const SKIP_NAME = /vivaengage|donotdelete|botalerts/i;

/**
 * Normalize config.sites, or fall back to the legacy single-site fields
 * (siteHostname / sitePath / libraryName / milestonesList).
 */
export function configuredSites(config) {
  const host = config?.siteHostname || FIRM_HOSTNAME;
  const lib = config?.libraryName || 'Documents';
  if (Array.isArray(config?.sites) && config.sites.length) {
    return config.sites.map((s, i) => normalizeSite(s, { host, lib, index: i }));
  }
  if (config?.sitePath) {
    return [normalizeSite({
      key: 'default',
      label: 'SharePoint',
      hostname: host,
      path: config.sitePath,
      libraryName: lib,
      kind: 'practice',
      trackingList: config.milestonesList || null,
      trackingKind: config.milestonesList ? 'milestones' : null,
    }, { host, lib, index: 0 })];
  }
  return [];
}

function normalizeSite(s, { host, lib, index }) {
  const path = normalizeSitePath(s.path || s.sitePath || '');
  const key = s.key || path.replace(/^\/sites\//i, '').replace(/[^\w-]+/g, '') || `site${index}`;
  const trackingList = s.trackingList || s.milestonesList || null;
  const trackingKind = s.trackingKind || (trackingList && /case milestones/i.test(trackingList) ? 'milestones' : (trackingList ? 'generic' : null));
  return {
    key,
    label: s.label || key,
    hostname: s.hostname || host,
    path,
    libraryName: s.libraryName || lib,
    kind: s.kind === 'matterSite' ? 'matterSite' : 'practice',
    trackingList,
    trackingKind,
  };
}

export function normalizeSitePath(path) {
  const p = String(path || '').trim();
  if (!p) return '';
  try {
    if (/^https?:/i.test(p)) {
      const u = new URL(p);
      return u.pathname.replace(/\/+$/, '') || '/';
    }
  } catch { /* ignore */ }
  return p.startsWith('/') ? p.replace(/\/+$/, '') : `/${p.replace(/\/+$/, '')}`;
}

/** True for personal OneDrives and SharePoint system sites that are never matter libraries. */
export function isSkippedSite(webUrl) {
  const u = String(webUrl || '');
  if (!u) return true;
  if (/-my\.sharepoint\.com/i.test(u) || /\/personal\//i.test(u)) return true;
  if (SKIP_PATH.test(u)) return true;
  if (SKIP_NAME.test(u)) return true;
  return false;
}

/** Parse https://kapadialaw.sharepoint.com/sites/Lease/Shared Documents/... → { hostname, path }. */
export function siteFromWebUrl(webUrl) {
  try {
    const u = new URL(webUrl);
    const host = u.hostname;
    const m = u.pathname.match(/^(\/sites\/[^/]+)/i);
    const path = m ? m[1] : (u.pathname.split('/').slice(0, 2).join('/') || '');
    return { hostname: host, path };
  } catch {
    return null;
  }
}

/** Prefer a unique key of driveId:itemId (item ids are not unique across drives). */
export function itemKey(item) {
  return `${item?.driveId || ''}:${item?.id || ''}`;
}
