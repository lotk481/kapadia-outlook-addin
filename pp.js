// Browser client for the firm's PracticePanther token service (see pp-service/). Feature-flagged: config.pp.enabled.
// The add-in never sees PracticePanther credentials: it sends its own Microsoft token to the service, which holds the
// PracticePanther secret/tokens and returns a small read-only summary of one matter.
export function createPpClient({ getToken, config, fetchImpl = (...a) => fetch(...a) }) {
  const pp = config.pp || {};
  const enabled = () => !!(pp.enabled && /^https:\/\//.test(pp.serviceUrl || ''));
  const cache = new Map();
  /** Returns { summary } on success, or { summary: null, reason } when off / not connected / not found / unavailable. Never throws. */
  async function getMatter(number) {
    if (!enabled()) return { summary: null, reason: 'disabled' };
    const hit = cache.get(number);
    if (hit && Date.now() - hit.at < 60000) return hit.v;
    let v;
    try {
      const token = await getToken();
      const res = await fetchImpl(`${pp.serviceUrl.replace(/\/+$/, '')}/api/pp/matter?number=${encodeURIComponent(number)}`, { headers: { Authorization: `Bearer ${token}` } });
      if (res.ok) v = { summary: await res.json() };
      else {
        let j = {}; try { j = await res.json(); } catch { /* ignore */ }
        const reasons = { pp_not_connected: 'PracticePanther is not connected yet (admin step).', pp_reconnect_needed: 'PracticePanther sign-in expired (admin must reconnect).', matter_not_found: 'Matter not found in PracticePanther.', pp_rate_limited: 'PracticePanther is busy; try again shortly.', not_allowed: 'This account is not allowed to use the matter service.' };
        v = { summary: null, reason: reasons[j.error] || `PracticePanther data unavailable (${res.status}).` };
      }
    } catch (e) { v = { summary: null, reason: 'PracticePanther data unavailable (service unreachable).' }; }
    if (v.summary || v.reason.startsWith('Matter not found')) cache.set(number, { at: Date.now(), v });
    return v;
  }
  return { enabled, getMatter };
}
