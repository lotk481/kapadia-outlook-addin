// Delegated sign-in. Preferred: Nested App Authentication (silent SSO from Outlook's own sign-in).
// Fallback: an Office dialog (dialog.html) that signs in with a redirect and posts the token back.
/* global msal, Office */
const SS_KEY = 'addin.dialogToken';

export function createAuth(config) {
  const authority = `https://login.microsoftonline.com/${config.tenantId}`;
  let pca = null;
  let mode = null;

  async function init() {
    const naa = typeof Office !== 'undefined' && Office.context?.requirements?.isSetSupported?.('NestedAppAuth', '1.1');
    if (naa) {
      try {
        pca = await msal.createNestablePublicClientApplication({ auth: { clientId: config.clientId, authority } });
        mode = 'naa';
        return mode;
      } catch (e) { console.warn('NAA unavailable, using dialog sign-in', e); }
    }
    mode = 'dialog';
    return mode;
  }

  async function naaToken(scopes) {
    const req = { scopes };
    try { return (await pca.acquireTokenSilent(req)).accessToken; }
    catch { return (await pca.acquireTokenPopup(req)).accessToken; }
  }

  function dialogToken(scopes) {
    const key = `${SS_KEY}.${scopes.join(' ')}`;
    const cached = JSON.parse(sessionStorage.getItem(key) || 'null');
    if (cached && cached.expiresOn - Date.now() > 120000) return Promise.resolve(cached.accessToken);
    return new Promise((resolve, reject) => {
      const url = `${location.origin}${location.pathname.replace(/[^/]*$/, '')}dialog.html?scopes=${encodeURIComponent(scopes.join(' '))}`;
      Office.context.ui.displayDialogAsync(url, { height: 60, width: 30, promptBeforeOpen: false }, (r) => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(`Could not open sign-in window: ${r.error.message}`));
        const dlg = r.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
          dlg.close();
          const msg = JSON.parse(arg.message);
          if (msg.error) return reject(new Error(msg.error));
          sessionStorage.setItem(key, JSON.stringify(msg));
          resolve(msg.accessToken);
        });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, () => reject(new Error('Sign-in window was closed.')));
      });
    });
  }

  /** scopes defaults to the read-only config.scopes; File to Matter passes config.writeScopes for uploads. */
  async function getToken(scopes) {
    const sc = scopes && scopes.length ? scopes : config.scopes;
    if (!mode) await init();
    try {
      return await (mode === 'naa' ? naaToken(sc) : dialogToken(sc));
    } catch (e) {
      const m = String(e?.message || e);
      if (/AADSTS65001|consent_required|AADSTS90094|admin/i.test(m)) {
        const err = new Error(`Needs admin consent for ${sc.join(', ')} on the add-in's app registration (Entra). Ask Tejas to grant it; nothing was saved.`);
        err.consent = true; throw err;
      }
      throw e;
    }
  }
  return { init, getToken, get mode() { return mode; } };
}
