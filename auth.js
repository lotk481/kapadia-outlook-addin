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

  async function naaToken() {
    const req = { scopes: config.scopes };
    try { return (await pca.acquireTokenSilent(req)).accessToken; }
    catch { return (await pca.acquireTokenPopup(req)).accessToken; }
  }

  function dialogToken() {
    const cached = JSON.parse(sessionStorage.getItem(SS_KEY) || 'null');
    if (cached && cached.expiresOn - Date.now() > 120000) return Promise.resolve(cached.accessToken);
    return new Promise((resolve, reject) => {
      const url = `${location.origin}${location.pathname.replace(/[^/]*$/, '')}dialog.html`;
      Office.context.ui.displayDialogAsync(url, { height: 60, width: 30, promptBeforeOpen: false }, (r) => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(`Could not open sign-in window: ${r.error.message}`));
        const dlg = r.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
          dlg.close();
          const msg = JSON.parse(arg.message);
          if (msg.error) return reject(new Error(msg.error));
          sessionStorage.setItem(SS_KEY, JSON.stringify(msg));
          resolve(msg.accessToken);
        });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, () => reject(new Error('Sign-in window was closed.')));
      });
    });
  }

  async function getToken() {
    if (!mode) await init();
    return mode === 'naa' ? naaToken() : dialogToken();
  }
  return { init, getToken, get mode() { return mode; } };
}
