// Runs inside the Office dialog: classic MSAL redirect sign-in, then hands the token to the task pane.
/* global msal, Office */
const cfg = window.ADDIN_CONFIG;
const post = (o) => Office.context.ui.messageParent(JSON.stringify(o));

// Which scopes the task pane asked for (?scopes=...). Kept in sessionStorage across the sign-in redirect.
const qs = new URLSearchParams(location.search).get('scopes');
if (qs) sessionStorage.setItem('addin.dialogScopes', qs);
const scopes = (sessionStorage.getItem('addin.dialogScopes') || '').split(' ').filter(Boolean);
const wanted = scopes.length ? scopes : cfg.scopes;

Office.onReady(async () => {
  try {
    const app = new msal.PublicClientApplication({
      auth: { clientId: cfg.clientId, authority: `https://login.microsoftonline.com/${cfg.tenantId}`, redirectUri: `${location.origin}${location.pathname}` },
      cache: { cacheLocation: 'localStorage' },
    });
    await app.initialize();
    let result = await app.handleRedirectPromise();
    if (!result) {
      const account = app.getAllAccounts()[0];
      if (account) {
        try { result = await app.acquireTokenSilent({ scopes: wanted, account }); } catch { /* fall through */ }
      }
    }
    if (!result) return app.loginRedirect({ scopes: wanted });
    post({ accessToken: result.accessToken, expiresOn: result.expiresOn ? new Date(result.expiresOn).getTime() : Date.now() + 3000000 });
  } catch (e) {
    post({ error: e.message || String(e) });
  }
});
