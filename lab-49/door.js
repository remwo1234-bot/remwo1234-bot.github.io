// Signs the person in, asks SharePoint for the app file and starts it. No SharePoint permission: no app.
{
const C = window.DOOR, G = 'https://graph.microsoft.com/v1.0', SITE = `${G}/sites/${C.siteId}`, SCOPES = ['Sites.ReadWrite.All'], $ = s => document.querySelector(s);
const T = {
  mr: { title: 'REMWO ॲप', lead: 'REMWO च्या Microsoft खात्याने sign in करा. SharePoint साइटची परवानगी असलेल्यांनाच ॲप उघडते.', signin: 'Microsoft ने sign in करा', load: 'ॲप उघडत आहे…', none: 'या खात्याला परवानगी नाही', ask: 'परवानगीसाठी Ramesh Shingan (REMWO) यांना सांगा. खाते:', gone: 'ॲपची फाइल SharePoint मध्ये सापडली नाही', err: 'ॲप उघडले नाही', retry: 'पुन्हा प्रयत्न करा', out: 'दुसऱ्या खात्याने sign in करा', home: 'सर्व ॲप्स' },
  en: { title: 'REMWO app', lead: 'Sign in with your REMWO Microsoft account. The app opens only for people who may open the SharePoint site.', signin: 'Sign in with Microsoft', load: 'Opening the app…', none: 'This account has no permission', ask: 'Ask Ramesh Shingan (REMWO) for access. Account:', gone: 'The app file was not found in SharePoint', err: 'The app did not open', retry: 'Try again', out: 'Sign in with another account', home: 'All apps' }
};
let lang = 'mr', app, acc; try { lang = localStorage.getItem('remwo-lang') === 'en' ? 'en' : 'mr'; } catch (e) {}
const t = T[lang]; document.documentElement.lang = lang; document.title = t.title;
const show = (h, p, ...b) => { const m = $('#main'); m.replaceChildren(); for (const [k, x] of [['h1', h], ['p', p]]) if (x) { const e = document.createElement(k); e.textContent = x; m.append(e); } const r = document.createElement('div'); r.className = 'row'; for (const [x, f, c] of b) { const e = document.createElement('button'); e.type = 'button'; e.className = c || 'plain'; e.textContent = x; e.onclick = f; r.append(e); } m.append(r); };
const signOut = () => app.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }), again = () => location.reload();

async function token() {
  try { return (await app.acquireTokenSilent({ scopes: SCOPES, account: acc })).accessToken; }
  catch (e) { if (!(e instanceof msal.InteractionRequiredAuthError)) throw e; await app.acquireTokenRedirect({ scopes: SCOPES, account: acc }); return new Promise(() => {}); }
}
async function call(url, opt = {}) {
  for (let n = 0; ; n++) {
    const r = await fetch(url, { ...opt, headers: { Authorization: 'Bearer ' + await token(), ...opt.headers } });
    if ((r.status === 429 || r.status === 503) && n < 3) { await new Promise(q => setTimeout(q, 1000 * (+r.headers.get('Retry-After') || 2 ** n))); continue; }
    if (r.ok) return r;
    const e = new Error('HTTP ' + r.status); e.status = r.status; e.code = r.status === 403 ? 'invalid_argument' : r.status === 507 ? 'quota_exceeded' : 'unavailable'; throw e;
  }
}
const enc = p => p.split('/').map(encodeURIComponent).join('/'), at = p => `${SITE}/drive/root:/${enc(p)}`;

function start(html) {
  html = html.replace('<head>', () => `<head><link rel="manifest" href="/lab-49/manifest.json"><link rel="icon" href="/lab-49/icon-192.png"><meta name="theme-color" content="#0f4a96"><meta name="robots" content="noindex,nofollow">`);
  document.open(); document.write(html); document.close();
}
(async () => {
  show('', t.load);
  try {
    app = new msal.PublicClientApplication({ auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenant, redirectUri: location.origin + '/' }, cache: { cacheLocation: 'localStorage' } });
    await app.initialize(); const r = await app.handleRedirectPromise(); acc = r?.account || app.getAllAccounts()[0];
    if (!acc) return show(t.title, t.lead, [t.signin, () => app.loginRedirect({ scopes: SCOPES }), 'gold big']);
    await call(`${SITE}?$select=id`);
    const file = n => `${at(C.appFolder + '/' + n)}:/content`, m = await (await call(file('App Version.json'), { cache: 'no-store' })).json();
    const parts = await Promise.all(m.parts.map(async p => { const b = await (await call(file('App Files/' + p.name))).arrayBuffer(); if (b.byteLength !== p.size) throw new Error('part size'); return b; }));
    const raw = await new Response(new Blob(parts).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
    const sum = [...new Uint8Array(await crypto.subtle.digest('SHA-256', raw))].map(x => x.toString(16).padStart(2, '0')).join('');
    if (sum !== m.sha256) throw new Error('app file check');
    start(new TextDecoder().decode(raw));
  } catch (e) {
    if (e.status === 403 || e.status === 404) {
      const site = await call(`${SITE}?$select=id`).then(() => 1, () => 0);
      return site ? show(t.gone, '', [t.retry, again]) : show(t.none, `${t.ask} ${acc.username}`, [t.out, signOut], [t.home, () => location.href = '/']);
    }
    show(t.err, e.message, [t.retry, again]);
  }
})();
}
