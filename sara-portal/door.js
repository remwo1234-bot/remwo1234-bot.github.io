// Signs the person in, opens the newest portal file of the folder and keeps that person's entries in a file of their own.
{
const C = window.DOOR, G = 'https://graph.microsoft.com/v1.0', SITE = `${G}/sites/${C.siteId}`, SCOPES = ['Sites.ReadWrite.All'];
const T = {
  mr: { title: 'प्रकल्प portal', lead: 'REMWO च्या Microsoft खात्याने sign in करा.', signin: 'Microsoft ने sign in करा', load: 'Portal उघडत आहे…', none: 'या खात्याला परवानगी नाही', ask: 'परवानगीसाठी Ramesh Shingan (REMWO) यांना सांगा. खाते:', gone: 'Portal ची फाइल SharePoint मध्ये सापडली नाही', err: 'Portal उघडले नाही', retry: 'पुन्हा प्रयत्न करा', out: 'दुसऱ्या खात्याने sign in करा' },
  en: { title: 'Project portal', lead: 'Sign in with your REMWO Microsoft account.', signin: 'Sign in with Microsoft', load: 'Opening the portal…', none: 'This account has no permission', ask: 'Ask Ramesh Shingan (REMWO) for access. Account:', gone: 'The portal file was not found in SharePoint', err: 'The portal did not open', retry: 'Try again', out: 'Sign in with another account' }
};
let app, acc, lang = 'en'; try { lang = localStorage.getItem('sara-lang') === 'mr' ? 'mr' : 'en'; } catch (e) {}
const t = T[lang]; document.documentElement.lang = lang; document.title = t.title;
const show = (h, p, ...b) => { const m = document.querySelector('#main'); m.replaceChildren(); for (const [k, x] of [['h1', h], ['p', p]]) if (x) { const e = document.createElement(k); e.textContent = x; m.append(e); } const r = document.createElement('div'); r.className = 'row'; for (const [x, f, c] of b) { const e = document.createElement('button'); e.type = 'button'; e.className = c || 'plain'; e.textContent = x; e.onclick = f; r.append(e); } m.append(r); };
async function token() {
  try { return (await app.acquireTokenSilent({ scopes: SCOPES, account: acc })).accessToken; }
  catch (e) { if (!(e instanceof msal.InteractionRequiredAuthError)) throw e; await app.acquireTokenRedirect({ scopes: SCOPES, account: acc }); return new Promise(() => {}); }
}
async function call(url, opt = {}) {
  for (let n = 0; ; n++) {
    const r = await fetch(url, { ...opt, headers: { Authorization: 'Bearer ' + await token(), ...opt.headers } });
    if ((r.status === 429 || r.status === 503) && n < 3) { await new Promise(q => setTimeout(q, 1000 * (+r.headers.get('Retry-After') || 2 ** n))); continue; }
    if (r.ok) return r; const e = new Error('HTTP ' + r.status); e.status = r.status; throw e;
  }
}
const at = p => `${SITE}/drive/root:/${p.split('/').map(encodeURIComponent).join('/')}`;
/* ---- entries: one file for each person, so nobody's study overwrites another's ---- */
const MARK = 'sara-portal-saved', now = () => { const o = {}; for (const k of C.keys) { const v = localStorage.getItem('remwo_' + k); if (v !== null) o[k] = v; } return JSON.stringify(o); };
const put = s => { const o = JSON.parse(s); for (const k of C.keys) k in o ? localStorage.setItem('remwo_' + k, o[k]) : localStorage.removeItem('remwo_' + k); };
async function entries() {
  const me = acc.username.toLowerCase(), file = `${at(`${C.folder}/Data/${me.split('@')[0].replace(/[^\w.-]/g, '')}.json`)}:/content`;
  let saved = null, last = null, ready = true; try { last = JSON.parse(localStorage.getItem(MARK) || 'null'); } catch (e) {}
  try { saved = await (await call(file)).json(); } catch (e) { if (e.status !== 404) ready = false; }
  if (!ready) return; // SharePoint copy could not be read: do not write over it
  const mine = last && last.who === me, unsaved = mine && now() !== last.data;
  if (saved && !unsaved) put(JSON.stringify(saved.data)); else if (!mine && last) put('{}');
  const mark = () => localStorage.setItem(MARK, JSON.stringify({ who: me, data: sent }));
  let sent = saved ? JSON.stringify(saved.data) : '{}', busy = false; if (!unsaved) mark();
  const save = async () => { const s = now(); if (busy || s === sent) return; busy = true; try { await call(file, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ who: me, saved: new Date().toISOString(), data: JSON.parse(s) }) }); sent = s; mark(); } catch (e) {} busy = false; };
  setInterval(save, 4000); document.addEventListener('visibilitychange', () => document.hidden && save());
}
const num = n => n.match(C.file)[1].split('.').map(Number), newer = (a, b) => { const x = num(a.name), y = num(b.name); for (let i = 0; i < Math.max(x.length, y.length); i++) if ((x[i] || 0) !== (y[i] || 0)) return (y[i] || 0) - (x[i] || 0); return 0; };
(async () => {
  show('', t.load);
  try {
    app = new msal.PublicClientApplication({ auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenant, redirectUri: location.origin + '/' }, cache: { cacheLocation: 'localStorage' } });
    await app.initialize(); const r = await app.handleRedirectPromise(); acc = r?.account || app.getAllAccounts()[0];
    if (!acc) return show(t.title, t.lead, [t.signin, () => app.loginRedirect({ scopes: SCOPES }), 'gold big']);
    await call(`${SITE}?$select=id`);
    const f = (await (await call(`${at(C.folder)}:/children?$select=id,name&$top=200`)).json()).value.filter(x => C.file.test(x.name)).sort(newer)[0];
    if (!f) return show(t.gone, '', [t.retry, () => location.reload()]);
    const html = await (await call(`${SITE}/drive/items/${f.id}/content`)).text(); await entries();
    document.open(); document.write(html.replace('<head>', () => '<head><meta name="robots" content="noindex,nofollow"><link rel="icon" href="icon-192.png">')); document.close();
  } catch (e) {
    if (e.status === 403 || e.status === 404) { const ok = await call(`${SITE}?$select=id`).then(() => 1, () => 0); return ok ? show(t.gone, '', [t.retry, () => location.reload()]) : show(t.none, `${t.ask} ${acc.username}`, [t.out, () => app.loginRedirect({ scopes: SCOPES, prompt: 'select_account' })]); }
    show(t.err, e.message, [t.retry, () => location.reload()]);
  }
})();
}
