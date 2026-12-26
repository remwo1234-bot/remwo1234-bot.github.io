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

/* ---- the app keeps its records as small files in the SharePoint site ---- */
const cols = {}, OWN = ['decisions', 'site', 'plan'], same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const owner = () => C.owners.includes(acc.username.toLowerCase());
async function pull(c) {
  const k = cols[c]; if (!k || k.busy) return; k.busy = true;
  try {
    let u = `${at(C.dataFolder + '/' + c)}:/children?$select=id,name,eTag&$top=200`, seen = {}, ch = !k.on;
    try {
      while (u) { const j = await (await call(u)).json(); for (const f of j.value) if (/\.json$/.test(f.name)) seen[f.name.slice(0, -5)] = f; u = j['@odata.nextLink']; }
    } catch (e) { if (e.status !== 404) throw e; }
    for (const id in k.d) if (!seen[id] && Date.now() - k.d[id].t > 60000) { delete k.d[id]; ch = true; }
    await Promise.all(Object.entries(seen).map(async ([id, f]) => { const o = k.d[id]; if (o && o.e === f.eTag) return; const v = await (await call(`${SITE}/drive/items/${f.id}/content`)).json(); if (o && o.t > Date.now() - 8000) return; if (!o || !same(o.v, v)) ch = true; k.d[id] = { v, e: f.eTag, t: 0 }; }));
    k.on = true; if (ch) tell(c);
  } catch (e) { if (!k.on) k.bad.forEach(f => f(e)); }
  k.busy = false;
}
const tell = c => cols[c].subs.forEach(f => f());
const col = c => cols[c] ??= { d: {}, subs: [], bad: [], on: false };
const snapOf = c => ({ docs: Object.entries(col(c).d).map(([id, o]) => ({ id, exists: true, data: () => JSON.parse(JSON.stringify(o.v)) })), metadata: { fromCache: false } });
const one = (c, id) => { const o = col(c).d[id]; return { id, exists: !!o, data: () => o && JSON.parse(JSON.stringify(o.v)) }; };
const listen = (c, f, bad) => { const k = col(c); k.subs.push(f); if (bad) k.bad.push(bad); if (k.on) setTimeout(f); else pull(c); };
const db = {
  collection: c => ({ onSnapshot: (f, bad) => listen(c, () => f(snapOf(c)), bad) }),
  doc: p => { const [c, id] = p.split('/'), file = `${at(`${C.dataFolder}/${c}/${id}.json`)}:/content`; return {
    async get() { try { const v = await (await call(file)).json(); return { exists: true, data: () => v }; } catch (e) { if (e.status === 404) return { exists: false, data: () => undefined }; throw e; } },
    async set(v) {
      if (OWN.includes(c) && !owner()) { const e = new Error('owner only'); e.code = 'invalid_argument'; throw e; }
      if (!/^[\w-]{1,80}$/.test(id)) throw new Error('bad id');
      const r = await (await call(file, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(v) })).json();
      const k = col(c); k.d[id] = { v: JSON.parse(JSON.stringify(v)), e: r.eTag, t: Date.now() }; if (k.on) tell(c);
    },
    onSnapshot: (f, bad) => listen(c, () => f(one(c, id)), bad)
  }; }
};
let seq = 0; const urls = {};
const assets = { async upload(b) { const d = new Date(), p = x => String(x).padStart(2, '0'), v = /^audio\//.test(b.type), x = !v ? 'jpg' : /mp4|m4a|aac/.test(b.type) ? 'm4a' : /mpeg|mp3/.test(b.type) ? 'mp3' : /ogg/.test(b.type) ? 'ogg' : /wav/.test(b.type) ? 'wav' : 'webm', n = `${v ? 'Voice Suggestion' : 'Site Photo'} ${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())} ${(++seq).toString(36)}${Math.random().toString(36).slice(2, 5)}.${x}`; const r = await (await call(`${at((v ? C.voiceFolder : C.photoFolder) + '/' + n)}:/content`, { method: 'PUT', headers: { 'Content-Type': v ? b.type : 'image/jpeg' }, body: b })).json(); urls[r.id] = Promise.resolve(URL.createObjectURL(b)); return { id: r.id }; } };
const photo = id => urls[id] ??= call(`${SITE}/drive/items/${encodeURIComponent(id)}/content`).then(r => r.blob()).then(b => URL.createObjectURL(b)).catch(e => { delete urls[id]; throw e; });
const nice = m => m.split('@')[0].split(/[._]/).map(w => w[0]?.toUpperCase() + w.slice(1)).join(' ');
const user = { me: async () => ({ id: acc.username.toLowerCase(), name: acc.name, isOwner: owner() }), profiles: async ids => Object.fromEntries(ids.map(i => [i, { name: i === acc.username.toLowerCase() ? acc.name : nice(i) }])), search: async q => /^[\w.+-]+@[\w-]+\.[\w.]+$/.test(q.trim()) ? [{ id: q.trim().toLowerCase(), name: nice(q.trim()) }] : [] };
const downloads = { async save({ filename, data }) { const a = document.createElement('a'); a.href = URL.createObjectURL(data instanceof Blob ? data : new Blob([data])); a.download = filename; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); } };

const REVIEW = /\/review\/?$/.test(location.pathname);
function start(html) {
  if (REVIEW) { const n = (acc.name || nice(acc.username)).replace(/^\([^)]*\)\s*/, ''); window.__REVIEW = { by: n, mr: n }; }
  html = html.replace('<head>', `<head><link rel="manifest" href="/om-sai-303/${REVIEW ? 'review/' : ''}manifest.json"><link rel="icon" href="/om-sai-303/icon-192.png"><meta name="theme-color" content="#0f4a96">`);
  window.claude = { use: async n => ({ db, assets, user, downloads })[n] || null };
  window.__spBlob = photo;
  const fix = () => document.querySelectorAll('img[src^="sp:"]').forEach(i => { const id = i.getAttribute('src').slice(3); i.removeAttribute('src'); photo(id).then(u => i.src = u, () => {}); });
  document.open(); document.write(html); document.close();
  new MutationObserver(fix).observe(document, { childList: true, subtree: true, attributes: true, attributeFilter: ['src'] }); fix();
  setInterval(() => { if (!document.hidden) Object.keys(cols).forEach(pull); }, C.refreshSeconds * 1000);
}
(async () => {
  show('', t.load);
  try {
    app = new msal.PublicClientApplication({ auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenant, redirectUri: location.origin + '/' }, cache: { cacheLocation: 'localStorage' } });
    await app.initialize(); const r = await app.handleRedirectPromise(); acc = r?.account || app.getAllAccounts()[0];
    if (!acc) return show(t.title, t.lead, [t.signin, () => app.loginRedirect({ scopes: SCOPES }), 'gold big']);
    await call(`${SITE}?$select=id`);
    start(await (await call(`${at(C.appFile)}:/content`)).text());
  } catch (e) {
    if (e.status === 403 || e.status === 404) {
      const site = await call(`${SITE}?$select=id`).then(() => 1, () => 0);
      return site ? show(t.gone, '', [t.retry, again]) : show(t.none, `${t.ask} ${acc.username}`, [t.out, signOut], [t.home, () => location.href = '/']);
    }
    show(t.err, e.message, [t.retry, again]);
  }
})();
}
