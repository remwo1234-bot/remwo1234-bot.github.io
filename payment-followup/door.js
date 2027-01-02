// Signs the person in, asks SharePoint for the app file and starts it. No SharePoint permission: no app.
{
const C = window.DOOR, G = 'https://graph.microsoft.com/v1.0', SITE = `${G}/sites/${C.siteId}`, SCOPES = ['Sites.ReadWrite.All'], $ = s => document.querySelector(s);
const T = {
  mr: { title: 'REMWO ॲप', lead: 'REMWO च्या Microsoft खात्याने sign in करा. SharePoint साइटची परवानगी असलेल्यांनाच ॲप उघडते.', signin: 'Microsoft ने sign in करा', load: 'ॲप उघडत आहे…', none: 'या खात्याला परवानगी नाही', ask: 'परवानगीसाठी Ramesh Shingan (REMWO) यांना सांगा. खाते:', gone: 'ॲपची फाइल SharePoint मध्ये सापडली नाही', err: 'ॲप उघडले नाही', retry: 'पुन्हा प्रयत्न करा', out: 'दुसऱ्या खात्याने sign in करा', home: 'सर्व ॲप्स' },
  en: { title: 'REMWO app', lead: 'Sign in with your REMWO Microsoft account. The app opens only for people who may open the SharePoint site.', signin: 'Sign in with Microsoft', load: 'Opening the app…', none: 'This account has no permission', ask: 'Ask Ramesh Shingan (REMWO) for access. Account:', gone: 'The app file was not found in SharePoint', err: 'The app did not open', retry: 'Try again', out: 'Sign in with another account', home: 'All apps' }
};
const lang = 'en'; let app, acc; // this page is always in English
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

/* ---- what the app may do in this site: read, write, list and move its own files ---- */
const kids = async p => { let u = `${at(p)}:/children?$select=id,name,eTag,file,lastModifiedDateTime&$top=200`, o = []; try { while (u) { const j = await (await call(u, { cache: 'no-store' })).json(); o.push(...j.value); u = j['@odata.nextLink']; } } catch (e) { if (e.status !== 404) throw e; } return o; };
const SPX = {
  get user() { return { name: acc.name || acc.username, id: acc.username.toLowerCase() }; },
  list: async p => (await kids(p)).filter(f => f.file).map(f => ({ id: f.id, name: f.name, tag: f.eTag, at: Date.parse(f.lastModifiedDateTime) })),
  // the tag is read before the content, so a newer content can only cause one more merge, never a lost change
  async get(p) { try { const m = await (await call(`${at(p)}?$select=id,eTag`, { cache: 'no-store' })).json(); return { tag: m.eTag, json: await (await call(`${SITE}/drive/items/${m.id}/content`, { cache: 'no-store' })).json() }; } catch (e) { if (e.status === 404) return null; throw e; } },
  // tag: '…' = only if unchanged, 'new' = only if it does not exist; answers null when somebody else was first
  async put(p, body, tag) {
    const h = { 'Content-Type': typeof body === 'string' ? 'application/json' : body.type || 'application/octet-stream' }; if (tag && tag !== 'new') h['If-Match'] = tag;
    try { return (await (await call(`${at(p)}:/content${tag === 'new' ? '?@microsoft.graph.conflictBehavior=fail' : ''}`, { method: 'PUT', headers: h, body })).json()).eTag; }
    catch (e) { if (tag && (e.status === 412 || e.status === 409)) return null; throw e; }
  },
  // documents: a folder is made only if it does not exist; an uploaded file never overwrites an older one
  async mkdir(p) { const i = p.lastIndexOf('/'); await call(i < 0 ? `${SITE}/drive/root/children` : `${at(p.slice(0, i))}:/children`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name: p.slice(i + 1), folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) }).catch(x => { if (x.status !== 409) throw x; }); },
  async up(p, file) {
    const s = await (await call(`${at(p)}:/createUploadSession`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }) })).json(), step = 5242880;
    if (!file.size) throw new Error('empty file');
    let done; for (let i = 0; i < file.size; i += step) { const e = Math.min(i + step, file.size); let r; for (let n = 0; n < 4; n++) { r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${i}-${e - 1}/${file.size}` }, body: file.slice(i, e) }).catch(() => null); if (r?.ok) break; await new Promise(q => setTimeout(q, 1000 * 2 ** n)); } if (!r?.ok) throw new Error('HTTP ' + (r?.status || 'network')); done = r; }
    return (await done.json()).name; // the name SharePoint gave it
  },
  async item(p) { const j = await (await call(`${at(p)}?$select=id,webUrl`, { cache: 'no-store' })).json(); return { id: j.id, url: /^https:\/\/remwo\.sharepoint\.com\//.test(j.webUrl) ? j.webUrl : '#' }; },
  async tree(p, depth = 3, dir = '') {
    const o = [], f = []; let u = `${at(p)}:/children?$select=id,name,size,file,folder,webUrl,lastModifiedDateTime&$top=200`;
    try { while (u) { const j = await (await call(u, { cache: 'no-store' })).json(); for (const x of j.value) x.folder ? x.folder.childCount && f.push(x.name) : o.push({ id: x.id, name: x.name, size: x.size, url: x.webUrl, dir, at: x.lastModifiedDateTime.slice(0, 16) }); u = j['@odata.nextLink']; } } catch (e) { if (e.status !== 404) throw e; }
    if (depth > 1) for (const r of await Promise.all(f.map(n => SPX.tree(`${p}/${n}`, depth - 1, dir ? `${dir}/${n}` : n)))) o.push(...r);
    return o;
  },
  blob: async id => (await call(`${SITE}/drive/items/${encodeURIComponent(id)}/content`)).blob(),
  async move(id, folder, name) {
    const i = folder.lastIndexOf('/'), find = async () => (await (await call(`${at(folder)}?$select=id`)).json()).id; let to;
    try { to = await find(); } catch (e) { if (e.status !== 404) throw e; await call(`${at(folder.slice(0, i))}:/children`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name: folder.slice(i + 1), folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) }).catch(x => { if (x.status !== 409) throw x; }); to = await find(); }
    await call(`${SITE}/drive/items/${encodeURIComponent(id)}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ parentReference: { id: to }, name }) });
  }
};
function start(html) {
  window.SPX = SPX;
  html = html.replace('<head>', () => `<head><link rel="manifest" href="/payment-followup/manifest.json"><link rel="icon" href="/payment-followup/icon-192.png"><meta name="theme-color" content="#0f4a96"><meta name="robots" content="noindex,nofollow">`);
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
