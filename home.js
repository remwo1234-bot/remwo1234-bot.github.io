{
const C = window.HOME, G = 'https://graph.microsoft.com/v1.0', SCOPES = ['Sites.ReadWrite.All'], $ = s => document.querySelector(s);
const T = {
  mr: { title: 'REMWO ॲप्स', lead: 'REMWO च्या Microsoft खात्याने sign in करा. तुम्हाला परवानगी असलेली ॲप्सच दिसतील.', signin: 'Microsoft ने sign in करा', load: 'तुमची ॲप्स शोधत आहे…', mine: 'तुमची ॲप्स', open: 'ॲप उघडा', sp: 'SharePoint साइट', none: 'तुम्हाला अजून कोणत्याही ॲपची परवानगी नाही', ask: 'परवानगीसाठी Ramesh Shingan (REMWO) यांना सांगा.', err: 'काही ॲप्स तपासता आली नाहीत', retry: 'पुन्हा प्रयत्न करा', out: 'Sign out', lang: 'Switch to English' },
  en: { title: 'REMWO Apps', lead: 'Sign in with your REMWO Microsoft account. You will see only the apps you have permission for.', signin: 'Sign in with Microsoft', load: 'Finding your apps…', mine: 'Your apps', open: 'Open app', sp: 'SharePoint site', none: 'You do not have permission for any app yet', ask: 'Ask Ramesh Shingan (REMWO) for access.', err: 'Some apps could not be checked', retry: 'Try again', out: 'Sign out', lang: 'मराठीत पहा' }
};
let lang = 'mr', app, acc, state = 'load', found = [], problem = '';
try { lang = localStorage.getItem('remwo-lang') === 'en' ? 'en' : 'mr'; } catch (e) {}
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text) e.textContent = text; return e; };
const button = (cls, text, fn) => { const b = el('button', cls, text); b.type = 'button'; b.onclick = fn; return b; };

function draw() {
  const t = T[lang], m = $('#main'); document.documentElement.lang = lang; document.title = t.title;
  $('#name').textContent = t.title; $('#ver').textContent = 'v' + C.version;
  $('#lang').title = t.lang; $('#lang').setAttribute('aria-label', t.lang); $('#out').title = t.out; $('#out').setAttribute('aria-label', t.out);
  $('#who').textContent = acc ? acc.name || acc.username : ''; $('#who').hidden = $('#out').hidden = !acc;
  m.replaceChildren();
  if (state === 'load') { m.append(el('p', 'wait', t.load)); return; }
  if (state === 'signin') { const c = el('section', 'panel'); c.append(el('h1', '', t.title), el('p', '', t.lead), button('gold big', t.signin, () => app.loginRedirect({ scopes: SCOPES }))); m.append(c); return; }
  if (found.length) {
    m.append(el('h1', '', t.mine)); const g = el('div', 'grid');
    for (const a of found) {
      const c = el('article', 'card'), i = el('img'), x = el('div', 'txt'), r = el('div', 'row'), o = el('a', 'gold big', t.open), s = el('a', 'plain', t.sp);
      i.src = '/' + a.path + '/icon-192.png'; i.alt = ''; i.width = i.height = 72;
      o.href = '/' + a.path + '/'; s.href = a.url; s.target = '_blank'; s.rel = 'noopener';
      r.append(o, s); x.append(el('span', 'kind', a[lang]), el('h2', '', a.name), r); c.append(i, x); g.append(c);
    }
    m.append(g);
  } else if (!problem) { const c = el('section', 'panel'); c.append(el('h1', '', t.none), el('p', '', t.ask)); m.append(c); }
  if (problem) { const c = el('section', 'panel'); c.append(el('h1', '', t.err), el('p', '', problem), button('plain', t.retry, () => location.reload())); m.append(c); }
}

async function token() {
  try { return (await app.acquireTokenSilent({ scopes: SCOPES, account: acc })).accessToken; }
  catch (e) { if (!(e instanceof msal.InteractionRequiredAuthError)) throw e; await app.acquireTokenRedirect({ scopes: SCOPES, account: acc }); return new Promise(() => {}); }
}
// SharePoint itself answers whether this person may open the site; 403 or 404 means the app is not shown.
async function check(a, t) {
  const r = await fetch(`${G}/sites/${a.siteId}?$select=displayName,webUrl`, { headers: { Authorization: 'Bearer ' + t } });
  if (r.status === 403 || r.status === 404) return null;
  if (!r.ok) throw new Error('HTTP ' + r.status);
  const s = await r.json(); return /^https:\/\/remwo\.sharepoint\.com\//.test(s.webUrl) ? { ...a, name: s.displayName, url: s.webUrl } : null;
}

$('#lang').onclick = () => { lang = lang === 'mr' ? 'en' : 'mr'; try { localStorage.setItem('remwo-lang', lang); } catch (e) {} draw(); };
$('#out').onclick = () => app.logoutRedirect({ account: acc, postLogoutRedirectUri: location.origin + '/' });
draw();
(async () => {
  try {
    app = new msal.PublicClientApplication({ auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenant, redirectUri: location.origin + '/' }, cache: { cacheLocation: 'localStorage' } });
    await app.initialize(); const r = await app.handleRedirectPromise(); acc = r?.account || app.getAllAccounts()[0];
    if (!acc) { state = 'signin'; return draw(); }
    draw(); const t = await token(), all = await Promise.allSettled(C.apps.map(a => check(a, t)));
    found = all.map(x => x.value).filter(Boolean); problem = all.find(x => x.reason)?.reason.message || '';
  } catch (e) { problem = e.message; }
  state = 'done'; draw();
})();
}
