/* SharePoint live mode: Microsoft sign in and the few Microsoft Graph calls the application needs.
   The browser talks to Microsoft directly. Nothing passes through GitHub or any other server.
   The connection details (application id, directory id, folder link) are kept in this browser only. */
(function () {
  'use strict';
  const KEY = 'pm-sp', GRAPH = 'https://graph.microsoft.com/v1.0', SCOPES = ['Files.ReadWrite.All', 'User.Read'];
  let conf = null, pca = null, account = null, test = null, lastToken = '';

  const b64u = s => btoa(unescape(encodeURIComponent(s))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  const unb64u = s => decodeURIComponent(escape(atob(s.replace(/_/g, '/').replace(/-/g, '+'))));
  const clean = c => { if (!c || typeof c !== 'object') return null; const o = { client: String(c.client || c.c || '').trim(), tenant: String(c.tenant || c.t || '').trim(), link: String(c.link || c.l || '').trim(), workbook: String(c.workbook || c.w || '').trim() }; return o.link ? o : null; };

  class SPError extends Error { constructor(status, code, message) { super(message || code || ('HTTP ' + status)); this.name = 'SPError'; this.status = status; this.code = code || ''; } }

  function fromHash() {
    const m = /[#&]sp=([A-Za-z0-9_-]+)/.exec(location.hash || ''); if (!m) return null;
    try { return clean(JSON.parse(unb64u(m[1]))); } catch (e) { return null; }
  }
  function load() {
    if (conf) return conf;
    const h = fromHash();
    if (h) { conf = h; try { localStorage.setItem(KEY, JSON.stringify(conf)); } catch (e) { /* private window */ } try { history.replaceState(null, '', location.pathname + location.search); } catch (e) { /* ignore */ } return conf; }
    try { conf = clean(JSON.parse(localStorage.getItem(KEY) || 'null')); } catch (e) { conf = null; }
    return conf;
  }
  function setConf(c) { conf = clean(c); try { if (conf) localStorage.setItem(KEY, JSON.stringify(conf)); else localStorage.removeItem(KEY); } catch (e) { /* ignore */ } pca = null; account = null; return conf; }
  const shareLink = () => conf ? location.origin + location.pathname + '#sp=' + b64u(JSON.stringify({ c: conf.client, t: conf.tenant, l: conf.link, w: conf.workbook })) : '';
  const ready = () => !!test || !!(load() && conf.client && conf.tenant && conf.link);

  /* ---------- sign in ---------- */
  const loadScript = src => new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('The sign in library could not be loaded.')); document.head.appendChild(s); });
  async function client() {
    if (pca) return pca;
    if (!window.msal) await loadScript('pm/msal-browser.min.js');
    const p = new window.msal.PublicClientApplication({
      auth: { clientId: conf.client, authority: 'https://login.microsoftonline.com/' + conf.tenant, redirectUri: new URL('auth.html', location.href).href },
      cache: { cacheLocation: 'localStorage' }
    });
    await p.initialize();
    const all = p.getAllAccounts(); account = p.getActiveAccount() || all[0] || null;
    pca = p; return p;
  }
  async function signedIn() { if (test) return true; if (!ready()) return false; try { await client(); return !!account; } catch (e) { return false; } }
  async function signIn() {
    if (test) return;
    const p = await client();
    const r = await p.loginPopup({ scopes: SCOPES, prompt: 'select_account' });
    account = r.account; p.setActiveAccount(account); lastToken = r.accessToken || '';
  }
  async function signOut() { if (test || !pca) return; const a = account; account = null; lastToken = ''; try { await pca.clearCache({ account: a }); } catch (e) { /* ignore */ } }
  async function token() {
    if (test) return test.token || '';
    const p = await client(); if (!account) throw new SPError(401, 'signedOut', 'Sign in with Microsoft first.');
    try { const r = await p.acquireTokenSilent({ scopes: SCOPES, account }); lastToken = r.accessToken; }
    catch (e) { const r = await p.acquireTokenPopup({ scopes: SCOPES, account }); lastToken = r.accessToken; }
    return lastToken;
  }

  /* ---------- Graph ---------- */
  const root = () => test ? test.base : GRAPH;
  async function call(method, path, body, type) {
    const t = await token(); const headers = { Accept: 'application/json' };
    if (t) headers.Authorization = 'Bearer ' + t;
    let payload;
    if (body instanceof Uint8Array || typeof body === 'string') { payload = body; headers['Content-Type'] = type || 'application/octet-stream'; }
    else if (body !== undefined && body !== null) { payload = JSON.stringify(body); headers['Content-Type'] = 'application/json'; }
    let r; try { r = await fetch(root() + path, { method, headers, body: payload }); } catch (e) { throw new SPError(0, 'network', 'Microsoft could not be reached. Check the connection.'); }
    const text = r.status === 204 ? '' : await r.text(); let j = null; try { j = text ? JSON.parse(text) : null; } catch (e) { /* not json */ }
    if (!r.ok) { const er = j && j.error || {}; throw new SPError(r.status, er.code, er.message || text.slice(0, 200)); }
    return j;
  }
  const SEL = '$select=id,name,eTag,cTag,size,lastModifiedDateTime,lastModifiedBy,publication,file,folder,webUrl,parentReference,@microsoft.graph.downloadUrl';
  const person = s => s && s.user ? (s.user.displayName || s.user.email || '') : '';
  const shape = j => {
    const p = j.publication || {};
    return { id: j.id, name: j.name, eTag: j.eTag || '', cTag: j.cTag || j.eTag || '', size: j.size || 0, mod: Date.parse(j.lastModifiedDateTime) || 0, by: person(j.lastModifiedBy), isFolder: !!j.folder,
      driveId: j.parentReference ? j.parentReference.driveId : '', parentId: j.parentReference ? j.parentReference.id : '', webUrl: j.webUrl || '',
      level: p.level || 'published', lockBy: person(p.checkedOutBy), url: j['@microsoft.graph.downloadUrl'] || j['@content.downloadUrl'] || '' };
  };
  const it = (d, id) => '/drives/' + d + '/items/' + id;
  const enc = p => p.split('/').map(encodeURIComponent).join('/');

  // some tenants refuse part of the field list. Then ask plainly and read the check out state on its own.
  async function getItem(path) {
    try { return await call('GET', path + '?' + SEL); }
    catch (e) { if (e.status !== 400) throw e; const j = await call('GET', path); try { j.publication = (await call('GET', path + '?$select=id,publication')).publication; } catch (e2) { /* stays unknown */ } return j; }
  }

  const api = {
    async resolve(link) { return shape(await getItem('/shares/u!' + b64u(link) + '/driveItem')); },
    async list(d, id) { const out = []; let j; try { j = await call('GET', it(d, id) + '/children?$top=200&' + SEL); } catch (e) { if (e.status !== 400) throw e; j = await call('GET', it(d, id) + '/children?$top=200'); } for (;;) { for (const x of j.value || []) out.push(shape(x)); const next = j['@odata.nextLink']; if (!next || out.length > 2000) break; j = await call('GET', next.replace(root(), '')); } return out; },
    async meta(d, id) { return shape(await getItem(it(d, id))); },
    async metaAt(d, folderId, rel) { try { return shape(await getItem(it(d, folderId) + ':/' + enc(rel))); } catch (e) { if (e.status === 404) return null; throw e; } },
    async bytes(m) {
      // the download address is already authorised by Microsoft and is fetched without the sign in header
      let url = m.url;
      if (!url) { const j = await call('GET', it(m.driveId, m.id)); url = j['@microsoft.graph.downloadUrl'] || j['@content.downloadUrl'] || ''; }
      if (!url) throw new SPError(0, 'download', 'SharePoint did not give a download address for ' + m.name + '.');
      let r; try { r = await fetch(url); } catch (e) { throw new SPError(0, 'network', 'The file could not be downloaded from SharePoint.'); }
      if (!r.ok) throw new SPError(r.status, 'download', 'The file could not be downloaded from SharePoint.');
      return new Uint8Array(await r.arrayBuffer());
    },
    async text(m) { return new TextDecoder().decode(await api.bytes(m)); },
    async put(d, id, u8) { return shape(await call('PUT', it(d, id) + '/content', u8)); },
    async putAt(d, folderId, rel, data, type) { return shape(await call('PUT', it(d, folderId) + ':/' + enc(rel) + ':/content', data, type)); },
    checkout: (d, id) => call('POST', it(d, id) + '/checkout'),
    checkin: (d, id, comment) => call('POST', it(d, id) + '/checkin', { comment: String(comment || '').slice(0, 1000) }),
    discard: (d, id) => call('POST', it(d, id) + '/discardCheckout'),
    // last chance release when the page is closed
    discardOnExit(d, id) { try { const headers = { Accept: 'application/json' }; const t = test ? test.token : lastToken; if (t) headers.Authorization = 'Bearer ' + t; fetch(root() + it(d, id) + '/discardCheckout', { method: 'POST', headers, keepalive: true }); } catch (e) { /* best effort */ } },
    async versions(d, id) { const j = await call('GET', it(d, id) + '/versions'); return (j.value || []).map(v => ({ id: v.id, at: Date.parse(v.lastModifiedDateTime) || 0, size: v.size || 0, by: person(v.lastModifiedBy), comment: v.checkInComment || (v.publication && v.publication.comment) || '' })); },
    restoreVersion: (d, id, vid) => call('POST', it(d, id) + '/versions/' + encodeURIComponent(vid) + '/restoreVersion'),
    async me() { const j = await call('GET', '/me?$select=displayName,mail,userPrincipalName'); return { name: j.displayName || (account && account.name) || '', mail: j.mail || j.userPrincipalName || '' }; }
  };

  if (window.__pmSim) { test = window.__pmSim; conf = { client: 'test', tenant: 'test', link: test.link, workbook: test.workbook || '' }; }

  window.PMSP = Object.assign(api, {
    SPError, conf: load, setConf, shareLink, ready, signedIn, signIn, signOut,
    account: () => test ? { name: test.user, username: test.user } : account,
    // used by the automated tests and the simulator only
    useTest(t) { test = t; if (t && t.link) conf = { client: 'test', tenant: 'test', link: t.link, workbook: t.workbook || '' }; }
  });
})();
