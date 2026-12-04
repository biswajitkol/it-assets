// Microsoft sign-in, reading IT_Assets.xlsx from SharePoint, and opening a local Excel file.
(() => {
  const cfg = window.ITD_CONFIG || {};
  const $ = (id) => document.getElementById(id);
  const ui = {
    status: $('itd-status'), signin: $('itd-signin'), refresh: $('itd-refresh'),
    signout: $('itd-signout'), file: $('itd-file'), user: $('itd-user'),
  };
  const show = (el, on) => { if (el) el.hidden = !on; };
  const say = (text, kind) => { ui.status.textContent = text; ui.status.dataset.kind = kind || ''; };
  const SCOPES = ['Files.Read.All'];

  // ---- light / dark switch (remembered on this browser) ----
  const themeBtn = $('itd-theme');
  const paintTheme = () => {
    const dark = document.documentElement.dataset.theme === 'dark';
    themeBtn.textContent = dark ? '☀️ Light' : '🌙 Dark';
    window.dash.colors[0] = dark ? '#5b9bd5' : '#1f4e79';
    window.dash._redraw();
  };
  themeBtn.addEventListener('click', () => {
    const dark = document.documentElement.dataset.theme !== 'dark';
    if (dark) document.documentElement.dataset.theme = 'dark'; else delete document.documentElement.dataset.theme;
    try { localStorage.setItem('itd-theme', dark ? 'dark' : 'light'); } catch (e) {}
    paintTheme();
  });
  paintTheme();

  // ---- Excel -> tab-separated text the dashboard reads ----
  function workbookToText(buf) {
    const wb = XLSX.read(buf, {type: 'array', cellNF: true});
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      if (!ws['!ref']) continue;
      const range = XLSX.utils.decode_range(ws['!ref']);
      const lines = [];
      for (let r = range.s.r; r <= range.e.r; r++) {
        const cells = [];
        for (let c = range.s.c; c <= range.e.c; c++) {
          const cell = ws[XLSX.utils.encode_cell({r, c})];
          let v = '';
          if (cell && cell.v != null) {
            if (cell.t === 'n' && cell.z && XLSX.SSF.is_date(cell.z)) {
              const d = XLSX.SSF.parse_date_code(cell.v);
              v = `${d.m}/${d.d}/${d.y}`;
            } else if (cell.t === 'd' && cell.v instanceof Date) {
              v = `${cell.v.getMonth() + 1}/${cell.v.getDate()}/${cell.v.getFullYear()}`;
            } else if (cell.t === 'b') v = cell.v ? 'TRUE' : 'FALSE';
            else v = cell.w != null ? cell.w : String(cell.v);
          }
          cells.push(String(v).replace(/[\t\r\n]+/g, ' '));
        }
        if (cells.some((x) => x.trim())) lines.push(cells.join('\t'));
      }
      const h = lines.findIndex((l) => l.split('\t').map((s) => s.trim()).includes('Asset type'));
      if (h >= 0) {
        // make sure the header line is found by the reader even if "Asset type" is the first/last column
        lines[h] = '\t' + lines[h] + '\t';
        for (let i = h + 1; i < lines.length; i++) lines[i] = '\t' + lines[i] + '\t';
        return lines.slice(h).join('\n');
      }
    }
    throw new Error('No sheet with an "Asset type" column was found in this file.');
  }

  function loadBuffer(buf, label) {
    let n;
    try { n = window.dash._setText(workbookToText(buf)); }
    catch (e) { window.dash._setStatus('error', e.message); say('Could not read the file: ' + e.message, 'bad'); return; }
    if (n < 0) say('Could not read the file. Check it is the asset export with an "Asset type" column.', 'bad');
    else say(`${n.toLocaleString('en-IN')} assets · ${label}`, 'ok');
  }

  // ---- open a local Excel file (works without sign-in) ----
  ui.file.addEventListener('change', async () => {
    const f = ui.file.files[0];
    if (!f) return;
    say('Reading ' + f.name + '…');
    loadBuffer(await f.arrayBuffer(), `from ${f.name} (opened on this computer)`);
    ui.file.value = '';
  });

  // ---- Microsoft sign-in ----
  const configured = cfg.clientId && !/PASTE/i.test(cfg.clientId) && cfg.tenantId && !/PASTE/i.test(cfg.tenantId);
  if (!configured) {
    window.dash._setStatus('missing', 'Not connected');
    say('Microsoft sign-in is not set up yet (see SETUP.md). You can still open an Excel export below.', 'warn');
    return;
  }
  if (typeof msal === 'undefined') { say('The sign-in library did not load. Check your internet connection or that cdn.jsdelivr.net is not blocked on your network.', 'bad'); return; }

  const pca = new msal.PublicClientApplication({
    auth: {
      clientId: cfg.clientId,
      authority: `https://login.microsoftonline.com/${cfg.tenantId}`,
      redirectUri: cfg.redirectUri || (location.origin + location.pathname),
    },
    cache: {cacheLocation: 'sessionStorage'},
  });

  async function token(account) {
    try {
      return (await pca.acquireTokenSilent({scopes: SCOPES, account})).accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) {
        await pca.acquireTokenRedirect({scopes: SCOPES, account});
        return new Promise(() => {}); // page is navigating away
      }
      throw e;
    }
  }

  async function loadFromSharePoint(account) {
    window.dash._setStatus('loading');
    say('Loading the asset register from SharePoint…');
    try {
      const t = await token(account);
      const path = cfg.filePath.split('/').map(encodeURIComponent).join('/');
      const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${cfg.driveId}/root:/${path}`, {headers: {Authorization: 'Bearer ' + t}});
      if (r.status === 404) throw new Error(`The file "${cfg.filePath}" was not found in IT Portal › Site Assets. It may have been renamed or moved.`);
      if (r.status === 403 || r.status === 401) throw new Error('Your account does not have access to the asset file in IT Portal. Ask IT to give you read access to the IT Portal site.');
      if (!r.ok) throw new Error(`SharePoint answered ${r.status}.`);
      const item = await r.json();
      const f = await fetch(item['@microsoft.graph.downloadUrl']);
      if (!f.ok) throw new Error(`Download failed (${f.status}).`);
      const when = item.lastModifiedDateTime ? new Date(item.lastModifiedDateTime).toLocaleString('en-IN', {dateStyle: 'medium', timeStyle: 'short'}) : '';
      const who = item.lastModifiedBy && item.lastModifiedBy.user ? item.lastModifiedBy.user.displayName : '';
      loadBuffer(await f.arrayBuffer(), `from IT_Assets.xlsx, file updated ${when}${who ? ' by ' + who : ''}`);
    } catch (e) {
      window.dash._setStatus('error', e.message);
      say(e.message, 'bad');
    }
  }

  // ---- IT_Assets list, read live (falls back to the Excel file) ----
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  async function gget(url, tok) {
    const r = await fetch(url.startsWith('http') ? url : GRAPH + url, {headers: {Authorization: 'Bearer ' + tok}});
    if (!r.ok) { const e = new Error(`SharePoint answered ${r.status}`); e.status = r.status; throw e; }
    return r.json();
  }
  async function gall(url, tok) {
    const out = []; let next = url;
    while (next) { const j = await gget(next, tok); out.push(...(j.value || [])); next = j['@odata.nextLink']; }
    return out;
  }
  const SITE = Object.assign({siteHost: 'praxisfoundation.sharepoint.com', sitePath: '/sites/ITPortal', assetListPath: '/Lists/IT_Assets'}, cfg);
  const pad = (n) => String(n).padStart(2, '0');
  function cellText(f, c, users) {
    let v = f[c.name];
    if ((c.personOrGroup || c.lookup) && v == null && f[c.name + 'LookupId'] != null) return [].concat(f[c.name + 'LookupId']).map((x) => users[x] || '').join(', ');
    if (v == null || v === '') return '';
    if (Array.isArray(v)) return v.map((x) => (typeof x === 'object' ? x.LookupValue || x.Description || '' : x)).join(', ');
    if (typeof v === 'object') return v.Description || v.Url || v.LookupValue || '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (c.dateTime && /^\d{4}-\d\d-\d\dT/.test(v)) { const d = new Date(v); return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`; }
    return String(v).replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').replace(/[\t\r\n]+/g, ' ').trim();
  }
  async function loadAssetsFromList(account) {
    window.dash._setStatus('loading');
    say('Loading the IT Assets list from SharePoint…');
    let tok;
    try { tok = (await pca.acquireTokenSilent({scopes: SW_SCOPES, account})).accessToken; }
    catch (e) { return loadFromSharePoint(account); }
    try {
      const site = await gget(`/sites/${SITE.siteHost}:${SITE.sitePath}?$select=id`, tok);
      const lists = await gall(`/sites/${site.id}/lists?$select=id,displayName,webUrl&$top=200`, tok);
      const want = decodeURIComponent(SITE.assetListPath).toLowerCase();
      const list = lists.find((l) => decodeURIComponent(l.webUrl || '').toLowerCase().endsWith(want));
      if (!list) throw Object.assign(new Error('The IT_Assets list was not found in IT Portal.'), {status: 404});
      const [cols, items] = await Promise.all([
        gall(`/sites/${site.id}/lists/${list.id}/columns`, tok),
        gall(`/sites/${site.id}/lists/${list.id}/items?expand=fields&$top=500`, tok),
      ]);
      const shown = cols.filter((c) => !c.hidden && c.displayName);
      if (!shown.some((c) => c.displayName.trim() === 'Asset type')) throw new Error('The IT_Assets list has no "Asset type" column.');
      let users = {};
      if (shown.some((c) => c.personOrGroup)) {
        try {
          const u = await gall(`/sites/${site.id}/lists/${encodeURIComponent('User Information List')}/items?expand=fields(select=Title,EMail)&$top=999`, tok);
          u.forEach((x) => { users[x.id] = x.fields && (x.fields.Title || x.fields.EMail); });
        } catch (e) { users = {}; }
      }
      const lines = ['\t' + shown.map((c) => c.displayName.trim()).join('\t') + '\t'];
      items.forEach((it) => {
        const f = it.fields || {};
        const cells = shown.map((c) => cellText(f, c, users));
        if (cells.some((x) => x)) lines.push('\t' + cells.join('\t') + '\t');
      });
      let last = null, who = '';
      items.forEach((it) => { if (it.lastModifiedDateTime && (!last || it.lastModifiedDateTime > last)) { last = it.lastModifiedDateTime; who = it.lastModifiedBy && it.lastModifiedBy.user ? it.lastModifiedBy.user.displayName : ''; } });
      const when = last ? new Date(last).toLocaleString('en-IN', {dateStyle: 'medium', timeStyle: 'short'}) : '';
      const n = window.dash._setText(lines.join('\n'));
      if (n < 0) throw new Error('The IT_Assets list could not be read.');
      say(`${n.toLocaleString('en-IN')} assets · live from the IT_Assets list${when ? ` · last change ${when}${who ? ' by ' + who : ''}` : ''}`, 'ok');
    } catch (e) {
      console.warn('IT_Assets list read failed, using the Excel file instead:', e);
      await loadFromSharePoint(account);
      if (ui.status.dataset.kind === 'ok') ui.status.textContent += ' (the live list could not be read: ' + e.message + ')';
    }
  }
  async function loadAll(account) {
    await loadAssetsFromList(account);
    loadSoftware(account);
  }

  // Software / License list (needs the Sites.Read.All permission)
  const SW_SCOPES = ['Sites.Read.All'];
  function loadSoftware(account) {
    if (!window.itdSoftware) return;
    const swCfg = Object.assign({
      siteHost: 'praxisfoundation.sharepoint.com',
      sitePath: '/sites/ITPortal',
      softwareListPath: '/Lists/Software%20%20License',
      softwareListTitle: 'Software / License',
      softwareListLink: 'https://praxisfoundation.sharepoint.com/sites/ITPortal/Lists/Software%20%20License/AllItems.aspx',
    }, cfg);
    const getToken = async (interactive) => {
      if (interactive) { await pca.acquireTokenRedirect({scopes: SW_SCOPES, account}); return new Promise(() => {}); }
      return (await pca.acquireTokenSilent({scopes: SW_SCOPES, account})).accessToken;
    };
    window.itdSoftware.load(getToken, swCfg);
  }

  ui.signin.addEventListener('click', () => pca.loginRedirect({scopes: SCOPES}));

  pca.handleRedirectPromise().then((res) => {
    const account = (res && res.account) || pca.getAllAccounts()[0];
    if (!account) {
      window.dash._setStatus('missing', 'Sign in to load');
      show(ui.signin, true);
      say('Sign in with your Praxis Microsoft account to load the asset register.');
      return;
    }
    pca.setActiveAccount(account);
    ui.user.textContent = account.name || account.username;
    show(ui.user, true); show(ui.refresh, true); show(ui.signout, true); show(ui.signin, false);
    ui.refresh.onclick = () => loadAll(account);
    ui.signout.onclick = () => pca.logoutRedirect({account});
    loadAll(account);
  }).catch((e) => { say('Sign-in failed: ' + (e.errorMessage || e.message), 'bad'); show(ui.signin, true); });
})();
