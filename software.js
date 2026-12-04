// Software / License list: read live from SharePoint through Microsoft Graph and drawn as its own section.
(() => {
  const $ = (id) => document.getElementById(id);
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const SKIP = new Set(['ContentType', 'Attachments', 'Edit', 'LinkTitle', 'LinkTitleNoMenu', 'DocIcon', 'ItemChildCount',
    'FolderChildCount', '_ComplianceFlags', '_ComplianceTag', '_ComplianceTagWrittenTime', '_ComplianceTagUserId', '_IsRecord',
    'AppAuthor', 'AppEditor', '_UIVersionString', 'ComplianceAssetId', '_ColorTag', '_Version', 'ID', 'Created', 'Modified',
    'Author', 'Editor', '_HasCopyDestinations', '_CopySource', 'owshiddenversion', 'WorkflowVersion', 'WorkflowInstanceID',
    'ParentVersionString', 'ParentLeafName', 'CheckoutUser', 'SelectTitle', 'InstanceID', 'Order', 'GUID', 'FileRef', 'FileDirRef',
    'Last_x0020_Modified', 'Created_x0020_Date', 'FSObjType', 'SortBehavior', 'PermMask', 'FileLeafRef', 'UniqueId', 'ProgId',
    'ScopeId', 'File_x0020_Type', 'HTML_x0020_File_x0020_Type', '_EditMenuTableStart', '_EditMenuTableStart2', '_EditMenuTableEnd',
    'LinkFilenameNoMenu', 'LinkFilename', 'LinkFilename2', 'ServerUrl', 'EncodedAbsUrl', 'BaseName', 'MetaInfo', '_Level', '_IsCurrentVersion',
    'AppVersion', 'ContentTypeId', 'SMTotalSize', 'SMLastModifiedDate', 'SMTotalFileStreamSize', 'SMTotalFileCount', '_CommentFlags', '_CommentCount']);
  const SECRET = /key|password|pwd|secret|serial|activation|product code|credential/i;
  const inr = new Intl.NumberFormat('en-IN', {style: 'currency', currency: 'INR', maximumFractionDigits: 0});
  const fmtD = (d) => d ? d.toLocaleDateString('en-GB', {day: '2-digit', month: 'short', year: 'numeric'}) : '';
  const today = (() => { const t = new Date(); return new Date(t.getFullYear(), t.getMonth(), t.getDate()); })();
  const state = {cols: [], items: [], roles: {}, sel: null};

  const msg = (text, kind) => { const m = $('swMsg'); m.hidden = !text; m.textContent = text || ''; m.dataset.kind = kind || ''; };

  // ---------- reading the list ----------
  async function gget(url, token) {
    const r = await fetch(url.startsWith('http') ? url : GRAPH + url, {headers: {Authorization: 'Bearer ' + token}});
    if (!r.ok) { const e = new Error('Graph ' + r.status); e.status = r.status; throw e; }
    return r.json();
  }
  async function all(url, token) {
    const out = [];
    let next = url;
    while (next) { const j = await gget(next, token); out.push(...(j.value || [])); next = j['@odata.nextLink']; }
    return out;
  }

  async function load(getToken, cfg) {
    $('software').hidden = false;
    if (cfg.softwareListLink) $('swListLink').href = cfg.softwareListLink;
    msg('Loading the Software / License list…');
    let token;
    try { token = await getToken(); }
    catch (e) {
      msg('', '');
      const m = $('swMsg'); m.hidden = false; m.dataset.kind = 'bad';
      m.textContent = 'The dashboard needs one more permission to read SharePoint lists (Sites.Read.All). ';
      const b = document.createElement('button'); b.type = 'button'; b.className = 'itd-btn'; b.textContent = 'Allow access';
      b.onclick = () => getToken(true); m.appendChild(b);
      return;
    }
    try {
      const site = await gget(`/sites/${cfg.siteHost}:${cfg.sitePath}?$select=id`, token);
      const lists = await all(`/sites/${site.id}/lists?$select=id,displayName,webUrl&$top=200`, token);
      const want = decodeURIComponent(cfg.softwareListPath).toLowerCase();
      const list = lists.find((l) => decodeURIComponent(l.webUrl || '').toLowerCase().endsWith(want))
        || lists.find((l) => (l.displayName || '').toLowerCase().replace(/\s+/g, ' ') === (cfg.softwareListTitle || '').toLowerCase());
      if (!list) throw Object.assign(new Error('nolist'), {status: 404});
      const [cols, items] = await Promise.all([
        all(`/sites/${site.id}/lists/${list.id}/columns`, token),
        all(`/sites/${site.id}/lists/${list.id}/items?expand=fields&$top=500`, token),
      ]);
      let users = {};
      if (cols.some((c) => c.personOrGroup)) {
        try {
          const u = await all(`/sites/${site.id}/lists/${encodeURIComponent('User Information List')}/items?expand=fields(select=Title,EMail)&$top=999`, token);
          u.forEach((x) => { users[x.id] = x.fields && (x.fields.Title || x.fields.EMail); });
        } catch (e) { users = {}; }
      }
      render(cols, items.map((i) => i.fields || {}), users);
    } catch (e) {
      $('swBody').hidden = true;
      if (e.status === 403 || e.status === 401) msg('Your account cannot read the Software / License list. Ask IT for read access to it in the IT Portal site.', 'bad');
      else if (e.status === 404) msg('The Software / License list was not found in IT Portal. It may have been renamed (check softwareListPath in config.js).', 'bad');
      else msg('Could not load the Software / License list: ' + e.message, 'bad');
    }
  }

  // ---------- understanding the columns ----------
  function kind(c) {
    return c.dateTime ? 'date' : c.currency ? 'money' : c.number ? 'number' : c.boolean ? 'bool' : c.personOrGroup ? 'person'
      : c.choice ? 'choice' : c.lookup ? 'lookup' : c.hyperlinkOrPicture ? 'link' : c.calculated ? 'calc' : 'text';
  }
  function pickRoles(cols, fieldsList) {
    const filled = (c) => fieldsList.filter((f) => { const v = f[c.name]; return v != null && v !== '' && !(Array.isArray(v) && !v.length); }).length
      + fieldsList.filter((f) => f[c.name + 'LookupId'] != null).length;
    const best = (list) => list.filter((c) => filled(c) > 0).sort((a, b) => filled(b) - filled(a))[0] || list[0];
    const find = (re, kinds) => best(cols.filter((c) => re.test(c.displayName) && (!kinds || kinds.includes(c.kind))));
    const r = {};
    const nameRe = /name|software|product|application|licen[cs]e|title|subscription|tool/i;
    const nameCands = cols.filter((c) => (c.name === 'Title' || nameRe.test(c.displayName)) && ['text', 'choice', 'lookup', 'calc'].includes(c.kind)
      && !/type|key|code|status|model|number|no\.?$|count|vendor|user|assign|owner|department/i.test(c.displayName));
    r.name = nameCands.filter((c) => filled(c) > 0).sort((a, b) => (/name/i.test(b.displayName) - /name/i.test(a.displayName)) || filled(b) - filled(a))[0]
      || cols.filter((c) => c.kind === 'text').sort((a, b) => filled(b) - filled(a))[0];
    r.start = find(/start|purchase|activ|begin|issue|bought|order/i, ['date']);
    r.expiry = find(/expir|renew|end|valid|due|till|until|exp\b|exp\.|deadline/i, ['date', 'calc'])
      || best(cols.filter((c) => c.kind === 'date' && c !== r.start));
    r.assigned = find(/assign|user|used by|allocated/i, ['person', 'text', 'choice', 'lookup']);
    r.owner = cols.find((c) => c !== r.assigned && /owner|responsible|managed|custodian|admin/i.test(c.displayName) && ['person', 'text', 'choice', 'lookup'].includes(c.kind));
    if (!r.assigned && !r.owner) r.assigned = cols.find((c) => c.kind === 'person');
    r.type = find(/type|category|kind|license model|plan/i, ['choice', 'text', 'lookup']);
    r.vendor = find(/vendor|publisher|manufacturer|supplier|provider|company|brand/i, ['text', 'choice', 'lookup']);
    r.dept = find(/department|dept|team|division|school|section/i, ['text', 'choice', 'lookup']);
    r.cost = find(/cost|price|amount|value|fee|charge/i, ['money', 'number', 'calc']);
    r.seats = find(/seat|qty|quantity|licen[cs]es?|count|no\.? of|users/i, ['number']);
    r.status = find(/status|state/i, ['choice', 'text']);
    return r;
  }
  function value(f, c, users) {
    let v = f[c.name];
    if (c.kind === 'person' || c.kind === 'lookup') {
      if (Array.isArray(v)) return v.map((x) => x.LookupValue || users[x.LookupId] || '').filter(Boolean).join(', ');
      const id = f[c.name + 'LookupId'];
      if (v == null && id != null) return [].concat(id).map((x) => users[x] || `User #${x}`).join(', ');
    }
    if (v == null || v === '') return '';
    if (Array.isArray(v)) return v.map((x) => (typeof x === 'object' ? x.LookupValue || x.Description || '' : x)).join(', ');
    if (typeof v === 'object') return v.Description || v.Url || v.LookupValue || JSON.stringify(v);
    if (c.kind === 'date' || (c.kind === 'calc' && /^\d{4}-\d\d-\d\dT/.test(v))) { const d = new Date(v); return isNaN(d) ? String(v) : d; }
    if (c.kind === 'bool') return v ? 'Yes' : 'No';
    if (typeof v === 'string') return v.replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim();
    return v;
  }
  const asText = (v, c) => v instanceof Date ? fmtD(v) : v === '' || v == null ? '' : c && c.kind === 'money' ? inr.format(v) : String(v);
  const mask = (s) => { s = String(s); return s.length <= 4 ? '••••' : '••••' + s.slice(-4); };

  // ---------- drawing ----------
  function render(rawCols, fieldsList, users) {
    const cols = rawCols.filter((c) => !c.hidden && !SKIP.has(c.name) && (!c.readOnly || c.name === 'Title' || c.calculated))
      .map((c) => ({...c, kind: kind(c)}));
    const roles = pickRoles(cols, fieldsList);
    const rows = fieldsList.map((f, i) => {
      const vals = {};
      cols.forEach((c) => { vals[c.name] = value(f, c, users); });
      const get = (role) => (roles[role] ? vals[roles[role].name] : '');
      let exp = get('expiry');
      if (exp && !(exp instanceof Date)) { const d = new Date(exp); exp = isNaN(d) ? null : d; }
      const days = exp ? Math.round((new Date(exp.getFullYear(), exp.getMonth(), exp.getDate()) - today) / 864e5) : null;
      const st = days == null ? 'nodate' : days < 0 ? 'expired' : days <= 30 ? 'due30' : days <= 90 ? 'due90' : 'active';
      return {i, vals, name: asText(get('name')) || '(no name)', type: asText(get('type')), vendor: asText(get('vendor')),
        assigned: asText(get('assigned')), owner: asText(get('owner')), dept: asText(get('dept')), cost: typeof get('cost') === 'number' ? get('cost') : parseFloat(String(get('cost')).replace(/[^\d.]/g, '')) || null,
        seats: get('seats'), expiry: exp || null, days, st};
    }).filter((r) => Object.values(r.vals).some((v) => v !== '' && v != null));
    const used = cols.filter((c) => rows.some((x) => x.vals[c.name] !== '' && x.vals[c.name] != null));
    Object.assign(state, {cols: used, roles, items: rows});
    document.body.classList.add('itd-sw-on');
    msg(rows.length ? '' : 'The Software / License list is empty. Add items in SharePoint and press Refresh.');
    $('swBody').hidden = !rows.length;
    if (!rows.length) return;
    drawKpis(); drawCharts(); drawHead(); drawRows(); drawGaps(); drawMap();
  }

  function card(label, value, note, cls) {
    return `<div class="itd-card"><div class="itd-kpi-label"></div><div class="itd-kpi-value ${cls || ''}"></div><div class="itd-kpi-note"></div></div>`;
  }
  function drawKpis() {
    const it = state.items, r = state.roles;
    const n = (s) => it.filter((x) => x.st === s).length;
    const cost = it.reduce((a, x) => a + (x.cost || 0), 0);
    const priced = it.filter((x) => x.cost).length;
    const k = [
      ['Software & licenses', it.length, `${new Set(it.map((x) => x.type).filter(Boolean)).size || '—'} types`, ''],
      ['Expired', n('expired'), r.expiry ? 'Renew or remove' : 'No expiry date column found', 'itd-bad'],
      ['Renew within 30 days', n('due30'), 'Act now', 'itd-bad'],
      ['Renew within 90 days', n('due90') + n('due30'), 'Plan budget and approvals', 'itd-warn'],
    ];
    if (r.cost) k.push(['Recorded cost', inr.format(cost), `${priced} of ${it.length} items have a cost`, '']);
    const box = $('swKpis'); box.innerHTML = '';
    k.forEach(([l, v, note, cls]) => {
      const d = document.createElement('div'); d.innerHTML = card(); const c = d.firstElementChild;
      c.children[0].textContent = l; c.children[1].textContent = typeof v === 'number' ? v.toLocaleString('en-IN') : v;
      if (cls) c.children[1].classList.add(cls); c.children[2].textContent = note; box.appendChild(c);
    });
  }
  function bars(el, data, onPick) {
    el.innerHTML = '';
    const max = Math.max(1, ...data.map((d) => d.n));
    data.forEach((d) => {
      const l = document.createElement('div'); l.className = 'lbl'; l.textContent = d.label; l.title = d.label;
      const t = document.createElement('div'); t.className = 'track';
      const f = document.createElement('div'); f.className = 'fill'; f.style.width = (d.n / max * 100) + '%'; f.title = `${d.label}: ${d.n}`;
      if (d.color) f.style.background = d.color;
      f.onclick = () => onPick(d); t.appendChild(f);
      const v = document.createElement('div'); v.textContent = d.text != null ? d.text : d.n; v.style.fontVariantNumeric = 'tabular-nums';
      el.append(l, t, v);
    });
    if (!data.length) { const p = document.createElement('div'); p.className = 'itd-muted'; p.style.gridColumn = '1 / -1'; p.textContent = 'Nothing to show.'; el.appendChild(p); }
  }
  function drawCharts() {
    const r = state.roles;
    const key = r.type ? 'type' : r.dept ? 'dept' : 'vendor';
    $('swChartTitle').textContent = key === 'type' ? 'By type' : key === 'dept' ? 'By department' : 'By vendor';
    const m = new Map();
    state.items.forEach((x) => { const k = x[key] || 'Not recorded'; m.set(k, (m.get(k) || 0) + 1); });
    bars($('swChart'), [...m].map(([label, n]) => ({label, n})).sort((a, b) => b.n - a.n).slice(0, 15),
      (d) => { $('swSearch').value = d.label === 'Not recorded' ? '' : d.label; $('swFilter').value = ''; drawRows(); $('swSearch').scrollIntoView({behavior: 'smooth', block: 'center'}); });
    const soon = state.items.filter((x) => x.days != null && x.days <= 120).sort((a, b) => a.days - b.days).slice(0, 10);
    const maxd = 120;
    bars($('swSoon'), soon.map((x) => ({label: x.name, n: Math.max(maxd - Math.max(x.days, 0), 4), item: x,
      text: x.days < 0 ? `expired ${-x.days}d ago` : x.days === 0 ? 'today' : `${x.days} days`,
      color: x.days <= 30 ? 'var(--color-bad)' : 'var(--color-warn)'})), (d) => openItem(d.item));
    if (!soon.length) $('swSoon').firstChild.textContent = r.expiry ? 'No renewals due in the next 120 days.' : 'Add an expiry / renewal date column to track renewals.';
  }
  const STL = {expired: 'Expired', due30: 'Renew ≤ 30 days', due90: 'Renew ≤ 90 days', active: 'Active', nodate: 'No date'};
  function drawHead() {
    const r = state.roles;
    const h = ['Name', r.type && 'Type', r.assigned && 'Assigned to', r.dept && 'Department', r.owner && 'Owner', r.expiry && 'Expiry date', r.expiry && 'Days left', r.cost && 'Cost', 'Status'].filter(Boolean);
    const tr = document.createElement('tr');
    h.forEach((t) => { const th = document.createElement('th'); th.textContent = t; if (/Cost|Days/.test(t)) th.className = 'itd-num'; tr.appendChild(th); });
    $('swHead').innerHTML = ''; $('swHead').appendChild(tr);
  }
  function filtered() {
    const q = $('swSearch').value.trim().toLowerCase(), f = $('swFilter').value;
    return state.items.filter((x) => (!f || x.st === f || (f === 'due90' && x.st === 'due30'))
      && (!q || [x.name, x.type, x.vendor, x.assigned, x.owner, x.dept, ...Object.values(x.vals).map((v) => asText(v))].join(' ').toLowerCase().includes(q)));
  }
  function drawRows() {
    const r = state.roles, tb = $('swRows'); tb.innerHTML = '';
    const order = {expired: 0, due30: 1, due90: 2, active: 3, nodate: 4};
    const rows = filtered().sort((a, b) => order[a.st] - order[b.st] || (a.days ?? 1e9) - (b.days ?? 1e9) || a.name.localeCompare(b.name));
    rows.forEach((x) => {
      const tr = document.createElement('tr'); if (state.sel === x) tr.className = 'sel';
      const td = (t, num) => { const c = document.createElement('td'); c.textContent = t == null || t === '' ? '—' : t; if (num) c.className = 'itd-num'; tr.appendChild(c); return c; };
      td(x.name).style.fontWeight = '600';
      if (r.type) td(x.type); if (r.assigned) td(x.assigned); if (r.dept) td(x.dept); if (r.owner) td(x.owner);
      if (r.expiry) { td(fmtD(x.expiry)); td(x.days == null ? '' : x.days, true); }
      if (r.cost) td(x.cost ? inr.format(x.cost) : '', true);
      const c = td(''); c.textContent = ''; const p = document.createElement('span'); p.className = 'sw-pill st-' + x.st; p.textContent = STL[x.st]; c.appendChild(p);
      tr.onclick = () => openItem(x);
      tb.appendChild(tr);
    });
    $('swCount').textContent = `Showing ${rows.length} of ${state.items.length} items`;
  }
  function drawGaps() {
    const r = state.roles, it = state.items, parts = [];
    if (r.expiry) { const n = it.filter((x) => !x.expiry).length; if (n) parts.push([n, 'no expiry / renewal date']); }
    else parts.push(['!', 'no expiry or renewal date column was found in the list']);
    const need = [['type', 'Type', 'no type'], ['assigned', 'Assigned To', 'no assigned user'], ['dept', 'Department', 'no department'], ['owner', 'Owner', 'no owner'], ['cost', 'Cost', 'no cost']];
    need.forEach(([k, col, txt]) => {
      if (!r[k]) parts.push(['!', `no "${col}" column was found in the list`]);
      else { const n = it.filter((x) => !x[k]).length; if (n) parts.push([n, txt]); }
    });
    const el = $('swGaps'); el.innerHTML = '';
    if (!parts.length) { el.textContent = 'Every item has all the key details filled in.'; return; }
    el.append('To fill in SharePoint: ');
    parts.forEach(([n, t], i) => { const b = document.createElement('b'); b.textContent = n === '!' ? '' : n + ' '; el.append(b, (n === '!' ? '' : (n === 1 ? 'item with ' : 'items with ')) + t + (i < parts.length - 1 ? ' · ' : '.')); });
  }
  function drawMap() {
    const el = $('swMap'); if (!el) return;
    const label = {name: 'Name', type: 'Type', assigned: 'Assigned to', dept: 'Department', owner: 'Owner', expiry: 'Expiry date', cost: 'Cost', start: 'Start / purchase date', vendor: 'Vendor'};
    const body = el.querySelector('tbody'); body.innerHTML = '';
    state.cols.forEach((c) => {
      const role = Object.keys(label).find((k) => state.roles[k] === c);
      const tr = document.createElement('tr');
      [c.displayName, c.kind, role ? label[role] : '—'].forEach((v) => { const td = document.createElement('td'); td.textContent = v; tr.appendChild(td); });
      body.appendChild(tr);
    });
    const miss = Object.keys(label).filter((k) => !state.roles[k]).map((k) => label[k]);
    el.querySelector('.sw-miss').textContent = miss.length ? 'Not found in the list: ' + miss.join(', ') + '.' : 'Every dashboard field was found.';
  }
  function openItem(x) {
    state.sel = x;
    $('sw-detail').hidden = false;
    $('swDTitle').textContent = x.name;
    $('swDSub').textContent = [x.type, x.assigned && 'Assigned to ' + x.assigned, STL[x.st] + (x.days != null ? (x.days < 0 ? ` (${-x.days} days ago)` : ` (${x.days} days left)`) : '')].filter(Boolean).join(' · ');
    const dl = $('swDList'); dl.innerHTML = '';
    state.cols.forEach((c) => {
      const v = x.vals[c.name];
      const dt = document.createElement('dt'); dt.textContent = c.displayName;
      const dd = document.createElement('dd');
      let t = asText(v, c);
      if (t && SECRET.test(c.displayName)) t = mask(t) + ' (hidden, see SharePoint)';
      if (t && c.kind === 'link' && /^https?:\/\//.test(String(v))) { const a = document.createElement('a'); a.href = String(v); a.target = '_blank'; a.rel = 'noopener'; a.textContent = t; dd.appendChild(a); }
      else { dd.textContent = t || '—'; if (!t) dd.className = 'itd-muted'; }
      dl.append(dt, dd);
    });
    drawRows();
    $('sw-detail').scrollIntoView({behavior: 'smooth', block: 'start'});
  }
  document.addEventListener('DOMContentLoaded', () => {});
  $('swSearch').addEventListener('input', drawRowsSafe);
  $('swFilter').addEventListener('change', drawRowsSafe);
  $('swDClose').addEventListener('click', () => { $('sw-detail').hidden = true; state.sel = null; drawRowsSafe(); });
  function drawRowsSafe() { if (state.items.length) drawRows(); }

  window.itdSoftware = {load, render};
})();
