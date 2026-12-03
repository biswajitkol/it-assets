// Small runtime that feeds the dashboard's charts and tables (loader -> calcs -> drawings).
window.dash = (() => {
  const loaders = {}, calcs = {}, drawers = {}, listeners = [];
  let cache = {}, rows = null, columns = [], status = 'loading', message = '';
  const colors = [document.documentElement.dataset.theme === 'dark' ? '#5b9bd5' : '#1f4e79', '#c8203f', '#3c8d6e', '#d08a1e', '#6b5ca5', '#2a9bb5', '#8a8a85', '#b55d8a'];

  function data(id) {
    if (cache[id]) return cache[id];
    const isCalc = !!calcs[id];
    if (status !== 'ok') return {status, message, data: isCalc ? null : []};
    let out;
    if (isCalc) {
      const c = calcs[id];
      const ins = c.inputs.map(data);
      const bad = ins.find((x) => x.status !== 'ok');
      if (bad) out = {status: bad.status, message: bad.message, data: null};
      else {
        try { out = {status: 'ok', data: c.fn(...ins.map((x) => x.data))}; }
        catch (e) { console.error(id, e); out = {status: 'error', message: e.message, data: null}; }
      }
    } else if (rows && id === 'assets') {
      out = {status: 'ok', data: rows, columns};
    } else out = {status: 'missing', data: []};
    cache[id] = out;
    return out;
  }

  function runDraw(name) {
    const fn = drawers[name];
    if (!fn) return;
    document.querySelectorAll(`[data-draw="${name}"]`).forEach((el) => {
      try { fn(el); } catch (e) { console.error('draw', name, e); }
    });
  }
  function redrawAll() {
    Object.keys(drawers).forEach(runDraw);
    listeners.forEach((fn) => { try { fn(); } catch (e) { console.error(e); } });
  }
  let t;
  window.addEventListener('resize', () => { clearTimeout(t); t = setTimeout(redrawAll, 150); });

  return {
    colors,
    loader(id, def) { loaders[id] = def; },
    calc(id, def) { calcs[id] = def; },
    data,
    draw(name, fn) { if (fn) drawers[name] = fn; runDraw(name); },
    onData(fn) { listeners.push(fn); try { fn(); } catch (e) { console.error(e); } },
    params: () => ({}),
    _redraw: redrawAll,
    // called by app.js
    _setText(text) {
      cache = {};
      try {
        const out = loaders.assets.fn({answer: text});
        rows = out.rows; columns = out.columns; status = 'ok'; message = '';
      } catch (e) {
        rows = null; status = 'error'; message = e.message;
      }
      redrawAll();
      return status === 'ok' ? rows.length : -1;
    },
    _setStatus(s, msg) { cache = {}; status = s; message = msg || ''; if (s !== 'ok') rows = null; redrawAll(); },
  };
})();
