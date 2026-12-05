/* UI: file loading, tabs, inputs and rendering. No network access is used anywhere. */
(function () {
  'use strict';
  var P = window.CCParse, M = window.CCModel;
  var S = { parsed: null, peer: M.DEFAULT_PEER, base: null, fa: null, wa: null, charts: {}, tab: 'overview', fileName: '' };

  /* ---------------- formatting ---------------- */
  function k(v) { if (v === null || v === undefined || !isFinite(v)) return '–'; var x = Math.round(v / 1000) || 0; return x < 0 ? '(' + Math.abs(x).toLocaleString() + ')' : x.toLocaleString(); }
  function money(v) { if (v === null || !isFinite(v)) return '–'; var a = Math.abs(v), s = v < 0 ? '-' : ''; return a >= 1e9 ? s + '$' + (a / 1e9).toFixed(2) + 'B' : a >= 1e6 ? s + '$' + (a / 1e6).toFixed(1) + 'M' : a >= 1e3 ? s + '$' + (a / 1e3).toFixed(0) + 'K' : s + '$' + a.toFixed(0); }
  function pct(v, d) { return v === null || v === undefined || !isFinite(v) ? '–' : (v * 100).toFixed(d === undefined ? 1 : d) + '%'; }
  function x2(v) { return v === null || !isFinite(v) ? '–' : v.toFixed(2) + '×'; }
  function days(v) { return v === null || !isFinite(v) ? '–' : v.toFixed(1); }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function $(id) { return document.getElementById(id); }

  /* ---------------- loading ---------------- */
  function readFile(file) {
    return new Promise(function (res, rej) {
      var r = new FileReader();
      r.onload = function () {
        try { res({ name: file.name, wb: XLSX.read(new Uint8Array(r.result), { type: 'array', cellDates: true }) }); }
        catch (e) { rej(new Error(file.name + ' could not be read as a spreadsheet.')); }
      };
      r.onerror = function () { rej(new Error('Could not read ' + file.name)); };
      r.readAsArrayBuffer(file);
    });
  }

  function loadFiles(files) {
    var err = $('loadError'); err.hidden = true;
    Promise.all([].slice.call(files).map(readFile)).then(function (list) {
      var main = null, peerFound = null, problems = [];
      list.forEach(function (f) {
        var p = P.parseWorkbook(f.wb, f.name);
        if (p.peer) { peerFound = p.peer; peerFound.name = 'Mister Car Wash (MCW), from ' + f.name; return; }
        if (p.is && p.bs) { main = p; S.fileName = f.name; } else problems.push(f.name + ': ' + p.warnings.join(' '));
      });
      if (peerFound) S.peer = peerFound;
      if (!main && !S.parsed) {
        err.textContent = problems.length ? problems.join(' ') : 'Peer workbook loaded. Now open CleanCar’s consolidated financials.';
        err.hidden = false; return;
      }
      if (main) {
        S.parsed = main;
        S.base = M.buildBase(main);
        S.fa = M.defaultAssumptions(S.base);
        S.wa = defaultWacc();
      }
      start();
    }).catch(function (e) { err.textContent = e.message; err.hidden = false; });
  }

  function defaultWacc() {
    var m = M.MARKET;
    return { rf: m.rf, mrp: m.mrp, peerBeta: m.peerBeta, peerDebt: m.peerDebt, peerEquity: m.peerEquity, tax: m.tax,
      wD: m.peerDebt / (m.peerDebt + m.peerEquity), rD: S.fa.intRate, sizePrem: 0 };
  }

  function start() {
    $('empty').hidden = true; $('dash').hidden = false; $('exportBtn').hidden = false;
    $('fileLine').textContent = S.fileName + ' · base year ' + S.base.year + ' · peer: ' + (S.peer.builtIn ? 'built-in MCW data' : 'uploaded');
    renderInputs();
    renderAll();
  }

  /* ---------------- inputs ---------------- */
  // An input is bound to a path like "wa.rf" or "fa.growth.0". kind: pct | num | int | bool
  function field(path, label, kind, hint, opts) {
    opts = opts || {};
    var v = get(path), val = kind === 'pct' ? +(v * 100).toFixed(opts.dp === undefined ? 2 : opts.dp) : v;
    if (kind === 'bool') return '<label class="check"><input type="checkbox" data-path="' + path + '" data-kind="bool"' + (v ? ' checked' : '') + '> ' + label + '</label>' + (hint ? '<p class="hint">' + hint + '</p>' : '');
    return '<label class="field"><span>' + label + '</span><span class="inwrap"><input type="number" inputmode="decimal" step="' + (opts.step || 'any') + '" data-path="' + path + '" data-kind="' + kind + '" value="' + val + '">' + '<em>' + (kind === 'pct' ? '%' : opts.unit || '') + '</em>' + '</span></label>' + (hint ? '<p class="hint">' + hint + '</p>' : '');
  }
  function get(path) { return path.split('.').reduce(function (o, p) { return o[p]; }, S); }
  function set(path, v) { var ps = path.split('.'), o = S; for (var i = 0; i < ps.length - 1; i++) o = o[ps[i]]; o[ps[ps.length - 1]] = v; }

  document.addEventListener('input', function (e) {
    var t = e.target; if (!t.dataset || !t.dataset.path) return;
    var kind = t.dataset.kind, v;
    if (kind === 'bool') v = t.checked;
    else { v = parseFloat(t.value); if (!isFinite(v)) return; if (kind === 'pct') v = v / 100; if (kind === 'int') v = Math.round(v); }
    if (t.dataset.path === 'fa.years') v = Math.min(5, Math.max(1, v));
    set(t.dataset.path, v);
    if (t.dataset.path === 'fa.years') renderInputs();
    renderAll();
  });
  document.addEventListener('change', function (e) { if (e.target.dataset && e.target.dataset.kind === 'bool') { set(e.target.dataset.path, e.target.checked); renderAll(); } });

  function renderInputs() {
    var m = M.MARKET, b = S.base, fa = S.fa;
    $('tab-wacc').innerHTML =
      '<div class="split"><aside class="card inputs"><h3>Inputs</h3>' +
      field('wa.rf', 'Risk-free rate', 'pct', m.rfNote) +
      field('wa.mrp', 'Market risk premium', 'pct', m.mrpNote) +
      field('wa.peerBeta', 'Peer levered beta (MCW)', 'num', m.peerBetaNote, { step: 0.01 }) +
      field('wa.peerDebt', 'Peer debt', 'num', null, { unit: '$M', step: 10 }) +
      field('wa.peerEquity', 'Peer market value of equity', 'num', m.peerCapNote, { unit: '$M', step: 10 }) +
      field('wa.tax', 'Tax rate', 'pct', m.taxNote) +
      field('wa.wD', 'CleanCar target debt weight D/(D+E)', 'pct', 'CleanCar is private and its book equity is negative, so a target weight is used. Default: MCW’s market weights.') +
      field('wa.rD', 'CleanCar pre-tax cost of debt', 'pct', 'Default: ' + b.year + ' interest expense ÷ year-end interest-bearing debt (' + money(b.interest) + ' ÷ ' + money(b.bs.debt) + ').') +
      field('wa.sizePrem', 'Size / private-company premium', 'pct', 'Optional add-on to the cost of equity. 0% means pure CAPM.') +
      '<button class="btn small" data-reset="wa" type="button">Reset to defaults</button></aside><div class="outputs" id="waccOut"></div></div>';

    var g = '';
    for (var i = 0; i < fa.years; i++) g += field('fa.growth.' + i, 'Sales growth ' + (b.year + i + 1), 'pct', null, { dp: 1 });
    $('tab-forecast').innerHTML =
      '<div class="split"><aside class="card inputs"><h3>Forecast assumptions</h3>' +
      field('fa.years', 'Years to forecast (1–5)', 'int', null, { step: 1 }) + g +
      '<p class="hint">Historical growth ' + (b.year - 1) + '→' + b.year + ': ' + pct(fa.histGrowth) + '. Raymond James: MCW net revenue +5.7% y/y; national wash volume +8.2%.</p>' +
      '<h4>Income statement (% of sales)</h4>' +
      field('fa.cogsPct', 'Cost of goods sold', 'pct', 'Base year ' + pct(b.cogs / b.revenue)) +
      field('fa.opexPct', 'Operating expenses excl. D&amp;A', 'pct', 'Base year ' + pct(b.opexExDA / b.revenue)) +
      field('fa.daPct', 'Depreciation (% of prior net fixed assets)', 'pct', 'Base year ' + pct(b.da / b.bs.nfa, 2) + '. The books record very little depreciation.', { dp: 3 }) +
      field('fa.intRate', 'Interest rate on debt and EFN', 'pct', 'Base year ' + pct(b.interest / b.bs.debt)) +
      field('fa.payout', 'Owner distributions (% of net income)', 'pct', 'Applied only when net income is positive.') +
      '<p class="hint">Tax rate comes from the Cost of capital tab (' + pct(S.wa.tax) + ').</p>' +
      field('fa.chargeInterestOnEFN', 'Charge interest on prior-year EFN', 'bool') +
      '<h4>Balance sheet (% of sales)</h4>' +
      field('fa.pct.cash', 'Cash', 'pct', 'Base ' + pct(b.bs.cash / b.revenue)) +
      field('fa.pct.ar', 'Receivables (trade + card deposits in transit)', 'pct', 'Base ' + pct(b.bs.ar / b.revenue)) +
      field('fa.pct.inv', 'Inventory', 'pct', 'Base ' + pct(b.bs.inv / b.revenue)) +
      field('fa.pct.otherCA', 'Prepaids and other current assets', 'pct', 'Base ' + pct(b.bs.otherCA / b.revenue)) +
      field('fa.capUtil', 'Fixed-asset capacity used in ' + b.year, 'pct', '100% = full capacity, so fixed assets grow with sales (base ' + pct(b.bs.nfa / b.revenue, 0) + ' of sales). Below 100%, no new fixed assets are needed until sales reach full capacity.', { dp: 0 }) +
      field('fa.pct.ap', 'Accounts payable', 'pct', 'Base ' + pct(b.bs.ap / b.revenue)) +
      field('fa.pct.accrued', 'Accrued and other current liabilities', 'pct', 'Base ' + pct(b.bs.accrued / b.revenue)) +
      field('fa.pct.defRev', 'Deferred revenue (prepaid washes)', 'pct', 'Base ' + pct(b.bs.defRev / b.revenue)) +
      '<p class="hint">Held constant: related-party balances, lease assets and liabilities, existing debt. EFN is the plug that balances the balance sheet.</p>' +
      '<button class="btn small" data-reset="fa" type="button">Reset to defaults</button></aside><div class="outputs" id="fcOut"></div></div>';
  }

  document.addEventListener('click', function (e) {
    var t = e.target;
    if (t.dataset && t.dataset.reset) {
      if (t.dataset.reset === 'fa') S.fa = M.defaultAssumptions(S.base); else S.wa = defaultWacc();
      renderInputs(); renderAll();
    }
    if (t.getAttribute && t.getAttribute('role') === 'tab') showTab(t.dataset.tab);
  });

  function showTab(name) {
    S.tab = name;
    [].forEach.call(document.querySelectorAll('[role=tab]'), function (b) { b.setAttribute('aria-selected', b.dataset.tab === name ? 'true' : 'false'); });
    [].forEach.call(document.querySelectorAll('.panel'), function (p) { p.hidden = p.id !== 'tab-' + name; });
    renderAll();
  }

  /* ---------------- compute ---------------- */
  function compute() {
    var fa = Object.assign({}, S.fa, { tax: S.wa.tax });
    return {
      w: M.wacc(S.wa), pw: M.peerWacc(S.peer, S.wa), fc: M.forecast(S.base, fa),
      wc: M.wcRatios(S.base), pr: M.peerRatios(S.peer), trend: M.monthlyTrend(S.parsed)
    };
  }

  function renderAll() {
    if (!S.base) return;
    var c = compute();
    destroyCharts();
    if (S.tab === 'overview') renderOverview(c);
    if (S.tab === 'wacc') renderWacc(c);
    if (S.tab === 'forecast') renderForecast(c);
    if (S.tab === 'wc') renderWC(c);
    if (S.tab === 'data') renderData();
  }

  function tile(label, value, sub, tone) { return '<div class="tile' + (tone ? ' ' + tone : '') + '"><div class="tl">' + label + '</div><div class="tv">' + value + '</div>' + (sub ? '<div class="ts">' + sub + '</div>' : '') + '</div>'; }

  /* ---------------- overview ---------------- */
  function renderOverview(c) {
    var b = S.base, h = b.hist, prev = h[h.length - 2], f1 = c.fc[0];
    var msgs = b.warnings.map(function (w) { return '<li class="warn">' + esc(w) + '</li>'; }).concat(b.notes.map(function (n) { return '<li>' + esc(n) + '</li>'; }));
    var efnText = f1.efn >= 0
      ? 'At ' + pct(f1.growth) + ' sales growth, CleanCar needs <strong>' + money(f1.efn) + '</strong> of new outside financing in ' + f1.year + '.'
      : 'At ' + pct(f1.growth) + ' sales growth, CleanCar generates <strong>' + money(-f1.efn) + '</strong> more funds than it needs in ' + f1.year + '.';
    $('tab-overview').innerHTML =
      '<div class="tiles">' +
      tile('Revenue ' + b.year, money(b.revenue), prev ? pct(b.revenue / prev.revenue - 1) + ' vs ' + prev.year : '') +
      tile('Gross margin', pct((b.revenue - b.cogs) / b.revenue), 'COGS ' + money(b.cogs)) +
      tile('Operating margin', pct(b.ebit / b.revenue), 'Operating income ' + money(b.ebit)) +
      tile('Net income', money(b.ni), 'Interest expense ' + money(b.interest), b.ni < 0 ? 'neg' : '') +
      tile('WACC', pct(c.w.wacc, 2), 'Cost of equity ' + pct(c.w.rE)) +
      tile('EFN ' + f1.year, money(f1.efn), f1.efn >= 0 ? 'Funding needed' : 'Surplus funds', f1.efn > 0 ? 'neg' : 'pos') +
      tile('Cash conversion cycle', days(c.wc.ccc) + ' days', 'MCW ' + days(c.pr.ccc) + ' days') +
      tile('Times interest earned', x2(b.ebit / b.interest), 'MCW ' + x2(S.peer.series.ebit[0] / S.peer.series.interest[0])) +
      '</div>' +
      '<div class="card lead"><p>' + efnText + ' Its WACC is ' + pct(c.w.wacc, 2) + ' using MCW as the market comparable. Its cash conversion cycle is ' + days(c.wc.ccc) + ' days, versus ' + days(c.pr.ccc) + ' for MCW, which collects from customers before it pays suppliers.</p></div>' +
      '<div class="grid2"><div class="card"><h3>Revenue and net income</h3><p class="muted">Actual ' + h[0].year + '–' + b.year + ', forecast after. $ millions.</p><div class="chart"><canvas id="chRev" aria-label="Revenue and net income by year"></canvas></div></div>' +
      '<div class="card"><h3>What the file told us</h3>' + (msgs.length ? '<ul class="notes">' + msgs.join('') + '</ul>' : '<p>No data issues found.</p>') +
      '<p class="muted">See Data checks for which rows were used.</p></div></div>';
    var labels = h.map(function (r) { return String(r.year); }).concat(c.fc.map(function (r) { return r.year + 'F'; }));
    bar('chRev', labels, [
      { label: 'Revenue', data: h.map(function (r) { return r.revenue / 1e6; }).concat(c.fc.map(function (r) { return r.revenue / 1e6; })), color: 1 },
      { label: 'Net income', data: h.map(function (r) { return r.ni / 1e6; }).concat(c.fc.map(function (r) { return r.ni / 1e6; })), color: 2 }
    ], '$M');
  }

  /* ---------------- cost of capital ---------------- */
  function renderWacc(c) {
    var w = c.w, a = S.wa, pw = c.pw;
    var rows = [
      ['Peer D/E (market)', a.peerDebt.toLocaleString() + ' ÷ ' + a.peerEquity.toLocaleString(), x2(w.peerDE)],
      ['Unlevered beta', 'βL ÷ [1 + (1−t)·D/E]', w.betaU.toFixed(3)],
      ['CleanCar target D/E', pct(w.wD) + ' ÷ ' + pct(w.wE), x2(w.targetDE)],
      ['Relevered beta', 'βU · [1 + (1−t)·D/E]', w.betaL.toFixed(3)],
      ['Cost of equity', 'rf + β·MRP' + (a.sizePrem ? ' + premium' : ''), pct(w.rE, 2)],
      ['After-tax cost of debt', 'rD · (1−t)', pct(w.rDafter, 2)],
      ['WACC', 'wE·rE + wD·rD·(1−t)', '<strong>' + pct(w.wacc, 2) + '</strong>']
    ];
    var betas = [-0.3, -0.15, 0, 0.15, 0.3].map(function (d) { return a.peerBeta + d; });
    var wds = [0.2, 0.3, 0.4, 0.5, 0.6];
    var sens = '<table class="tbl sens"><thead><tr><th>Peer beta ↓ / Debt weight →</th>' + wds.map(function (d) { return '<th>' + pct(d, 0) + '</th>'; }).join('') + '</tr></thead><tbody>' +
      betas.map(function (bt) {
        return '<tr><th>' + bt.toFixed(2) + '</th>' + wds.map(function (d) {
          var v = M.wacc(Object.assign({}, a, { peerBeta: bt, wD: d })).wacc;
          return '<td' + (Math.abs(bt - a.peerBeta) < 1e-9 ? ' class="hl"' : '') + '>' + pct(v, 2) + '</td>';
        }).join('') + '</tr>';
      }).join('') + '</tbody></table>';
    $('waccOut').innerHTML =
      '<div class="tiles">' + tile('CleanCar WACC', pct(w.wacc, 2), 'Hurdle rate for new washes') + tile('Cost of equity', pct(w.rE, 2), 'Relevered beta ' + w.betaL.toFixed(2)) +
      tile('After-tax cost of debt', pct(w.rDafter, 2), 'Pre-tax ' + pct(a.rD, 2)) + tile('MCW WACC (benchmark)', pct(pw.wacc, 2), 'MCW cost of debt ' + pct(pw.rD, 2)) + '</div>' +
      '<div class="card"><h3>How the WACC is built</h3><table class="tbl"><thead><tr><th>Step</th><th>Formula</th><th class="r">Value</th></tr></thead><tbody>' +
      rows.map(function (r) { return '<tr><td>' + r[0] + '</td><td class="muted">' + r[1] + '</td><td class="r">' + r[2] + '</td></tr>'; }).join('') + '</tbody></table>' +
      '<p class="muted">CleanCar has no traded stock, so its beta comes from Mister Car Wash, the closest public car wash operator: MCW’s beta is unlevered at MCW’s own debt-to-equity and relevered at CleanCar’s target capital structure (Hamada).</p></div>' +
      '<div class="grid2"><div class="card"><h3>CleanCar vs. MCW</h3><table class="tbl"><thead><tr><th></th><th class="r">CleanCar</th><th class="r">MCW</th></tr></thead><tbody>' +
      '<tr><td>Beta</td><td class="r">' + w.betaL.toFixed(2) + '</td><td class="r">' + a.peerBeta.toFixed(2) + '</td></tr>' +
      '<tr><td>Cost of equity</td><td class="r">' + pct(w.rE, 2) + '</td><td class="r">' + pct(pw.rE, 2) + '</td></tr>' +
      '<tr><td>Pre-tax cost of debt</td><td class="r">' + pct(a.rD, 2) + '</td><td class="r">' + pct(pw.rD, 2) + '</td></tr>' +
      '<tr><td>Tax rate</td><td class="r">' + pct(a.tax) + '</td><td class="r">' + pct(pw.tax) + '</td></tr>' +
      '<tr><td>Debt weight</td><td class="r">' + pct(w.wD) + '</td><td class="r">' + pct(pw.wD) + '</td></tr>' +
      '<tr class="tot"><td>WACC</td><td class="r">' + pct(w.wacc, 2) + '</td><td class="r">' + pct(pw.wacc, 2) + '</td></tr></tbody></table>' +
      '<p class="muted">MCW cost of debt = interest expense ÷ debt and finance leases. MCW tax rate = tax provision ÷ pretax income.</p></div>' +
      '<div class="card"><h3>Sensitivity</h3><p class="muted">CleanCar WACC as peer beta and target debt weight change.</p>' + sens + '</div></div>';
  }

  /* ---------------- forecast ---------------- */
  function table(title, cols, rows, note) {
    var h = '<div class="card"><h3>' + title + '</h3><div class="scroll"><table class="tbl fin"><thead><tr><th>$ thousands</th>' + cols.map(function (c) { return '<th class="r">' + c + '</th>'; }).join('') + '</tr></thead><tbody>';
    rows.forEach(function (r) {
      if (r.section) { h += '<tr class="sec"><td colspan="' + (cols.length + 1) + '">' + r.section + '</td></tr>'; return; }
      h += '<tr class="' + (r.cls || '') + '"><td>' + r.label + '</td>' + r.vals.map(function (v) { return '<td class="r">' + (typeof v === 'string' ? v : k(v)) + '</td>'; }).join('') + '</tr>';
    });
    return h + '</tbody></table></div>' + (note ? '<p class="muted">' + note + '</p>' : '') + '</div>';
  }

  function renderForecast(c) {
    var b = S.base, B = b.bs, fc = c.fc;
    var cols = [b.year + ' A'].concat(fc.map(function (x) { return x.year + ' F'; }));
    function line(label, baseV, key, cls) { return { label: label, vals: [baseV].concat(fc.map(function (x) { return x[key]; })), cls: cls }; }
    var baseCA = B.cash + B.ar + B.relRec + B.inv + B.otherCA;
    var isRows = [
      line('Revenue', b.revenue, 'revenue', 'b'),
      { label: 'Growth', vals: [b.hist.length > 1 ? pct(b.revenue / b.hist[b.hist.length - 2].revenue - 1) : '–'].concat(fc.map(function (x) { return pct(x.growth); })), cls: 'muted' },
      line('Cost of goods sold', b.cogs, 'cogs'), line('Gross profit', b.revenue - b.cogs, 'gp', 'tot'),
      line('Operating expenses excl. D&A', b.opexExDA, 'opex'), line('Depreciation & amortization', b.da, 'da'),
      line('Operating income (EBIT)', b.ebit, 'ebit', 'tot'), line('Interest expense', b.interest, 'interest'),
      { label: 'Other income / (expense), net', vals: [b.ni - b.ebit + b.interest].concat(fc.map(function () { return 0; })), cls: 'muted' },
      line('Taxes', 0, 'tax'), line('Net income', b.ni, 'ni', 'tot'), line('Owner distributions', 0, 'dist'), line('Addition to equity', b.ni, 'addRE')
    ];
    var bsRows = [
      { section: 'Assets' },
      line('Cash', B.cash, 'cash'), line('Receivables', B.ar, 'ar'), line('Related-party receivables', B.relRec, 'relRec'),
      line('Inventory', B.inv, 'inv'), line('Prepaids & other current assets', B.otherCA, 'otherCA'),
      line('Total current assets', baseCA, 'CA', 'tot'),
      line('Net fixed assets', B.nfa, 'nfa'), line('Lease right-of-use assets', B.rou, 'rou'), line('Other long-term assets', B.otherLTA, 'otherLTA'),
      line('Total assets', B.TA, 'TA', 'tot'),
      { section: 'Liabilities and equity' },
      line('Accounts payable', B.ap, 'ap'), line('Accrued & other current liabilities', B.accrued, 'accrued'), line('Deferred revenue', B.defRev, 'defRev'),
      line('Related-party payables', B.relPay, 'relPay'), line('Lease liabilities', B.lease, 'lease'), line('Interest-bearing debt', B.debt, 'debt'),
      line('Other long-term liabilities', B.otherLTL, 'otherLTL'),
      line('EFN: new financing (cumulative plug)', 0, 'efnCum', 'plug'),
      line('Equity', B.equity, 'equity'),
      line('Total liabilities & equity', B.TA, 'TLE', 'tot'),
      { label: 'Balance check (assets − L&E)', vals: [0].concat(fc.map(function (x) { return x.TA - x.TLE; })).map(function (v) { return Math.abs(v) < 1 ? '✓ 0' : k(v); }), cls: 'muted' }
    ];
    var dash = '–';
    var cfRows = [
      { section: 'Operating activities' },
      { label: 'Net income', vals: [dash].concat(fc.map(function (x) { return x.ni; })) },
      { label: 'Depreciation & amortization', vals: [dash].concat(fc.map(function (x) { return x.da; })) },
      { label: 'Change in receivables, inventory, other CA', vals: [dash].concat(fc.map(function (x, i) { var p = i ? fc[i - 1] : B; return -((x.ar - p.ar) + (x.inv - p.inv) + (x.otherCA - p.otherCA)); })) },
      { label: 'Change in payables, accruals, deferred revenue', vals: [dash].concat(fc.map(function (x, i) { var p = i ? fc[i - 1] : B; return (x.ap - p.ap) + (x.accrued - p.accrued) + (x.defRev - p.defRev); })) },
      { label: 'Cash from operations', vals: [dash].concat(fc.map(function (x) { return x.cfo; })), cls: 'tot' },
      { section: 'Investing activities' },
      { label: 'Capital expenditures', vals: [dash].concat(fc.map(function (x) { return -x.capex; })) },
      { label: 'Cash from investing', vals: [dash].concat(fc.map(function (x) { return x.cfi; })), cls: 'tot' },
      { section: 'Financing activities' },
      { label: 'New financing (EFN)', vals: [dash].concat(fc.map(function (x) { return x.efn; })), cls: 'plug' },
      { label: 'Owner distributions', vals: [dash].concat(fc.map(function (x) { return -x.dist; })) },
      { label: 'Cash from financing', vals: [dash].concat(fc.map(function (x) { return x.cff; })), cls: 'tot' },
      { label: 'Net change in cash', vals: [dash].concat(fc.map(function (x) { return x.netCash; })), cls: 'tot' },
      { label: 'Check: equals change in balance sheet cash', vals: [dash].concat(fc.map(function (x) { return Math.abs(x.netCash - x.dCash) < 1 ? '✓' : k(x.netCash - x.dCash); })), cls: 'muted' }
    ];
    var f1 = fc[0];
    var decomp = '<table class="tbl"><tbody>' +
      '<tr><td>Increase in assets needed to support sales</td><td class="r">' + money(f1.dAssets) + '</td></tr>' +
      '<tr><td>Less: spontaneous liabilities (payables, accruals, deferred revenue)</td><td class="r">' + (f1.dSpontL >= 0 ? '−' : '+') + money(Math.abs(f1.dSpontL)) + '</td></tr>' +
      '<tr><td>' + (f1.addRE >= 0 ? 'Less: addition to equity (net income − distributions)' : 'Plus: net loss (reduces equity, so more must be raised)') + '</td><td class="r">' + (f1.addRE >= 0 ? '−' : '+') + money(Math.abs(f1.addRE)) + '</td></tr>' +
      '<tr class="tot"><td>EFN ' + f1.year + '</td><td class="r">' + money(f1.efn) + '</td></tr></tbody></table>';
    $('fcOut').innerHTML =
      '<div class="tiles">' + fc.map(function (x) { return tile('EFN ' + x.year, money(x.efn), x.efn >= 0 ? 'New financing needed' : 'Surplus funds', x.efn > 0 ? 'neg' : 'pos'); }).join('') +
      tile('Cumulative EFN', money(fc[fc.length - 1].efnCum), 'By ' + fc[fc.length - 1].year) + '</div>' +
      '<div class="grid2"><div class="card"><h3>Why ' + f1.year + ' needs ' + (f1.efn >= 0 ? 'outside funding' : 'no outside funding') + '</h3>' + decomp +
      '<p class="muted">EFN = ΔAssets − ΔSpontaneous liabilities − ΔRetained earnings. In the balance sheet it appears as the plug that makes assets equal liabilities plus equity.</p></div>' +
      '<div class="card"><h3>External financing needed by year</h3><div class="chart small"><canvas id="chEfn" aria-label="EFN by year"></canvas></div></div></div>' +
      table('Forecast income statement', cols, isRows, b.year + ' actual includes one-time items (asset sale loss, debt extinguishment) in other income/expense; the forecast leaves them out.') +
      table('Forecast balance sheet', cols, bsRows, 'Base year is the ' + esc(b.bsLabel) + ' balance sheet. Lease liabilities and loans that the books file as current are grouped with long-term financing here.') +
      table('Forecast statement of cash flows', cols, cfRows, 'Indirect method, built from the forecast income statement and the change in each balance sheet line.');
    bar('chEfn', fc.map(function (x) { return String(x.year); }), [{ label: 'EFN', data: fc.map(function (x) { return x.efn / 1e6; }), color: 1 }], '$M');
  }

  /* ---------------- working capital ---------------- */
  function renderWC(c) {
    var w = c.wc, p = c.pr, b = S.base;
    function row(label, a, m, f, note) { return '<tr><td>' + label + (note ? '<div class="muted small">' + note + '</div>' : '') + '</td><td class="r">' + f(a) + '</td><td class="r">' + f(m) + '</td></tr>'; }
    var trend = c.trend;
    var firstReal = 0; while (firstReal < trend.length - 1 && trend[firstReal + 1].cash === trend[0].cash && trend[firstReal + 1].ap === trend[0].ap) firstReal++;
    var shown = trend.slice(firstReal);
    $('tab-wc').innerHTML =
      '<div class="tiles">' +
      tile('Days sales outstanding', days(w.dso), 'MCW ' + days(p.dso)) +
      tile('Days inventory outstanding', days(w.dio), 'MCW ' + days(p.dio)) +
      tile('Days payables outstanding', days(w.dpo), 'MCW ' + days(p.dpo)) +
      tile('Cash conversion cycle', days(w.ccc) + ' days', 'MCW ' + days(p.ccc) + ' days', w.ccc > p.ccc ? 'neg' : 'pos') +
      '</div>' +
      '<div class="grid2"><div class="card"><h3>Ratios vs. MCW</h3><table class="tbl"><thead><tr><th></th><th class="r">CleanCar ' + b.year + '</th><th class="r">MCW ' + p.year + '</th></tr></thead><tbody>' +
      row('DSO (days)', w.dso, p.dso, days, 'Receivables ÷ (sales ÷ 365). CleanCar receivables include card deposits in transit.') +
      row('DIO (days)', w.dio, p.dio, days, 'Inventory ÷ (COGS ÷ 365)') +
      row('DPO (days)', w.dpo, p.dpo, days, 'Accounts payable ÷ (COGS ÷ 365)') +
      row('Cash conversion cycle (days)', w.ccc, p.ccc, days, 'DIO + DSO − DPO') +
      row('Inventory turnover', w.invTurn, p.invTurn, x2) +
      row('Receivables turnover', w.arTurn, p.arTurn, x2) +
      row('Payables turnover', w.apTurn, p.apTurn, x2) +
      row('Current ratio, as reported', w.current, p.current, x2, 'CleanCar files ' + money(b.bs.clDebtLease) + ' of lease liabilities and loans as current.') +
      row('Current ratio, operating', w.currentAdj, p.current, x2, 'Excludes those lease liabilities and loans from current liabilities.') +
      row('Quick ratio, operating', w.quickAdj, p.quick, x2) +
      row('Cash ratio, as reported', w.cashRatio, p.cashRatio, x2) +
      '</tbody></table>' + (p.cogsEstimated ? '<p class="muted">MCW reports no cost of revenue for ' + p.year + ', so its ' + p.cogsFrom + ' COGS-to-sales ratio is applied.</p>' : '') +
      '<p class="muted">Related-party receivables (' + money(b.bs.relRec) + ') are left out of DSO. Including them, DSO is ' + days(w.dsoAll) + ' days.</p></div>' +
      '<div class="card"><h3>Cash conversion cycle components</h3><p class="muted">Days. DPO is subtracted.</p><div class="chart"><canvas id="chCcc" aria-label="DIO, DSO and DPO for CleanCar and MCW"></canvas></div>' +
      '<h3>Monthly working capital balances</h3><p class="muted">' + (firstReal ? 'Shown from ' + shown[0].label + ': earlier months carry identical balances in the file. ' : '') + '$ thousands.</p><div class="chart"><canvas id="chTrend" aria-label="Monthly working capital balances"></canvas></div></div></div>' +
      '<div class="card"><h3>Reading the numbers</h3><ul class="notes">' +
      '<li>A car wash is paid at the point of sale or by monthly membership, so receivables are small. CleanCar’s DSO is ' + days(w.dso) + ' days, mostly card settlements in transit.</li>' +
      '<li>Inventory is chemicals, supplies and warehouse parts. CleanCar holds about ' + days(w.dio) + ' days of COGS, ' + (p.dio ? (w.dio > p.dio ? 'more' : 'less') + ' than MCW’s ' + days(p.dio) : '') + ' days.</li>' +
      '<li>CleanCar pays suppliers in about ' + days(w.dpo) + ' days, versus ' + days(p.dpo) + ' at MCW. Stretching payables toward MCW’s level would free about ' + money(Math.max(0, (p.dpo - w.dpo)) * b.cogs / 365) + ' of cash.</li>' +
      '<li>Deferred revenue from prepaid washes (' + money(b.bs.defRev) + ') is customer-provided financing that grows with sales.</li></ul></div>';

    bar('chCcc', ['DIO', 'DSO', 'DPO'], [
      { label: 'CleanCar', data: [w.dio, w.dso, w.dpo], color: 1 },
      { label: 'MCW', data: [p.dio, p.dso, p.dpo], color: 2 }
    ], 'days');
    lines('chTrend', shown.map(function (t) { return t.label; }), [
      { label: 'Cash', data: shown.map(function (t) { return t.cash / 1e3; }), color: 1 },
      { label: 'Receivables', data: shown.map(function (t) { return t.ar / 1e3; }), color: 2 },
      { label: 'Inventory', data: shown.map(function (t) { return t.inv / 1e3; }), color: 3 },
      { label: 'Accounts payable', data: shown.map(function (t) { return t.ap / 1e3; }), color: 7 }
    ], '$K');
  }

  /* ---------------- data checks ---------------- */
  var BUCKET_NAMES = { cash: 'Cash', ar: 'Receivables', relRec: 'Related-party receivables', inv: 'Inventory', otherCA: 'Prepaids & other current assets', grossFA: 'Fixed assets (gross)', accDep: 'Accumulated depreciation', rou: 'Lease right-of-use assets', otherLTA: 'Other long-term assets', ap: 'Accounts payable', accrued: 'Accrued & other current liabilities', defRev: 'Deferred revenue', relPay: 'Related-party payables', lease: 'Lease liabilities', debt: 'Interest-bearing debt', otherLTL: 'Other long-term liabilities', equity: 'Equity' };
  function renderData() {
    var pr = S.parsed, is = pr.is, per = S.base.period;
    var used = Object.keys(is.rowsUsed).map(function (key) { var u = is.rowsUsed[key]; return '<tr><td>' + key + '</td><td>' + (u ? 'Row ' + u.row + ': ' + esc(u.label) : '<span class="warn">not found</span>') + '</td></tr>'; }).join('') +
      '<tr><td>D&amp;A</td><td>' + (is.daRows.length ? is.daRows.map(function (d) { return 'Row ' + d.row + ': ' + esc(d.label); }).join('; ') : 'none') + '</td></tr>';
    var groups = {};
    per.leaves.forEach(function (l) { (groups[l.bucket] = groups[l.bucket] || []).push(l); });
    var detail = Object.keys(BUCKET_NAMES).filter(function (kk) { return groups[kk]; }).map(function (kk) {
      var tot = groups[kk].reduce(function (s, l) { return s + l.v; }, 0);
      return '<details><summary>' + BUCKET_NAMES[kk] + ' <span class="r">' + money(tot) + '</span></summary><table class="tbl"><tbody>' +
        groups[kk].map(function (l) { return '<tr><td>' + (l.synthetic ? '<em>' : '') + esc(l.label) + (l.synthetic ? '</em>' : '') + '<div class="muted small">' + esc(l.path.join(' › ')) + '</div></td><td class="r">' + k(l.v) + '</td></tr>'; }).join('') + '</tbody></table></details>';
    }).join('');
    var gaps = per.subGaps.filter(function (g) { return Math.abs(g.gap) > 1.5; });
    $('tab-data').innerHTML =
      '<div class="grid2"><div class="card"><h3>Where the numbers came from</h3><table class="tbl"><tbody>' +
      '<tr><td>File</td><td>' + esc(pr.fileName) + '</td></tr>' +
      '<tr><td>Income statement</td><td>Sheet “' + esc(pr.isSheet) + '”, years ' + is.years.join(', ') + '</td></tr>' +
      '<tr><td>Balance sheet</td><td>Sheet “' + esc(pr.bsSheet) + '”, column ' + per.col + ' (' + esc(S.base.bsLabel) + ')</td></tr>' +
      (pr.monthlySheet ? '<tr><td>Monthly income statement</td><td>Sheet “' + esc(pr.monthlySheet) + '”</td></tr>' : '') +
      '<tr><td>Peer data</td><td>' + esc(S.peer.name) + (S.peer.builtIn ? ' (built in)' : '') + '</td></tr>' +
      '<tr><td>Balance check</td><td>Total assets ' + money(per.TA) + ' vs. liabilities &amp; equity ' + money(per.TLE) + (Math.abs(per.TA - per.TLE) < 1 ? ' ✓' : ' <span class="warn">does not balance</span>') + '</td></tr>' +
      '</tbody></table><h4>Income statement rows found by label</h4><table class="tbl"><tbody>' + used + '</tbody></table></div>' +
      '<div class="card"><h3>Notes on the file</h3><ul class="notes">' + S.base.warnings.concat(S.base.notes).map(function (n) { return '<li>' + esc(n) + '</li>'; }).join('') +
      (gaps.length ? '<li>' + gaps.length + ' subtotals in the export are larger or smaller than the accounts listed under them (for example “' + esc(gaps[0].group) + '”: subtotal ' + money(gaps[0].subtotal) + ', accounts ' + money(gaps[0].itemized) + '). The subtotal is trusted and the difference is shown as “not itemized” below.</li>' : '') +
      '</ul><h4>Balance sheet accounts by category</h4><p class="muted">Each account is categorized from its label and the group it sits under. Open a category to see its accounts.</p>' + detail + '</div></div>';
  }

  /* ---------------- charts ---------------- */
  function cssVar(n) { return getComputedStyle(document.documentElement).getPropertyValue(n).trim(); }
  function destroyCharts() { Object.keys(S.charts).forEach(function (id) { S.charts[id].destroy(); }); S.charts = {}; }
  function baseOpts(unit) {
    var ink = cssVar('--text-2'), grid = cssVar('--grid');
    return {
      responsive: true, maintainAspectRatio: false, animation: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { position: 'top', align: 'start', labels: { color: ink, boxWidth: 12, boxHeight: 12, useBorderRadius: true, borderRadius: 2 } },
        tooltip: { callbacks: { label: function (ctx) { var v = ctx.parsed.y; return ctx.dataset.label + ': ' + (unit === 'days' ? v.toFixed(1) + ' days' : (unit === '$M' ? '$' + v.toFixed(2) + 'M' : '$' + Math.round(v).toLocaleString() + 'K')); } } }
      },
      scales: {
        x: { ticks: { color: ink }, grid: { display: false }, border: { color: grid } },
        y: { ticks: { color: ink }, grid: { color: grid }, border: { display: false } }
      }
    };
  }
  function bar(id, labels, series, unit) {
    var el = $(id); if (!el || !window.Chart) return;
    var o = baseOpts(unit); if (series.length === 1) o.plugins.legend.display = false;
    S.charts[id] = new Chart(el, {
      type: 'bar', options: o,
      data: { labels: labels, datasets: series.map(function (s) { return { label: s.label, data: s.data, backgroundColor: cssVar('--s' + s.color), borderRadius: 4, borderSkipped: 'start', maxBarThickness: 36, borderColor: cssVar('--surface'), borderWidth: 1 }; }) }
    });
  }
  function lines(id, labels, series, unit) {
    var el = $(id); if (!el || !window.Chart) return;
    S.charts[id] = new Chart(el, {
      type: 'line', options: baseOpts(unit),
      data: { labels: labels, datasets: series.map(function (s) { var col = cssVar('--s' + s.color); return { label: s.label, data: s.data, borderColor: col, backgroundColor: col, borderWidth: 2, pointRadius: 3, pointHoverRadius: 5, tension: 0.2 }; }) }
    });
  }

  /* ---------------- export ---------------- */
  function exportXlsx() {
    var c = compute(), b = S.base, fc = c.fc, wb = XLSX.utils.book_new();
    var head = ['Line', b.year + ' A'].concat(fc.map(function (x) { return x.year + ' F'; }));
    function r(label, baseV, key) { return [label, baseV].concat(fc.map(function (x) { return typeof key === 'function' ? key(x) : x[key]; })); }
    var B = b.bs;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head,
      r('Revenue', b.revenue, 'revenue'), r('COGS', b.cogs, 'cogs'), r('Gross profit', b.revenue - b.cogs, 'gp'), r('Opex excl. D&A', b.opexExDA, 'opex'),
      r('D&A', b.da, 'da'), r('EBIT', b.ebit, 'ebit'), r('Interest', b.interest, 'interest'), r('Taxes', 0, 'tax'), r('Net income', b.ni, 'ni'), r('Distributions', 0, 'dist')]), 'Income statement');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head,
      r('Cash', B.cash, 'cash'), r('Receivables', B.ar, 'ar'), r('Related-party receivables', B.relRec, 'relRec'), r('Inventory', B.inv, 'inv'), r('Other current assets', B.otherCA, 'otherCA'),
      r('Net fixed assets', B.nfa, 'nfa'), r('ROU assets', B.rou, 'rou'), r('Other LT assets', B.otherLTA, 'otherLTA'), r('Total assets', B.TA, 'TA'),
      r('Accounts payable', B.ap, 'ap'), r('Accrued', B.accrued, 'accrued'), r('Deferred revenue', B.defRev, 'defRev'), r('Related-party payables', B.relPay, 'relPay'),
      r('Lease liabilities', B.lease, 'lease'), r('Debt', B.debt, 'debt'), r('Other LT liabilities', B.otherLTL, 'otherLTL'), r('EFN (cumulative plug)', 0, 'efnCum'),
      r('Equity', B.equity, 'equity'), r('Total L&E', B.TA, 'TLE')]), 'Balance sheet');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Line'].concat(fc.map(function (x) { return x.year + ' F'; }))].concat([
      ['Cash from operations', 'cfo'], ['Capital expenditures', 'capex'], ['Cash from investing', 'cfi'], ['New financing (EFN)', 'efn'], ['Distributions', 'dist'], ['Cash from financing', 'cff'], ['Net change in cash', 'netCash']
    ].map(function (p) { return [p[0]].concat(fc.map(function (x) { return x[p[1]]; })); }))), 'Cash flow');
    var w = c.w;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Input / result', 'Value'],
      ['Risk-free rate', S.wa.rf], ['Market risk premium', S.wa.mrp], ['Peer beta', S.wa.peerBeta], ['Peer D/E', w.peerDE], ['Unlevered beta', w.betaU],
      ['Target debt weight', w.wD], ['Relevered beta', w.betaL], ['Cost of equity', w.rE], ['Pre-tax cost of debt', S.wa.rD], ['Tax rate', S.wa.tax], ['WACC', w.wacc]]), 'WACC');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Ratio', 'CleanCar', 'MCW'],
      ['DSO', c.wc.dso, c.pr.dso], ['DIO', c.wc.dio, c.pr.dio], ['DPO', c.wc.dpo, c.pr.dpo], ['CCC', c.wc.ccc, c.pr.ccc],
      ['Current ratio (reported)', c.wc.current, c.pr.current], ['Current ratio (operating)', c.wc.currentAdj, c.pr.current]]), 'Working capital');
    var fa = S.fa;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Assumption', 'Value']].concat(
      fc.map(function (x, i) { return ['Sales growth ' + x.year, fa.growth[i]]; }),
      [['COGS % sales', fa.cogsPct], ['Opex excl. D&A % sales', fa.opexPct], ['D&A % prior NFA', fa.daPct], ['Interest rate', fa.intRate], ['Tax rate', S.wa.tax], ['Payout', fa.payout], ['Capacity used', fa.capUtil]],
      Object.keys(fa.pct).map(function (kk) { return [kk + ' % sales', fa.pct[kk]]; }))), 'Assumptions');
    XLSX.writeFile(wb, 'CleanCar forecast ' + (b.year + 1) + '.xlsx');
  }

  /* ---------------- wiring ---------------- */
  document.addEventListener('DOMContentLoaded', function () {
    $('fileInput').addEventListener('change', function (e) { if (e.target.files.length) loadFiles(e.target.files); e.target.value = ''; });
    $('exportBtn').addEventListener('click', exportXlsx);
    var dz = document.body;
    ['dragenter', 'dragover'].forEach(function (ev) { dz.addEventListener(ev, function (e) { e.preventDefault(); document.body.classList.add('dragging'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { dz.addEventListener(ev, function (e) { e.preventDefault(); if (ev === 'drop' || e.target === document.body) document.body.classList.remove('dragging'); }); });
    dz.addEventListener('drop', function (e) { if (e.dataTransfer && e.dataTransfer.files.length) loadFiles(e.dataTransfer.files); });
    $('empty').addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') $('fileInput').click(); });
    var mq = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)');
    if (mq && mq.addEventListener) mq.addEventListener('change', renderAll);
  });
  window.CCApp = { state: S, loadFiles: loadFiles };
})();
