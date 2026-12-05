/* UI: file loading, tabs, inputs and rendering. No network access is used anywhere:
   the workbook is read with FileReader and parsed in this page. */
(function () {
  'use strict';
  var P = window.CCParse, M = window.CCModel;
  var S = { parsed: null, base: null, fa: null, wa: null, wt: null, cp: null, peer: M.DEFAULT_PEER, charts: {}, tab: 'overview', fileName: '' };

  /* ---------------- formatting ---------------- */
  function usd(v) { if (v === null || v === undefined || !isFinite(v)) return '–'; var x = Math.round(v) || 0; return x < 0 ? '(' + Math.abs(x).toLocaleString() + ')' : x.toLocaleString(); }
  function money(v) { if (v === null || v === undefined || !isFinite(v)) return '–'; var a = Math.abs(v), s = v < 0 ? '-' : ''; return a >= 1e6 ? s + '$' + (a / 1e6).toFixed(2) + 'M' : a >= 1e4 ? s + '$' + (a / 1e3).toFixed(0) + 'K' : a >= 1e3 ? s + '$' + (a / 1e3).toFixed(1) + 'K' : s + '$' + a.toFixed(0); }
  function pct(v, d) { if (v === null || v === undefined || !isFinite(v)) return '–'; var t = (v * 100).toFixed(d === undefined ? 1 : d); return (/^-0(\.0+)?$/.test(t) ? t.slice(1) : t) + '%'; }
  function days(v) { return v === null || v === undefined || !isFinite(v) ? '–' : v.toFixed(1); }
  function dol2(v) { return v === null || v === undefined || !isFinite(v) ? '–' : '$' + v.toFixed(2); }
  function int(v) { return v === null || v === undefined || !isFinite(v) ? '–' : Math.round(v).toLocaleString(); }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function $(id) { return document.getElementById(id); }
  function fy(y) { return 'FY' + y; }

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
      var main = null, problems = [];
      list.forEach(function (f) {
        var p = P.parseWorkbook(f.wb, f.name);
        if (p.peer) { S.peer = peerFromUpload(p.peer) || S.peer; return; }
        if (p.is && p.bs) { main = p; S.fileName = f.name; } else problems.push(f.name + ': ' + p.warnings.join(' '));
      });
      if (!main && !S.parsed) { err.textContent = problems.length ? problems.join(' ') : 'Peer workbook loaded. Now open the site workbook.'; err.hidden = false; return; }
      if (main) {
        try { S.base = M.buildBase(main); } catch (e) { err.textContent = S.fileName + ': ' + e.message; err.hidden = false; return; }
        S.parsed = main;
        S.fa = M.defaultAssumptions(S.base);
        S.wa = defaultWacc(); S.wt = defaultTargets(); S.cp = defaultCredit();
      }
      start();
    }).catch(function (e) { err.textContent = e.message; err.hidden = false; });
  }
  function peerFromUpload(pp) {
    var s = pp.series, i = 0;
    if (!s.revenue || !s.revenue[i]) return null;
    var cogs = s.cogs && s.cogs[i];
    if (!cogs && s.cogs) for (var k = 1; k < s.cogs.length; k++) if (s.cogs[k]) { cogs = s.cogs[k] / s.revenue[k] * s.revenue[i]; break; }
    return { name: 'Mister Car Wash (MCW) FY' + pp.years[i] + ', from uploaded file', year: pp.years[i], revenue: s.revenue[i], cogs: cogs, ar: s.ar[i], inv: s.inv[i], ap: s.ap[i] };
  }
  function defaultWacc() {
    var m = M.MARKET;
    return { rf: m.rf, mrp: m.mrp, tax: m.tax, sizePrem: 0, wdMethod: 'peer', wdCustom: 0.4,
      comps: m.comps.map(function (c) { return Object.assign({}, c); }),
      coupon: S.fa.intRate, price: 100, maturity: 5, freq: 1, evMultiple: m.evMultiple };
  }
  function defaultTargets() { var pr = M.peerRatios(S.peer), r = M.wcRatios(S.base)[1]; var basis = r.dpoSite !== null ? 'site' : 'reported', now = basis === 'site' ? r.dpoSite : r.dpo;
    // Do not default to paying vendors faster than today: target DPO = the slower of MCW and the site.
    return { dso: Math.min(pr.dso, r.dso), dio: Math.min(pr.dio, r.dio), dpo: Math.max(pr.dpo, now), dpoBasis: basis }; }
  function defaultCredit() {
    var C = S.base.H[1], r = M.wcRatios(S.base)[1];
    return { sales: C.fleet || C.revenue * 0.03, lift: 0.2, curDays: r.dso, newDays: 30, badOld: 0, badNew: 0.02, disc: 0, discTake: 0, vcr: C.cogs / C.revenue };
  }

  function start() {
    $('empty').hidden = true; $('dash').hidden = false; $('exportBtn').hidden = false;
    var b = S.base;
    $('fileLine').textContent = (b.title || S.fileName) + ' · ' + fy(b.years[0]) + '–' + fy(b.years[1]) + ' · forecast from ' + fy(b.years[1] + 1);
    renderInputs();
    renderAll();
  }

  /* ---------------- inputs ---------------- */
  function get(path) { return path.split('.').reduce(function (o, p) { return o[p]; }, S); }
  function set(path, v) { var ps = path.split('.'), o = S; for (var i = 0; i < ps.length - 1; i++) o = o[ps[i]]; o[ps[ps.length - 1]] = v; }
  function field(path, label, kind, hint, opts) {
    opts = opts || {};
    var v = get(path);
    if (kind === 'bool') return '<label class="check"><input type="checkbox" data-path="' + path + '" data-kind="bool"' + (v ? ' checked' : '') + '> ' + label + '</label>' + (hint ? '<p class="hint">' + hint + '</p>' : '');
    if (kind === 'select') return '<label class="field"><span>' + label + '</span><select data-path="' + path + '" data-kind="select">' + opts.options.map(function (o) { return '<option value="' + o[0] + '"' + (o[0] === v ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></label>' + (hint ? '<p class="hint">' + hint + '</p>' : '');
    var val = kind === 'pct' ? +(v * 100).toFixed(opts.dp === undefined ? 2 : opts.dp) : +(+v).toFixed(opts.dp === undefined ? 2 : opts.dp);
    return '<label class="field"><span>' + label + '</span><span class="inwrap"><input type="number" inputmode="decimal" step="' + (opts.step || 'any') + '" data-path="' + path + '" data-kind="' + kind + '" value="' + val + '"><em>' + (kind === 'pct' ? '%' : opts.unit || '') + '</em></span></label>' + (hint ? '<p class="hint">' + hint + '</p>' : '');
  }
  document.addEventListener('input', function (e) {
    var t = e.target; if (!t.dataset || !t.dataset.path || t.dataset.kind === 'bool' || t.dataset.kind === 'select') return;
    var v = parseFloat(t.value); if (!isFinite(v)) return;
    if (t.dataset.kind === 'pct') v = v / 100;
    if (t.dataset.kind === 'int') v = Math.round(v);
    if (t.dataset.path === 'fa.years') v = Math.min(5, Math.max(1, v));
    set(t.dataset.path, v);
    renderAll();
  });
  document.addEventListener('change', function (e) {
    var t = e.target; if (!t.dataset || !t.dataset.path) return;
    if (t.dataset.kind === 'bool') set(t.dataset.path, t.checked);
    else if (t.dataset.kind === 'select') set(t.dataset.path, t.value); else return;
    renderAll();
  });
  document.addEventListener('click', function (e) {
    var t = e.target;
    if (t.dataset && t.dataset.reset) {
      if (t.dataset.reset === 'fa') S.fa = M.defaultAssumptions(S.base);
      if (t.dataset.reset === 'wa') S.wa = defaultWacc();
      if (t.dataset.reset === 'wc') { S.wt = defaultTargets(); S.cp = defaultCredit(); }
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

  function renderInputs() {
    var m = M.MARKET, b = S.base, C = b.H[1], Pv = b.H[0], B = b.BS[1], fa = S.fa, wa = S.wa;
    var comps = wa.comps.map(function (c, i) {
      return '<div class="comp"><label class="check"><input type="checkbox" data-path="wa.comps.' + i + '.on" data-kind="bool"' + (c.on ? ' checked' : '') + '> <strong>' + esc(c.name) + '</strong></label>' +
        field('wa.comps.' + i + '.beta', 'Levered beta', 'num', null, { step: 0.01 }) +
        field('wa.comps.' + i + '.debt', 'Total debt', 'num', null, { unit: '$M', step: 10, dp: 0 }) +
        field('wa.comps.' + i + '.equity', 'Market value of equity', 'num', null, { unit: '$M', step: 10, dp: 0 }) +
        '<p class="hint">' + esc(c.note) + '</p></div>';
    }).join('');
    $('tab-wacc').innerHTML =
      '<div class="split"><aside class="card inputs"><h3>Market inputs</h3>' +
      field('wa.rf', 'Risk-free rate', 'pct', m.rfNote) +
      field('wa.mrp', 'Market risk premium', 'pct', m.mrpNote) +
      field('wa.tax', 'Tax rate (Hamada and debt shield)', 'pct', m.taxNote) +
      field('wa.sizePrem', 'Size / private-company premium', 'pct', 'Optional add-on to CAPM for a single private site. 0% = pure CAPM.') +
      '<h4>Pure-play comparables</h4><p class="hint">Checked companies are averaged after unlevering.</p>' + comps +
      '<h4>Capital structure</h4>' +
      field('wa.wdMethod', 'Debt weight basis', 'select', 'The site is private and its book equity is negative, so a target structure is used.', { options: [['peer', 'Comparables’ market weights'], ['custom', 'Custom target']] }) +
      field('wa.wdCustom', 'Custom target D/(D+E)', 'pct', null, { dp: 1 }) +
      '<h4>Cost of debt (yield to maturity)</h4>' +
      field('wa.coupon', 'Coupon / contract rate', 'pct', 'Default: ' + fy(C.fy) + ' interest on allocated debt ÷ average allocated debt = ' + money(C.interestRecurring) + ' ÷ ' + money((b.BS[0].debt + B.debt) / 2) + '.', { dp: 2 }) +
      field('wa.price', 'Price (% of par)', 'num', '100 = loan carried at par. Below 100 raises the yield.', { step: 0.5 }) +
      field('wa.maturity', 'Years to maturity', 'num', null, { step: 1, dp: 1 }) +
      field('wa.evMultiple', 'EV/EBITDA multiple for the site value check', 'num', 'Used only to test the site’s market-value leverage.', { step: 0.5, unit: '×', dp: 1 }) +
      '<button class="btn small" data-reset="wa" type="button">Reset to defaults</button></aside><div class="outputs" id="waccOut"></div></div>';

    var hist = function (a, z) { return a !== null && z !== null && a ? pct(z / a - 1) : '–'; };
    $('tab-forecast').innerHTML =
      '<div class="split"><aside class="card inputs"><h3>Forecast drivers</h3>' +
      field('fa.years', 'Years to forecast (1–5)', 'int', null, { step: 1, dp: 0 }) +
      '<h4>Volume and price</h4>' +
      field('fa.passGrowth', 'Unlimited passes growth / yr', 'pct', fy(C.fy) + ': ' + int(Pv.passes) + ' → ' + int(C.passes) + ' average passes (' + hist(Pv.passes, C.passes) + ').', { dp: 1 }) +
      field('fa.arpuChange', 'Revenue per pass per month, change / yr', 'pct', fy(C.fy) + ': ' + dol2(Pv.arpu) + ' → ' + dol2(C.arpu) + ' (' + hist(Pv.arpu, C.arpu) + ').', { dp: 1 }) +
      field('fa.otherGrowth', 'Single-wash, washbook and other revenue growth / yr', 'pct', fy(C.fy) + ': ' + money(Pv.other) + ' → ' + money(C.other) + ' (' + hist(Pv.other, C.other) + '). Members replace single washes.', { dp: 1 }) +
      field('fa.carGrowth', 'Car count growth / yr', 'pct', fy(C.fy) + ': ' + int(Pv.cars) + ' → ' + int(C.cars) + ' cars (' + hist(Pv.cars, C.cars) + '). Drives labor and chemicals.', { dp: 1 }) +
      '<h4>Costs</h4>' +
      field('fa.cogsPerCar', 'Labor + chemicals per car', 'num', fy(Pv.fy) + ' ' + dol2(Pv.cogsPerCar) + ', ' + fy(C.fy) + ' ' + dol2(C.cogsPerCar) + '.', { unit: '$', step: 0.05 }) +
      field('fa.opexPct', 'Site operating expenses (% of revenue)', 'pct', fy(C.fy) + ' ' + pct(C.opex / C.revenue) + '.') +
      field('fa.gaPct', 'G&amp;A incl. allocated overhead, excl. D&amp;A (% of revenue)', 'pct', fy(C.fy) + ' ' + pct(C.gaExDA / C.revenue) + ', ' + fy(Pv.fy) + ' ' + pct(Pv.gaExDA / Pv.revenue) + '.') +
      field('fa.daRate', 'Depreciation (% of prior-year net PP&amp;E)', 'pct', fy(C.fy) + ' ' + pct(fa.daRate, 2) + '.') +
      field('fa.capexPct', 'Capital expenditures (% of revenue)', 'pct', fy(C.fy) + ' implied capex = change in net PP&amp;E + depreciation = ' + money(fa.capexPct * C.revenue) + '.') +
      field('fa.intRate', 'Interest rate on allocated debt and EFN', 'pct', fy(C.fy) + ' effective rate.') +
      field('fa.debtChange', 'Scheduled change in allocated debt / yr', 'num', 'Negative = principal repaid.', { unit: '$', step: 10000, dp: 0 }) +
      field('fa.entityTax', 'Entity income tax rate', 'pct', 'The site is held by LLCs (pass-through); the workbook shows no income tax.') +
      field('fa.payout', 'Owner distributions (% of positive net income)', 'pct') +
      field('fa.includeOther', 'Repeat ' + fy(C.fy) + ' other income/expense (' + money(C.otherNet) + ')', 'bool', 'Off = treated as non-recurring (asset sales, implementation, old rent).') +
      field('fa.efnInterest', 'Charge interest on prior-year EFN', 'bool') +
      '<h4>Working capital</h4>' +
      field('fa.cashPct', 'Cash (% of revenue)', 'pct', fy(C.fy) + ' ' + pct(B.cash / C.revenue)) +
      field('fa.dso', 'DSO (days of revenue)', 'num', null, { unit: 'days', step: 0.5, dp: 1 }) +
      field('fa.dio', 'DIO (days of labor + chemicals)', 'num', null, { unit: 'days', step: 1, dp: 1 }) +
      field('fa.prepaidPct', 'Prepaid expenses (% of revenue)', 'pct') +
      field('fa.dpo', 'DPO on reported AP (days of labor + chemicals)', 'num', 'Reported AP is negative (allocated pool), so this starts negative.', { unit: 'days', step: 1, dp: 1 }) +
      field('fa.ccPct', 'Credit cards payable (% of revenue)', 'pct') +
      field('fa.accruedPct', 'Accrued liabilities (% of revenue)', 'pct') +
      field('fa.defRevPct', 'Deferred revenue: prepaid washes (% of revenue)', 'pct') +
      '<p class="hint">Held constant: lease assets and liabilities, owners’ capital, home-office funding. EFN is the plug that balances the balance sheet.</p>' +
      '<button class="btn small" data-reset="fa" type="button">Reset to defaults</button></aside><div class="outputs" id="fcOut"></div></div>';

    var r = M.wcRatios(b)[1];
    $('tab-wc').innerHTML =
      '<div class="split"><aside class="card inputs"><h3>Targets</h3><p class="hint">Default targets: ' + esc(S.peer.name) + ' for DSO and DIO. DPO target defaults to today’s site DPO when the site already pays slower than MCW.</p>' +
      field('wt.dso', 'Target DSO', 'num', null, { unit: 'days', step: 0.5, dp: 1 }) +
      field('wt.dio', 'Target DIO', 'num', null, { unit: 'days', step: 1, dp: 1 }) +
      field('wt.dpo', 'Target DPO', 'num', null, { unit: 'days', step: 1, dp: 1 }) +
      field('wt.dpoBasis', 'Current DPO measured on', 'select', 'Reported AP is a debit balance after allocation. Site-coded AP (hidden Data_BS tab) is the site’s own vendor balance.', { options: [['site', 'Site-coded AP (Data_BS)'], ['reported', 'Reported AP (balance sheet)']] }) +
      '<h4>Credit-policy change</h4><p class="hint">Offer net terms to fleet and dealership accounts to win more of them.</p>' +
      field('cp.sales', 'Current credit (fleet + dealership) sales', 'num', fy(C.fy) + ' fleet revenue: ' + money(C.fleet) + '.', { unit: '$', step: 1000, dp: 0 }) +
      field('cp.lift', 'Expected increase in those sales', 'pct', null, { dp: 1 }) +
      field('cp.curDays', 'Current collection period', 'num', 'Site DSO today: ' + days(r.dso) + ' days.', { unit: 'days', step: 1, dp: 1 }) +
      field('cp.newDays', 'New collection period', 'num', null, { unit: 'days', step: 5, dp: 0 }) +
      field('cp.badOld', 'Bad debts now (% of credit sales)', 'pct') +
      field('cp.badNew', 'Bad debts under new terms', 'pct') +
      field('cp.disc', 'Early-pay discount offered', 'pct') +
      field('cp.discTake', 'Share of customers taking discount', 'pct', null, { dp: 0 }) +
      field('cp.vcr', 'Variable cost ratio (labor + chemicals ÷ revenue)', 'pct') +
      '<button class="btn small" data-reset="wc" type="button">Reset to defaults</button></aside><div class="outputs" id="wcOut"></div></div>';
  }

  /* ---------------- compute ---------------- */
  function compute() {
    var w = M.wacc(S.wa, S.base);
    var fc = M.forecast(S.base, S.fa, S.wa.tax);
    var wc = M.wcRatios(S.base), pr = M.peerRatios(S.peer);
    return { w: w, fc: fc, wc: wc, pr: pr, tg: M.wcTargets(wc[1], S.wt, w.wacc), cp: M.creditPolicy(S.cp, w.wacc), hcf: M.histCashFlow(S.base) };
  }
  function renderAll() {
    if (!S.base) return;
    var c = compute();
    destroyCharts();
    if (S.tab === 'overview') renderOverview(c);
    if (S.tab === 'wacc') renderWacc(c);
    if (S.tab === 'forecast') renderForecast(c);
    if (S.tab === 'wc') renderWC(c);
    if (S.tab === 'data') renderData(c);
  }

  function tile(label, value, sub, tone) { return '<div class="tile' + (tone ? ' ' + tone : '') + '"><div class="tl">' + label + '</div><div class="tv">' + value + '</div>' + (sub ? '<div class="ts">' + sub + '</div>' : '') + '</div>'; }
  function table(title, cols, rows, note, fmt) {
    fmt = fmt || usd;
    var h = '<div class="card"><h3>' + title + '</h3><div class="scroll"><table class="tbl fin"><thead><tr><th>US dollars</th>' + cols.map(function (c) { return '<th class="r">' + c + '</th>'; }).join('') + '</tr></thead><tbody>';
    rows.forEach(function (r) {
      if (r.head) { h += '<tr class="sec"><td colspan="' + (cols.length + 1) + '">' + r.head + '</td></tr>'; return; }
      h += '<tr class="' + (r.cls || '') + '"><td>' + r.label + '</td>' + r.vals.map(function (v) { return '<td class="r">' + (typeof v === 'string' ? v : (r.f || fmt)(v)) + '</td>'; }).join('') + '</tr>';
    });
    return h + '</tbody></table></div>' + (note ? '<p class="muted small">' + note + '</p>' : '') + '</div>';
  }

  /* ---------------- Overview ---------------- */
  function renderOverview(c) {
    var b = S.base, Pv = b.H[0], C = b.H[1], f1 = c.fc[0], w = c.w, B = b.BS[1];
    var msgs = b.warnings.map(function (x) { return '<li class="warn">' + esc(x) + '</li>'; }).join('');
    var tiles = '<div class="tiles">' +
      tile('Revenue ' + fy(C.fy), money(C.revenue), pct(C.revenue / Pv.revenue - 1) + ' vs ' + fy(Pv.fy)) +
      tile('4-wall operating income', money(C.fourWall), pct(C.fourWall / C.revenue) + ' margin') +
      tile('EBITDA', money(C.ebitda), 'after allocated G&amp;A') +
      tile('Net income', money(C.ni), 'after ' + money(C.interest) + ' allocated interest', C.ni < 0 ? 'neg' : 'pos') +
      tile('WACC', pct(w.wacc, 2), '4-wall return on PP&amp;E ' + pct(w.fourWallReturn), w.fourWallReturn < w.wacc ? 'neg' : 'pos') +
      tile('EFN ' + fy(f1.fy), money(f1.efn), f1.efn > 0 ? 'outside funding needed' : 'surplus', f1.efn > 0 ? 'neg' : 'pos') +
      tile('Free cash flow ' + fy(f1.fy), money(f1.fcf), 'before financing', f1.fcf < 0 ? 'neg' : 'pos') +
      tile('Cash conversion cycle', days(c.tg.cccNow), 'days (site-coded AP); MCW ' + days(c.pr.ccc)) +
      '</div>';
    var pl = b.pl ? '<div class="card"><h3>Where the loss comes from</h3><p>On its own books the site earned <strong>' + money(b.pl.siteNI[1]) + '</strong> in ' + fy(C.fy) + ' (' + money(b.pl.siteNI[0]) + ' in ' + fy(Pv.fy) + '). Company costs allocated to it were <strong>' + money(-b.pl.allocNI[1]) + '</strong>, which turns that into a net loss of ' + money(C.ni) + '.</p>' +
      '<table class="tbl"><thead><tr><th>Allocated to the site</th><th class="r">' + fy(Pv.fy) + '</th><th class="r">' + fy(C.fy) + '</th></tr></thead><tbody>' +
      Object.keys(b.pl.allocBy).map(function (k) { return '<tr><td>' + esc(k) + '</td><td class="r">' + usd(b.pl.allocBy[k][0]) + '</td><td class="r">' + usd(b.pl.allocBy[k][1]) + '</td></tr>'; }).join('') +
      '<tr class="tot"><td>Total allocated</td><td class="r">' + usd(-b.pl.allocNI[0]) + '</td><td class="r">' + usd(-b.pl.allocNI[1]) + '</td></tr></tbody></table>' +
      '<p class="muted small">From the hidden Data_PL tab. Allocation basis: monthly share of company car count (' + pct(Pv.carShare, 2) + ' → ' + pct(C.carShare, 2) + ').</p></div>' : '';
    var kpi = '<div class="card"><h3>Operating drivers</h3><table class="tbl"><thead><tr><th></th><th class="r">' + fy(Pv.fy) + '</th><th class="r">' + fy(C.fy) + '</th><th class="r">Change</th></tr></thead><tbody>' +
      [['Cars washed', int(Pv.cars), int(C.cars), pct(C.cars / Pv.cars - 1)],
        ['Unlimited passes (12-month avg)', int(Pv.passes), int(C.passes), pct(C.passes / Pv.passes - 1)],
        ['Membership revenue share', pct(Pv.member / Pv.revenue), pct(C.member / C.revenue), ''],
        ['Revenue per pass per month', dol2(Pv.arpu), dol2(C.arpu), pct(C.arpu / Pv.arpu - 1)],
        ['Revenue per car', dol2(Pv.revPerCar), dol2(C.revPerCar), pct(C.revPerCar / Pv.revPerCar - 1)],
        ['Labor per car', dol2(Pv.laborPerCar), dol2(C.laborPerCar), pct(C.laborPerCar / Pv.laborPerCar - 1)],
        ['Chemicals per car', dol2(Pv.chemPerCar), dol2(C.chemPerCar), pct(C.chemPerCar / Pv.chemPerCar - 1)],
        ['Site share of company cars', pct(Pv.carShare, 2), pct(C.carShare, 2), '']
      ].map(function (r) { return '<tr><td>' + r[0] + '</td><td class="r">' + r[1] + '</td><td class="r">' + r[2] + '</td><td class="r">' + r[3] + '</td></tr>'; }).join('') + '</tbody></table></div>';
    $('tab-overview').innerHTML = '<div class="card lead"><h2>' + esc(b.title) + '</h2><p class="muted">' + esc(b.subtitle) + '</p>' + (msgs ? '<ul class="notes">' + msgs + '</ul>' : '') + '</div>' + tiles +
      '<div class="grid2">' + pl + kpi + '</div>' +
      '<div class="card"><h3>Monthly car count and unlimited passes</h3><div class="chart"><canvas id="chCars" aria-label="Monthly cars and passes"></canvas></div></div>' +
      '<div class="card"><h3>Revenue and net income, actual and forecast</h3><div class="chart small"><canvas id="chRev" aria-label="Revenue and net income"></canvas></div></div>';
    if (b.counts.length) {
      var ms = b.counts;
      lines('chCars', ms.map(function (m) { return m.label; }), [
        { label: 'Cars washed', data: ms.map(function (m) { return m.cars; }), color: 1 },
        { label: 'Active unlimited passes (right axis)', data: ms.map(function (m) { return m.passes; }), color: 2, y2: true }], 'count');
    }
    var lab = [fy(Pv.fy), fy(C.fy)].concat(c.fc.map(function (x) { return fy(x.fy) + 'F'; }));
    bar('chRev', lab, [
      { label: 'Revenue', data: [Pv.revenue, C.revenue].concat(c.fc.map(function (x) { return x.revenue; })).map(function (v) { return v / 1e3; }), color: 1 },
      { label: 'Net income', data: [Pv.ni, C.ni].concat(c.fc.map(function (x) { return x.ni; })).map(function (v) { return v / 1e3; }), color: 2 }], '$K');
  }

  /* ---------------- Cost of capital ---------------- */
  function renderWacc(c) {
    var w = c.w, wa = S.wa, b = S.base;
    var compRows = w.comps.map(function (x) { return '<tr' + (x.on ? '' : ' class="muted"') + '><td>' + esc(x.name) + (x.on ? '' : ' (not used)') + '</td><td class="r">' + x.beta.toFixed(2) + '</td><td class="r">' + x.de.toFixed(2) + '</td><td class="r">' + x.betaU.toFixed(3) + '</td></tr>'; }).join('');
    var steps = [
      ['Unlevered (asset) beta', 'βU = βL ÷ [1 + (1 − t) D/E], averaged over checked comps', w.betaU.toFixed(3)],
      ['Target D/(D+E)', wa.wdMethod === 'custom' ? 'Custom target' : 'Average of comparables’ market weights', pct(w.wD)],
      ['Target D/E', 'wD ÷ (1 − wD)', w.de.toFixed(3)],
      ['Relevered beta', 'βL = βU × [1 + (1 − t) D/E]', w.betaL.toFixed(3)],
      ['Cost of equity', 'rf + βL × MRP' + (wa.sizePrem ? ' + size premium' : '') + ' = ' + pct(wa.rf, 2) + ' + ' + w.betaL.toFixed(2) + ' × ' + pct(wa.mrp, 2) + (wa.sizePrem ? ' + ' + pct(wa.sizePrem, 2) : ''), pct(w.rE, 2)],
      ['Pre-tax cost of debt (YTM)', 'Yield on a ' + wa.maturity + '-year loan, ' + pct(wa.coupon, 2) + ' coupon, priced at ' + wa.price, pct(w.rD, 2)],
      ['After-tax cost of debt', 'YTM × (1 − t)', pct(w.rDat, 2)],
      ['WACC', 'wD × rD(1 − t) + wE × rE = ' + pct(w.wD) + ' × ' + pct(w.rDat, 2) + ' + ' + pct(w.wE) + ' × ' + pct(w.rE, 2), '<strong>' + pct(w.wacc, 2) + '</strong>']
    ];
    var betas = [-0.2, -0.1, 0, 0.1, 0.2].map(function (d) { return w.betaU + d; }), wds = [0.2, 0.3, 0.4, 0.5, 0.6];
    var sens = '<table class="tbl sens"><thead><tr><th>Unlevered beta ↓ / debt weight →</th>' + wds.map(function (d) { return '<th class="r">' + pct(d, 0) + '</th>'; }).join('') + '</tr></thead><tbody>' +
      betas.map(function (bu) {
        return '<tr><th>' + bu.toFixed(2) + '</th>' + wds.map(function (d) {
          var bl = bu * (1 + (1 - wa.tax) * d / (1 - d)), re = wa.rf + bl * wa.mrp + wa.sizePrem;
          return '<td class="r">' + pct(d * w.rD * (1 - wa.tax) + (1 - d) * re, 2) + '</td>';
        }).join('') + '</tr>';
      }).join('') + '</tbody></table>';
    var C = b.H[1];
    $('waccOut').innerHTML =
      '<div class="tiles">' + tile('WACC', pct(w.wacc, 2), 'after-tax, target structure') + tile('Cost of equity', pct(w.rE, 2), 'β ' + w.betaL.toFixed(2)) + tile('Cost of debt (YTM)', pct(w.rD, 2), pct(w.rDat, 2) + ' after tax') +
      tile('4-wall return on net PP&amp;E', pct(w.fourWallReturn), w.fourWallReturn < w.wacc ? 'below WACC' : 'above WACC', w.fourWallReturn < w.wacc ? 'neg' : 'pos') + '</div>' +
      '<div class="card"><h3>Pure-play beta (Hamada)</h3><table class="tbl"><thead><tr><th>Company</th><th class="r">Levered β</th><th class="r">D/E</th><th class="r">Unlevered β</th></tr></thead><tbody>' + compRows + '</tbody></table></div>' +
      '<div class="card"><h3>Build-up</h3><table class="tbl"><tbody>' + steps.map(function (r) { return '<tr><td>' + r[0] + '</td><td class="muted">' + r[1] + '</td><td class="r">' + r[2] + '</td></tr>'; }).join('') + '</tbody></table></div>' +
      '<div class="card"><h3>Why a target capital structure</h3><table class="tbl"><tbody>' +
      '<tr><td>Allocated debt, ' + esc(b.BS[1].label) + '</td><td class="r">' + money(w.bookDebt) + '</td></tr>' +
      '<tr><td>Book equity</td><td class="r">' + money(w.bookEquity) + '</td></tr>' +
      '<tr><td>Book D/(D+E)</td><td class="r">' + (w.bookWd === null ? 'not meaningful (equity &lt; 0)' : pct(w.bookWd)) + '</td></tr>' +
      '<tr><td>Site value at ' + wa.evMultiple.toFixed(1) + '× ' + fy(C.fy) + ' EBITDA (' + money(C.ebitda) + ')</td><td class="r">' + money(w.ev) + '</td></tr>' +
      '<tr><td>Implied equity value (value − allocated debt)</td><td class="r">' + money(w.impliedEquity) + '</td></tr>' +
      '<tr><td>Effective interest rate on allocated debt</td><td class="r">' + pct(w.effRate, 2) + '</td></tr>' +
      '</tbody></table><p class="muted small">Allocated debt is larger than both book equity and a market-multiple value of the site, so the site’s own weights would put WACC almost entirely on debt. The WACC uses the comparables’ market structure as the target a stand-alone owner would hold.</p></div>' +
      '<div class="card"><h3>Sensitivity: WACC by unlevered beta and debt weight</h3><div class="scroll">' + sens + '</div></div>';
  }

  /* ---------------- Forecast ---------------- */
  function renderForecast(c) {
    var b = S.base, fc = c.fc, C = b.H[1], B = b.BS[1], h = c.hcf;
    var cols = [fy(C.fy) + ' A'].concat(fc.map(function (x) { return fy(x.fy) + ' F'; }));
    function line(label, baseV, key, cls, f) { return { label: label, vals: [baseV].concat(fc.map(function (x) { return typeof key === 'function' ? key(x) : x[key]; })), cls: cls, f: f }; }
    var is = table('Forecast income statement', cols, [
      { head: 'Drivers' },
      line('Cars washed', C.cars, 'cars', 'muted', int),
      line('Unlimited passes (avg)', C.passes, 'passes', 'muted', int),
      line('Revenue per pass per month', C.arpu, 'arpu', 'muted', dol2),
      { head: 'Income statement' },
      line('Membership revenue', C.member, 'member'),
      line('Single-wash, washbook and other revenue', C.other, 'other'),
      line('Total revenue', C.revenue, 'revenue', 'tot'),
      line('Growth', C.revenue / b.H[0].revenue - 1, 'growth', 'muted', pct),
      line('Labor and chemicals (cost of sales)', -C.cogs, function (x) { return -x.cogs; }),
      line('Gross profit', C.gp, 'gp', 'tot'),
      line('Site operating expenses', -C.opex, function (x) { return -x.opex; }),
      line('4-wall operating income', C.fourWall, 'fourWall', 'tot'),
      line('G&amp;A incl. allocated overhead (excl. D&amp;A)', -C.gaExDA, function (x) { return -x.ga; }),
      line('Other income / (expense)', C.otherNet, 'otherNet'),
      line('EBITDA', C.ebitda, 'ebitda', 'tot'),
      line('Depreciation', -C.da, function (x) { return -x.da; }),
      line('EBIT', C.ebit, 'ebit', 'tot'),
      line('Interest on allocated debt and EFN', -C.interest, function (x) { return -x.interest; }),
      line('Income tax', -C.tax, function (x) { return -x.tax; }),
      line('Net income', C.ni, 'ni', 'tot')
    ]);
    var bs = table('Forecast balance sheet', cols, [
      line('Cash', B.cash, 'cash'), line('Accounts receivable', B.ar, 'ar'), line('Inventory and site supplies', B.inv, 'inv'), line('Prepaid expenses', B.prepaid, 'prepaid'),
      line('Total current assets', B.tca, 'tca', 'tot'),
      line('Net property and equipment', B.nppe, 'nppe'), line('Lease and other assets', B.otherLTA, 'otherLTA'),
      line('Total assets', B.ta, 'ta', 'tot'),
      line('Accounts payable (reported)', B.ap, 'ap'), line('Credit cards payable', B.cc, 'cc'), line('Accrued liabilities', B.accrued, 'accrued'), line('Deferred revenue', B.defRev, 'defRev'),
      line('Lease and other liabilities', B.lease + B.otherL, function (x) { return x.lease + x.otherL; }),
      line('Allocated notes payable and debt', B.debt, 'debt'),
      line('EFN: new external funding (cumulative plug)', 0, 'efnCum', 'plug'),
      line('Total liabilities', B.tl, 'tl', 'tot'),
      line('Owners’ capital and home-office funding', B.owners + B.homeOffice + B.otherE, function (x) { return x.owners + x.homeOffice + x.otherE; }),
      line('Retained earnings', B.re, 're'),
      line('Total equity', B.te, 'te', 'tot'),
      line('Total liabilities and equity', B.tle, 'tle', 'tot'),
      line('Check: assets − liabilities − equity', B.ta - B.tle, function (x) { return x.ta - x.tle; }, 'muted', function (v) { return Math.abs(v) < 1 ? '✓ 0' : usd(v); })
    ]);
    var cf = table('Cash flow statement and free cash flow', cols, [
      line('Net income', h.ni, 'ni'), line('Depreciation', h.da, 'da'),
      line('Change in receivables, inventory, prepaids', h.dCA, function (x) { return -(x.dAR + x.dInv + x.dPre); }),
      line('Change in payables, accruals, deferred revenue', h.dCL, function (x) { return x.dAP + x.dCC + x.dAcc + x.dDef; }),
      line('Cash from operations', h.cfo, 'cfo', 'tot'),
      line('Capital expenditures', -h.capex, function (x) { return -x.capex; }),
      line('Cash from investing', h.cfi, 'cfi', 'tot'),
      line('Change in allocated debt and leases', h.dDebt + h.dLease, function () { return S.fa.debtChange; }),
      line('EFN raised', 0, 'efn', 'plug'),
      line('Owner and home-office funding, allocation changes', h.dOwners + h.dHO + h.allocEq, function (x) { return -x.dist; }),
      line('Cash from financing', h.cff, 'cff', 'tot'),
      line('Net change in cash', h.net, 'netCash', 'tot'),
      line('Check: equals change in balance-sheet cash', h.net - h.dCash, function (x) { return x.netCash - x.dCash; }, 'muted', function (v) { return Math.abs(v) < 1 ? '✓' : usd(v); }),
      { head: 'Free cash flow to the firm' },
      line('NOPAT = EBIT × (1 − t) when EBIT > 0', C.ebit > 0 ? C.ebit * (1 - S.wa.tax) : C.ebit, 'nopat'),
      line('+ Depreciation − capex − increase in working capital', h.fcf - (C.ebit > 0 ? C.ebit * (1 - S.wa.tax) : C.ebit), function (x) { return x.da - x.capex + x.dWC; }),
      line('Free cash flow', h.fcf, 'fcf', 'tot')
    ], 'The ' + fy(C.fy) + ' actual column is derived from the two balance sheets and the income statement; "allocation changes" covers equity moves from re-allocating company balances. FCF uses the ' + pct(S.wa.tax, 0) + ' tax rate from the Cost of capital tab.');
    var f1 = fc[0], cum = fc[fc.length - 1].efnCum;
    $('fcOut').innerHTML = '<div class="tiles">' +
      tile('EFN ' + fy(f1.fy), money(f1.efn), f1.efn > 0 ? 'new funding needed' : 'surplus funds', f1.efn > 0 ? 'neg' : 'pos') +
      tile('Cumulative EFN ' + fy(fc[fc.length - 1].fy), money(cum), fc.length + '-year total') +
      tile('Free cash flow ' + fy(f1.fy), money(f1.fcf), 'operations less capex') +
      tile('Interest ' + fy(f1.fy), money(f1.interest), 'on ' + money(B.debt) + ' allocated debt') + '</div>' +
      '<div class="card"><h3>What drives the funding need</h3><p>The site’s operations produce positive free cash flow (' + money(f1.fcf) + ' in ' + fy(f1.fy) + '), but interest on its share of company debt (' + money(f1.interest) + ') is larger, so the balance sheet needs ' + money(f1.efn) + ' of outside funds that year. EFN = total assets − (liabilities before the plug + equity).</p><div class="chart small"><canvas id="chEfn"></canvas></div></div>' +
      is + bs + cf;
    bar('chEfn', fc.map(function (x) { return fy(x.fy); }), [
      { label: 'Free cash flow', data: fc.map(function (x) { return x.fcf / 1e3; }), color: 3 },
      { label: 'Interest', data: fc.map(function (x) { return x.interest / 1e3; }), color: 2 },
      { label: 'EFN', data: fc.map(function (x) { return x.efn / 1e3; }), color: 1 }], '$K');
  }

  /* ---------------- Short-term assets ---------------- */
  function renderWC(c) {
    var b = S.base, wc = c.wc, pr = c.pr, tg = c.tg, r = wc[1], cp = c.cp, k = c.w.wacc;
    function row(label, a, z, p, t, note) { return '<tr><td>' + label + (note ? '<div class="muted small">' + note + '</div>' : '') + '</td><td class="r">' + a + '</td><td class="r">' + z + '</td><td class="r">' + p + '</td><td class="r">' + t + '</td></tr>'; }
    var ratios = '<div class="card"><h3>Cash conversion cycle vs. benchmark</h3><table class="tbl"><thead><tr><th>Days</th><th class="r">' + fy(wc[0].fy) + '</th><th class="r">' + fy(wc[1].fy) + '</th><th class="r">MCW</th><th class="r">Target</th></tr></thead><tbody>' +
      row('DSO: receivables ÷ revenue × 365', days(wc[0].dso), days(r.dso), days(pr.dso), days(S.wt.dso)) +
      row('DIO: inventory ÷ (labor + chemicals) × 365', days(wc[0].dio), days(r.dio), days(pr.dio), days(S.wt.dio)) +
      row('DPO, site-coded AP', days(wc[0].dpoSite), days(r.dpoSite), days(pr.dpo), days(S.wt.dpo), 'Site AP ' + money(r.apSite) + ' from Data_BS') +
      row('DPO, reported AP', days(wc[0].dpo), days(r.dpo), days(pr.dpo), '', 'Reported AP ' + money(b.BS[1].ap) + ' after the allocated pool') +
      '<tr class="tot"><td>CCC = DSO + DIO − DPO (' + (S.wt.dpoBasis === 'site' ? 'site-coded' : 'reported') + ' AP)</td><td class="r">' + days(S.wt.dpoBasis === 'site' ? wc[0].cccSite : wc[0].ccc) + '</td><td class="r">' + days(tg.cccNow) + '</td><td class="r">' + days(pr.ccc) + '</td><td class="r">' + days(tg.cccTarget) + '</td></tr>' +
      row('Deferred revenue (prepaid washes), days of revenue', days(wc[0].defRevDays), days(r.defRevDays), '', '', 'Customers fund the site in advance') +
      '</tbody></table><p class="muted small">Benchmark: ' + esc(pr.name) + '. MCW reports labor and chemicals as its cost of revenue, the same definition used here.</p></div>';
    var gaps = '<div class="card"><h3>Benchmark gaps in dollars</h3><table class="tbl"><thead><tr><th></th><th class="r">Gap (days)</th><th class="r">Cash released (used)</th><th class="r">Annual value at WACC ' + pct(k, 1) + '</th></tr></thead><tbody>' +
      '<tr><td>Receivables to target DSO</td><td class="r">' + days(r.dso - S.wt.dso) + '</td><td class="r">' + usd(tg.cDSO) + '</td><td class="r">' + usd(tg.cDSO * k) + '</td></tr>' +
      '<tr><td>Inventory to target DIO</td><td class="r">' + days(r.dio - S.wt.dio) + '</td><td class="r">' + usd(tg.cDIO) + '</td><td class="r">' + usd(tg.cDIO * k) + '</td></tr>' +
      '<tr><td>Payables to target DPO</td><td class="r">' + days(S.wt.dpo - tg.dpoNow) + '</td><td class="r">' + usd(tg.cDPO) + '</td><td class="r">' + usd(tg.cDPO * k) + '</td></tr>' +
      '<tr class="tot"><td>Total</td><td></td><td class="r">' + usd(tg.total) + '</td><td class="r">' + usd(tg.annual) + '</td></tr></tbody></table>' +
      '<p class="muted small">Cash released = gap in days × daily revenue (DSO) or daily labor + chemicals (DIO, DPO). A negative payables figure means paying vendors faster than today, which uses cash.</p></div>';
    var credit = '<div class="card"><h3>Credit-policy change: net terms for fleet accounts</h3><table class="tbl"><tbody>' +
      '<tr><td>Credit sales: now → new</td><td class="r">' + money(S.cp.sales) + ' → ' + money(cp.newSales) + '</td></tr>' +
      '<tr><td>Receivables: now → new</td><td class="r">' + money(cp.arOld) + ' → ' + money(cp.arNew) + '</td></tr>' +
      '<tr><td>Added contribution margin = Δsales × (1 − VC)</td><td class="r">' + usd(cp.contrib) + '</td></tr>' +
      '<tr><td>− Carrying cost = ΔAR × VC × WACC</td><td class="r">' + usd(-cp.carrying) + '</td></tr>' +
      '<tr><td>− Added bad debts</td><td class="r">' + usd(-cp.bad) + '</td></tr>' +
      '<tr><td>− Discounts taken</td><td class="r">' + usd(-cp.disc) + '</td></tr>' +
      '<tr class="tot"><td>Net annual impact</td><td class="r">' + usd(cp.net) + '</td></tr></tbody></table>' +
      '<p class="muted small">' + (cp.net >= 0 ? 'The change adds value at these inputs.' : 'The change does not pay at these inputs.') + ' Break-even sales lift ≈ ' + pct(breakEvenLift(), 1) + '.</p></div>';
    var tiles = '<div class="tiles">' + tile('CCC ' + fy(r.fy), days(tg.cccNow), 'days; MCW ' + days(pr.ccc)) + tile('DIO', days(r.dio), 'days; MCW ' + days(pr.dio), r.dio > pr.dio ? 'neg' : 'pos') +
      tile('Cash from closing gaps', money(tg.total), money(tg.annual) + ' a year at WACC') + tile('Credit-policy change', money(cp.net), 'net annual impact', cp.net < 0 ? 'neg' : 'pos') + '</div>';
    $('wcOut').innerHTML = tiles + ratios + gaps + credit + '<div class="card"><h3>Days by year</h3><div class="chart small"><canvas id="chDays"></canvas></div></div>';
    var site = S.wt.dpoBasis === 'site';
    bar('chDays', ['DSO', 'DIO', 'DPO', 'CCC'], [
      { label: fy(wc[0].fy), data: [wc[0].dso, wc[0].dio, site ? wc[0].dpoSite : wc[0].dpo, site ? wc[0].cccSite : wc[0].ccc], color: 7 },
      { label: fy(r.fy), data: [r.dso, r.dio, tg.dpoNow, tg.cccNow], color: 1 },
      { label: 'MCW', data: [pr.dso, pr.dio, pr.dpo, pr.ccc], color: 2 }], 'days');
  }
  function breakEvenLift() {
    var lo = -0.5, hi = 5, k = M.wacc(S.wa, S.base).wacc;
    for (var i = 0; i < 80; i++) { var mid = (lo + hi) / 2, cp = Object.assign({}, S.cp, { lift: mid }); if (M.creditPolicy(cp, k).net < 0) lo = mid; else hi = mid; }
    return hi;
  }

  /* ---------------- Data checks ---------------- */
  function renderData(c) {
    var b = S.base, sh = b.sheets;
    var rows = [['Income statement', sh.is], ['Balance sheet', sh.bs], ['Car counts & passes', sh.counts], ['Allocation support', sh.alloc], ['GL detail: P&L', sh.dataPL], ['GL detail: balance sheet', sh.dataBS]]
      .map(function (r) { return '<tr><td>' + r[0] + '</td><td>' + (r[1] ? esc(r[1]) : '<span class="warn">not found</span>') + '</td></tr>'; }).join('');
    var bal = b.BS.map(function (s) { return '<tr><td>Balance sheet ' + esc(s.label) + '</td><td>Assets ' + usd(s.ta) + ' vs liabilities &amp; equity ' + usd(s.tle) + (Math.abs(s.gap) < 1 ? ' ✓' : ' <span class="warn">gap ' + usd(s.gap) + '</span>') + '</td></tr>'; }).join('');
    var ni = b.H.map(function (h) { return '<tr><td>Net income ' + fy(h.fy) + '</td><td>' + usd(h.ni) + (b.pl ? ' · Data_PL site + allocated = ' + usd(b.pl.siteNI[b.H.indexOf(h)] + b.pl.allocNI[b.H.indexOf(h)]) : '') + '</td></tr>'; }).join('');
    var share = Object.keys(b.bsShare).map(function (y) { return fy(y) + ' ' + pct(b.bsShare[y], 2); }).join(', ');
    $('tab-data').innerHTML = '<div class="grid2"><div class="card"><h3>What was read</h3><table class="tbl"><tbody>' +
      '<tr><td>File</td><td>' + esc(S.fileName) + '</td></tr>' + rows + bal + ni +
      '<tr><td>Balance-sheet allocation share</td><td>' + (share || '–') + '</td></tr>' +
      '<tr><td>Monthly rows read</td><td>' + b.counts.length + '</td></tr>' +
      '<tr><td>Peer benchmark</td><td>' + esc(S.peer.name) + '</td></tr></tbody></table></div>' +
      '<div class="card"><h3>Notes on the data</h3><ul class="notes">' + b.warnings.map(function (n) { return '<li class="warn">' + esc(n) + '</li>'; }).join('') + b.notes.map(function (n) { return '<li>' + esc(n) + '</li>'; }).join('') +
      (b.site ? '<li>Site-coded credit cards payable is ' + money(b.site[1].cc) + ', but the reported line is ' + money(b.BS[1].cc) + ' after the allocated company balance is netted in.</li>' : '') +
      '<li>Sheets, columns and rows are found by their labels, so next year’s workbook in the same layout loads without changes.</li></ul></div></div>';
  }

  /* ---------------- charts ---------------- */
  function cssVar(n) { return getComputedStyle(document.documentElement).getPropertyValue(n).trim(); }
  function destroyCharts() { Object.keys(S.charts).forEach(function (id) { S.charts[id].destroy(); }); S.charts = {}; }
  function baseOpts(unit) {
    var ink = cssVar('--text-2'), grid = cssVar('--grid');
    return {
      responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { position: 'top', align: 'start', labels: { color: ink, boxWidth: 12, boxHeight: 12 } },
        tooltip: { callbacks: { label: function (ctx) { var v = ctx.parsed.y; return ctx.dataset.label + ': ' + (unit === 'days' ? v.toFixed(1) + ' days' : unit === 'count' ? Math.round(v).toLocaleString() : '$' + Math.round(v).toLocaleString() + 'K'); } } }
      },
      scales: { x: { ticks: { color: ink }, grid: { display: false }, border: { color: grid } }, y: { ticks: { color: ink }, grid: { color: grid }, border: { display: false } } }
    };
  }
  function bar(id, labels, series, unit) {
    var el = $(id); if (!el || !window.Chart) return;
    S.charts[id] = new Chart(el, { type: 'bar', options: baseOpts(unit),
      data: { labels: labels, datasets: series.map(function (s) { return { label: s.label, data: s.data, backgroundColor: cssVar('--s' + s.color), borderRadius: 4, maxBarThickness: 36 }; }) } });
  }
  function lines(id, labels, series, unit) {
    var el = $(id); if (!el || !window.Chart) return;
    S.charts[id] = new Chart(el, { type: 'line', options: baseOpts(unit),
      data: { labels: labels, datasets: series.map(function (s) { var col = cssVar('--s' + s.color); return { label: s.label, data: s.data, borderColor: col, backgroundColor: col, borderWidth: 2, pointRadius: 2, tension: 0.2, yAxisID: s.y2 ? 'y2' : 'y' }; }) } });
    if (series.some(function (s) { return s.y2; })) { var o = S.charts[id].options; o.scales.y2 = { position: 'right', ticks: { color: cssVar('--text-2') }, grid: { display: false }, border: { display: false } }; S.charts[id].update(); }
  }

  /* ---------------- export (built in the browser, saved locally) ---------------- */
  function exportXlsx() {
    var c = compute(), b = S.base, fc = c.fc, C = b.H[1], B = b.BS[1], wb = XLSX.utils.book_new();
    var head = ['Line', fy(C.fy) + ' A'].concat(fc.map(function (x) { return fy(x.fy) + ' F'; }));
    function r(label, baseV, key) { return [label, baseV].concat(fc.map(function (x) { return typeof key === 'function' ? key(x) : x[key]; })); }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head, r('Cars', C.cars, 'cars'), r('Unlimited passes', C.passes, 'passes'), r('Revenue per pass / month', C.arpu, 'arpu'),
      r('Membership revenue', C.member, 'member'), r('Other revenue', C.other, 'other'), r('Revenue', C.revenue, 'revenue'), r('Cost of sales', C.cogs, 'cogs'), r('Gross profit', C.gp, 'gp'),
      r('Site opex', C.opex, 'opex'), r('4-wall operating income', C.fourWall, 'fourWall'), r('G&A excl. D&A', C.gaExDA, 'ga'), r('Other income/(expense)', C.otherNet, 'otherNet'),
      r('EBITDA', C.ebitda, 'ebitda'), r('Depreciation', C.da, 'da'), r('EBIT', C.ebit, 'ebit'), r('Interest', C.interest, 'interest'), r('Tax', C.tax, 'tax'), r('Net income', C.ni, 'ni')]), 'Income statement');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head, r('Cash', B.cash, 'cash'), r('Receivables', B.ar, 'ar'), r('Inventory', B.inv, 'inv'), r('Prepaids', B.prepaid, 'prepaid'),
      r('Net PP&E', B.nppe, 'nppe'), r('Other assets', B.otherLTA, 'otherLTA'), r('Total assets', B.ta, 'ta'), r('Accounts payable', B.ap, 'ap'), r('Credit cards', B.cc, 'cc'),
      r('Accrued', B.accrued, 'accrued'), r('Deferred revenue', B.defRev, 'defRev'), r('Leases & other', B.lease + B.otherL, function (x) { return x.lease + x.otherL; }), r('Debt', B.debt, 'debt'),
      r('EFN (cumulative)', 0, 'efnCum'), r('Total liabilities', B.tl, 'tl'), r('Total equity', B.te, 'te'), r('Total L&E', B.tle, 'tle')]), 'Balance sheet');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head.slice(0, 1).concat(head.slice(2))].concat([['Net income', 'ni'], ['Depreciation', 'da'], ['Working capital change', 'dWC'], ['Cash from operations', 'cfo'],
      ['Capex', 'capex'], ['Cash from investing', 'cfi'], ['EFN', 'efn'], ['Distributions', 'dist'], ['Cash from financing', 'cff'], ['Net change in cash', 'netCash'], ['Free cash flow', 'fcf']]
      .map(function (p) { return [p[0]].concat(fc.map(function (x) { return x[p[1]]; })); }))), 'Cash flow');
    var w = c.w;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Input / result', 'Value'], ['Risk-free rate', S.wa.rf], ['Market risk premium', S.wa.mrp], ['Tax rate', S.wa.tax]]
      .concat(w.comps.map(function (x) { return [x.name + ' levered / unlevered beta' + (x.on ? '' : ' (not used)'), x.beta + ' / ' + x.betaU.toFixed(3)]; }))
      .concat([['Unlevered beta', w.betaU], ['Target D/(D+E)', w.wD], ['Relevered beta', w.betaL], ['Size premium', S.wa.sizePrem], ['Cost of equity', w.rE], ['YTM (pre-tax cost of debt)', w.rD], ['WACC', w.wacc]])), 'WACC');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Days', fy(c.wc[0].fy), fy(c.wc[1].fy), 'MCW'], ['DSO', c.wc[0].dso, c.wc[1].dso, c.pr.dso], ['DIO', c.wc[0].dio, c.wc[1].dio, c.pr.dio],
      ['DPO site-coded', c.wc[0].dpoSite, c.wc[1].dpoSite, c.pr.dpo], ['DPO reported', c.wc[0].dpo, c.wc[1].dpo, c.pr.dpo], ['Cash from closing gaps', '', c.tg.total, ''], ['Credit policy net impact', '', c.cp.net, '']]), 'Short-term assets');
    XLSX.writeFile(wb, (b.title || 'CleanCar site').replace(/[^\w #-]/g, '') + ' forecast FY' + (C.fy + 1) + '.xlsx');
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
  window.CCApp = { state: S, loadFiles: loadFiles, compute: compute };
})();
