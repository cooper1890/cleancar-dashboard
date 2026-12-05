/* Workbook parsing. Everything is located by label and header pattern, never by fixed cell,
   so next year's export in the same layout parses the same way. Runs entirely in the browser. */
(function (global) {
  'use strict';

  var MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

  function num(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (v instanceof Date) return null;
    var s = String(v).trim();
    if (s === '' || s === '-' || s === '—' || s === '–' || /^#/.test(s)) return null;
    var neg = /^\(.*\)$/.test(s);
    s = s.replace(/[()$,\s]/g, '');
    var n = parseFloat(s);
    if (!isFinite(n)) return null;
    return neg ? -n : n;
  }

  function text(v) {
    if (v === null || v === undefined) return '';
    return String(v).replace(/ /g, ' ').trim();
  }

  // Strip NetSuite account numbers ("12102 - Huntington") and "Total - " prefixes.
  function norm(label) {
    var s = text(label).toLowerCase();
    s = s.replace(/^total\s*-\s*/, 'total ');
    s = s.replace(/^(total\s+)?\d{3,6}\s*-\s*/, '$1');
    return s.replace(/\s+/g, ' ').trim();
  }
  function isTotal(label) { return /^total\b/i.test(text(label)); }
  function baseName(label) { return norm(label).replace(/^total\s+/, ''); }

  function yearOf(v) {
    if (v instanceof Date) return v.getFullYear();
    if (typeof v === 'number' && v >= 1990 && v <= 2100 && Math.round(v) === v) return v;
    var m = /^(?:fy\s*)?((?:19|20)\d{2})$/i.exec(text(v));
    return m ? +m[1] : null;
  }
  function monthOf(v) {
    if (v instanceof Date) return v.getMonth();
    var s = text(v).toLowerCase().slice(0, 3);
    var i = MONTHS.indexOf(s);
    return i >= 0 && text(v).length <= 9 ? i : null;
  }

  function sheetRows(ws) {
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
  }

  function findRow(rows, regex, startAt) {
    for (var i = startAt || 0; i < rows.length; i++) {
      if (rows[i] && regex.test(norm(rows[i][0]))) return i;
    }
    return -1;
  }
  function hasLabel(rows, regex) { return findRow(rows, regex) >= 0; }

  function titleYear(rows, sheetName) {
    for (var i = 0; i < Math.min(rows.length, 6); i++) {
      var m = /\b((?:19|20)\d{2})\b/.exec(text(rows[i] && rows[i][0]));
      if (m) return +m[1];
    }
    var m2 = /\b((?:19|20)\d{2})\b/.exec(sheetName);
    return m2 ? +m2[1] : null;
  }

  // Find the header row: the first row (in the top 15) with >= minCount cells matching test().
  function headerRow(rows, test, minCount) {
    for (var i = 0; i < Math.min(rows.length, 15); i++) {
      var r = rows[i] || [], cols = [];
      for (var c = 1; c < r.length; c++) { var t = test(r[c]); if (t !== null) cols.push({ c: c, v: t }); }
      if (cols.length >= minCount) return { row: i, cols: cols };
    }
    return null;
  }

  /* ---------------- Income statement (annual, multi-year) ---------------- */
  var IS_LABELS = {
    revenue: /^(total revenues?|total income|total sales|net sales|net revenues?)$/,
    cogs: /^total cost of (goods sold|sales|revenues?)$/,
    gp: /^gross profit$/,
    opex: /^(total operating expenses|total expenses?)$/,
    ebit: /^(net operating income|operating income|net ordinary income|income from operations)$/,
    interestExp: /^interest expense$/,
    interestInc: /^interest income/,
    tax: /^(income tax(es)?|tax provision|provision for income taxes)$/,
    ni: /^net income$/
  };

  function parseAnnualIS(rows) {
    var hdr = headerRow(rows, yearOf, 2);
    if (!hdr) return null;
    var years = hdr.cols.map(function (x) { return x.v; });
    if (new Set(years).size !== years.length) return null; // a monthly sheet, not a multi-year one
    var out = { years: years, lines: {}, rowsUsed: {}, da: years.map(function () { return 0; }), daRows: [], other: {} };
    Object.keys(IS_LABELS).forEach(function (k) {
      var i = findRow(rows, IS_LABELS[k], hdr.row + 1);
      out.rowsUsed[k] = i >= 0 ? { row: i + 1, label: text(rows[i][0]) } : null;
      out.lines[k] = hdr.cols.map(function (h) { return i >= 0 ? (num(rows[i][h.c]) || 0) : null; });
    });
    // Depreciation & amortization: sum every non-total line that mentions it.
    for (var i = hdr.row + 1; i < rows.length; i++) {
      var lab = norm(rows[i] && rows[i][0]);
      if (/depreciation|amortization/.test(lab) && !isTotal(rows[i][0]) && !/accumulated/.test(lab)) {
        out.daRows.push({ row: i + 1, label: text(rows[i][0]) });
        hdr.cols.forEach(function (h, j) { out.da[j] += Math.abs(num(rows[i][h.c]) || 0); });
      }
    }
    // Derive missing pieces where possible.
    var L = out.lines;
    years.forEach(function (_, j) {
      if (L.gp[j] === null && L.revenue[j] !== null && L.cogs[j] !== null) L.gp[j] = L.revenue[j] - L.cogs[j];
      if (L.ebit[j] === null && L.gp[j] !== null && L.opex[j] !== null) L.ebit[j] = L.gp[j] - L.opex[j];
      if (L.interestExp[j] !== null) L.interestExp[j] = Math.abs(L.interestExp[j]);
      if (L.tax[j] !== null) L.tax[j] = Math.abs(L.tax[j]);
    });
    return out;
  }

  /* ---------------- Monthly income statement (optional, for seasonality) ---------------- */
  function parseMonthlyIS(rows) {
    var hdr = headerRow(rows, function (v) { return v instanceof Date ? v.getMonth() : monthOf(v); }, 6);
    if (!hdr) return null;
    var cols = hdr.cols.slice(0, 12);
    function line(re) {
      var i = findRow(rows, re, hdr.row + 1);
      return i < 0 ? null : cols.map(function (h) { return num(rows[i][h.c]) || 0; });
    }
    return {
      months: cols.map(function (h) { return MONTHS[h.v]; }),
      revenue: line(/^(total income|total revenues?)$/),
      cogs: line(/^total cost of (sales|goods sold)$/),
      ni: line(/^net income$/)
    };
  }

  /* ---------------- Balance sheet ---------------- */
  var SECTION_HEADERS = [
    { re: /^current assets$/, sec: 'CA' },
    { re: /^(fixed assets|property,? plant (and|&) equipment)$/, sec: 'FA' },
    { re: /^(other assets|other long[- ]term assets|non-?current assets)$/, sec: 'OA' },
    { re: /^current liabilities$/, sec: 'CL' },
    { re: /^(long[- ]term liabilities|non-?current liabilities)$/, sec: 'LTL' },
    { re: /^(equity|owners'? equity|members'? equity|stockholders'? equity)$/, sec: 'EQ' }
  ];
  var BS_TOTALS = {
    CA: /^total current assets$/, FA: /^total fixed assets$/, OA: /^total other assets$/,
    TA: /^total assets$/, CL: /^total current liabilities$/, LTL: /^total long[- ]term liabilities$/,
    TL: /^total liabilities$/, EQ: /^total equity$/, TLE: /^total liabilities (&|and) (equity|capital)$/
  };

  // Map one leaf account to a model bucket using its own label and its parent groups.
  function classify(sec, label, path) {
    var l = norm(label), p = path.map(norm).join(' / ') + ' / ' + l;
    if (sec === 'CA') {
      if (/intercompany|loan to|due from|related/.test(p)) return 'relRec';
      if (/(^| \/ )bank( |$)|bank accounts|petty cash|undeposited|cash on hand|money market|^cash$|checking|savings/.test(p)) return 'cash';
      if (/\bdit\b|deposits? in transit|merchant|credit card/.test(l)) return 'ar';
      if (/receivable/.test(p)) return 'ar';
      if (/inventor/.test(p)) return 'inv';
      return 'otherCA';
    }
    if (sec === 'FA') return /accumulated depreciation/.test(l) ? 'accDep' : 'grossFA';
    if (sec === 'OA') return /rou|right[- ]of[- ]use/.test(p) ? 'rou' : 'otherLTA';
    if (sec === 'CL' || sec === 'LTL') {
      if (/intercompany|due to/.test(l)) return 'relPay';
      if (/lease liabilit/.test(l)) return 'lease';
      if (/accounts payable$/.test(l)) return 'ap';
      if (/deferred revenue|prepaid|gift card|washbook/.test(p) && sec === 'CL') return 'defRev';
      if (/loan|note(s)? payable|line of credit|tranche|term debt|mortgage|borrowing/.test(l)) return 'debt';
      return sec === 'CL' ? 'accrued' : 'otherLTL';
    }
    return 'equity';
  }

  var BUCKET_SECTION = {
    cash: 'CA', ar: 'CA', relRec: 'CA', inv: 'CA', otherCA: 'CA',
    grossFA: 'FA', accDep: 'FA', rou: 'OA', otherLTA: 'OA',
    ap: 'CL', accrued: 'CL', defRev: 'CL', relPay: 'L', lease: 'L', debt: 'L', otherLTL: 'LTL', equity: 'EQ'
  };

  // Parse one column of a balance sheet into buckets, with a reconciliation to the reported totals.
  function parseBSColumn(rows, startRow, col, dataCols) {
    var stack = [], sec = null, leaves = [], totals = {}, subGaps = [];
    function anyValue(r) { return dataCols.some(function (c) { return num(r[c]) !== null; }); }
    function low(v) { return text(v).toLowerCase(); }
    function labels() { return stack.map(function (g) { return g.label; }); }
    for (var i = startRow; i < rows.length; i++) {
      var r = rows[i] || [], raw = r[0], l = norm(raw), rl = low(raw);
      if (!l) continue;
      var s = SECTION_HEADERS.filter(function (h) { return h.re.test(l); })[0];
      if (s && !anyValue(r)) { sec = s.sec; stack = []; continue; }
      if (isTotal(raw)) {
        // Later matches win (e.g. "Total Equity" after the "Total - Equity" subgroup).
        Object.keys(BS_TOTALS).forEach(function (k) { if (BS_TOTALS[k].test(l)) totals[k] = num(r[col]) || 0; });
        var bn = baseName(raw);
        for (var k = stack.length - 1; k >= 0; k--) {
          if (norm(stack[k].label) === bn) {
            var g = stack[k]; stack.length = k;
            // A subtotal that differs from its itemized accounts: the export left the parent's own balance out.
            var sub = num(r[col]);
            if (sub !== null && sec) {
              var sum = leaves.slice(g.start).reduce(function (a, x) { return a + x.v; }, 0);
              var gap = sub - sum;
              if (Math.abs(gap) > 1.5) {
                var path = labels();
                leaves.push({ row: i + 1, label: g.label + ' (not itemized in the export)', path: path, sec: sec, bucket: classify(sec, g.label, path), v: gap, synthetic: true });
                subGaps.push({ group: g.label, subtotal: sub, itemized: sum, gap: gap });
              }
            }
            break;
          }
        }
        continue;
      }
      if (/^(net income|retained earnings)$/.test(l) && sec === 'EQ') { leaves.push({ row: i + 1, label: text(raw), path: [], sec: sec, bucket: 'equity', v: num(r[col]) || 0 }); continue; }
      var next = rows[i + 1] ? low(rows[i + 1][0]) : null;
      var top = stack.length ? low(stack[stack.length - 1].label) : null;
      if (!anyValue(r)) { if (top !== rl) stack.push({ label: text(raw), start: leaves.length }); continue; }
      if (next === rl && top !== rl) { stack.push({ label: text(raw), start: leaves.length }); continue; } // parent row repeated as its own child
      if (!sec) continue;
      leaves.push({ row: i + 1, label: text(raw), path: labels(), sec: sec, bucket: classify(sec, raw, labels()), v: num(r[col]) || 0 });
    }
    var b = {};
    Object.keys(BUCKET_SECTION).forEach(function (k) { b[k] = 0; });
    leaves.forEach(function (x) { b[x.bucket] += x.v; });

    // Reconcile each section to its reported total; any gap goes to that section's "other" bucket.
    var recon = [];
    function fix(secKey, buckets, otherBucket, label) {
      if (totals[secKey] === undefined) return;
      var sum = buckets.reduce(function (a, k) { return a + leaves.filter(function (x) { return x.sec === secKey && x.bucket === k; }).reduce(function (s, x) { return s + x.v; }, 0); }, 0);
      var gap = totals[secKey] - sum;
      if (Math.abs(gap) > 1.5) { b[otherBucket] += gap; recon.push({ section: label, reported: totals[secKey], sumOfAccounts: sum, gap: gap, putIn: otherBucket }); }
    }
    fix('CA', ['cash', 'ar', 'relRec', 'inv', 'otherCA'], 'otherCA', 'Current assets');
    fix('FA', ['grossFA', 'accDep'], 'grossFA', 'Fixed assets');
    fix('OA', ['rou', 'otherLTA'], 'otherLTA', 'Other assets');
    fix('CL', ['ap', 'accrued', 'defRev', 'relPay', 'lease', 'debt'], 'accrued', 'Current liabilities');
    fix('LTL', ['relPay', 'lease', 'debt', 'otherLTL'], 'otherLTL', 'Long-term liabilities');
    if (totals.EQ !== undefined) b.equity = totals.EQ;

    var TA = totals.TA !== undefined ? totals.TA : b.cash + b.ar + b.relRec + b.inv + b.otherCA + b.grossFA + b.accDep + b.rou + b.otherLTA;
    var TLE = totals.TLE !== undefined ? totals.TLE : null;
    return { buckets: b, leaves: leaves, totals: totals, recon: recon, subGaps: subGaps, TA: TA, TLE: TLE };
  }

  function parseBS(rows, sheetName) {
    // Monthly layout (Jan..Dec) preferred; otherwise year/date columns.
    var hdr = headerRow(rows, function (v) { return v instanceof Date ? null : monthOf(v); }, 3);
    var kind = 'monthly';
    if (!hdr) { hdr = headerRow(rows, yearOf, 1); kind = 'annual'; }
    if (!hdr) return null;
    var dataCols = hdr.cols.map(function (h) { return h.c; });
    var taRow = findRow(rows, BS_TOTALS.TA, hdr.row + 1);
    var cols = hdr.cols.filter(function (h) { return taRow < 0 || num(rows[taRow][h.c]) !== null; });
    if (!cols.length) return null;
    var yr = kind === 'monthly' ? titleYear(rows, sheetName) : null;
    var periods = cols.map(function (h) {
      var p = parseBSColumn(rows, hdr.row + 1, h.c, dataCols);
      p.label = kind === 'monthly' ? MONTHS[h.v].charAt(0).toUpperCase() + MONTHS[h.v].slice(1) : String(h.v);
      p.col = XLSX.utils.encode_col(h.c);
      p.year = kind === 'monthly' ? yr : h.v;
      return p;
    });
    return { kind: kind, year: kind === 'monthly' ? yr : periods[periods.length - 1].year, periods: periods };
  }

  /* ---------------- Peer workbook (Mister Car Wash style export) ---------------- */
  function peerYear(v) {
    // That export's year headers were read as dates: "2025" became 25-Dec-2026, so the day holds the year.
    if (v instanceof Date) return v.getMonth() === 11 && v.getDate() <= 99 ? 2000 + v.getDate() : v.getFullYear();
    return yearOf(v);
  }
  function parsePeer(wb) {
    var data = {}, years = null, ratios = {};
    wb.SheetNames.forEach(function (n) {
      var rows = sheetRows(wb.Sheets[n]);
      var hdr = headerRow(rows, peerYear, 2);
      if (!hdr) return;
      if (!years) years = hdr.cols.map(function (h) { return peerYear(rows[hdr.row][h.c]); });
      for (var i = 0; i < rows.length; i++) {
        var lab = text(rows[i] && rows[i][0]);
        if (!lab || i === hdr.row) continue;
        if (/fiscal year ends/i.test(lab)) continue;
        var key = lab.toLowerCase();
        if (data[key]) continue;
        data[key] = hdr.cols.map(function (h) { return num(rows[i][h.c]); });
      }
    });
    if (!years) return null;
    function get(re) { var k = Object.keys(data).filter(function (x) { return re.test(x); })[0]; return k ? data[k] : null; }
    var peer = { years: years, unit: 'millions', series: {} };
    var map = {
      revenue: /^total revenue$/, cogs: /^cost of revenue$/, ebit: /^operating income/, interest: /^interest expense/,
      pretax: /^pretax income$/, tax: /^tax provision$/, ni: /^net income/, cash: /^cash cash equivalents/,
      ar: /^accounts receivable$/, inv: /^inventory$/, ca: /^current assets$/, ap: /^accounts payable$/,
      cl: /^current liabilities$/, ta: /^total assets$/, equity: /^stockholders equity$/,
      ltDebt: /^long term debt and capital lease obligation$/, stDebt: /^current debt and capital lease obligation$/, prepaid: /^prepaid assets$/
    };
    Object.keys(map).forEach(function (k) { peer.series[k] = get(map[k]); });
    if (!peer.series.revenue || !peer.series.ta) return null;
    return peer;
  }

  /* ---------------- Top level ---------------- */
  function parseWorkbook(wb, fileName) {
    var res = { fileName: fileName, is: null, isSheet: null, bs: null, bsSheet: null, monthly: null, monthlySheet: null, peer: null, warnings: [], notes: [] };
    var bsCandidates = [];
    var peerLike = wb.SheetNames.some(function (n) {
      var rows = sheetRows(wb.Sheets[n]);
      return rows.some(function (r) { return r && /fiscal year ends|^stockholders'? equity$|^net income common stockholders$/i.test(text(r[0])); });
    });
    if (peerLike) {
      var pp = parsePeer(wb);
      if (pp) { res.peer = pp; return res; }
    }
    wb.SheetNames.forEach(function (n) {
      var rows = sheetRows(wb.Sheets[n]);
      var isBS = hasLabel(rows, BS_TOTALS.TA);
      var isIS = hasLabel(rows, /^net income$/) && (hasLabel(rows, /^gross profit$/) || hasLabel(rows, IS_LABELS.revenue));
      if (isBS) { var b = parseBS(rows, n); if (b) bsCandidates.push({ name: n, bs: b }); return; }
      if (isIS) {
        var a = parseAnnualIS(rows);
        if (a && a.years.length >= 2 && (!res.is || a.years.length > res.is.years.length)) { res.is = a; res.isSheet = n; return; }
        var m = parseMonthlyIS(rows);
        if (m && m.revenue && !res.monthly) { res.monthly = m; res.monthlySheet = n; m.year = titleYear(rows, n); }
      }
    });
    // Prefer a monthly balance sheet that balances; fall back to annual.
    bsCandidates.sort(function (x, y) {
      function score(c) {
        var last = c.bs.periods[c.bs.periods.length - 1];
        var balances = last.TLE !== null && Math.abs(last.TA - last.TLE) < 1;
        return (balances ? 10 : 0) + (c.bs.kind === 'monthly' ? 5 : 0) + (c.bs.year || 0) / 10000;
      }
      return score(y) - score(x);
    });
    if (bsCandidates.length) {
      res.bs = bsCandidates[0].bs; res.bsSheet = bsCandidates[0].name;
      bsCandidates.slice(1).forEach(function (c) {
        var last = c.bs.periods[c.bs.periods.length - 1];
        if (last.TLE !== null && Math.abs(last.TA - last.TLE) > 1) res.notes.push('Sheet "' + c.name + '" was skipped because it does not balance (assets minus liabilities and equity = ' + Math.round(last.TA - last.TLE).toLocaleString() + ').');
      });
    }
    if (!res.is) res.warnings.push('No multi-year income statement was found (a sheet with year columns and a "Net Income" row).');
    if (!res.bs) res.warnings.push('No balance sheet was found (a sheet with a "Total Assets" row).');
    return res;
  }

  global.CCParse = { parseWorkbook: parseWorkbook, norm: norm, num: num, MONTHS: MONTHS };
})(window);
