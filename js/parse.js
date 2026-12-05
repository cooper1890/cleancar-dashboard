/* Workbook parsing for a CleanCar site workbook ("CleanCar - <Site> - Site Financials FYxxxx-FYyyyy.xlsx").
   Every sheet, column and row is found by its title, header text or row label, never by a fixed cell,
   so next year's workbook in the same layout (new years, extra or missing account rows) parses the same way.
   Runs entirely in the browser: the workbook is read from a local File object and never leaves the device. */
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
    if (!/^-?[\d.]+(e-?\d+)?%?$/i.test(s)) return null;
    var n = parseFloat(s);
    if (!isFinite(n)) return null;
    if (/%$/.test(s)) n = n / 100;
    return neg ? -n : n;
  }
  function text(v) {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return (v.getMonth() + 1) + '/' + v.getDate() + '/' + v.getFullYear();
    return String(v).replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
  }
  // "Total - 41010 - Exterior Only Revenue" -> "total exterior only revenue"; "xx100000 - Total Car Count" -> "total car count"
  var ACCT_RE = /^(total\s*-\s*)?((?:[a-z]{1,2})?\d{3,8})\s*-\s*(.*)$/i;
  function norm(label) {
    var s = text(label).toLowerCase();
    var m = ACCT_RE.exec(s);
    if (m) s = (m[1] ? 'total ' : '') + m[3];
    s = s.replace(/^total\s*-\s*/, 'total ');
    return s.replace(/\s+/g, ' ').trim();
  }
  function acctOf(label) { var m = ACCT_RE.exec(text(label)); return m ? m[2] : null; }
  function rowsOf(ws) { return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true }); }
  function lastYear(s) { var m = text(s).match(/(19|20)\d{2}/g); return m ? +m[m.length - 1] : null; }
  function fyOf(d) { return d.getFullYear() + (d.getMonth() >= 9 ? 1 : 0); } // fiscal year ends Sep 30
  function dateOf(v) {
    if (v instanceof Date) return v;
    var m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(text(v));
    if (m) { var y = +m[3]; if (y < 100) y += 2000; return new Date(y, +m[1] - 1, +m[2]); }
    m = /^(\d{4})-(\d{2})-(\d{2})/.exec(text(v));
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    return null;
  }
  function sheetTitle(rows) { for (var i = 0; i < Math.min(rows.length, 4); i++) if (rows[i] && text(rows[i][0])) return text(rows[i][0]); return ''; }
  function isHidden(wb, n) {
    var s = wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets.filter(function (x) { return x.name === n; })[0];
    return !!(s && s.Hidden);
  }
  function findSheet(wb, cache, test) {
    for (var i = 0; i < wb.SheetNames.length; i++) {
      var n = wb.SheetNames[i];
      if (test(cache[n], n)) return { name: n, rows: cache[n], hidden: isHidden(wb, n) };
    }
    return null;
  }
  function anyLabel(rows, re) { return rows.some(function (r) { return r && re.test(norm(r[0])); }); }
  function headerIndex(rows, re, maxRow) {
    for (var i = 0; i < Math.min(rows.length, maxRow || 15); i++) {
      var r = rows[i] || [];
      for (var c = 0; c < r.length; c++) if (re.test(text(r[c]).toLowerCase())) return i;
    }
    return -1;
  }

  /* ---------------- Income statement (two fiscal-year columns, GL-account rows) ---------------- */
  function parseIS(sh) {
    var rows = sh.rows, h = -1;
    function isPeriodHeader(v) { var t = text(v).toLowerCase(); return lastYear(t) && !/%|change/.test(t); }
    for (var i = 0; i < Math.min(rows.length, 15); i++) {
      var r = rows[i] || [], n = 0;
      for (var c = 1; c < r.length; c++) if (isPeriodHeader(r[c])) n++;
      if (n >= 2) { h = i; break; }
    }
    if (h < 0) return null;
    var cols = [];
    (rows[h] || []).forEach(function (v, c) {
      if (c > 0 && isPeriodHeader(v)) cols.push({ c: c, fy: lastYear(v), label: text(v).replace(/^(prior|current) year\s*/i, '') });
    });
    cols.sort(function (a, b) { return a.fy - b.fy; });
    cols = cols.slice(-2);
    var lines = [], section = 'stat';
    for (var j = h + 1; j < rows.length; j++) {
      var r2 = rows[j] || [], lab = text(r2[0]);
      if (!lab) continue;
      var nl = norm(lab);
      if (/^key operating metrics|^notes?:?$/.test(nl)) break;
      if (/^income$/.test(nl)) section = 'income';
      else if (/^cost of (sales|goods sold|revenue)$/.test(nl)) section = 'cogs';
      else if (/^operating expenses$/.test(nl)) section = 'opex';
      else if (/^general and administrative$/.test(nl)) section = 'ga';
      else if (/^other income$/.test(nl)) section = 'otherinc';
      else if (/^other expense$/.test(nl)) section = 'otherexp';
      var vals = cols.map(function (x) { return num(r2[x.c]); });
      lines.push({ row: j + 1, label: lab, name: nl, acct: acctOf(lab), total: /^total\b/i.test(lab), section: section,
        vals: vals.map(function (v) { return v || 0; }), has: vals.some(function (v) { return v !== null; }) });
    }
    return { sheet: sh.name, cols: cols, lines: lines };
  }

  /* ---------------- Balance sheet (date columns, summarized lines) ---------------- */
  var BS_MAP = [
    ['cash', /^cash/, 'assets'], ['ar', /receivable/, 'assets'], ['inv', /inventor/, 'assets'], ['prepaid', /^prepaid/, 'assets'],
    ['land', /^land\b/, 'assets'], ['bldg', /building/, 'assets'], ['equip', /equipment|signs|vehicles/, 'assets'], ['accDep', /accumulated depreciation/, 'assets'],
    ['rou', /right-of-use|\brou\b/, 'assets'], ['deposits', /^deposits|other assets$/, 'assets'],
    ['ap', /^accounts payable/, 'liab'], ['cc', /credit card/, 'liab'], ['accrued', /accrued/, 'liab'], ['defRev', /deferred revenue|prepaid washes/, 'liab'],
    ['lease', /lease liabilit/, 'liab'], ['debt', /notes payable|long-term debt|loans? payable|^debt/, 'liab'],
    ['owners', /owner|capital|draws|apic|paid-in/, 'equity'], ['re', /retained earnings/, 'equity'], ['homeOffice', /home office|intercompany funding|net investment/, 'equity']
  ];
  var BS_TOT = { tca: /^total current assets$/, nppe: /^net property/, toa: /^total other assets$/, ta: /^total assets$/,
    tl: /^total liabilities$/, te: /^total (owners'? |members'? )?equity$/, tle: /^total liabilities (&|and) (owners'? |members'? )?equity$/ };
  function parseBS(sh) {
    var rows = sh.rows, h = -1, cols = [];
    for (var i = 0; i < Math.min(rows.length, 15) && h < 0; i++) {
      var r = rows[i] || [], found = [];
      for (var c = 1; c < r.length; c++) { var d = dateOf(r[c]); if (d) found.push({ c: c, date: d, fy: fyOf(d), label: text(r[c]) }); }
      if (found.length >= 2) { h = i; cols = found; }
    }
    if (h < 0) return null;
    cols.sort(function (a, b) { return a.date - b.date; });
    cols = cols.slice(-2);
    var section = 'assets', periods = cols.map(function () { return { lines: {}, totals: {}, other: { assets: 0, liab: 0, equity: 0 } }; }), unknown = [];
    for (var j = h + 1; j < rows.length; j++) {
      var r2 = rows[j] || [], lab = text(r2[0]), nl = lab.toLowerCase().replace(/^less:\s*/, '');
      if (!lab) continue;
      if (/^notes?:?$/.test(nl)) break;
      if (/^liabilities\b/.test(nl) && !/equity/.test(nl)) section = 'liab';
      if (/^(owners'? |members'? )?equity$/.test(nl)) section = 'equity';
      var vals = cols.map(function (x) { return num(r2[x.c]); });
      if (!vals.some(function (v) { return v !== null; })) continue;
      var tot = Object.keys(BS_TOT).filter(function (k) { return BS_TOT[k].test(nl); })[0];
      if (tot) { periods.forEach(function (p, k) { p.totals[tot] = vals[k] || 0; }); if (tot === 'tl') section = 'equity'; continue; }
      if (/^total\b|^net\b/.test(nl)) continue;
      var key = null;
      for (var m = 0; m < BS_MAP.length; m++) if (BS_MAP[m][1].test(nl) && BS_MAP[m][2] === section) { key = BS_MAP[m][0]; break; }
      if (!key) unknown.push(lab + ' (' + section + ')');
      periods.forEach(function (p, k) {
        var v = vals[k] || 0;
        if (key) p.lines[key] = (p.lines[key] || 0) + v; else p.other[section] += v;
      });
    }
    return { sheet: sh.name, cols: cols, periods: periods, unknown: unknown };
  }

  /* ---------------- Monthly car counts and unlimited passes ---------------- */
  function parseCounts(sh) {
    var rows = sh.rows, h = headerIndex(rows, /^site car count/, 12);
    if (h < 0) return null;
    var hdr = (rows[h] || []).map(function (v) { return text(v).toLowerCase(); });
    function col(re) { for (var c = 0; c < hdr.length; c++) if (re.test(hdr[c])) return c; return -1; }
    var cM = col(/^month/), cCars = col(/site car count/), cCoCars = col(/company car count/), cPass = col(/site unlimited/), cCoPass = col(/company unlimited/);
    if (cM < 0) cM = 0;
    if (cCars < 0) return null;
    var months = [];
    for (var j = h + 1; j < rows.length; j++) {
      var r = rows[j] || [], v = r[cM], mi = null, yr = null;
      if (v instanceof Date) { mi = v.getMonth(); yr = v.getFullYear(); }
      else { var m = /^([a-z]{3})[a-z]*\.?[\s\-']*(\d{2,4})$/i.exec(text(v)); if (m && MONTHS.indexOf(m[1].toLowerCase()) >= 0) { mi = MONTHS.indexOf(m[1].toLowerCase()); yr = +m[2]; if (yr < 100) yr += 2000; } }
      if (mi === null || num(r[cCars]) === null) continue;
      months.push({ label: MONTHS[mi].charAt(0).toUpperCase() + MONTHS[mi].slice(1) + ' ' + yr, month: mi, year: yr, fy: yr + (mi >= 9 ? 1 : 0),
        cars: num(r[cCars]), coCars: cCoCars >= 0 ? num(r[cCoCars]) : null, passes: cPass >= 0 ? num(r[cPass]) : null, coPasses: cCoPass >= 0 ? num(r[cCoPass]) : null });
    }
    return months.length ? { sheet: sh.name, months: months } : null;
  }

  /* ---------------- Allocation support (balance-sheet allocation %) ---------------- */
  function parseAllocation(sh) {
    var rows = sh.rows, out = { sheet: sh.name, bsShare: {} }, dates = null;
    for (var j = 0; j < rows.length; j++) {
      var r = rows[j] || [];
      var ds = r.map(function (v, c) { var d = c > 0 ? dateOf(v) : null; return d ? { c: c, d: d } : null; }).filter(Boolean);
      if (ds.length >= 2 && !dates) dates = ds;
      if (dates && /^site share of (total store )?fixed assets|balance sheet allocation %/i.test(text(r[0]))) {
        dates.forEach(function (x) { var v = num(r[x.c]); if (v !== null) out.bsShare[fyOf(x.d)] = v; });
      }
    }
    return out;
  }

  /* ---------------- Hidden GL detail: Data_PL and Data_BS ---------------- */
  function parseDataPL(sh) {
    var rows = sh.rows, h = headerIndex(rows, /^treatment$/, 10);
    if (h < 0) return null;
    var hdr = (rows[h] || []).map(function (v) { return text(v).toLowerCase(); });
    var site = [], alloc = [], cT = -1, cA = -1, cN = -1;
    hdr.forEach(function (t, c) {
      if (/^site\b/.test(t)) site.push(c);
      else if (/^allocated\b/.test(t)) alloc.push(c);
      else if (/^treatment/.test(t)) cT = c;
      else if (/^account$/.test(t)) cA = c;
      else if (/account name/.test(t)) cN = c;
    });
    if (site.length < 2 || alloc.length < 2) return null;
    site = site.slice(-2); alloc = alloc.slice(-2);
    var out = { sheet: sh.name, site: [0, 0], alloc: [0, 0], allocBy: {}, rows: 0 };
    for (var j = h + 1; j < rows.length; j++) {
      var r = rows[j] || [], tr = cT >= 0 ? text(r[cT]) : 'Included';
      if (num(r[site[0]]) === null && num(r[alloc[0]]) === null) continue;
      if (!/^included/i.test(tr)) continue;
      out.rows++;
      var acct = cA >= 0 ? text(r[cA]) : '', nm = cN >= 0 ? text(r[cN]) : '';
      var g = /interest|debt extinguish/i.test(nm) || /^803/.test(acct) ? 'Interest on company debt (Tranche A/B, other)'
        : /depreciation/i.test(nm) ? 'Depreciation of company assets' : 'Other company overhead (G&A, legal, rent, etc.)';
      out.allocBy[g] = out.allocBy[g] || [0, 0];
      for (var k = 0; k < 2; k++) {
        var s = num(r[site[k]]) || 0, a = num(r[alloc[k]]) || 0;
        out.site[k] += s; out.alloc[k] += a; out.allocBy[g][k] += a;
      }
    }
    return out;
  }
  function parseDataBS(sh) {
    var rows = sh.rows, h = headerIndex(rows, /balance sheet line/, 10);
    if (h < 0) return null;
    var hdr = (rows[h] || []).map(function (v) { return text(v).toLowerCase(); });
    var cL = -1, site = [], pool = [];
    hdr.forEach(function (t, c) { if (/balance sheet line/.test(t)) cL = c; else if (/^site\b/.test(t)) site.push(c); else if (/pool/.test(t)) pool.push(c); });
    if (cL < 0 || site.length < 2) return null;
    site = site.slice(-2); pool = pool.slice(-2);
    var byLine = {};
    for (var j = h + 1; j < rows.length; j++) {
      var r = rows[j] || [], line = text(r[cL]).toLowerCase();
      if (!line) continue;
      var e = byLine[line] = byLine[line] || { site: [0, 0], pool: [0, 0] };
      for (var k = 0; k < 2; k++) { e.site[k] += num(r[site[k]]) || 0; if (pool.length > k) e.pool[k] += num(r[pool[k]]) || 0; }
    }
    return { sheet: sh.name, byLine: byLine };
  }

  /* ---------------- Peer workbook (Mister Car Wash export), optional ---------------- */
  function peerYear(v) {
    // That export's year headers were read as dates ("2025" became 25-Dec), so the day holds the year.
    if (v instanceof Date) return v.getMonth() === 11 ? 2000 + v.getDate() : v.getFullYear();
    if (typeof v === 'number' && v >= 1990 && v <= 2100 && Math.round(v) === v) return v;
    var m = /^(?:fy\s*)?((?:19|20)\d{2})$/i.exec(text(v)); return m ? +m[1] : null;
  }
  function parsePeer(wb) {
    var data = {}, years = null;
    wb.SheetNames.forEach(function (n) {
      var rows = rowsOf(wb.Sheets[n]);
      for (var i = 0; i < Math.min(rows.length, 10); i++) {
        var r = rows[i] || [], ys = [];
        for (var c = 1; c < r.length; c++) { var y = peerYear(r[c]); if (y) ys.push({ c: c, y: y }); }
        if (ys.length >= 2) {
          if (!years) years = ys.map(function (x) { return x.y; });
          for (var j = i + 1; j < rows.length; j++) {
            var lab = text(rows[j] && rows[j][0]).toLowerCase();
            if (!lab || data[lab]) continue;
            data[lab] = ys.map(function (x) { return num(rows[j][x.c]); });
          }
          break;
        }
      }
    });
    if (!years) return null;
    function get(re) { var k = Object.keys(data).filter(function (x) { return re.test(x); })[0]; return k ? data[k] : null; }
    var map = { revenue: /^total revenue$/, cogs: /^cost of revenue$/, ar: /^accounts receivable$/, inv: /^inventory$/, ap: /^accounts payable$/ };
    var peer = { years: years, series: {}, name: 'Mister Car Wash (MCW), uploaded file' };
    Object.keys(map).forEach(function (k) { peer.series[k] = get(map[k]); });
    return peer.series.revenue && peer.series.ar ? peer : null;
  }

  /* ---------------- Top level ---------------- */
  function parseWorkbook(wb, fileName) {
    var res = { fileName: fileName, warnings: [], sheets: {} }, cache = {};
    wb.SheetNames.forEach(function (n) { cache[n] = rowsOf(wb.Sheets[n]); });
    var peerLike = wb.SheetNames.some(function (n) { return cache[n].some(function (r) { return r && /fiscal year ends|^stockholders'? equity$/i.test(text(r[0])); }); });
    if (peerLike) { var pp = parsePeer(wb); if (pp) { res.peer = pp; return res; } }

    var isSh = findSheet(wb, cache, function (rows) { return anyLabel(rows, /^net income$/) && anyLabel(rows, /^gross profit$|^total income$/); });
    var bsSh = findSheet(wb, cache, function (rows) { return anyLabel(rows, /^total assets$/) && anyLabel(rows, /^total liabilities (&|and)/); });
    var ccSh = findSheet(wb, cache, function (rows) { return headerIndex(rows, /^site car count/, 12) >= 0; });
    var alSh = findSheet(wb, cache, function (rows) { return rows.some(function (r) { return r && /^site share of (total store )?fixed assets/i.test(text(r[0])); }); });
    var plSh = findSheet(wb, cache, function (rows) { return headerIndex(rows, /^allocated/, 10) >= 0 && headerIndex(rows, /^treatment$/, 10) >= 0; });
    var dbSh = findSheet(wb, cache, function (rows) { return headerIndex(rows, /balance sheet line/, 10) >= 0; });

    if (isSh) res.is = parseIS(isSh);
    if (bsSh) res.bs = parseBS(bsSh);
    if (ccSh) res.counts = parseCounts(ccSh);
    if (alSh) res.alloc = parseAllocation(alSh);
    if (plSh) res.dataPL = parseDataPL(plSh);
    if (dbSh) res.dataBS = parseDataBS(dbSh);
    res.title = isSh ? sheetTitle(isSh.rows).replace(/\s*-\s*income statement$/i, '') : fileName;
    res.subtitle = isSh && isSh.rows[1] ? text(isSh.rows[1][0]) : '';
    if (!res.is) res.warnings.push('No income statement found (a sheet with "Gross Profit" and "Net Income" rows and two fiscal-year columns).');
    if (!res.bs) res.warnings.push('No balance sheet found (a sheet with "TOTAL ASSETS" and "TOTAL LIABILITIES & EQUITY" rows and two date columns).');
    res.sheets = { is: isSh && isSh.name, bs: bsSh && bsSh.name, counts: ccSh && ccSh.name, alloc: alSh && alSh.name,
      dataPL: plSh && (plSh.name + (plSh.hidden ? ' (hidden)' : '')), dataBS: dbSh && (dbSh.name + (dbSh.hidden ? ' (hidden)' : '')) };
    return res;
  }

  global.CCParse = { parseWorkbook: parseWorkbook, norm: norm, num: num };
})(typeof window !== 'undefined' ? window : globalThis);
