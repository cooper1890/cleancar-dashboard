/* Financial model: cost of capital, percent-of-sales forecast with an EFN plug, working-capital ratios.
   Pure functions of the parsed workbook and the assumptions on screen. */
(function (global) {
  'use strict';

  // Built-in peer benchmark: Mister Car Wash, USD millions, from "MCW Financials and Ratios.xlsx".
  // Replaced automatically when that workbook (or next year's version) is uploaded.
  var DEFAULT_PEER = {
    name: 'Mister Car Wash (MCW)', years: [2025, 2024, 2023, 2022, 2021], unit: 'millions', builtIn: true,
    series: {
      revenue: [1051.73, 994.73, 927.07, 876.51, 758.36], cogs: [null, 290.71, 279.38, 268.47, null],
      ebit: [200.2, 178.93, 178.15, 187.72, -4.51], interest: [58.88, 79.49, 75.1, 41.9, 39.42],
      pretax: [140.84, 102.67, 103.04, 145.82, -47.14], tax: [37.76, 32.43, 22.91, 32.92, -25.09],
      ni: [103.08, 70.24, 80.13, 112.9, -22.05], cash: [28.45, 67.46, 19.05, 65.15, 19.74],
      ar: [0.64, 0.79, 6.3, 3.94, 1.09], inv: [5.49, 5.73, 8.95, 9.17, 6.33], ca: [59.68, 99.09, 60.89, 106.14, 58.84],
      ap: [27.82, 30.02, 33.64, 25.65, 27.35], cl: [184.85, 186.97, 169.56, 154.49, 130.23],
      ta: [3173.14, 3101.8, 2881.54, 2686.23, 2448.1], equity: [1133.01, 998.35, 915.04, 801.13, 657.15],
      ltDebt: [1715.61, 1812.97, 1720.87, 1670.38, 1629.25], stDebt: [54.5, 56.71, 44.73, 41.04, 37.9],
      prepaid: [9.62, 11.59, 11.88, 12.62, 8.77]
    }
  };

  // Market inputs gathered Dec 3, 2026. All editable on screen.
  var MARKET = {
    rf: 0.0493, rfNote: '10-year US Treasury, close Nov 30, 2026',
    mrp: 0.055, mrpNote: 'Common textbook range 5% to 6%',
    peerBeta: 1.29, peerBetaNote: 'MCW 5-year beta (stockanalysis.com). MCW was taken private in May 2026, so this is its last traded beta',
    peerDebt: 1750, peerEquity: 2340, peerCapNote: 'MCW total debt $1.75B and market cap $2.34B at its last trade',
    tax: 0.25, taxNote: 'Assumed 21% federal + ~4.5% Utah. CleanCar is an LLC, so this is the owners’ tax, not an entity tax'
  };

  function sum(a) { return a.reduce(function (s, x) { return s + (x || 0); }, 0); }
  function safeDiv(a, b) { return b ? a / b : null; }

  /* ---------- Base year ---------- */
  function buildBase(parsed) {
    var is = parsed.is, bs = parsed.bs, warn = [], notes = parsed.notes.slice();
    var j = is.years.length - 1;
    var year = is.years[j];
    var L = is.lines;
    var period = bs.periods[bs.periods.length - 1];
    if (bs.year && bs.year !== year) warn.push('The balance sheet is for ' + bs.year + ' but the latest income statement year is ' + year + '.');
    if (period.TLE !== null && Math.abs(period.TA - period.TLE) > 1) warn.push('The balance sheet does not balance: assets minus liabilities and equity = ' + Math.round(period.TA - period.TLE).toLocaleString() + '.');

    // Identical consecutive months usually mean the books were not closed for those months.
    var same = 0;
    for (var k = 1; k < bs.periods.length; k++) if (bs.periods[k].TA === bs.periods[k - 1].TA && bs.periods[k].buckets.equity === bs.periods[k - 1].buckets.equity) same++;
    if (bs.kind === 'monthly' && same >= 2) {
      var firstDiff = 1; while (firstDiff < bs.periods.length && bs.periods[firstDiff].TA === bs.periods[0].TA) firstDiff++;
      notes.push('Balance sheet months ' + bs.periods[0].label + ' to ' + bs.periods[firstDiff - 1].label + ' carry identical balances, so the monthly trend is only informative from ' + (bs.periods[firstDiff] ? bs.periods[firstDiff].label : '') + ' on.');
    }
    var bsNI = period.leaves.filter(function (x) { return /^net income$/i.test(x.label); })[0];
    if (bsNI && Math.abs(bsNI.v - L.ni[j]) > 1000) notes.push('Net income on the balance sheet (' + fmtM(bsNI.v) + ') differs from the income statement (' + fmtM(L.ni[j]) + '). The forecast starts from balance sheet equity and income statement margins.');

    var b = period.buckets;
    var clDebtLease = sum(period.leaves.filter(function (x) { return x.sec === 'CL' && (x.bucket === 'debt' || x.bucket === 'lease'); }).map(function (x) { return x.v; }));
    var opexDA = Math.min(is.da[j], L.opex[j] || 0);
    var hist = is.years.map(function (y, i) {
      return { year: y, revenue: L.revenue[i], cogs: L.cogs[i], gp: L.gp[i], opex: L.opex[i], ebit: L.ebit[i], interest: L.interestExp[i], ni: L.ni[i], da: is.da[i] };
    });
    return {
      year: year, bsLabel: period.label + ' ' + (bs.year || ''), hist: hist,
      revenue: L.revenue[j], cogs: L.cogs[j], opex: L.opex[j], da: is.da[j], opexExDA: (L.opex[j] || 0) - opexDA,
      ebit: L.ebit[j], interest: L.interestExp[j] || 0, ni: L.ni[j],
      bs: {
        cash: b.cash, ar: b.ar, relRec: b.relRec, inv: b.inv, otherCA: b.otherCA,
        nfa: b.grossFA + b.accDep, rou: b.rou, otherLTA: b.otherLTA,
        ap: b.ap, accrued: b.accrued, defRev: b.defRev, relPay: b.relPay, lease: b.lease, debt: b.debt, otherLTL: b.otherLTL,
        equity: b.equity, TA: period.TA, CA: period.totals.CA, CL: period.totals.CL, clDebtLease: clDebtLease
      },
      period: period, warnings: warn, notes: notes
    };
  }

  /* ---------- Cost of capital ---------- */
  function wacc(a) {
    var peerDE = a.peerDebt / a.peerEquity;
    var betaU = a.peerBeta / (1 + (1 - a.tax) * peerDE);
    var wD = a.wD, wE = 1 - wD;
    var targetDE = wE > 0 ? wD / wE : 0;
    var betaL = betaU * (1 + (1 - a.tax) * targetDE);
    var rE = a.rf + betaL * a.mrp + a.sizePrem;
    var rDafter = a.rD * (1 - a.tax);
    return { peerDE: peerDE, betaU: betaU, targetDE: targetDE, betaL: betaL, rE: rE, rDafter: rDafter, wD: wD, wE: wE, wacc: wE * rE + wD * rDafter };
  }

  function peerWacc(peer, a) {
    var s = peer.series, i = 0;
    var debt = (s.ltDebt[i] || 0) + (s.stDebt[i] || 0);
    var rD = safeDiv(s.interest[i], debt) || 0;
    var t = safeDiv(s.tax[i], s.pretax[i]); if (t === null || t < 0) t = a.tax;
    var E = a.peerEquity, D = a.peerDebt;
    var rE = a.rf + a.peerBeta * a.mrp;
    var wD = D / (D + E);
    return { rD: rD, tax: t, rE: rE, wD: wD, wacc: (1 - wD) * rE + wD * rD * (1 - t) };
  }

  /* ---------- Forecast with EFN plug ---------- */
  function defaultAssumptions(base) {
    var S = base.revenue, B = base.bs, h = base.hist;
    var g = h.length >= 2 ? h[h.length - 1].revenue / h[h.length - 2].revenue - 1 : 0.1;
    var nfa0 = B.nfa;
    return {
      years: 3,
      growth: [0.10, 0.08, 0.06, 0.05, 0.05],
      histGrowth: g,
      cogsPct: base.cogs / S, opexPct: base.opexExDA / S, daPct: nfa0 ? base.da / nfa0 : 0,
      tax: MARKET.tax, payout: 0,
      intRate: B.debt ? base.interest / B.debt : 0.07,
      pct: { cash: B.cash / S, ar: B.ar / S, inv: B.inv / S, otherCA: B.otherCA / S, nfa: B.nfa / S, ap: B.ap / S, accrued: B.accrued / S, defRev: B.defRev / S },
      chargeInterestOnEFN: true, capUtil: 1
    };
  }

  function forecast(base, a) {
    var B = base.bs, cols = [];
    var prev = {
      year: base.year, revenue: base.revenue, cash: B.cash, ar: B.ar, relRec: B.relRec, inv: B.inv, otherCA: B.otherCA,
      nfa: B.nfa, rou: B.rou, otherLTA: B.otherLTA, ap: B.ap, accrued: B.accrued, defRev: B.defRev,
      relPay: B.relPay, lease: B.lease, debt: B.debt, otherLTL: B.otherLTL, equity: B.equity, efnCum: 0
    };
    for (var t = 0; t < a.years; t++) {
      var c = { year: prev.year + 1 };
      c.growth = a.growth[t] || 0;
      c.revenue = prev.revenue * (1 + c.growth);
      c.cogs = a.cogsPct * c.revenue;
      c.gp = c.revenue - c.cogs;
      c.opex = a.opexPct * c.revenue;
      c.da = a.daPct * prev.nfa;
      c.ebit = c.gp - c.opex - c.da;
      c.interest = a.intRate * (prev.debt + (a.chargeInterestOnEFN ? Math.max(prev.efnCum, 0) : 0));
      c.ebt = c.ebit - c.interest;
      c.tax = Math.max(c.ebt, 0) * a.tax;
      c.ni = c.ebt - c.tax;
      c.dist = Math.max(c.ni, 0) * a.payout;
      c.addRE = c.ni - c.dist;
      // Balance sheet: spontaneous items move with sales; financing and lease items held constant.
      ['cash', 'ar', 'inv', 'otherCA', 'ap', 'accrued', 'defRev'].forEach(function (k) { c[k] = a.pct[k] * c.revenue; });
      // Fixed assets: only grow once sales pass full-capacity sales (base sales / capacity used).
      var fullCap = base.revenue / Math.max(a.capUtil, 0.01);
      c.nfa = Math.max(B.nfa, B.nfa / fullCap * c.revenue);
      ['relRec', 'rou', 'otherLTA', 'relPay', 'lease', 'debt', 'otherLTL'].forEach(function (k) { c[k] = prev[k]; });
      c.equity = prev.equity + c.addRE;
      c.CA = c.cash + c.ar + c.relRec + c.inv + c.otherCA;
      c.TA = c.CA + c.nfa + c.rou + c.otherLTA;
      c.liabNoEFN = c.ap + c.accrued + c.defRev + c.relPay + c.lease + c.debt + c.otherLTL;
      c.efnCum = c.TA - c.liabNoEFN - c.equity;   // the plug
      c.efn = c.efnCum - prev.efnCum;             // new financing needed this year
      c.TLE = c.liabNoEFN + c.efnCum + c.equity;
      // EFN decomposition (textbook AFN): required asset growth - spontaneous liabilities - retained earnings.
      c.dAssets = c.TA - (prev.TA !== undefined ? prev.TA : B.TA);
      c.dSpontL = (c.ap + c.accrued + c.defRev) - (prev.ap + prev.accrued + prev.defRev);
      // Cash flow (indirect).
      c.cfo = c.ni + c.da - (c.ar - prev.ar) - (c.inv - prev.inv) - (c.otherCA - prev.otherCA) + (c.ap - prev.ap) + (c.accrued - prev.accrued) + (c.defRev - prev.defRev);
      c.capex = c.nfa - prev.nfa + c.da;
      c.cfi = -c.capex;
      c.cff = c.efn - c.dist;
      c.netCash = c.cfo + c.cfi + c.cff;
      c.dCash = c.cash - prev.cash;
      cols.push(c);
      prev = c;
    }
    return cols;
  }

  /* ---------- Working capital ---------- */
  function wcRatios(base) {
    var B = base.bs, S = base.revenue, C = base.cogs;
    var clAdj = B.CL - B.clDebtLease;
    return {
      dso: B.ar / (S / 365), dsoAll: (B.ar + B.relRec) / (S / 365),
      dio: B.inv / (C / 365), dpo: B.ap / (C / 365),
      ccc: B.inv / (C / 365) + B.ar / (S / 365) - B.ap / (C / 365),
      invTurn: C / B.inv, arTurn: S / B.ar, apTurn: C / B.ap,
      current: B.CA / B.CL, quick: (B.CA - B.inv) / B.CL, cashRatio: B.cash / B.CL,
      currentAdj: B.CA / clAdj, quickAdj: (B.CA - B.inv) / clAdj, clAdj: clAdj,
      nwc: B.CA - B.CL, nwcAdj: B.CA - clAdj, opNWC: B.ar + B.inv + B.otherCA - B.ap - B.accrued - B.defRev
    };
  }

  function peerRatios(peer) {
    var s = peer.series, i = 0;
    var cogsYear = i, cogs = s.cogs[i], estimated = false;
    if (cogs === null || cogs === undefined) {
      for (var k = 1; k < peer.years.length; k++) if (s.cogs[k]) { cogs = s.cogs[k] / s.revenue[k] * s.revenue[i]; cogsYear = k; estimated = true; break; }
    }
    var S = s.revenue[i];
    var dso = s.ar[i] / (S / 365), dio = cogs ? s.inv[i] / (cogs / 365) : null, dpo = cogs ? s.ap[i] / (cogs / 365) : null;
    return {
      year: peer.years[i], cogsEstimated: estimated, cogsFrom: peer.years[cogsYear],
      dso: dso, dio: dio, dpo: dpo, ccc: dio !== null ? dio + dso - dpo : null,
      invTurn: cogs ? cogs / s.inv[i] : null, arTurn: S / s.ar[i], apTurn: cogs ? cogs / s.ap[i] : null,
      current: s.ca[i] / s.cl[i], quick: (s.ca[i] - s.inv[i]) / s.cl[i], cashRatio: s.cash[i] / s.cl[i]
    };
  }

  function monthlyTrend(parsed) {
    return parsed.bs.periods.map(function (p) {
      var b = p.buckets;
      return { label: p.label, cash: b.cash, ar: b.ar, inv: b.inv, ap: b.ap, ca: p.totals.CA, cl: p.totals.CL };
    });
  }

  function fmtM(v) { return (v < 0 ? '-' : '') + '$' + (Math.abs(v) / 1e6).toFixed(2) + 'M'; }

  global.CCModel = {
    DEFAULT_PEER: DEFAULT_PEER, MARKET: MARKET, buildBase: buildBase, wacc: wacc, peerWacc: peerWacc,
    defaultAssumptions: defaultAssumptions, forecast: forecast, wcRatios: wcRatios, peerRatios: peerRatios, monthlyTrend: monthlyTrend
  };
})(window);
