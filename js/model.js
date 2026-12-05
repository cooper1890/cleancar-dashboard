/* Financial model for one CleanCar site: cost of capital, three-statement forecast with an EFN plug,
   cash flow statement and free cash flow, and short-term asset management. Pure functions of the parsed
   workbook and the assumptions on screen. */
(function (global) {
  'use strict';

  /* Market inputs (all editable on screen). Sources are listed in README.md and on the Cost of capital tab. */
  var MARKET = {
    rf: 0.0493, rfNote: '10-year US Treasury yield, close Nov 30, 2026 (U.S. Treasury par yield curve)',
    mrp: 0.055, mrpNote: 'Within the 5% to 6% range used by Kroll and Damodaran for the US equity premium',
    tax: 0.25, taxNote: '21% federal + about 4.5% Utah. The site is held in LLCs (pass-through), so this is the owners’ rate',
    comps: [
      { name: 'Mister Car Wash (MCW)', beta: 1.29, debt: 1750, equity: 2340, on: true,
        note: 'Pure-play car wash. 5-year beta from stockanalysis.com; debt $1.75B and equity $2.34B at its last trade before going private in 2026.' },
      { name: 'Driven Brands (DRVN)', beta: 0.96, debt: 2220, equity: 1940, on: false,
        note: 'Auto services (Take 5 oil change); sold most US car washes in 2025, so a cross-check only. stockanalysis.com, Oct 23, 2026.' }
    ],
    evMultiple: 10
  };

  /* Peer benchmark for working capital: Mister Car Wash FY2025, $ millions, from "MCW Financials and Ratios.xlsx".
     FY2025 cost of revenue is blank in that file, so the FY2024 ratio of cost to revenue is applied. */
  var DEFAULT_PEER = { name: 'Mister Car Wash (MCW) FY2025, built in', year: 2025,
    revenue: 1051.73, cogs: 1051.73 * (290.71 / 994.73), ar: 0.64, inv: 5.49, ap: 27.82 };

  function sum(a) { return a.reduce(function (s, x) { return s + (x || 0); }, 0); }
  function div(a, b) { return b ? a / b : null; }

  /* ---------------- Base: two historical years from the workbook ---------------- */
  function buildBase(p) {
    var L = p.is.lines, warn = [], notes = [];
    function find(re, sec) {
      for (var i = 0; i < L.length; i++) if (L[i].has && re.test(L[i].name) && (!sec || L[i].section === sec)) return L[i].vals.slice();
      return null;
    }
    function leaves(test) {
      var out = [0, 0];
      L.forEach(function (l) { if (!l.total && l.has && test(l)) { out[0] += l.vals[0]; out[1] += l.vals[1]; } });
      return out;
    }
    function or(a, b) { return a || b; }
    var years = p.is.cols.map(function (c) { return c.fy; });
    var rev = or(find(/^total income$/), find(/^total revenues?$/));
    var cogs = find(/^total cost of (sales|goods sold|revenue)$/) || [0, 0];
    var opex = find(/^total operating expenses$/) || [0, 0];
    var ga = find(/^total general and administrative$/) || [0, 0];
    var ni = find(/^net income$/);
    var netOrd = find(/^net ordinary income$/);
    if (!rev || !ni) throw new Error('The income statement is missing a "Total - Income" or "Net Income" row.');
    var interest = find(/^total interest expense$/) || leaves(function (l) { return /interest/.test(l.name) && l.section === 'otherexp'; });
    var extinguish = leaves(function (l) { return /extinguish/.test(l.name); });
    var daGA = leaves(function (l) { return /depreciation|amortization/.test(l.name) && l.section !== 'otherexp'; });
    var daOther = leaves(function (l) { return /depreciation|amortization/.test(l.name) && l.section === 'otherexp'; });
    var tax = leaves(function (l) { return /income tax/.test(l.name); });
    var cars = find(/car count/, 'stat'), passes = find(/unlimited passes/, 'stat');
    var member = leaves(function (l) { return l.section === 'income' && /unlimited/.test(l.name); });
    var fleet = find(/^total fleet revenue$/) || leaves(function (l) { return l.section === 'income' && /fleet|dealership/.test(l.name); });
    var labor = find(/^total labor$/) || [0, 0], chem = find(/^total chemicals$/) || [0, 0];

    var counts = p.counts ? p.counts.months : [];
    function fyCounts(fy) { var m = counts.filter(function (x) { return x.fy === fy; }); return m.length ? m : null; }
    var H = years.map(function (fy, k) {
      var m = fyCounts(fy);
      var c = cars ? cars[k] : (m ? sum(m.map(function (x) { return x.cars; })) : null);
      var ps = passes ? passes[k] : (m ? sum(m.map(function (x) { return x.passes; })) / m.length : null);
      var coCars = m && m[0].coCars !== null ? sum(m.map(function (x) { return x.coCars; })) : null;
      var da = daGA[k] + daOther[k];
      var ebit = ni[k] + interest[k] + tax[k];
      var gp = rev[k] - cogs[k];
      var nOrd = netOrd ? netOrd[k] : gp - opex[k] - ga[k];
      var otherNet = ni[k] - nOrd + interest[k] + tax[k] + daOther[k]; // other income/expense excluding interest, D&A and tax
      return {
        fy: fy, revenue: rev[k], cogs: cogs[k], gp: gp, opex: opex[k], fourWall: gp - opex[k], ga: ga[k], gaExDA: ga[k] - daGA[k],
        otherNet: otherNet, ebitda: ebit + da, da: da, ebit: ebit, interest: interest[k], interestRecurring: interest[k] - extinguish[k],
        tax: tax[k], ni: ni[k], cars: c, passes: ps, coCars: coCars, carShare: coCars ? c / coCars : null,
        member: member[k], other: rev[k] - member[k], fleet: fleet[k], labor: labor[k], chem: chem[k],
        revPerCar: div(rev[k], c), cogsPerCar: div(cogs[k], c), laborPerCar: div(labor[k], c), chemPerCar: div(chem[k], c),
        arpu: ps ? member[k] / ps / 12 : null, passesPer100: c ? ps / (c / 12) * 100 : null
      };
    });
    var chk = H.map(function (h) { return Math.abs(h.revenue - h.cogs - h.opex - h.gaExDA + h.otherNet - h.ebitda); });
    if (chk.some(function (x) { return x > 2; })) warn.push('Income statement subtotals do not add up to net income (gap ' + Math.round(Math.max.apply(null, chk)).toLocaleString() + ').');

    // Balance sheet
    var BS = p.bs.periods.map(function (q, k) {
      var l = q.lines, g = function (key) { return l[key] || 0; };
      var b = {
        fy: p.bs.cols[k].fy, label: p.bs.cols[k].label,
        cash: g('cash'), ar: g('ar'), inv: g('inv'), prepaid: g('prepaid'),
        land: g('land'), bldg: g('bldg'), equip: g('equip'), accDep: g('accDep'),
        rou: g('rou'), deposits: g('deposits'), otherA: q.other.assets,
        ap: g('ap'), cc: g('cc'), accrued: g('accrued'), defRev: g('defRev'), lease: g('lease'), debt: g('debt'), otherL: q.other.liab,
        owners: g('owners'), re: g('re'), homeOffice: g('homeOffice'), otherE: q.other.equity, totals: q.totals
      };
      b.tca = b.cash + b.ar + b.inv + b.prepaid;
      b.gppe = b.land + b.bldg + b.equip;
      b.nppe = b.gppe + b.accDep;
      b.otherLTA = b.rou + b.deposits + b.otherA;
      b.ta = b.tca + b.nppe + b.otherLTA;
      b.tl = b.ap + b.cc + b.accrued + b.defRev + b.lease + b.debt + b.otherL;
      b.te = b.owners + b.re + b.homeOffice + b.otherE;
      b.tle = b.tl + b.te;
      b.gap = b.ta - b.tle;
      if (q.totals.ta !== undefined && Math.abs(q.totals.ta - b.ta) > 2) warn.push('Balance sheet ' + b.label + ': lines add to ' + Math.round(b.ta).toLocaleString() + ' but TOTAL ASSETS shows ' + Math.round(q.totals.ta).toLocaleString() + '.');
      if (Math.abs(b.gap) > 2) warn.push('Balance sheet ' + b.label + ' does not balance (assets minus liabilities & equity = ' + Math.round(b.gap).toLocaleString() + '). The difference is carried in equity.');
      b.nwcOp = b.ar + b.inv + b.prepaid - b.ap - b.cc - b.accrued - b.defRev;
      return b;
    });
    if (p.bs.unknown.length) notes.push('Balance sheet lines not recognized by name and grouped as "other": ' + p.bs.unknown.join('; ') + '.');
    if (BS[0].fy !== years[0] || BS[1].fy !== years[1]) warn.push('Balance sheet dates (FY' + BS[0].fy + ', FY' + BS[1].fy + ') do not match the income statement years (FY' + years.join(', FY') + ').');

    // Site-coded vs allocated detail from the hidden GL tabs
    var site = null;
    if (p.dataBS) {
      var bl = p.dataBS.byLine, g2 = function (name, k) { var e = bl[name]; return e ? e.site[k] : null; };
      site = [0, 1].map(function (k) {
        var ap = g2('accounts payable', k), inv = g2('inventory & site supplies', k);
        return { ap: ap === null ? null : -ap, inv: inv, cc: g2('credit cards payable', k) === null ? null : -g2('credit cards payable', k) };
      });
    }
    var pl = p.dataPL ? { siteNI: p.dataPL.site.map(function (x) { return -x; }), allocNI: p.dataPL.alloc.map(function (x) { return -x; }), allocBy: p.dataPL.allocBy } : null;
    if (pl && Math.abs(pl.siteNI[1] + pl.allocNI[1] - H[1].ni) > 5) notes.push('Data_PL site + allocated amounts (' + Math.round(pl.siteNI[1] + pl.allocNI[1]).toLocaleString() + ') differ from the income statement net income.');

    if (BS[1].ap < 0) notes.push('Reported accounts payable is a debit balance (' + Math.round(BS[1].ap).toLocaleString() + ') because the allocated company AP pool carries a debit balance. Site-coded AP from Data_BS is shown alongside it.');
    if (BS[1].te < 0) notes.push('Site equity is negative (' + Math.round(BS[1].te).toLocaleString() + '): allocated debt exceeds the site’s net assets, so book capital-structure weights are not meaningful.');
    if (H[1].da > 5 * Math.max(1, H[0].da)) notes.push('Depreciation jumps from ' + Math.round(H[0].da).toLocaleString() + ' to ' + Math.round(H[1].da).toLocaleString() + '. The current year is used as the run-rate.');
    if (Math.abs(H[0].otherNet) > 0.05 * H[0].revenue) notes.push('Prior year includes ' + Math.round(-H[0].otherNet).toLocaleString() + ' of non-recurring other expense (rent before the property was owned, loss on asset sales). The forecast leaves these out by default.');

    return { title: p.title, subtitle: p.subtitle, years: years, H: H, BS: BS, site: site, pl: pl, counts: counts,
      bsShare: p.alloc ? p.alloc.bsShare : {}, warnings: warn.concat(p.warnings || []), notes: notes, sheets: p.sheets };
  }

  /* ---------------- Historical cash flow (derived from two balance sheets + income statement) ---------------- */
  function histCashFlow(b) {
    var P = b.BS[0], C = b.BS[1], h = b.H[1];
    var dWC = -((C.ar - P.ar) + (C.inv - P.inv) + (C.prepaid - P.prepaid)) + ((C.ap - P.ap) + (C.cc - P.cc) + (C.accrued - P.accrued) + (C.defRev - P.defRev));
    var cfo = h.ni + h.da + dWC;
    var capex = (C.nppe - P.nppe) + h.da;
    var cfi = -capex - (C.otherLTA - P.otherLTA);
    var dDebt = C.debt - P.debt, dLease = C.lease - P.lease, dOwners = C.owners - P.owners, dHO = C.homeOffice - P.homeOffice;
    var allocEq = (C.re - P.re) - h.ni + (C.otherE - P.otherE) + (C.otherL - P.otherL);
    var cff = dDebt + dLease + dOwners + dHO + allocEq;
    var dCA = -((C.ar - P.ar) + (C.inv - P.inv) + (C.prepaid - P.prepaid));
    return { ni: h.ni, da: h.da, dWC: dWC, dCA: dCA, dCL: dWC - dCA, cfo: cfo, capex: capex, cfi: cfi, dDebt: dDebt, dLease: dLease, dOwners: dOwners, dHO: dHO, allocEq: allocEq,
      cff: cff, net: cfo + cfi + cff, dCash: C.cash - P.cash,
      fcf: h.ebit * (h.ebit > 0 ? 1 - MARKET.tax : 1) + h.da - capex + dWC };
  }

  /* ---------------- Forecast defaults ---------------- */
  function defaultAssumptions(b) {
    var P = b.H[0], C = b.H[1], B0 = b.BS[0], B = b.BS[1], R = C.revenue;
    function g(a, z) { return a && z !== null && a !== null ? z / a - 1 : 0; }
    var capex = Math.max(0, (B.nppe - B0.nppe) + C.da);
    return {
      years: 3,
      carGrowth: g(P.cars, C.cars), passGrowth: g(P.passes, C.passes), arpuChange: g(P.arpu, C.arpu), otherGrowth: g(P.other, C.other),
      cogsPerCar: C.cogsPerCar || C.cogs / R, opexPct: C.opex / R, gaPct: C.gaExDA / R, includeOther: false,
      daRate: B0.nppe ? C.da / B0.nppe : 0.05, capexPct: capex / R,
      intRate: div(C.interestRecurring, (B0.debt + B.debt) / 2) || 0.08, efnInterest: true, entityTax: 0, payout: 0, debtChange: 0,
      cashPct: B.cash / R, prepaidPct: B.prepaid / R, ccPct: B.cc / R, accruedPct: B.accrued / R, defRevPct: B.defRev / R,
      dso: B.ar / R * 365, dio: C.cogs ? B.inv / C.cogs * 365 : 0, dpo: C.cogs ? B.ap / C.cogs * 365 : 0
    };
  }

  /* ---------------- Three-statement forecast with EFN plug ---------------- */
  function forecast(b, fa, waccTax) {
    var C = b.H[1], B = b.BS[1];
    var prev = { fy: C.fy, cars: C.cars || 0, passes: C.passes || 0, arpu: C.arpu || 0, other: C.other, member: C.member,
      cash: B.cash, ar: B.ar, inv: B.inv, prepaid: B.prepaid, nppe: B.nppe, otherLTA: B.otherLTA,
      ap: B.ap, cc: B.cc, accrued: B.accrued, defRev: B.defRev, lease: B.lease, debt: B.debt, otherL: B.otherL,
      owners: B.owners, re: B.re, homeOffice: B.homeOffice, otherE: B.otherE, efnCum: 0, revenue: C.revenue };
    var out = [];
    var hasDrivers = C.cars && C.passes && C.arpu;
    for (var t = 0; t < fa.years; t++) {
      var x = { fy: prev.fy + 1 };
      if (hasDrivers) {
        x.cars = prev.cars * (1 + fa.carGrowth); x.passes = prev.passes * (1 + fa.passGrowth); x.arpu = prev.arpu * (1 + fa.arpuChange);
        x.member = x.passes * x.arpu * 12;
      } else { x.cars = null; x.passes = null; x.arpu = null; x.member = prev.member * (1 + fa.passGrowth); }
      x.other = prev.other * (1 + fa.otherGrowth);
      x.revenue = x.member + x.other;
      x.growth = x.revenue / prev.revenue - 1;
      x.cogs = x.cars ? x.cars * fa.cogsPerCar : x.revenue * fa.cogsPerCar;
      x.gp = x.revenue - x.cogs;
      x.opex = x.revenue * fa.opexPct;
      x.fourWall = x.gp - x.opex;
      x.ga = x.revenue * fa.gaPct;
      x.otherNet = fa.includeOther ? C.otherNet : 0;
      x.ebitda = x.fourWall - x.ga + x.otherNet;
      x.da = fa.daRate * prev.nppe;
      x.ebit = x.ebitda - x.da;
      x.interest = fa.intRate * prev.debt + (fa.efnInterest ? fa.intRate * prev.efnCum : 0);
      x.ebt = x.ebit - x.interest;
      x.tax = Math.max(0, x.ebt) * fa.entityTax;
      x.ni = x.ebt - x.tax;
      x.dist = x.ni > 0 ? x.ni * fa.payout : 0;
      // Balance sheet
      x.cash = x.revenue * fa.cashPct; x.ar = fa.dso * x.revenue / 365; x.inv = fa.dio * x.cogs / 365; x.prepaid = x.revenue * fa.prepaidPct;
      x.tca = x.cash + x.ar + x.inv + x.prepaid;
      x.capex = x.revenue * fa.capexPct;
      x.nppe = prev.nppe + x.capex - x.da;
      x.otherLTA = prev.otherLTA;
      x.ta = x.tca + x.nppe + x.otherLTA;
      x.ap = fa.dpo * x.cogs / 365; x.cc = x.revenue * fa.ccPct; x.accrued = x.revenue * fa.accruedPct; x.defRev = x.revenue * fa.defRevPct;
      x.lease = prev.lease; x.otherL = prev.otherL; x.debt = prev.debt + fa.debtChange;
      x.owners = prev.owners; x.homeOffice = prev.homeOffice; x.otherE = prev.otherE; x.re = prev.re + x.ni - x.dist;
      x.te = x.owners + x.re + x.homeOffice + x.otherE;
      x.tlPre = x.ap + x.cc + x.accrued + x.defRev + x.lease + x.debt + x.otherL;
      x.efnCum = x.ta - x.tlPre - x.te;          // the plug: cumulative external funds needed
      x.efn = x.efnCum - prev.efnCum;            // new funds needed this year
      x.tl = x.tlPre + x.efnCum; x.tle = x.tl + x.te;
      // Cash flow statement (indirect)
      x.dAR = x.ar - prev.ar; x.dInv = x.inv - prev.inv; x.dPre = x.prepaid - prev.prepaid;
      x.dAP = x.ap - prev.ap; x.dCC = x.cc - prev.cc; x.dAcc = x.accrued - prev.accrued; x.dDef = x.defRev - prev.defRev;
      x.dWC = -(x.dAR + x.dInv + x.dPre) + (x.dAP + x.dCC + x.dAcc + x.dDef);
      x.cfo = x.ni + x.da + x.dWC;
      x.cfi = -x.capex;
      x.cff = fa.debtChange + x.efn - x.dist;
      x.netCash = x.cfo + x.cfi + x.cff; x.dCash = x.cash - prev.cash;
      // Free cash flow to the firm: NOPAT + D&A - capex - increase in operating working capital
      x.nopat = x.ebit > 0 ? x.ebit * (1 - waccTax) : x.ebit;
      x.fcf = x.nopat + x.da - x.capex + x.dWC;
      x.revPerCar = x.cars ? x.revenue / x.cars : null;
      out.push(x); prev = x;
    }
    return out;
  }

  /* ---------------- Cost of capital ---------------- */
  function ytm(price, coupon, years, freq) {
    // Yield to maturity of a bond/loan priced at `price` per 100 of par. Solved by bisection.
    freq = freq || 1;
    var n = Math.max(1, Math.round(years * freq)), c = 100 * coupon / freq;
    function pv(y) { var r = y / freq, s = 0; for (var i = 1; i <= n; i++) s += c / Math.pow(1 + r, i); return s + 100 / Math.pow(1 + r, n); }
    var lo = -0.5, hi = 1.5;
    for (var k = 0; k < 200; k++) { var mid = (lo + hi) / 2; if (pv(mid) > price) lo = mid; else hi = mid; }
    return (lo + hi) / 2;
  }
  function wacc(wa, b) {
    var t = wa.tax;
    var comps = wa.comps.map(function (c) {
      var de = c.equity ? c.debt / c.equity : 0;
      return { name: c.name, on: c.on, beta: c.beta, de: de, wd: c.debt / (c.debt + c.equity), betaU: c.beta / (1 + (1 - t) * de) };
    });
    var used = comps.filter(function (c) { return c.on; });
    if (!used.length) used = comps.slice(0, 1);
    var betaU = sum(used.map(function (c) { return c.betaU; })) / used.length;
    var peerWd = sum(used.map(function (c) { return c.wd; })) / used.length;
    var wD = wa.wdMethod === 'custom' ? wa.wdCustom : peerWd;
    var de = wD / (1 - wD);
    var betaL = betaU * (1 + (1 - t) * de);
    var rE = wa.rf + betaL * wa.mrp + wa.sizePrem;
    var rD = ytm(wa.price, wa.coupon, wa.maturity, wa.freq);
    var w = wD * rD * (1 - t) + (1 - wD) * rE;
    var B = b.BS[1], C = b.H[1];
    var ev = C.ebitda * wa.evMultiple;
    return { comps: comps, betaU: betaU, peerWd: peerWd, wD: wD, wE: 1 - wD, de: de, betaL: betaL, rE: rE, rD: rD, rDat: rD * (1 - t), wacc: w,
      bookDebt: B.debt, bookEquity: B.te, bookWd: B.te > 0 ? B.debt / (B.debt + B.te) : null,
      ev: ev, impliedEquity: ev - B.debt, mktWd: ev > B.debt && ev > 0 ? B.debt / ev : null,
      fourWallReturn: div(C.fourWall, B.nppe), roic: div(C.ebit > 0 ? C.ebit * (1 - t) : C.ebit, B.nppe + B.nwcOp + B.otherLTA),
      effRate: div(C.interestRecurring, (b.BS[0].debt + B.debt) / 2) };
  }

  /* ---------------- Short-term asset management ---------------- */
  function peerRatios(peer) {
    var p = peer || DEFAULT_PEER;
    var dso = p.ar / p.revenue * 365, dio = p.inv / p.cogs * 365, dpo = p.ap / p.cogs * 365;
    return { name: p.name, dso: dso, dio: dio, dpo: dpo, ccc: dso + dio - dpo };
  }
  function wcRatios(b) {
    return [0, 1].map(function (k) {
      var h = b.H[k], s = b.BS[k], site = b.site ? b.site[k] : null;
      var dso = s.ar / h.revenue * 365, dio = s.inv / h.cogs * 365, dpo = s.ap / h.cogs * 365;
      var dpoSite = site && site.ap !== null ? site.ap / h.cogs * 365 : null;
      return { fy: h.fy, dso: dso, dio: dio, dpo: dpo, ccc: dso + dio - dpo, dpoSite: dpoSite, cccSite: dpoSite !== null ? dso + dio - dpoSite : null,
        defRevDays: s.defRev / h.revenue * 365, dailySales: h.revenue / 365, dailyCogs: h.cogs / 365,
        current: (s.tca) / (s.ap + s.cc + s.accrued + s.defRev), nwcOp: s.nwcOp, apSite: site ? site.ap : null };
    });
  }
  function wcTargets(r, t, k) {
    var cDSO = (r.dso - t.dso) * r.dailySales, cDIO = (r.dio - t.dio) * r.dailyCogs;
    var dpoNow = t.dpoBasis === 'site' && r.dpoSite !== null ? r.dpoSite : r.dpo;
    var cDPO = (t.dpo - dpoNow) * r.dailyCogs;
    var total = cDSO + cDIO + cDPO;
    return { cDSO: cDSO, cDIO: cDIO, cDPO: cDPO, total: total, annual: total * k, dpoNow: dpoNow,
      cccNow: r.dso + r.dio - dpoNow, cccTarget: t.dso + t.dio - t.dpo };
  }
  function creditPolicy(cp, k) {
    var newSales = cp.sales * (1 + cp.lift);
    var arOld = cp.sales * cp.curDays / 365, arNew = newSales * cp.newDays / 365;
    var dAR = arNew - arOld;
    var contrib = cp.sales * cp.lift * (1 - cp.vcr);
    var carrying = dAR * cp.vcr * k;
    var bad = newSales * cp.badNew - cp.sales * cp.badOld;
    var disc = newSales * cp.discTake * cp.disc;
    return { newSales: newSales, arOld: arOld, arNew: arNew, dAR: dAR, contrib: contrib, carrying: carrying, bad: bad, disc: disc,
      net: contrib - carrying - bad - disc };
  }

  global.CCModel = { MARKET: MARKET, DEFAULT_PEER: DEFAULT_PEER, buildBase: buildBase, histCashFlow: histCashFlow, defaultAssumptions: defaultAssumptions,
    forecast: forecast, ytm: ytm, wacc: wacc, peerRatios: peerRatios, wcRatios: wcRatios, wcTargets: wcTargets, creditPolicy: creditPolicy };
})(typeof window !== 'undefined' ? window : globalThis);
