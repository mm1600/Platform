/* Module: Layer 2 · Concentration & risk — how concentrated the selected platform is by name, sponsor, sector, country,
 * rating, currency and maturity, read against ILLUSTRATIVE thresholds (js/calc/aum.js §1) (never mandate limits).
 *
 * Scope.concentration holds the pure helpers. Nothing here touches the DOM at load time, so tests/concentration.tests.js
 * runs them in Node:
 *   hhi(values) · effectiveN(hhiOrValues) · groupShares(rows, keyFn, valueFn) · paretoCumulative(items, total)
 *   addMonths(date, n) · maturityLadder(rows, reportingDate, opts) · thresholds(res) · metrics(res) · baseCurrency(res)
 * The page registers only where Scope.registerModule exists (the app shell). Clicking a chart adds a global filter
 * (Scope.filters) so every page follows the selection. Amounts are in the display currency, in millions. */
(function (global) {
  'use strict';
  const Scope = global.Scope || (global.Scope = {});
  const isNum = (x) => typeof x === 'number' && isFinite(x);
  const toNum = (v) => (Scope.util && Scope.util.toNumber ? Scope.util.toNumber(v) : typeof v === 'number' ? v : parseFloat(v));
  const BLANK = '(blank)';
  const expo = (r) => (r && isNum(r.exposure_m) ? r.exposure_m : 0);
  const sumOf = (arr, f) => arr.reduce((s, x) => s + f(x), 0);

  const CX = (Scope.concentration = {});
  CX.BLANK = BLANK;

  // ======================================================================
  // Pure helpers
  // ======================================================================

  /** Herfindahl–Hirschman index Σ share² (0 … 1) of a list of amounts. Non-numeric and non-positive amounts are ignored; NaN when none remain. */
  CX.hhi = function (values) {
    const v = (values || []).filter((x) => isNum(x) && x > 0);
    const t = sumOf(v, (x) => x);
    if (!(t > 0)) return NaN;
    return sumOf(v, (x) => (x / t) * (x / t));
  };

  /** Effective number of names = 1 / HHI. Accepts an HHI (number) or a list of amounts; NaN when undefined. */
  CX.effectiveN = function (x) {
    const h = Array.isArray(x) ? CX.hhi(x) : x;
    return isNum(h) && h > 0 ? 1 / h : NaN;
  };

  /** Group rows by a key → [{ label, value, share, count }], largest first. Blank keys read "(blank)"; rows with a non-numeric value are skipped. */
  CX.groupShares = function (rows, keyFn, valueFn) {
    valueFn = valueFn || expo;
    const m = new Map();
    let total = 0;
    for (const r of rows || []) {
      const v = valueFn(r);
      if (!isNum(v)) continue;
      const k0 = keyFn(r), k = k0 === '' || k0 === null || k0 === undefined ? BLANK : String(k0);
      if (!m.has(k)) m.set(k, { label: k, value: 0, count: 0 });
      const g = m.get(k); g.value += v; g.count++; total += v;
    }
    return Array.from(m.values()).map((g) => Object.assign(g, { share: total ? g.value / total : NaN }))
      .sort((a, b) => b.value - a.value || a.label.localeCompare(b.label));
  };

  /**
   * Shares of exposure by a position-level key (currency, fixed_floating): each row's exposure shared out by its split
   * (rows.split, built position by position by the calculation), so a multi-currency or mixed-rate asset counts in each
   * part, as on the AUM page; a row with no split counts whole under its own value. → [{ label, value, share, count }]
   */
  CX.splitShares = function (rows, key, valueFn) {
    valueFn = valueFn || expo;
    const m = new Map(); let total = 0;
    const put = (k0, v) => { const k = k0 === '' || k0 === null || k0 === undefined ? BLANK : String(k0); if (!m.has(k)) m.set(k, { label: k, value: 0, count: 0, seen: new Set() }); const g = m.get(k); g.value += v; total += v; };
    for (const r of rows || []) {
      const v = valueFn(r); if (!isNum(v)) continue;
      const sp = r.split && r.split[key], parts = sp ? Object.entries(sp).filter(([, x]) => isNum(x) && x) : [], t = parts.reduce((a, [, x]) => a + x, 0);
      if (parts.length && t > 0) for (const [k, x] of parts) { put(k, v * x / t); m.get(k === '' ? BLANK : k).seen.add(r.code); }
      else { put(r[key], v); m.get(r[key] === '' || r[key] === null || r[key] === undefined ? BLANK : String(r[key])).seen.add(r.code); }
    }
    return Array.from(m.values()).map((g) => ({ label: g.label, value: g.value, count: g.seen.size, share: total ? g.value / total : NaN }))
      .sort((a, b) => b.value - a.value || a.label.localeCompare(b.label));
  };

  /** Rank items { value } largest first and add rank, share of total and cumulative share. `total` defaults to Σ values (pass the book total for a top-N cut). */
  CX.paretoCumulative = function (items, total) {
    const list = (items || []).filter((x) => x && isNum(x.value)).slice().sort((a, b) => b.value - a.value);
    const t = isNum(total) && total > 0 ? total : sumOf(list, (x) => x.value);
    let cum = 0;
    return list.map((x, i) => { cum += x.value; return Object.assign({}, x, { rank: i + 1, share: t ? x.value / t : NaN, cumShare: t ? cum / t : NaN }); });
  };

  /** Add n calendar months to a UTC date, clamping to the month end (31 Jan + 1 month = 28/29 Feb). */
  CX.addMonths = function (d, n) {
    if (!(d instanceof Date) || isNaN(d)) return null;
    const y = d.getUTCFullYear(), m = d.getUTCMonth() + n;
    const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    return new Date(Date.UTC(y, m, Math.min(d.getUTCDate(), last)));
  };

  CX.WINDOWS = [12, 24, 36];
  CX.MAX_LADDER_YEARS = 80; // guard against a stray date stretching the ladder; older years fold into the first bar

  /**
   * Maturity ladder: exposure maturing per calendar year of maturity_date, plus "maturing within n months" windows.
   * Years run continuously from the reporting year (or the earliest maturity, if earlier) to the last maturity, so empty
   * years show as gaps. Rows without a maturity date go to `unknown`. A window counts every dated row maturing on or
   * before reportingDate + n months, including any already past due on the reporting date.
   * opts: { value(row) → amount (default exposure_m), windows: [months] }
   * → { years:[{ label, year, value, count, share, cumShare }], unknown:{ value, count, share }, within:{ n:{ months, until, value, count, share } }, total }
   */
  CX.maturityLadder = function (rows, reportingDate, opts) {
    opts = opts || {};
    const valueFn = opts.value || expo;
    const rd = reportingDate instanceof Date && !isNaN(reportingDate) ? reportingDate : null;
    const byYear = new Map(), unknown = { value: 0, count: 0, share: NaN };
    let total = 0;
    const dated = [];
    for (const r of rows || []) {
      const v = valueFn(r);
      if (!isNum(v)) continue;
      total += v;
      const d = r.maturity_date;
      if (!(d instanceof Date) || isNaN(d)) { unknown.value += v; unknown.count++; continue; }
      dated.push({ d, v });
      const y = d.getUTCFullYear();
      if (!byYear.has(y)) byYear.set(y, { value: 0, count: 0 });
      const b = byYear.get(y); b.value += v; b.count++;
    }
    const years = [];
    const ys = Array.from(byYear.keys());
    if (ys.length) {
      const last = Math.max.apply(null, ys);
      let first = Math.min.apply(null, rd ? ys.concat([rd.getUTCFullYear()]) : ys);
      const floor = last - CX.MAX_LADDER_YEARS;
      let carry = { value: 0, count: 0 };
      if (first < floor) { for (const y of ys) if (y < floor) { carry.value += byYear.get(y).value; carry.count += byYear.get(y).count; } first = floor; }
      let cum = 0;
      for (let y = first; y <= last; y++) {
        const b = byYear.get(y) || { value: 0, count: 0 };
        const value = b.value + (y === first ? carry.value : 0), count = b.count + (y === first ? carry.count : 0);
        cum += value;
        years.push({ label: y === first && carry.count ? y + ' or earlier' : String(y), year: y, value, count, share: total ? value / total : NaN, cumShare: total ? cum / total : NaN });
      }
    }
    unknown.share = total ? unknown.value / total : NaN;
    const within = {};
    for (const n of opts.windows || CX.WINDOWS) {
      const until = rd ? CX.addMonths(rd, n) : null;
      let value = 0, count = 0;
      if (until) for (const x of dated) if (x.d <= until) { value += x.v; count++; }
      within[n] = { months: n, until, value: until ? value : NaN, count, share: until && total ? value / total : NaN };
    }
    return { years, unknown, within, total };
  };

  /** Base currency of the book (js/calc/aum.js §1 baseCurrency), used for the non-base-currency share. */
  CX.baseCurrency = function (res) {
    const c = (res && res.config) || {};
    return c.base_currency || (c.raw && c.raw.base_currency) || 'EUR';
  };

  /** The illustrative thresholds set in js/calc/aum.js §1 (percent values). `field` is the dataset field the worst contributor filters on. */
  CX.THRESHOLDS = [
    { id: 'single_name', key: 'limit_single_name_pct', label: 'Largest asset', field: 'asset_code' },
    { id: 'sponsor', key: 'limit_sponsor_pct', label: 'Largest sponsor', field: 'sponsor' },
    { id: 'sector', key: 'limit_sector_pct', label: 'Largest sector', field: 'sector' },
    { id: 'country', key: 'limit_country_pct', label: 'Largest country', field: 'country' },
    { id: 'sub_ig', key: 'limit_sub_ig_pct', label: 'Sub-IG share', field: 'ig_label' },
    { id: 'non_base_ccy', key: 'limit_non_base_ccy_pct', label: 'Non-base-currency share', field: 'currency' },
  ];

  // largest asset of a row set → contributor { label, code, value, share, filter }
  function topAsset(rows, total, filter) {
    let top = null;
    for (const r of rows) if (!top || expo(r) > expo(top)) top = r;
    if (!top) return null;
    return { label: top.name || top.code, code: top.code, value: expo(top), share: total > 0 ? expo(top) / total : NaN, filter: filter || { field: 'asset_code', value: [top.code] } };
  }

  /**
   * Measure the book against each illustrative threshold set in js/calc/aum.js §1 (limit_*_pct, in percent).
   * Largest sponsor / sector / country ignore blank labels (an unknown sponsor is not one counterparty). Sub-IG is
   * rated sub-investment-grade exposure over all exposure (NR excluded, as in the engine metrics). Non-base currency is
   * exposure whose position currency differs from config base_currency; a multi-currency asset counts as non-base.
   * → [{ id, key, label, field, measured, limit, headroom, utilisation, status:'within'|'above'|'na', worst, illustrative:true }]
   */
  CX.thresholds = function (res) {
    const rows = (res && res.rows) || [];
    const raw = (res && res.config && res.config.raw) || {};
    const total = sumOf(rows, expo);
    const share = (v) => (total > 0 ? v / total : NaN);
    return CX.THRESHOLDS.map((def) => {
      const pctValue = toNum(raw[def.key]);
      const limit = isNum(pctValue) ? pctValue / 100 : NaN;
      let measured = NaN, worst = null;
      if (def.id === 'single_name') {
        worst = topAsset(rows, total);
        measured = worst ? worst.share : NaN;
      } else if (def.id === 'sponsor' || def.id === 'sector' || def.id === 'country') {
        const g = CX.groupShares(rows, (r) => r[def.id]).filter((x) => x.label !== BLANK)[0];
        measured = g ? share(g.value) : total > 0 ? 0 : NaN;
        if (g) worst = { label: g.label, value: g.value, share: share(g.value), filter: { field: def.field, value: [g.label] } };
      } else if (def.id === 'sub_ig') {
        const sub = rows.filter((r) => r.rating_status === 'rated' && r.ig_label === 'SUB IG');
        measured = share(sumOf(sub, expo));
        worst = topAsset(sub, total, { field: 'ig_label', value: ['SUB IG'] });
      } else if (def.id === 'non_base_ccy') {
        const base = CX.baseCurrency(res);
        const nb = CX.splitShares(rows, 'currency').filter((g) => g.label !== base && g.label !== BLANK); // position by position, as the AUM page
        measured = share(sumOf(nb, (g) => g.value));
        const g = nb[0];
        if (g) worst = { label: g.label, value: g.value, share: share(g.value), filter: { field: 'currency', value: [g.label] } };
      }
      const ok = isNum(limit) && isNum(measured);
      return {
        id: def.id, key: def.key, label: def.label, field: def.field, measured, limit,
        headroom: ok ? limit - measured : NaN, utilisation: ok && limit > 0 ? measured / limit : NaN,
        status: !ok ? 'na' : measured > limit + 1e-12 ? 'above' : 'within', worst, illustrative: true,
      };
    });
  };

  /**
   * Headline concentration measures of an engine result (rows with exposure on the selected platform).
   * HHIs are fractions (0 … 1); multiply by 10,000 for index points.
   */
  CX.metrics = function (res) {
    const rows = (res && res.rows) || [];
    const total = sumOf(rows, expo);
    const share = (v) => (total > 0 ? v / total : NaN);
    const sorted = rows.slice().sort((a, b) => expo(b) - expo(a));
    const exps = sorted.map(expo);
    const topShare = (n) => share(sumOf(exps.slice(0, n), (x) => x));
    const sectors = CX.groupShares(rows, (r) => r.sector), countries = CX.groupShares(rows, (r) => r.country);
    const sponsors = CX.groupShares(rows, (r) => r.sponsor).filter((s) => s.label !== BLANK);
    const currencies = CX.splitShares(rows, 'currency'), rates = CX.splitShares(rows, 'fixed_floating'); // position by position, as the AUM page
    const base = CX.baseCurrency(res);
    const where = (f) => sumOf(rows.filter(f), expo);
    const hhiAsset = CX.hhi(exps), hhiSector = CX.hhi(sectors.map((g) => g.value)), hhiCountry = CX.hhi(countries.map((g) => g.value)), hhiSponsor = CX.hhi(sponsors.map((g) => g.value));
    const ladder = CX.maturityLadder(rows, res && res.reportingDate);
    const undrawn = sumOf(rows, (r) => (isNum(r.undrawn_m) ? r.undrawn_m : 0)), drawn = sumOf(rows, (r) => (isNum(r.drawn_m) ? r.drawn_m : 0));
    const big = sorted[0];
    return {
      total, nAssets: rows.length, nPositions: sumOf(rows, (r) => (isNum(r.positions) ? r.positions : 0)), nSponsors: sponsors.length,
      largest: big ? { name: big.name || big.code, code: big.code, value: expo(big), share: share(expo(big)) } : null,
      top5Share: topShare(5), top10Share: topShare(10),
      hhiAsset, effectiveN: CX.effectiveN(hhiAsset),
      hhiSector, effectiveSectors: CX.effectiveN(hhiSector), largestSector: sectors[0] || null,
      hhiCountry, effectiveCountries: CX.effectiveN(hhiCountry), largestCountry: countries[0] || null,
      hhiSponsor, largestSponsor: sponsors[0] || null,
      subIgShare: share(where((r) => r.rating_status === 'rated' && r.ig_label === 'SUB IG')), nrShare: share(where((r) => r.rating_status !== 'rated')),
      floatingShare: share(sumOf(rates.filter((g) => g.label === 'Floating'), (g) => g.value)), fixedShare: share(sumOf(rates.filter((g) => g.label === 'Fixed'), (g) => g.value)),
      baseCurrency: base, nonBaseShare: share(sumOf(currencies.filter((g) => g.label !== base && g.label !== BLANK), (g) => g.value)),
      largestNonBase: currencies.filter((c) => c.label !== base && c.label !== BLANK)[0] || null,
      drawn, drawnShare: share(drawn), undrawn, undrawnShare: share(undrawn),
      maturing: ladder.within, ladder, sectors, countries, sponsors, currencies,
    };
  };

  // ======================================================================
  // Page (browser only)
  // ======================================================================
  // ---------- covenant headroom: the figures behind its charts ----------
  CX.HEADROOM_BANDS = [['Past the level', -Infinity, 0], ['0 to 5%', 0, 0.05], ['5 to 10%', 0.05, 0.1], ['10 to 20%', 0.1, 0.2], ['20 to 50%', 0.2, 0.5], ['Over 50%', 0.5, Infinity]];
  CX.SIZE_BANDS = [['Under 25m', 0, 25], ['25 to 50m', 25, 50], ['50 to 100m', 50, 100], ['100 to 250m', 100, 250], ['Over 250m', 250, Infinity]];
  const bandOf = (bands, v) => { const b = bands.find((x) => v >= x[1] && v < x[2]); return b ? b[0] : ''; };
  /** The ways the headroom charts can split the assets: { id, label, keys(item) → [[group, weight]], order }. */
  CX.HEADROOM_SPLITS = [
    { id: 'asset', label: 'Each asset' },
    { id: 'sector', label: 'Sector', keys: (x) => [[x.sector || BLANK, x.exp]] },
    { id: 'country', label: 'Country', keys: (x) => [[x.country || BLANK, x.exp]] },
    { id: 'rating', label: 'Rating', keys: (x) => [[x.rating || 'NR', x.exp]], rank: (x) => (isNum(x.ratingNum) ? x.ratingNum : 1e9) },
    { id: 'year', label: 'Maturity year', keys: (x) => [[isNum(x.year) ? String(x.year) : 'No maturity', x.exp]], rank: (x) => (isNum(x.year) ? x.year : 1e9) },
    { id: 'size', label: 'Size of exposure', keys: (x) => [[bandOf(CX.SIZE_BANDS, x.exp), x.exp]], order: CX.SIZE_BANDS.map((b) => b[0]) },
    { id: 'band', label: 'Headroom band', keys: (x) => [[bandOf(CX.HEADROOM_BANDS, x.v), x.exp]], order: CX.HEADROOM_BANDS.map((b) => b[0]) },
    { id: 'investor', label: 'Investor (portfolio)', keys: (x) => Object.entries(x.investors || {}).filter(([, m]) => m > 0) }, // an asset counts in each investor holding it, by that investor's amount
  ];
  /**
   * The assets of a headroom result (Scope.engine.ask.covenantHeadroom) as chart items for one level ('lockup' | 'covenant'):
   * [{ code, name, v (headroom as a share of the level), exp, ratio, actual, level, sector, country, rating, ratingNum, year, investors }].
   */
  CX.headroomItems = function (cov, level) {
    const k = level === 'covenant' ? 'toCovenant' : 'toLockup', rk = level === 'covenant' ? 'covenant' : 'lockup';
    // a transaction group whose deals differ ("Mixed") is placed by its largest deal
    const of = (o, f) => { if (o[f] !== 'Mixed' || !Array.isArray(o._members) || !o._members.length) return o[f] || ''; const big = o._members.slice().sort((p, q) => (q.exposure_m || 0) - (p.exposure_m || 0))[0]; return big[f] || ''; };
    return ((cov && cov.rows) || []).filter((r) => isNum(r[k])).map((r) => { const o = r.row || {}, x = r[rk] || {};
      return { code: r.code, name: r.name, v: r[k], exp: r.exposure_m || 0, ratio: x.label || '', actual: x.actual || '', level: x[rk] || '', sector: of(o, 'sector'), country: of(o, 'country'), rating: o.rating || '', ratingNum: o.rating_numeric,
        year: o.maturity_date instanceof Date && !isNaN(o.maturity_date) ? o.maturity_date.getUTCFullYear() : NaN, investors: o.investors || {} }; });
  };
  /**
   * The items split into groups: [{ label, n, exp, weighted, plain, min, codes }], in the split's own order (ratings, years
   * and bands) else tightest first. weighted = Σ headroom × weight ÷ Σ weight (weight = exposure, or the investor's amount).
   */
  CX.headroomGroups = function (items, splitId) {
    const sp = CX.HEADROOM_SPLITS.find((x) => x.id === splitId) || CX.HEADROOM_SPLITS[1], m = new Map();
    if (sp.id === 'asset') return items.slice().sort((a, b) => a.v - b.v).map((x) => ({ label: x.name, n: 1, exp: x.exp, weighted: x.v, plain: x.v, min: x.v, codes: [x.code], item: x }));
    for (const x of items) for (const [g, w] of sp.keys(x)) { if (!m.has(g)) m.set(g, { label: g, n: 0, exp: 0, sw: 0, s: 0, min: Infinity, codes: [], rank: sp.rank ? sp.rank(x) : 0 }); const o = m.get(g); o.n++; o.exp += w; o.sw += x.v * w; o.s += x.v; o.min = Math.min(o.min, x.v); o.codes.push(x.code); if (sp.rank) o.rank = Math.min(o.rank, sp.rank(x)); }
    const out = Array.from(m.values()).map((o) => ({ label: o.label, n: o.n, exp: o.exp, weighted: o.exp ? o.sw / o.exp : o.s / o.n, plain: o.s / o.n, min: o.min, codes: o.codes, rank: o.rank }));
    if (sp.order) return sp.order.map((l) => out.find((o) => o.label === l)).filter(Boolean);
    return out.sort(sp.rank ? (a, b) => a.rank - b.rank : (a, b) => a.weighted - b.weighted);
  };
  const escH = (t) => String(t === null || t === undefined ? '' : t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const toneOf = (v) => (v < 0 ? 'var(--danger)' : v < 0.1 ? 'var(--warning)' : 'var(--success)');
  /** Bars either side of a zero line (headroom) or from zero (amounts and counts). rows: [{ label, value, tip, tone }]; fmt formats the value. */
  function drawBars(body, rows, fmt, signed, onPick) {
    if (!rows.length) { body.innerHTML = '<div class="chart-empty">Nothing to show</div>'; return; }
    const W = Math.max(320, body.clientWidth || 640), rowH = 22, labelW = Math.min(230, Math.max(90, Math.max(...rows.map((r) => String(r.label).length)) * 6.4 + 14)), valW = 64, plot = Math.max(60, W - labelW - valW - 10);
    const lo = signed ? Math.min(0, ...rows.map((r) => r.value)) : 0, hi = Math.max(0, ...rows.map((r) => r.value)) || 1, span = hi - lo || 1, x0 = labelW + ((0 - lo) / span) * plot, H = rows.length * rowH + 8;
    let g = `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" class="chart cx-hr" role="img">`;
    rows.forEach((r, i) => { const y = 4 + i * rowH, w = Math.max(1, (Math.abs(r.value) / span) * plot), x = r.value < 0 ? x0 - w : x0;
      g += `<g class="bar-row cx-hr-row" data-i="${i}"><rect x="0" y="${y}" width="${W}" height="${rowH}" fill="transparent"></rect><text x="${labelW - 8}" y="${y + 14}" text-anchor="end" class="chart-label">${escH(String(r.label).length > 34 ? String(r.label).slice(0, 33) + '…' : r.label)}</text><rect x="${x.toFixed(1)}" y="${y + 3}" width="${w.toFixed(1)}" height="${rowH - 8}" rx="3" fill="${r.tone}" class="bar"></rect><text x="${(r.value < 0 ? x0 + 6 : x0 + w + 6).toFixed(1)}" y="${y + 14}" class="chart-value">${escH(fmt(r.value))}</text></g>`; });
    g += `<line x1="${x0.toFixed(1)}" y1="2" x2="${x0.toFixed(1)}" y2="${H - 2}" class="chart-axis"></line></svg>`;
    body.innerHTML = g; wire(body, '.cx-hr-row', rows, onPick);
  }
  /** One dot per asset: x by `xOf` (a number; `ticks` labels it), y = headroom, area = exposure. */
  function drawDots(body, items, ax, onPick, pctFmt) {
    const pts = items.filter((x) => isNum(ax.x(x)));
    if (!pts.length) { body.innerHTML = '<div class="chart-empty">Nothing to show</div>'; return; }
    const W = Math.max(360, body.clientWidth || 640), H = 340, L = 52, R = 16, T = 12, B = 40;
    const xs = pts.map(ax.x), x0 = Math.min(...xs), x1 = Math.max(...xs), xs0 = x0 === x1 ? x0 - 1 : x0, xs1 = x0 === x1 ? x1 + 1 : x1;
    const cap = 1.5, ys = pts.map((p) => Math.min(p.v, cap)), y0 = Math.min(-0.05, ...ys), y1 = Math.max(0.2, ...ys), eMax = Math.max(...pts.map((p) => p.exp)) || 1;
    const X = (v) => L + ((v - xs0) / (xs1 - xs0)) * (W - L - R), Y = (v) => T + (1 - (v - y0) / (y1 - y0)) * (H - T - B);
    let g = `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" class="chart cx-hr" role="img">`;
    const step = (y1 - y0) > 1 ? 0.25 : (y1 - y0) > 0.5 ? 0.1 : 0.05;
    for (let v = Math.ceil(y0 / step) * step; v <= y1 + 1e-9; v += step) g += `<line x1="${L}" y1="${Y(v).toFixed(1)}" x2="${W - R}" y2="${Y(v).toFixed(1)}" class="${Math.abs(v) < 1e-9 ? 'chart-axis' : 'chart-grid'}"></line><text x="${L - 6}" y="${(Y(v) + 4).toFixed(1)}" text-anchor="end" class="chart-tick">${pctFmt(v)}</text>`;
    for (const t of ax.ticks(xs0, xs1)) g += `<text x="${X(t[0]).toFixed(1)}" y="${H - B + 16}" text-anchor="middle" class="chart-tick">${escH(t[1])}</text>`;
    g += `<text x="${(L + W - R) / 2}" y="${H - 6}" text-anchor="middle" class="chart-tick">${escH(ax.label)}</text>`;
    pts.slice().sort((a, b) => b.exp - a.exp).forEach((p) => { const i = pts.indexOf(p); g += `<circle class="cx-hr-dot" data-i="${i}" cx="${X(ax.x(p)).toFixed(1)}" cy="${Y(Math.min(p.v, cap)).toFixed(1)}" r="${(3.5 + Math.sqrt(p.exp / eMax) * 13).toFixed(1)}" fill="${toneOf(p.v)}" fill-opacity=".55" stroke="${toneOf(p.v)}"></circle>`; });
    body.innerHTML = g + '</svg>'; wire(body, '.cx-hr-dot', pts.map((p) => ({ tip: p.tip, item: p })), onPick);
  }
  function wire(body, sel, rows, onPick) {
    const Ch = Scope.charts;
    body.querySelectorAll(sel).forEach((n) => { const r = rows[+n.getAttribute('data-i')]; if (!r) return;
      n.addEventListener('mousemove', (e) => { if (Ch && Ch.showTip) Ch.showTip(r.tip, e.clientX, e.clientY); }); n.addEventListener('mouseleave', () => { if (Ch && Ch.hideTip) Ch.hideTip(); });
      if (onPick) { n.style.cursor = 'pointer'; n.addEventListener('click', () => onPick(r)); } });
  }

  if (typeof Scope.registerModule !== 'function') return;

  // view state survives re-renders (a chart click adds a global filter, which re-renders the page)
  const VIEW_KEY = 'scope.concentration.view';
  const view = { group: 'sector', rowDim: 'rating', colDim: 'maturity_bucket', measure: 'exposure', mapView: null, selected: null, hrChart: 'bars', hrLevel: 'lockup', hrSplit: 'sector', hrShow: 'weighted', hrX: 'year' };
  let viewLoaded = false;
  // restore the per-viewer layout choices (best effort: storage may be unavailable)
  function loadView() {
    try { const s = JSON.parse(global.localStorage.getItem(VIEW_KEY) || 'null'); if (s && typeof s === 'object') for (const k of ['group', 'rowDim', 'colDim', 'measure', 'mapView', 'hrChart', 'hrLevel', 'hrSplit', 'hrShow', 'hrX']) if (typeof s[k] === 'string') view[k] = s[k]; } catch (e) { /* storage unavailable */ }
  }
  // persist the layout choices (never the selection, which depends on the filters)
  function saveView() {
    try { global.localStorage.setItem(VIEW_KEY, JSON.stringify({ group: view.group, rowDim: view.rowDim, colDim: view.colDim, measure: view.measure, mapView: view.mapView, hrChart: view.hrChart, hrLevel: view.hrLevel, hrSplit: view.hrSplit, hrShow: view.hrShow, hrX: view.hrX })); } catch (e) { /* storage unavailable */ }
  }

  /** Add global filters ({ field, value[] }) shared by every page; without Scope.filters, open the Explorer instead. */
  function addFilters(list) {
    const fs = (list || []).filter((f) => f && f.field);
    if (!fs.length) return;
    if (Scope.filters && typeof Scope.filters.add === 'function') {
      for (const f of fs) Scope.filters.add({ field: f.field, op: 'in', value: (Array.isArray(f.value) ? f.value : [f.value]).map((v) => (v === '' || v === null || v === undefined ? BLANK : String(v))) });
    } else if (Scope.navigate) Scope.navigate('explorer');
  }
  const addFilter = (field, value) => addFilters([{ field, value }]);

  // treemap groupings
  const GROUPINGS = [
    { id: 'sector', label: 'Sector', key: (r) => r.sector },
    { id: 'country', label: 'Country', key: (r) => r.country },
    { id: 'sponsor', label: 'Sponsor', key: (r) => r.sponsor },
    { id: 'rating', label: 'Rating', key: (r) => (r.rating_status === 'rated' ? r.rating : 'NR') },
  ];
  // heatmap dimensions (dataset field ids, so a clicked cell maps straight onto a global filter)
  const HEAT_DIMS = ['rating', 'ig_label', 'maturity_bucket', 'maturity_year', 'sector', 'subsector', 'country', 'region', 'currency', 'fixed_floating', 'sponsor', 'investor_group', 'investor_label', 'watchlist'];

  function render(el, ctx) {
    if (!viewLoaded) { loadView(); viewLoaded = true; }
    const U = Scope.util, F = U.fmt, UI = Scope.ui, h = UI.h, Ch = Scope.charts;
    const res = ctx.result, ccy = res.displayCurrency, rows = res.rows || [];
    const A = (res.config && res.config.attribution_label) || 'Group';
    const mfmt = (v) => F.m(v) + 'm';       // chart labels, display-currency millions
    const cfmt = (v) => F.ccy(v, ccy);      // KPI values, "EUR 1,234.5m"
    const pts = (x) => (isNum(x) ? F.int(x * 10000) : '–'); // HHI in index points
    const M = CX.metrics(res), TH = CX.thresholds(res);
    const thById = {}; TH.forEach((t) => { thById[t.id] = t; });
    const base = M.baseCurrency;
    const draws = []; // { body, fn } chart renderers, re-run on resize

    // ---------- header ----------
    const actions = [h('button', { class: 'btn btn-sm', onClick: () => Scope.navigate('explorer'), title: 'Open the Explorer pivot over the same data' }, Scope.icon('grid', { size: 14 }), 'Open in Explorer')];
    const sub = `${ccy} m · reporting date ${F.date(res.reportingDate)} · exposure by name, sponsor, sector, country, rating, currency and maturity`;
    el.appendChild(Scope.app && Scope.app.pageHead ? Scope.app.pageHead({ title: 'Concentration · ' + res.platform.label, sub, actions }) : h('h1', { class: 'h3' }, 'Concentration · ' + res.platform.label));

    // ---------- active global filters ----------
    const gf = res.globalFilters || [];
    if (gf.length) {
      const baseTotal = res.base && res.base.metrics ? res.base.metrics.total_exposure_m : NaN;
      const ds = Scope.engine && Scope.engine.dataset ? Scope.engine.dataset.build(res.base || res) : null;
      const label = (id) => (ds && ds.fieldById[id] ? ds.fieldById[id].label : id);
      const valueText = (f) => { const v = Array.isArray(f.value) ? f.value : [f.value]; return (f.op && f.op !== 'in' ? f.op + ' ' : '') + v.slice(0, 3).join(', ') + (v.length > 3 ? ` +${v.length - 3}` : ''); };
      el.appendChild(h('div', { class: 'notice info cx-filter-note' },
        h('div', {}, Scope.icon('filter', { size: 14 }), ` Figures reflect ${gf.length} active filter${gf.length === 1 ? '' : 's'} (${F.m(M.total)} of ${F.m(baseTotal)} ${ccy} m${isNum(baseTotal) && baseTotal > 0 ? ', ' + F.pct(M.total / baseTotal) : ''}).`),
        h('div', { class: 'cx-filter-list' }, gf.map((f) => `${label(f.field)}: ${valueText(f)}`).join(' · ')),
        Scope.filters && typeof Scope.filters.clear === 'function' ? h('button', { class: 'btn btn-sm btn-ghost', onClick: () => Scope.filters.clear() }, Scope.icon('x', { size: 14 }), 'Clear filters') : null));
    }
    if (!rows.length) { el.appendChild(UI.section({ title: 'No exposure', body: UI.empty('No asset has exposure on this platform with the current filters.') })); return; }

    // ---------- KPI row ----------
    const above = (id) => !!thById[id] && thById[id].status === 'above';
    const thTitle = (id) => { const t = thById[id]; return t && isNum(t.limit) ? `Illustrative threshold (js/calc/aum.js §1): ${F.pct(t.limit, 0)} (not a mandate limit)` : undefined; };
    const within = (n) => M.maturing[n] || {};
    const matKpi = (n) => UI.kpi({ icon: 'clock', label: `Maturing in ${n} months`, value: cfmt(within(n).value), sub: `${F.pct(within(n).share)} of exposure · ${F.int(within(n).count)} asset${within(n).count === 1 ? '' : 's'}`, title: `Maturity date on or before ${F.date(within(n).until)} (reporting date + ${n} months), past-due included` });
    // the largest sector and country as a share of the book (the concentration score, HHI, is in the hover text for those who use it)
    const shareKpi = (ic, label, g, th, hhi, n) => UI.kpi({ icon: ic, label, value: g ? F.pct(g.share) : '–', tone: above(th) ? 'warn' : null, sub: g ? `${g.label} · ${mfmt(g.value)}` : '',
      title: [thTitle(th), isNum(hhi) ? `Concentration score (HHI) ${pts(hhi)} of 10,000: each share squared and added up; 10,000 = everything in one. The same concentration as ${F.n1(n)} equal-sized holdings.` : null].filter(Boolean).join(' · ') });
    // covenant headroom from the write-ups: each asset counts once, by its tightest ratio
    const mon = (Scope.store && Scope.store.state && (Scope.store.state.reportData || {}).monitoring) || null, ASKE = Scope.engine && Scope.engine.ask;
    let COV = null; try { COV = mon && ASKE && ASKE.covenantHeadroom ? ASKE.covenantHeadroom(res, Object.assign({}, mon, { ways: (Scope.store.state.settings || {}).ratioWays || null })) : null; } catch (e) { console.error(e); }
    const sp = (v) => (isNum(v) ? (v < 0 ? '−' : '') + F.pct(Math.abs(v), 0) : '–');
    const covKpi = (k) => { const a = COV && COV.average[k], word = k === 'lockup' ? 'lock-up' : 'covenant (default)'; return UI.kpi({ icon: 'shield', label: k === 'lockup' ? 'Headroom to lock-up' : 'Headroom to covenant', value: a && a.n ? sp(a.weighted) : '–', tone: a && a.n && a.weighted < 0.1 ? 'warn' : null,
      title: `From the write-ups. For each asset, the ratio closest to its ${k === 'lockup' ? 'lock-up' : 'covenant'}: how far the actual figure is from that level, as a share of the level (20% = it can worsen by a fifth of the level before reaching it; negative = already past it). Weighted by exposure; the plain average counts every asset the same.`,
      sub: a && a.n ? `average, by exposure · plain ${sp(a.flat)} · ${F.int(a.n)} assets` : (mon ? 'no write-up has this level' : 'load the write-ups first') }); };
    el.appendChild(h('div', { class: 'kpis cx-kpis' },
      UI.kpi({ icon: 'database', label: 'Total exposure', value: cfmt(M.total), sub: `${F.int(M.nPositions)} positions · ${F.pct(M.drawnShare)} drawn` }),
      UI.kpi({ icon: 'box', label: 'Assets', value: F.int(M.nAssets), sub: 'with exposure in this view' }),
      UI.kpi({ icon: 'briefcase', label: 'Sponsors', value: F.int(M.nSponsors), tone: above('sponsor') ? 'warn' : null, title: thTitle('sponsor'), sub: M.largestSponsor ? `largest ${M.largestSponsor.label} ${F.pct(M.largestSponsor.share)}` : 'no sponsor recorded' }),
      UI.kpi({ icon: 'target', label: 'Largest asset', value: F.pct(M.largest && M.largest.share), tone: above('single_name') ? 'warn' : null, title: thTitle('single_name'), sub: M.largest ? `${M.largest.name} · ${mfmt(M.largest.value)}` : '' }),
      UI.kpi({ icon: 'bar-chart-2', label: 'Top-10 share', value: F.pct(M.top10Share), sub: `top 5 ${F.pct(M.top5Share)}` }),
      shareKpi('layers', 'Largest sector', M.largestSector, 'sector', M.hhiSector, M.effectiveSectors),
      shareKpi('map', 'Largest country', M.largestCountry, 'country', M.hhiCountry, M.effectiveCountries),
      covKpi('lockup'), covKpi('covenant'),
      UI.kpi({ icon: 'shield', label: 'Sub-IG share', value: F.pct(M.subIgShare), tone: above('sub_ig') ? 'warn' : null, title: thTitle('sub_ig'), sub: `NR ${F.pct(M.nrShare)} shown separately` }),
      UI.kpi({ icon: 'activity', label: 'Floating share', value: F.pct(M.floatingShare), sub: `fixed ${F.pct(M.fixedShare)}` }),
      UI.kpi({ icon: 'dollar-sign', label: 'Other currencies', value: F.pct(M.nonBaseShare), tone: above('non_base_ccy') ? 'warn' : null, title: thTitle('non_base_ccy'), sub: `base ${base}` + (M.largestNonBase ? ` · largest ${M.largestNonBase.label} ${F.pct(M.largestNonBase.share)}` : '') }),
      matKpi(12), matKpi(24), matKpi(36),
      UI.kpi({ icon: 'inbox', label: 'Undrawn', value: cfmt(M.undrawn), sub: `${F.pct(M.undrawnShare)} of exposure · exposure not yet drawn`, title: 'Exposure minus the drawn amount, added up over the assets. Measured on exposure (the view\'s amount), not on the original commitment.' }),
    ));

    // ---------- illustrative thresholds ----------
    const utilBar = (t) => {
      if (!isNum(t.utilisation)) return h('span', { class: 'muted' }, '–');
      return h('span', { class: 'cx-util-cell' }, h('span', { class: 'cx-util' + (t.status === 'above' ? ' cx-util-over' : ''), title: `${F.pct(t.utilisation, 0)} of the illustrative threshold` }, h('span', { style: { width: Math.min(100, t.utilisation * 100).toFixed(1) + '%' } })), h('span', { class: 'cx-util-pct' }, F.pct(t.utilisation, 0)));
    };
    const statusBadge = (t) => (t.status === 'above' ? UI.badge('Above', 'warn', 'Above the illustrative threshold in js/calc/aum.js §1') : t.status === 'within' ? UI.badge('Within', 'ok', 'Within the illustrative threshold in js/calc/aum.js §1') : UI.badge('Not set', 'muted', 'No illustrative threshold in js/calc/aum.js §1'));
    const thRows = TH.map((t) => Object.assign({}, t, { label: t.id === 'non_base_ccy' ? `${t.label} (base ${base})` : t.label, worstLabel: t.worst ? t.worst.label : '' }));
    el.appendChild(UI.section({ title: 'Illustrative thresholds', subtitle: 'Illustrative thresholds (js/calc/aum.js §1), not mandate limits · click a row to filter on its worst contributor',
      body: UI.table({ rows: thRows, filter: false, compact: true, onRow: (t) => { if (t.worst && t.worst.filter) addFilters([t.worst.filter]); }, columns: [
        { key: 'label', label: 'Measure', class: 'strong', title: 'Each threshold is an illustrative value in js/calc/aum.js §1' },
        { key: 'measured', label: 'Measured', align: 'right', format: (v) => F.pct(v) },
        { key: 'limit', label: 'Illustrative threshold', align: 'right', format: (v) => (isNum(v) ? F.pct(v, 0) : 'not set'), title: 'Illustrative threshold in js/calc/aum.js §1, not a mandate limit' },
        { key: 'headroom', label: 'Headroom', align: 'right', format: (v) => (isNum(v) ? (v >= 0 ? '+' : '-') + F.n1(Math.abs(v) * 100) + ' pp' : '–'), title: 'Threshold minus measured, in percentage points' },
        { key: 'utilisation', label: 'Utilisation', render: utilBar },
        { key: 'status', label: 'Status', render: statusBadge },
        { key: 'worstLabel', label: 'Worst contributor', format: (v, t) => (t.worst ? `${t.worst.label} · ${F.pct(t.worst.share)}` : '–') },
      ] }) }));

    // ---------- map ----------
    const mapBody = h('div');
    el.appendChild(UI.section({ title: 'Exposure by country', subtitle: `${ccy} m by asset country · click a country to filter`, body: mapBody }));
    const countryValues = {}; M.countries.forEach((c) => { countryValues[c.label] = c.value; });
    draws.push({ body: mapBody, fn: () => Ch.choropleth(mapBody, { values: countryValues, format: mfmt, view: view.mapView, onViewChange: (v) => { view.mapView = v; saveView(); }, onClick: (c) => addFilter('country', c) }) });

    // ---------- treemap with a details panel ----------
    const grouping = () => GROUPINGS.find((g) => g.id === view.group) || GROUPINGS[0];
    const select = (options, value, onChange) => h('select', { class: 'input cx-select', onChange: (e) => onChange(e.target.value) }, options.map((o) => h('option', { value: o.id, selected: o.id === value }, o.label)));
    const tmChart = h('div', { class: 'cx-tm-chart' }), tmPanel = h('div', { class: 'cx-panel' });
    // stable colour order from the unfiltered book, so filtering never repaints a group
    const groupOrder = () => { const d = (res.base || res).distributions; const g = grouping(); return d && d[g.id] ? d[g.id].map((x) => x.label) : CX.groupShares((res.base || res).rows || rows, g.key).map((x) => x.label); };
    const drawTreemap = () => Ch.treemap(tmChart, {
      items: rows.map((r) => ({ label: r.name, value: r.exposure_m, group: grouping().key(r) || BLANK, sub: `${r.code} · ${r.sector || BLANK} · ${r.country || BLANK}`, key: r.code })),
      format: mfmt, groupOrder: groupOrder(), selectedKey: view.selected,
      onClick: (it) => { view.selected = it.key; renderPanel(); addFilter('asset_code', it.key); },
    });
    // details of the selected tile, with the asset-page action a tooltip cannot offer
    function renderPanel() {
      tmPanel.innerHTML = '';
      const r = view.selected ? rows.find((x) => x.code === view.selected) : null;
      if (!r) { tmPanel.appendChild(h('div', { class: 'cx-panel-empty' }, Scope.icon('info', { size: 16 }), h('p', {}, 'Click a tile to filter every page on that asset. Its details appear here.'))); return; }
      const book = (res.base || res).metrics.total_exposure_m;
      tmPanel.append(
        h('div', { class: 'cx-panel-head' }, h('h3', {}, r.name), h('div', { class: 'small muted' }, r.code + (r.code_name ? ' · ' + r.code_name : ''))),
        UI.dl([
          ['Exposure', `${cfmt(r.exposure_m)} · ${F.pct(book ? r.exposure_m / book : NaN)} of platform`],
          ['Drawn / undrawn', `${F.m(r.drawn_m)} / ${F.m(r.undrawn_m)} ${ccy} m`],
          ['Sector', (r.sector || '–') + (r.subsector ? ' · ' + r.subsector : '')],
          ['Country', r.country || '–'], ['Sponsor', r.sponsor || '–'],
          ['Rating', r.rating_status === 'rated' ? `${r.rating} · ${r.ig_label}` : 'NR'],
          ['Maturity', `${F.date(r.maturity_date)} · ${F.yrs(r.remaining_years)}`],
          ['Margin', F.bps(r.margin_bps)], ['Watchlist', r.watchlist || '–'],
        ]),
        h('div', { class: 'cx-panel-actions' },
          h('button', { class: 'btn btn-primary btn-sm', onClick: () => Scope.navigate('asset', r.code) }, Scope.icon('eye', { size: 14 }), 'Open asset'),
          h('button', { class: 'btn btn-ghost btn-sm', onClick: () => { view.selected = null; renderPanel(); drawTreemap(); } }, 'Clear selection')));
    }
    el.appendChild(UI.section({ title: 'Exposure by asset', subtitle: 'tile area = exposure · click a tile to filter on the asset',
      actions: h('label', { class: 'cx-ctrl' }, 'Group by', select(GROUPINGS, grouping().id, (v) => { view.group = v; saveView(); drawTreemap(); })),
      body: h('div', { class: 'cx-tm' }, tmChart, tmPanel) }));
    renderPanel();
    draws.push({ body: tmChart, fn: drawTreemap });

    // ---------- pareto + maturity ladder ----------
    const parBody = h('div'), ladBody = h('div');
    const single = thById.single_name;
    const buckets = (res.distributions && res.distributions.maturity_bucket) || [];
    const bucketTable = h('div', { class: 'compact cx-buckets' }, h('table', { class: 'tbl' },
      h('thead', {}, h('tr', {}, h('th', {}, 'Remaining tenor'), h('th', { class: 'num' }, `Exposure ${ccy}m`), h('th', { class: 'num' }, 'Share'), h('th', { class: 'num' }, 'Assets'))),
      h('tbody', {}, buckets.map((d) => h('tr', { class: 'clickable', title: 'Filter on the assets maturing ' + d.label, onClick: () => addFilter('asset_code', rows.filter((r) => r.maturity_bucket === d.label).map((r) => r.code)) },
        h('td', {}, d.label), h('td', { class: 'num' }, F.m(d.exposure_m)), h('td', { class: 'num' }, F.pct(d.share)), h('td', { class: 'num' }, F.int(d.count)))))));
    const unk = M.ladder.unknown;
    el.appendChild(h('div', { class: 'charts' },
      UI.section({ title: 'Single-name concentration', subtitle: 'top 15 assets as % of exposure, cumulative share on the same axis · click a bar to filter', body: parBody }),
      UI.section({ title: 'Maturity ladder', subtitle: `${ccy} m maturing per calendar year · cumulative share below · click a bar to filter`,
        body: h('div', {}, ladBody, bucketTable, unk.value > 0 ? h('p', { class: 'cx-hint' }, `${mfmt(unk.value)} (${F.pct(unk.share)}) has no maturity date and is not in the ladder.`) : null) })));
    draws.push({ body: parBody, fn: () => Ch.pareto(parBody, {
      items: rows.map((r) => ({ label: r.name, value: r.exposure_m, key: r.code })), total: M.total, max: 15, format: mfmt,
      threshold: single && isNum(single.limit) ? { value: single.limit, label: 'Illustrative threshold' } : null,
      onClick: (it) => addFilter('asset_code', it.key) }) });
    draws.push({ body: ladBody, fn: () => Ch.ladder(ladBody, {
      items: M.ladder.years.map((y) => ({ label: y.label, value: y.value, year: y.year, carry: y.label !== String(y.year), sub: `${y.count} asset${y.count === 1 ? '' : 's'}` })), total: M.total, format: mfmt,
      // the bar's assets (an asset sits in the year of its first position's maturity; a carry bar holds every earlier year too)
      onClick: (it) => addFilter('asset_code', rows.filter((r) => r.maturity_date instanceof Date && !isNaN(r.maturity_date) && (it.carry ? r.maturity_date.getUTCFullYear() <= it.year : r.maturity_date.getUTCFullYear() === it.year)).map((r) => r.code)) }) });

    // ---------- cross-concentration heatmap ----------
    const DS = Scope.engine && Scope.engine.dataset, P = Scope.pivot;
    const ds = DS && P ? DS.build(res) : null;
    const undrawnField = { id: 'cx_undrawn', label: 'Undrawn', kind: 'measure', type: 'number', agg: 'sum', get: (r) => r.exposure - r.exposure_drawn };
    const MEASURES = [
      { id: 'exposure', label: 'Exposure', field: 'exposure' }, { id: 'drawn', label: 'Drawn', field: 'exposure_drawn' }, { id: 'undrawn', label: 'Undrawn', field: undrawnField },
      { id: 'attributed', label: A + ' attributed', field: 'attributed' }, { id: 'third_party', label: 'Other investors', field: 'third_party' },
    ];
    const dims = ds ? HEAT_DIMS.filter((id) => ds.fieldById[id]).map((id) => ({ id, label: ds.fieldById[id].label })) : [];
    if (!dims.some((d) => d.id === view.rowDim)) view.rowDim = 'rating';
    if (!dims.some((d) => d.id === view.colDim)) view.colDim = 'maturity_bucket';
    if (!MEASURES.some((m) => m.id === view.measure)) view.measure = 'exposure';
    const heatBody = h('div'), heatNote = h('p', { class: 'cx-hint' });
    // cross-tab of the selected measure over the two dimensions (positions of the assets on this page, excluded ones left out)
    const heatData = () => {
      const codes = new Set(rows.map((r) => r.code));
      const recs = ds.records.filter((r) => r.excluded === 'No' && codes.has(r.asset_code));
      const m = MEASURES.find((x) => x.id === view.measure) || MEASURES[0];
      const out = P.run({ records: recs, fieldById: ds.fieldById, rowDims: [view.rowDim], colDims: [view.colDim], values: [{ field: m.field }], filters: [], subtotals: false, grandTotal: true });
      const unit = ds.unit || 1e6, byLabel = new Map();
      out.rows.filter((r) => r.kind === 'group').forEach((r) => byLabel.set(r.label, r));
      return { rows: Array.from(byLabel.keys()), cols: out.colKeys.map((c) => c.label), cell: (r, c) => { const row = byLabel.get(r); const v = row && row.cells[c] ? row.cells[c][0] : NaN; return isNum(v) ? v / unit : NaN; } };
    };
    const drawHeat = () => {
      if (!ds) { heatBody.innerHTML = '<div class="chart-empty">Dataset engine not loaded</div>'; return; }
      const d = heatData();
      const m = MEASURES.find((x) => x.id === view.measure) || MEASURES[0];
      heatNote.textContent = `${m.label} in ${ccy} m` + (m.id === 'attributed' || m.id === 'third_party' ? ` · ${A} attributed and third party are book amounts across all investors, as on the AUM page` : '') + ' · click a cell to filter on both dimensions, a total to filter on one';
      Ch.heatmap(heatBody, { rows: d.rows, cols: d.cols, cell: d.cell, format: (v) => F.m(v), onClick: (r, c) => addFilters([r !== null ? { field: view.rowDim, value: [r] } : null, c !== null ? { field: view.colDim, value: [c] } : null]) });
    };
    const heatCtl = (labelText, options, key) => h('label', { class: 'cx-ctrl' }, labelText, select(options, view[key], (v) => { view[key] = v; saveView(); drawHeat(); }));
    el.appendChild(UI.section({ title: 'Cross-concentration', subtitle: 'two dimensions at a time, shaded by size',
      actions: ds ? h('div', { class: 'cx-controls' }, heatCtl('Rows', dims, 'rowDim'), heatCtl('Columns', dims, 'colDim'), heatCtl('Measure', MEASURES, 'measure')) : null,
      body: h('div', {}, heatBody, heatNote) }));
    draws.push({ body: heatBody, fn: drawHeat });

    // ---------- sponsors + currency mix ----------
    const spBody = h('div'), cyBody = h('div');
    const spTh = thById.sponsor;
    el.appendChild(h('div', { class: 'charts' },
      UI.section({ title: 'Sponsor concentration', subtitle: `top 10 sponsors · ${ccy} m` + (spTh && isNum(spTh.limit) ? ` · illustrative threshold in js/calc/aum.js §1 ${F.pct(spTh.limit, 0)}` : '') + ' · click to filter', body: spBody }),
      UI.section({ title: 'Currency mix', subtitle: `each position's own currency · base ${base} · click to filter`, body: cyBody })));
    draws.push({ body: spBody, fn: () => Ch.hbar(spBody, { items: M.sponsors.slice(0, 10).map((s) => ({ label: s.label, value: s.value, sub: `${F.pct(s.share)} of exposure · ${s.count} asset${s.count === 1 ? '' : 's'}` })), format: mfmt, onClick: (it) => addFilter('sponsor', it.label) }) });
    draws.push({ body: cyBody, fn: () => Ch.donut(cyBody, { items: M.currencies.map((c) => ({ label: c.label, value: c.value })), format: mfmt, centre: { value: F.pct(M.nonBaseShare, 0), label: 'non-' + base }, onClick: (it) => addFilter('currency', it.other ? it.other.map((o) => o.label) : it.label) }) });

    // ---------- top exposures ----------
    let cum = 0;
    const ranked = rows.slice().sort((a, b) => expo(b) - expo(a)).map((r, i) => {
      cum += expo(r);
      return { rank: i + 1, code: r.code, name: r.name, sponsor: r.sponsor, sector: r.sector, country: r.country, rating: r.rating_status === 'rated' ? r.rating : 'NR', rating_numeric: r.rating_status === 'rated' ? r.rating_numeric : NaN,
        exposure_m: r.exposure_m, share: M.total ? expo(r) / M.total : NaN, cum: M.total ? cum / M.total : NaN, maturity_date: r.maturity_date, watchlist: r.watchlist || '' };
    });
    const watchBadge = (r) => (!Scope.calc.aum.onWatchlist(r.watchlist) ? h('span', { class: 'muted' }, r.watchlist || '–') : UI.badge(r.watchlist, /intensive|red/i.test(r.watchlist) ? 'error' : 'warn'));
    el.appendChild(UI.section({ title: 'Top exposures', subtitle: `ranked by exposure · ${ccy} m · click a row to open the asset`, body: UI.table({
      rows: ranked, compact: true, pageSize: 25, filterPlaceholder: 'Filter assets…', onRow: (r) => Scope.navigate('asset', r.code),
      exportName: `scope_concentration_${res.platformId}_${ccy}_${U.isoDate(res.reportingDate)}.csv`, columns: [
        { key: 'rank', label: '#', align: 'right', format: F.int },
        { key: 'name', label: 'Asset', class: 'strong' }, { key: 'sponsor', label: 'Sponsor' }, { key: 'sector', label: 'Sector' }, { key: 'country', label: 'Country' },
        { key: 'rating', label: 'Rating', sortValue: (r) => r.rating_numeric },
        { key: 'exposure_m', label: `Exposure ${ccy}m`, align: 'right', format: F.m, total: 'sum' },
        { key: 'share', label: '% of total', align: 'right', format: (v) => F.pct(v), total: (rs) => F.pct(sumOf(rs, (r) => r.share)) },
        { key: 'cum', label: 'Cumulative %', align: 'right', format: (v) => F.pct(v), title: 'Cumulative share in rank order' },
        { key: 'maturity_date', label: 'Maturity', format: (v) => F.date(v), sortValue: (r) => (r.maturity_date ? r.maturity_date.getTime() : NaN) },
        { key: 'watchlist', label: 'Watchlist', render: watchBadge },
      ] }) }));

    // ---------- covenant headroom per asset (from the write-ups) ----------
    if (COV && COV.rows.length) {
      // ---------- covenant headroom charts: one plot, switched by its controls ----------
      const hrBody = h('div', { class: 'chart-body cx-hr-body' }), hrNote = h('p', { class: 'cx-hint' });
      const CHARTS = [{ id: 'bars', label: 'Bars' }, { id: 'dots', label: 'Dots (one per asset)' }], LEVELS = [{ id: 'lockup', label: 'Headroom to lock-up' }, { id: 'covenant', label: 'Headroom to covenant' }];
      const SHOWS = [{ id: 'weighted', label: 'Average headroom, by exposure' }, { id: 'plain', label: 'Average headroom, plain' }, { id: 'min', label: 'Tightest asset in the group' }, { id: 'exp', label: `Exposure ${ccy}m` }, { id: 'n', label: 'Number of assets' }];
      const XS = [{ id: 'year', label: 'Maturity year' }, { id: 'size', label: `Exposure ${ccy}m` }, { id: 'rating', label: 'Rating' }];
      const drawHr = () => {
        const items = CX.headroomItems(COV, view.hrLevel), lvl = view.hrLevel === 'covenant' ? 'covenant' : 'lock-up';
        const tipOf = (x) => `<b>${escH(x.name)}</b><br>${escH(x.ratio)} ${escH(x.actual)} against ${lvl} ${escH(x.level)}<br>headroom ${sp(x.v)} · ${mfmt(x.exp)}`;
        const open = (codes) => (codes.length === 1 ? Scope.navigate('asset', codes[0]) : addFilter('asset_code', codes));
        ctlWrap.querySelectorAll('[data-for]').forEach((n) => { n.style.display = n.dataset.for === view.hrChart ? '' : 'none'; });
        if (view.hrChart === 'dots') {
          const rk = (x) => x.ratingNum, ax = view.hrX === 'size' ? { label: `Exposure ${ccy}m (wider scale to the right)`, x: (x) => (x.exp > 0 ? Math.log10(x.exp) : NaN), ticks: (a, b) => { const out = []; for (const v of [1, 5, 10, 25, 50, 100, 250, 500, 1000]) if (Math.log10(v) >= a - 1e-9 && Math.log10(v) <= b + 1e-9) out.push([Math.log10(v), String(v)]); return out; } }
            : view.hrX === 'rating' ? { label: 'Rating (stronger to the left)', x: rk, ticks: () => { const seen = new Map(); for (const x of items) if (isNum(x.ratingNum) && !seen.has(x.ratingNum)) seen.set(x.ratingNum, x.rating); return Array.from(seen).sort((a, b) => a[0] - b[0]).filter((_, i, arr) => arr.length <= 12 || i % 2 === 0); } }
            : { label: 'Maturity year', x: (x) => x.year, ticks: (a, b) => { const out = [], st = Math.max(1, Math.ceil((b - a) / 12)); for (let y = Math.ceil(a); y <= b; y += st) out.push([y, String(y)]); return out; } };
          items.forEach((x) => { x.tip = tipOf(x); });
          drawDots(hrBody, items, ax, (r) => open([r.item.code]), sp);
          hrNote.textContent = `${F.int(items.filter((x) => isNum(ax.x(x))).length)} assets with a ${lvl} · dot size = exposure · red = past the level, orange = within 10% of it · headroom above 150% is drawn at 150% · click a dot to open the asset`;
          return;
        }
        const groups = CX.headroomGroups(items, view.hrSplit), isAvg = view.hrShow === 'weighted' || view.hrShow === 'plain' || view.hrShow === 'min' || view.hrSplit === 'asset';
        const val = (gr) => (view.hrSplit === 'asset' ? gr.weighted : view.hrShow === 'exp' ? gr.exp : view.hrShow === 'n' ? gr.n : gr[view.hrShow]);
        const shown = view.hrSplit === 'asset' ? groups.slice(0, 40) : groups;
        drawBars(hrBody, shown.map((gr) => ({ label: gr.label, value: val(gr), codes: gr.codes, tone: isAvg ? toneOf(val(gr)) : 'var(--series-1)',
          tip: gr.item ? tipOf(gr.item) : `<b>${escH(gr.label)}</b><br>${F.int(gr.n)} asset${gr.n === 1 ? '' : 's'} · ${mfmt(gr.exp)}<br>average headroom ${sp(gr.weighted)} by exposure, ${sp(gr.plain)} plain<br>tightest ${sp(gr.min)}` })),
          isAvg ? sp : view.hrShow === 'exp' ? mfmt : F.int, isAvg, (r) => open(r.codes));
        hrNote.textContent = `${F.int(items.length)} assets with a ${lvl}` + (view.hrSplit === 'asset' ? (groups.length > 40 ? ` · the 40 with the least headroom of ${F.int(groups.length)}` : '') + ' · click a bar to open the asset' : ` · ${F.int(groups.length)} groups · click a bar to filter every page to its assets`) + (view.hrSplit === 'investor' ? ' · an asset counts in each investor that holds it, by that investor\'s amount' : '');
      };
      const hrCtl = (labelText, options, key, only) => h('label', Object.assign({ class: 'cx-ctrl' }, only ? { dataset: { for: only } } : {}), labelText, select(options, view[key], (v) => { view[key] = v; saveView(); drawHr(); }));
      const ctlWrap = h('div', { class: 'cx-hr-ctl' }, hrCtl('Chart', CHARTS, 'hrChart'), hrCtl('Measure', LEVELS, 'hrLevel'), hrCtl('Split by', CX.HEADROOM_SPLITS, 'hrSplit', 'bars'), hrCtl('Show', SHOWS, 'hrShow', 'bars'), hrCtl('Across', XS, 'hrX', 'dots'));
      el.appendChild(UI.section({ title: 'Covenant headroom charts', subtitle: 'from the write-ups · each asset by its tightest ratio · choose the chart, the level, how to split the assets and what to show', actions: ctlWrap, body: h('div', {}, hrBody, hrNote) }));
      draws.push({ body: hrBody, fn: drawHr });
      const stateBadge = (r) => (r.state === 'breach' ? UI.badge('past the covenant', 'error') : r.state === 'lockup' ? UI.badge('past the lock-up', 'warn') : h('span', { class: 'muted' }, 'clear'));
      const lvl = (x) => (x ? `${x.label} ${x.actual || '–'}` : '–');
      const crow = COV.rows.map((r) => ({ code: r.code, name: r.name, exposure_m: r.exposure_m, state: r.state, toLockup: r.toLockup, toCovenant: r.toCovenant, n: r.ratios.length,
        lkRatio: r.lockup ? r.lockup.label : '', lkActual: r.lockup ? r.lockup.actual : '', lkLevel: r.lockup ? r.lockup.lockup : '', cvRatio: r.covenant ? r.covenant.label : '', cvActual: r.covenant ? r.covenant.actual : '', cvLevel: r.covenant ? r.covenant.covenant : '',
        all: r.ratios.map((x) => `${x.label} ${x.actual || '–'} (lock-up ${x.lockup || '–'}, covenant ${x.covenant || '–'})`).join(' · ') }))
        .sort((p, q) => (isNum(p.toLockup) ? p.toLockup : isNum(p.toCovenant) ? p.toCovenant : 9) - (isNum(q.toLockup) ? q.toLockup : isNum(q.toCovenant) ? q.toCovenant : 9));
      const dist = (v) => (isNum(v) ? h('span', { class: v < 0 ? 'cx-cov-past' : v < 0.1 ? 'cx-cov-tight' : '' }, sp(v)) : h('span', { class: 'muted' }, '–'));
      const past = crow.filter((r) => r.state !== 'ok').length;
      el.appendChild(UI.section({ title: 'Covenant headroom by asset', subtitle: `from the write-ups · ${F.int(crow.length)} asset${crow.length === 1 ? '' : 's'} with a ratio and a level · ${past ? F.int(past) + ' past a level' : 'none past a level'} · an asset with several covenants shows the one with the least room · tightest first · which way each ratio is good is set on Asset write-ups`,
        body: UI.table({ rows: crow, compact: true, pageSize: 25, filterPlaceholder: 'Filter assets…', onRow: (r) => Scope.navigate('asset', r.code), exportName: `scope_covenant_headroom_${res.platformId}_${U.isoDate(res.reportingDate)}.csv`, columns: [
          { key: 'name', label: 'Asset', class: 'strong', title: 'hover a row\'s ratio count for every ratio of the asset' },
          { key: 'exposure_m', label: `Exposure ${ccy}m`, align: 'right', format: F.m, total: 'sum' },
          { key: 'lkRatio', label: 'Closest to lock-up' }, { key: 'lkActual', label: 'Actual', align: 'right' }, { key: 'lkLevel', label: 'Lock-up', align: 'right' },
          { key: 'toLockup', label: '% from lock-up', align: 'right', render: (r) => dist(r.toLockup), sortValue: (r) => r.toLockup, title: '(actual − lock-up) ÷ lock-up for a ratio that is better higher; (lock-up − actual) ÷ lock-up for one that is better lower. Negative = past it.' },
          { key: 'cvRatio', label: 'Closest to covenant' }, { key: 'cvActual', label: 'Actual', align: 'right' }, { key: 'cvLevel', label: 'Covenant', align: 'right' },
          { key: 'toCovenant', label: '% from covenant', align: 'right', render: (r) => dist(r.toCovenant), sortValue: (r) => r.toCovenant, title: 'The same distance, to the covenant (default) level.' },
          { key: 'n', label: 'Ratios', align: 'right', render: (r) => h('span', { title: r.all }, F.int(r.n)) },
          { key: 'state', label: 'Status', render: stateBadge },
        ] }) }));
    } else {
      el.appendChild(UI.section({ title: 'Covenant headroom by asset', body: UI.empty(mon ? 'No write-up of an asset in this view has a ratio with a lock-up or covenant level that can be judged. Check "Ratios: which way is good" on Asset write-ups.' : 'Load the write-ups workbook on Asset write-ups: each asset\'s distance to its lock-up and covenant is then listed here.') }));
    }

    // ---------- draw charts once laid out, and again when the width changes ----------
    const drawAll = () => { for (const d of draws) { try { d.fn(); } catch (e) { console.error(e); d.body.innerHTML = '<div class="chart-empty">Chart unavailable</div>'; } } };
    requestAnimationFrame(drawAll);
    let lastW = el.clientWidth;
    const onResize = U.debounce(() => { if (!el.isConnected || el.clientWidth === lastW) return; lastW = el.clientWidth; drawAll(); }, 150);
    global.addEventListener('resize', onResize);
    return () => { global.removeEventListener('resize', onResize); if (Ch.hideTip) Ch.hideTip(); };
  }

  Scope.registerModule({ id: 'concentration', layer: 2, order: 1, title: 'Concentration & risk', status: 'built', icon: 'target', render });
})(typeof window !== 'undefined' ? window : globalThis);
