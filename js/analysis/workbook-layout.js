/* Scope · the layout of the workbook's Calculations and Output sheets (js/analysis/workbook-layout.js).
 *
 * Every column of the workbook's Calculations sheet (positions A to JG; the per-asset split DB to GK) and of its Output
 * sheet, in the workbook's order, each with its letters or label, its formula or source and how its value is read from the
 * AUM result. Used by the Calculations and Output sheet pages (js/modules/layer1-workbook.js) and by the tie-out against the
 * workbook's own sheets (js/analysis/tieout.js). Nothing is calculated here.
 */
(function (global) {
  'use strict';
  const Scope = global.Scope;
  const isNum = (v) => typeof v === 'number' && isFinite(v);
  /** A number typed as text (sheets loaded from CSV or pasted) as a number; anything else unchanged. Number columns only. */
  const toNum = (v) => (typeof v === 'string' && v.trim() !== '' && isFinite(+v) ? +v : v);
  const nk = (s) => String(s === null || s === undefined ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');
  const colName = (i) => { let s = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const colIndex = (l) => String(l).toUpperCase().split('').reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0) - 1;

  // ---------- raw sheet values by the workbook's own labels ----------
  /** Holdings column header for a row-2 output name (what Calculations' MATCH(label, Holdings!2:2) finds), else by header. */
  function holdingsLookup(res) {
    const cols = ((((res.inputs || {}).sheets || {}).Holdings || {}).columns) || [];
    const byOut = new Map(), byHdr = new Map();
    for (const c of cols) { if (c.output && !byOut.has(nk(c.output))) byOut.set(nk(c.output), c.header); if (!byHdr.has(nk(c.header))) byHdr.set(nk(c.header), c.header); }
    // then every name the engine accepts for a column it found (e.g. "External Rating Fitch" → "Rating Fitch"), so a label
    // shows the same column the calculation used; exact names above always win
    for (const r of ((res.inputs || {}).roles || [])) if (r.sheet === 'Holdings' && r.header) for (const cand of r.candidates || []) if (!byOut.has(nk(cand))) byOut.set(nk(cand), r.header);
    // A Holdings sheet with the workbook's names in row 2 is read by those names only, as Calculations' MATCH(label, Holdings!2:2) reads it:
    // a column whose row-2 cell is #N/A is not found there (blank on every row). Without a row 2, the row-3 headers are used.
    const hasRow2 = cols.some((c) => c.output && !/^#/.test(String(c.output).trim()));
    // ... and that holds whichever way the name was resolved: a column the engine found under another name still has no row-2 name the workbook could match
    const named = new Set(cols.filter((c) => c.output && !/^#/.test(String(c.output).trim())).map((c) => c.header));
    return (label) => { const h = byOut.get(nk(label)) || (hasRow2 ? null : byHdr.get(nk(label))) || null; return h && hasRow2 && !named.has(h) ? null : h; };
  }
  const rawOf = (p, header) => (header && p && p.sheet ? (p.sheet[header] === null || p.sheet[header] === undefined ? '' : p.sheet[header]) : '');
  /**
   * The Hardcoded column headers of the loaded workbook, so a column the workbook names after a client ("Jurisdiction
   * Tier - <group>", "<client> Classification") is labelled here exactly as the workbook labels it: hcHeader(res)(part, nth)
   * gives the nth header (row-2 label, else row-3 header) containing `part`, or null when the workbook has none.
   */
  function hcHeader(res) {
    const cols = ((((res.inputs || {}).sheets || {}).Hardcoded || {}).columns) || [];
    return (part, nth, exclude) => { const k = nk(part); const hits = cols.filter((c) => (nk(c.output).includes(k) || nk(c.header).includes(k)) && !(exclude && (nk(c.output).includes(nk(exclude)) || nk(c.header).includes(nk(exclude))))); const hit = hits[nth || 0]; return hit ? (hit.output || hit.header) : null; };
  }
  /** The generic labels of the Hardcoded classification columns, as the workbook names them when it does. */
  function classificationLabels(res) {
    const hh = hcHeader(res), attribution = ((res.config || {}).attribution_label) || 'Group';
    return {
      'Part of Global Strategy': hh('global strategy') || `Part of ${attribution} Global Strategy`,
      'Jurisdiction Tier': hh('jurisdiction') || `Jurisdiction Tier - ${attribution}`,
      Compartment: hh('compartment') || 'Compartment',
      Classification: hh('classification', 0, 'sector') || 'Classification',
      'Sector classification': hh('sector classification') || 'Sector classification',
      'Sector classification (investor)': hh('sector classification', 1) || 'Sector classification (investor)',
      'Country Tier': hh('country tier') || 'Country Tier',
    };
  }
  /** A keyed-sheet value (Hardcoded, ESG Hardcoded) of an asset by its row-2 label or header (what MATCH(label, sheet!2:2) finds). */
  function sheetValue(a, sheet, label) {
    const all = a && a.sheets && a.sheets[sheet]; if (!all) return '';
    const k = nk(label);
    for (const [hd, x] of Object.entries(all)) if (nk(x.label) === k) return x.value === null || x.value === undefined ? '' : x.value;
    for (const [hd, x] of Object.entries(all)) if (nk(hd) === k) return x.value === null || x.value === undefined ? '' : x.value;
    return '';
  }
  /**
   * Maturity at inception as the workbook has it: =IFERROR(YEARFRAC(funding date, maturity), 0) on the Hardcoded funding date.
   * A blank funding date is Excel's day 0 (January 0, 1900), so the years are counted from 1900; text, a missing Hardcoded
   * row or a missing maturity give 0. Scope's own figure (from the Holdings purchase date) is asset.initial_tenor.
   */
  function workbookTenor(a, maturity) {
    if (!a) return '';
    if (a.hasHardcoded === undefined) return isNum(a.initial_tenor) ? a.initial_tenor : 0;
    if (!a.hasHardcoded || !(maturity instanceof Date) || isNaN(maturity)) return 0;
    const span = (d) => { let x = d, y = maturity; if (x > y) { const t = x; x = y; y = t; } const v = Scope.util.yearfrac(x, y); return isNum(v) ? v : 0; }; // YEARFRAC counts between the two dates whichever comes first
    if (a.hardcoded_funding_date) return span(a.hardcoded_funding_date);
    const raw = a.hardcoded_funding_raw, n = typeof raw === 'number' ? raw : typeof raw === 'string' && /^\s*\d+(\.\d+)?\s*$/.test(raw) ? +raw : null;
    if (raw === null || raw === undefined || n === 0 || (typeof raw === 'string' && raw.trim() === '')) return (maturity.getUTCFullYear() - 1900) + maturity.getUTCMonth() / 12 + maturity.getUTCDate() / 360;
    // any other number is a date to Excel, however far off (a mistyped serial such as 420000 is a day in the year 3049)
    if (n !== null && n > 0 && n < 2958466) return span(new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86400000));
    return 0;
  }
  /** The Hardcoded funding date as the workbook's Output shows it: the date; a number Scope does not read as a date, as typed; blank when blank. */
  function workbookFunding(a, fallback) {
    if (!a || a.hasHardcoded === undefined) return fallback;
    if (a.hardcoded_funding_date) return a.hardcoded_funding_date;
    const raw = a.hardcoded_funding_raw; return typeof raw === 'number' && raw !== 0 ? raw : '';
  }
  /**
   * Would Excel's MATCH(Calculations D of this row, the sheet's key column, 0) find the asset's row? Only when the sheet has a
   * row under the identification ID and the two cells are the same kind: a number never matches the same digits stored as text.
   */
  function excelFinds(p, a, sheet) {
    const key = a.sheetKeyRaw ? a.sheetKeyRaw[sheet] : undefined, want = p && p.ident_raw !== undefined && p.ident_raw !== null ? p.ident_raw : undefined;
    if (key === undefined || key === null || want === undefined) return !!(a.sheetExact && a.sheetExact[sheet]);
    if (typeof key === 'number' || typeof want === 'number') return typeof key === typeof want && key === want;
    return String(key).toLowerCase() === String(want).toLowerCase();
  }
  const grade = (R, k) => (R ? R[k] : '');

  // The Calculations sheet's row-3 labels of the Holdings lookups, J to CG (76 columns), as printed.
  const HOLDINGS_LABELS = ['Project code', 'Model portfolio code', 'Amount (EUR)', 'Amount nominal (QC)', 'All-in spread (bps)', 'Internal / External', 'Amount (EUR)', 'Infra code', 'Current Maturity', 'Staff Monitoring',
    'Spread', 'Internal Rating', 'Rating Calculation', 'Borrower name', 'Listed / Unlisted', 'Portfolio name', 'Current duration', 'Primary / Secondary', 'Yield', 'Portfolio group code (short)', 'Portfolio currency',
    'Portfolio group code (long)', 'Financial Close', 'Currency', 'Country', 'Country code', 'Bullet / Amortizing', 'Current Maturity', 'Sector', 'Maturity date', 'Format', 'Borrower Name', 'Fixed / Floating', 'Business model',
    'Brownfield / Greenfield', 'Floored', 'Current WAL', 'IG / Sub IG', 'Initial Rating', 'External Rating Fitch', 'External Rating Moodys', 'External Rating S&P',
    'DSCR - 1 year', 'DSCR - 2 year', 'DSCR - 3 months', 'DSCR - 6 months', 'DSCR - 9 months', 'DSCR Lock-up', 'DSCR inception', 'DSCR Covenant', 'DSCR test', 'DSCR trend',
    'ICR - 1 year', 'ICR - 2 year', 'ICR - 3 months', 'ICR - 6 months', 'ICR - 9 months', 'ICR today', 'ICR inception', 'ICR Covenant', 'ICR test', 'ICR trend', 'Latest leverage', 'Leverage covenant', 'Leverage lock-up',
    'LTV - 1 year', 'LTV - 2 year', 'LTV - 3 months', 'LTV - 6 months', 'LTV - 9 months', 'LTV today', 'LTV inception', 'LTV Covenant', 'LTV test', 'LTV trend', 'FMCG monitoring'];
  // Additional AUM Data, HE to ID (26 columns): Hardcoded lookups except HW and ID, which are calculated.
  const HARDCODED_LABELS = ['Chronological order', 'Subsector', 'Cashflow Type', 'Detailed format (1)', 'Detailed format (2)', 'Description', 'Origination', 'Staff Closing', 'Upfront', 'Prepayment protection (1)',
    'Prepayment protection (2)', 'End of NC/MW', 'IC date', 'Funding date', 'Expected COD if greenfield', 'Total debt offering', 'Watchlist', 'End of NC / MW', '% of time protected', 'Jurisdiction Tier',
    'Classification', 'Sector classification', 'TICCS Code', 'Sector classification (investor)', 'Country Tier', 'Maturity at inception'];
  // ESG Data, II to IU (13 columns): ESG Hardcoded lookups except Shareholders, which the workbook reads from Hardcoded.
  const ESG_LABELS = ['E score', 'S score', 'G score', 'ESG score', 'Shareholders', 'CBI sector', 'CBI subsector', 'CBI subsubsector', 'CBI asset type', 'CBI asset specific', 'GHG Scope 1', 'GHG Scope 2', 'GHG Scope 3'];

  // ---------- the Calculations sheet: positions (rows 5 onwards) ----------
  /** Every column A to JG: { letters, label, formula, get, type, group }. */
  function positionColumns(res, hint) {
    const H = holdingsLookup(res), assetByCode = new Map((res.assets || []).map((a) => [a.code, a]));
    const attr = (res.config || {}).attribution_label || 'Group', refInv = (res.inputs && res.inputs.fx && res.inputs.fx.reference) || 'the reference investor', disp = res.displayCurrency || 'EUR';
    const asset = (p) => assetByCode.get(p.asset_code);
    const hl = (label, key) => `=IFNA(INDEX(Holdings!$1:$1048576, MATCH(${key || '$C5'}, Holdings!$B:$B, 0), MATCH("${label}", Holdings!$2:$2, 0)), "")`;
    const hc = (label) => `=IFNA(INDEX(Hardcoded!$1:$1048576, MATCH($D5, Hardcoded!$C:$C, 0), MATCH("${label}", Hardcoded!$2:$2, 0)), "")`;
    const es = (label) => `=IFNA(INDEX('ESG Hardcoded'!$1:$1048576, MATCH($D5, 'ESG Hardcoded'!$C:$C, 0), MATCH("${label}", 'ESG Hardcoded'!$2:$2, 0)), "")`;
    const numLabel = /amount|spread|calculation|yield|duration|wal|dscr|icr|ltv|leverage/i;
    const col = (letters, label, formula, get, opts) => Object.assign({ letters, label, formula, get, type: 'text', group: 'Keys' }, opts || {});
    const out = [
      col('A', 'Portfolio ID', '=Holdings!C4', (p) => p.investor_id),
      col('B', 'Holdings ID', '=Holdings!I4', (p) => p.holding_id),
      col('C', 'Backend identifier', '=A5 & "x" & B5', (p) => p.key),
      col('D', 'Identifier ID', '=XLOOKUP($B5, Mapping!$T:$T, Mapping!$S:$S)', (p) => p.asset_code || '#N/A'),
      col('E', 'Unique identifier', '=A5 & "x" & D5', (p) => (p.asset_code ? p.investor_id + 'x' + p.asset_code : '#N/A')),
      col('F', 'Group ID', '=G5 & D5', (p) => (p.asset_code ? p.investor_label + p.asset_code : '#N/A')),
      col('G', 'Mandate', '=XLOOKUP($K5, Mapping!$Y:$Y, Mapping!$Z:$Z)', (p) => p.investor_label),
      col('H', 'Mandate / Security ID', '=G5 & D5', (p) => (p.asset_code ? p.investor_label + p.asset_code : '#N/A')),
      col('I', '', '(blank)', () => ''),
    ];
    HOLDINGS_LABELS.forEach((label, k) => {
      const letters = colName(colIndex('J') + k);
      let formula = hl(label), get = (p) => rawOf(p, H(label)), type = numLabel.test(label) && !/\b(trend|test|status)\b|covenant$/i.test(label) ? 'number' : 'text';
      if (letters === 'K') { formula = '=IFERROR(XLOOKUP($A5, Mapping!$AA:$AA, Mapping!$Y:$Y), "")'; get = (p) => p.investor_key; type = 'text'; }
      if (letters === 'V') { formula = '=IFNA(XLOOKUP($U5, Mapping!$AC$4:$AC$43, Mapping!$AD$4:$AD$43), 0)'; get = (p) => grade(p.rating, 'internal_numeric'); type = 'number'; }
      if (letters === 'AP') { formula = `=IF(${hl('Fixed / Floating').slice(1)} = "Fixed", "Fixed", "Floating")`; get = (p) => p.fixed_floating; }
      if (letters === 'M') get = (p) => p.nominal;
      if (letters === 'AG') get = (p) => p.currency;
      if (letters === 'AM') { get = (p) => p.maturity_date; type = 'date'; }
      if (letters === 'U') get = (p) => rawOf(p, H(label)) || grade(p.rating, 'internal');
      out.push(col(letters, label, formula, get, { type, group: 'AUM Data (Holdings)', sum: type === 'number' && /amount/i.test(label) }));
    });
    const fx = (letters, label, formula, get, type) => col(letters, label, formula, get, { type: type || 'text', group: 'Forex / Drawn Amounts', sum: type === 'number' && !['CK', 'CL', 'CN', 'CX'].includes(letters) }); // rates are not summed
    out.push(fx('CH', '', hl('', '$E5') + ' (blank label)', () => ''));
    out.push(fx('CI', 'Currency', hl('Currency'), (p) => p.currency));
    out.push(fx('CJ', '', '=IF(CI5 > 0, "EUR", 0)', (p) => (p.currency ? 'EUR' : 0)));
    out.push(fx('CK', 'Forex', hl('Forex'), (p) => p.fx_input, 'number'));
    out.push(fx('CL', '', `=IF(AND(A5 = <exception code>, CI5 = "GBP", $DI$3 = "<exception view>"), CX5, XLOOKUP($CI5, $CU$5:$CU$10, $CW$5:$CW$10)): the rate of ${refInv}'s first row in CI, or the exception`, (p) => p.fx_rate, 'number'));
    out.push(fx('CM', '', '=G5 & CI5', (p) => p.investor_label + p.currency));
    const dispRate = (((res.inputs || {}).fx || {}).table || []).find((x) => x.currency === res.displayCurrency);
    out.push(fx('CN', '', '=XLOOKUP($CP$3, $CU$5:$CU$10, $CW$5:$CW$10): the rate of the reporting currency', () => (dispRate && isNum(dispRate.perEur) ? dispRate.perEur : 1), 'number'));
    out.push(fx('CO', 'Amount nominal (QC)', hl('Amount nominal (QC)'), (p) => p.nominal, 'number'));
    out.push(fx('CP', `=Output!$G$6 (${disp})`, '=IFERROR(CO5 / $CL5 × CN5, 0)', (p) => p.nominal_base, 'number'));
    out.push(fx('CQ', 'Current drawn amount (QC)', hl('Current drawn amount (QC)'), (p) => p.drawn, 'number'));
    out.push(fx('CR', `=Output!$G$6 (${disp})`, '=IFERROR(CQ5 / $CL5 × CN5, 0)', (p) => p.drawn_base, 'number'));
    out.push(fx('CS', 'Initial commitment (QC)', hl('Initial commitment (QC)'), (p) => p.commitment, 'number'));
    out.push(fx('CT', `=Output!$G$6 (${disp})`, '=IFERROR(CS5 / $CL5 × CN5, 0)', (p) => p.commitment_base, 'number'));
    out.push(Object.assign(fx('CU', '', 'rows 5–10: the currency list (EUR first)', () => ''), { table: true }));
    out.push(Object.assign(fx('CV', 'EUR conversion rates', `rows 5–10: "${refInv}" & currency, the key looked up in CM`, () => ''), { table: true }));
    out.push(Object.assign(fx('CW', '', '=XLOOKUP($CV5, $CM$5:$CM$6590, $CK$5:$CK$6590): the first rate of that key', () => ''), { table: true }));
    out.push(Object.assign(fx('CX', 'FX exception column', '=IFNA(INDEX(Hardcoded!$X:$X, MATCH(Calculations!J5, Hardcoded!$D:$D, 0)), 0)', (p) => {
      // the Hardcoded column the FX Exception table names; without one, the Hardcoded column whose name says FX. The row: the position's own project code (as the workbook's MATCH on Calculations J), else the asset's
      const ex = (res.inputs && res.inputs.fxException || []).find((x) => x.column);
      const pc = rawOf(p, H('Project code')), viaCode = pc === '' ? null : assetByCode.get(pc) || assetByCode.get(String(pc)) || assetByCode.get(+pc);
      const fxOf = (a) => { if (!a) return ''; if (ex) { const v = sheetValue(a, 'Hardcoded', ex.column); if (v !== '' && v !== 0) return v; } const hit = Object.entries((a.sheets || {}).Hardcoded || {}).find(([hd, x]) => /(^|[^a-z])fx([^a-z]|$)|exchange rate/i.test(String(x.label || '') + ' ' + hd) && typeof x.value === 'number' && x.value !== 0); if (hit) return hit[1].value; const want = nk(hint && hint.cxLabel); /* the name the loaded Calculations sheet gives CX, when it is being checked */ const named = want ? Object.entries((a.sheets || {}).Hardcoded || {}).find(([hd, x]) => (nk(x.label) === want || nk(hd) === want) && typeof x.value === 'number' && x.value !== 0) : null; return named ? named[1].value : ''; };
      for (const a of [viaCode, asset(p)]) { const v = fxOf(a); if (v !== '') return v; }
      return '';
    }, 'number'), { accept: /fx/i }));
    out.push(fx('CY', 'Drawn amount (reporting currency)', '=IFERROR(CQ5 / $CL5 × CN5, 0)', (p) => p.drawn_base, 'number'));
    out.push(fx('CZ', '', '(blank)', () => ''));
    out.push(fx('DA', '', hl('', '$E5') + ' (blank label)', () => ''));
    const rt = (letters, label, formula, get, type) => col(letters, label, formula, get, { type: type || 'text', group: 'Ratings' });
    out.push(rt('GQ', 'External Rating Fitch', '=AW5', (p) => grade(p.rating, 'fitch')));
    out.push(rt('GR', 'External Rating Moodys', '=AX5', (p) => grade(p.rating, 'moodys')));
    out.push(rt('GS', 'External Rating S&P', '=AY5', (p) => grade(p.rating, 'sp')));
    out.push(rt('GT', 'Fitch calc', '=IFNA(VLOOKUP(GQ5, Mapping!$AC$4:$AD$43, 2, 0), "")', (p) => grade(p.rating, 'fitch_numeric'), 'number'));
    out.push(rt('GU', 'Moodys calc', '=IFNA(VLOOKUP(GR5, Mapping!$AC$4:$AD$43, 2, 0), "")', (p) => grade(p.rating, 'moodys_numeric'), 'number'));
    out.push(rt('GV', 'SP calc', '=IFNA(VLOOKUP(GS5, Mapping!$AC$4:$AD$43, 2, 0), "")', (p) => grade(p.rating, 'sp_numeric'), 'number'));
    out.push(rt('GW', 'External calc', '=MAX(GT5:GV5)', (p) => grade(p.rating, 'external_numeric'), 'number'));
    out.push(rt('GX', 'External rating', '=IF(GW5 > 0, IF(GT5 = GW5, GQ5, IF(GU5 = GW5, GR5, GS5)), "NR")', (p) => grade(p.rating, 'external_grade')));
    out.push(rt('GY', 'Current rating', '=IF(U5 <> "NR", U5, GX5)', (p) => grade(p.rating, 'current_grade')));
    out.push(rt('GZ', 'Internal calc', '=IFNA(VLOOKUP(U5, Mapping!$AC$4:$AD$43, 2, 0), "")', (p) => grade(p.rating, 'internal_numeric'), 'number'));
    out.push(rt('HA', 'Current calc', '=MAX(GZ5, GW5)', (p) => grade(p.rating, 'current_numeric'), 'number'));
    out.push(rt('HB', 'INVGRD', `=IF(HA5 > ${(res.config || {}).ig_threshold}, "SUB IG", "IG") (Scope shows unrated as NR)`, (p) => (p.rating ? (p.rating.status === 'rated' ? p.rating.ig_label : 'NR') : '')));
    const CL = classificationLabels(res);
    HARDCODED_LABELS.forEach((label, k) => {
      const letters = colName(colIndex('HE') + k);
      const twin = HARDCODED_LABELS.some((l) => l !== label && nk(l) === nk(label)); // "End of NC/MW" and "End of NC / MW": the workbook's MATCH tells them apart, so each takes only the column of its exact name
      let formula = hc(label), get = twin ? (p) => { const all = (asset(p) || {}).sheets && asset(p).sheets.Hardcoded; const e = (t) => String(t === null || t === undefined ? '' : t).trim().toLowerCase(); const hit = all && Object.entries(all).find(([hd, x]) => e(x.label) === e(label)); return hit && hit[1].value !== null && hit[1].value !== undefined ? hit[1].value : ''; } : (p) => sheetValue(asset(p), 'Hardcoded', label), type = /order|upfront|offering/i.test(label) ? 'number' : 'text';
      if (letters === 'HW') { formula = '=IF(HV5 > 0, (HV5 − HR5) / (AM5 − HR5), "")'; get = (p) => { const a = asset(p); return a && isNum(a.protected_life_fraction) ? a.protected_life_fraction : ''; }; type = 'number'; }
      if (letters === 'ID') { formula = '=IFERROR(YEARFRAC(HR5, AM5), 0)'; get = (p) => workbookTenor(asset(p), p.maturity_date); type = 'number'; }
      if (/jurisdiction|classification|country tier/i.test(label)) get = (p) => { // HX–IC: the nth Hardcoded column named like the label (IB = the second "… Sector Classification"; HY never a sector one)
        const a = asset(p); const all = (a && a.sheets && a.sheets.Hardcoded) || {}; const nth = / \(investor\)$/.test(label) ? 1 : 0, k2 = nk(label.replace(' (investor)', '')), excl = /^classification$/i.test(label) ? 'sector' : null;
        const es = Object.entries(all).filter(([hd, x]) => !excl || !(nk(hd).includes(excl) || nk(x.label).includes(excl)));
        const exact = es.filter(([hd, x]) => nk(x.label) === k2 || nk(hd) === k2), loose = es.filter(([hd, x]) => nk(hd).includes(k2) || nk(x.label).includes(k2));
        const hit = exact[nth] || loose[nth] || (nth ? null : exact[0] || loose[0]);
        return hit ? (hit[1].value === null ? '' : hit[1].value) : '';
      };
      out.push(col(letters, CL[label] || label, formula, get, { type, group: 'Additional AUM Data (Hardcoded)' }));
    });
    ESG_LABELS.forEach((label, k) => {
      const letters = colName(colIndex('II') + k);
      const fromHc = label === 'Shareholders';
      out.push(col(letters, label, fromHc ? hc(label) : es(label), (p) => { const a = asset(p); if (!fromHc && a && a.sheetExact && !excelFinds(p, a, 'ESG Hardcoded')) return ''; /* the workbook's MATCH on the identification ID finds no row */ return sheetValue(a, fromHc ? 'Hardcoded' : 'ESG Hardcoded', label); }, { type: /score|ghg/i.test(label) ? 'number' : 'text', group: 'ESG Data' }));
    });
    const ge = (letters, label, formula, get, type) => col(letters, label, formula, get, { type: type || 'text', group: 'Geography', sum: type === 'number' });
    out.push(ge('IY', 'Group code', '=XLOOKUP($D5, Mapping!$S:$S, Mapping!$U:$U)', (p) => { const a = asset(p); return a ? a.attrs.transaction_group : ''; }));
    out.push(Object.assign(ge('IZ', `${attr} territory`, '=XLOOKUP($A5, Mapping!$AA:$AA, Mapping!$Z:$Z)', (p) => p.investor_label), { accept: /territory/i }));
    out.push(ge('JA', 'EUR exposure', '=SUM(CP5)', (p) => p.nominal_eur, 'number'));
    out.push(ge('JB', 'EUR funded', '=SUM(CR5)', (p) => p.drawn_eur, 'number'));
    out.push(ge('JC', 'Country', hl('Country'), (p) => rawOf(p, H('Country'))));
    out.push(ge('JD', 'Sector', hl('Sector'), (p) => rawOf(p, H('Sector'))));
    out.push(ge('JE', 'Subsector', hc('Subsector'), (p) => sheetValue(asset(p), 'Hardcoded', 'Subsector')));
    out.push(ge('JF', '', '(blank)', () => ''));
    out.push(ge('JG', 'Description', hc('Description'), (p) => sheetValue(asset(p), 'Hardcoded', 'Description')));
    out.push(col('—', 'Excluded (Scope)', 'not in the workbook: a row the workbook would zero or break, with its reason (Data › Issues)', (p) => (p.excluded ? p.exclusionReason : ''), { group: 'Scope' }));
    return out;
  }

  // ---------- the Calculations sheet: the per-asset split (DB to GK) ----------
  function assetColumns(res) {
    const attr = (res.config || {}).attribution_label || 'Group', disp = res.displayCurrency || 'EUR';
    const viewsDef = Object.fromEntries((res.inputs && res.inputs.views || []).map((v) => [v.view, v]));
    const lists = (res.platforms || []).filter((p) => viewsDef[p.id] && viewsDef[p.id].def === 'list');
    const order = new Map((res.assets || []).filter((a) => a.inActiveList).map((a, i) => [a.code, i + 1])), outRank = new Map((res.rows || []).map((r) => [r.code, r.rank]));
    const col = (letters, label, formula, get, opts) => Object.assign({ letters, label, formula, get, type: 'number', group: 'Split Calculations AUM', sum: true }, opts || {});
    const out = [
      col('DB', '', '=Active_Assets_Unique (the code names of Mapping › Active Assets)', (a) => a.code_name, { type: 'text', group: 'Assets' }),
      col('DC', '', '=IFERROR(XLOOKUP($DB5, Mapping!$Q:$Q, Mapping!$S:$S), "")', (a) => a.code, { type: 'text', group: 'Assets' }),
      col('DD', '', '=FILTER($DB$5:$DB$6590, $DI$5:$DI$6590 > 0): the assets with exposure in the selected view (the Output list)', (a) => ((a.platform[res.platformId] || {}).nominal > 0 ? a.code_name : ''), { type: 'text', group: 'Assets' }),
      col('DE', '', '=IFERROR(XLOOKUP(DD5, $DB$5:$DB$1149, $DF$5:$DF$1149), 0): the listed asset\'s number', (a) => (outRank.has(a.code) ? order.get(a.code) : ''), { group: 'Assets', sum: false }),
      col('DF', '', '=IFERROR(IF(NOT(ISBLANK(DB5)), 1, NA()) + DF4, 0): running number', (a) => order.get(a.code) || '', { group: 'Assets', sum: false }),
      col('DH', '', '=$K5 & $D5 (position level)', () => '', { type: 'text', group: 'Assets' }),
      col('DI', `=Output!G8 (${res.platform ? res.platform.label : ''})`, '=INDEX($DL5:$EU5,, MATCH(DI$3, Calculations!$DL$2:$EU$2, 0))', (a) => (a.platform[res.platformId] || {}).nominal),
      col('DK', 'Commitment', '=SUMIF($D:$D, $DC5, $CT:$CT)', (a) => a.commitment),
      col('DL', 'Infrastructure debt platform', '=SUMIF($D:$D, $DC5, $CP:$CP)', (a) => a.nominal),
    ];
    for (const label of res.investorColumns || []) out.push(col('DM…EN', label, `=SUMIF($F:$F, "${label}" & $DC5, $CP:$CP)`, (a) => (a.byInvestor.get(label) || {}).nominal || 0, { investor: label }));
    for (const p of lists) if (!p.lookThroughOf) out.push(col('DM…EN', p.id, '= ' + (viewsDef[p.id].formula || ''), (a) => (a.platform[p.id] || {}).nominal || 0));
    out.push(col('EO', attr, `=SUMPRODUCT(DL5:EN5, $DL$3:$EN$3): each column × its ${attr} ownership`, (a) => a.group_nominal));
    for (const p of lists) if (p.lookThroughOf) out.push(col('EQ…ES', p.id, '= ' + (viewsDef[p.id].formula || ''), (a) => (a.platform[p.id] || {}).nominal || 0));
    const dr = { group: 'Split calculations Drawn Amount' };
    out.push(col('FA', `=DI4 (${res.platform ? res.platform.label : ''})`, '=INDEX($FB5:$GK5,, MATCH(DI$3, Calculations!$FB$2:$GK$2, 0))', (a) => (a.platform[res.platformId] || {}).drawn, dr));
    out.push(col('FC', 'Infrastructure debt platform', '=SUMIF($D:$D, $DC5, $CY:$CY)', (a) => a.drawn, dr));
    for (const label of res.investorColumns || []) out.push(col('FD…GE', label, `=SUMIF($F:$F, "${label}" & $DC5, $CY:$CY)`, (a) => (a.byInvestor.get(label) || {}).drawn || 0, Object.assign({ investor: label }, dr)));
    for (const p of lists) if (!p.lookThroughOf) out.push(col('FD…GE', p.id, '= the same formula over the drawn columns', (a) => (a.platform[p.id] || {}).drawn || 0, dr));
    out.push(col('GF', attr, '=SUMPRODUCT(FB5:GE5, $FB$3:$GE$3)', (a) => a.group_drawn, dr));
    for (const p of lists) if (p.lookThroughOf) out.push(col('GH…GJ', p.id + ' draw', '= the same formula over the drawn columns', (a) => (a.platform[p.id] || {}).drawn || 0, dr));
    return out.map((c) => Object.assign(c, { unitLabel: c.type === 'number' ? disp : undefined }));
  }

  // ---------- the Output sheet: the header row in the workbook's order ----------
  /**
   * The investor columns in the order the workbook's own Output sheet lists them (ref: that sheet's grid, when it is
   * loaded for Check my data): the header row is the one naming the most investor columns; a column it does not name
   * keeps its place after the others. Without the sheet: the Mapping order.
   */
  function investorOrder(res, ref, extra) {
    const all = (res.investorColumns || []).concat(extra || []), rows = (ref && ref.rows) || [];
    if (!rows.length || !all.length) return all;
    const key = new Map(all.map((l) => [nk(l), l]));
    let best = null, score = 1;
    for (let r = 0; r < Math.min(40, rows.length); r++) { const seen = []; for (const v of rows[r] || []) { const l = key.get(nk(v)); if (l && !seen.includes(l)) seen.push(l); } if (seen.length > score) { score = seen.length; best = seen; } }
    return best ? best.concat(all.filter((l) => !best.includes(l))) : all;
  }
  function outputColumns(res, ref) {
    const H = holdingsLookup(res), unit = (res.config || {}).unit || 1e6, disp = res.displayCurrency || 'EUR';
    const viewsDef = Object.fromEntries((res.inputs && res.inputs.views || []).map((v) => [v.view, v]));
    const lts = (res.platforms || []).filter((p) => viewsDef[p.id] && viewsDef[p.id].def === 'list' && p.lookThroughOf);
    // a view that has a look-through but is not an investor column (a region: several investors added up) has its own column
    // among the investors, as the workbook's Output has; in the sheet's order when it is loaded, else after the investors
    const regionOf = new Map(); for (const p of lts) { const b = (res.platforms || []).find((x) => x.id === p.lookThroughOf) || (res.platforms || []).find((x) => x !== p && !x.lookThroughOf && nk(x.id) === nk(p.lookThroughOf)); /* the same name, however it is capitalised or spaced */ if (b && !(res.investorColumns || []).some((l) => nk(l) === nk(b.id))) regionOf.set(b.id, b); }
    const investorCols = investorOrder(res, ref, Array.from(regionOf.keys()));
    // The workbook's Output looks an asset's descriptive values up in Calculations and takes the first row it meets: the asset's
    // first Holdings row in sheet order, whether or not that row is counted (Excel does not know which rows Scope leaves out).
    const firstRow = new Map(); for (const p of res.positions || []) { if (p.asset_code === null || p.asset_code === undefined || p.asset_code === '') continue; const k = String(p.asset_code), cur = firstRow.get(k); if (!cur || (isNum(p.line) && isNum(cur.line) && p.line < cur.line)) firstRow.set(k, p); }
    const first = (r) => (r.asset && firstRow.get(String(r.asset.code))) || (r.asset && r.asset.positions && r.asset.positions[0]) || null;
    /** A Holdings column by its row-2 name; the column remembers whether this Holdings sheet carries it (see `col`). */
    const hv = (label) => Object.assign((r) => rawOf(first(r), H(label)), { found: !!H(label), holdingsHeader: H(label) });
    const hcv = (label) => (r) => sheetValue(r.asset, 'Hardcoded', label);
    const esv = (label) => (r) => sheetValue(r.asset, 'ESG Hardcoded', label);
    const anyHc = (part) => (r) => { const all = (r.asset.sheets || {}).Hardcoded || {}; const k = nk(part), es = Object.entries(all); const hit = es.find(([hd, x]) => nk(x.label) === k || nk(hd) === k) || es.find(([hd, x]) => nk(x.label).includes(k) || nk(hd).includes(k)); return hit ? (hit[1].value === null ? '' : hit[1].value) : ''; };
    const inSheet = (sheet, label) => (r) => { const all = (r.asset.sheets || {})[sheet] || {}; const k = nk(label), es = Object.entries(all); const hit = es.find(([hd, x]) => nk(x.label) === k || nk(hd) === k) || es.find(([hd, x]) => nk(x.label).includes(k) || nk(hd).includes(k)); return hit ? (hit[1].value === null || hit[1].value === undefined ? '' : hit[1].value) : ''; };
    const hasIn = (sheet, label) => { const cols = ((((res.inputs || {}).sheets || {})[sheet] || {}).columns) || [], k = nk(label); return cols.some((c) => nk(c.output) === k || nk(c.header) === k || nk(c.output).includes(k) || nk(c.header).includes(k)); };
    /** A column of the workbook's Output that Scope reads from wherever the workbook keeps it: Holdings, else Hardcoded, else ESG Hardcoded; marked as not carried when none has it. */
    const anywhere = (label, also) => { const names = [label].concat(also || []); for (const n of names) if (H(n)) return hv(n); for (const sh of ['Hardcoded', 'ESG Hardcoded']) for (const n of names) if (hasIn(sh, n)) return inSheet(sh, n); return Object.assign(() => '', { found: false }); };
    const esg = (label, also) => { const names = [label].concat(also || []); for (const n of names) if (hasIn('ESG Hardcoded', n)) return inSheet('ESG Hardcoded', n); for (const n of names) if (hasIn('Hardcoded', n)) return inSheet('Hardcoded', n); return Object.assign(() => '', { found: false }); };
    /** An ESG Hardcoded column by its exact name only (a short name such as "Sector" must not pick up "Subsector"). */
    const esgExact = (names) => { const cols = ((((res.inputs || {}).sheets || {})['ESG Hardcoded'] || {}).columns) || []; const ks = names.map(nk); const c = cols.find((x) => ks.includes(nk(x.output)) || ks.includes(nk(x.header))); if (!c) return Object.assign(() => '', { found: false }); return (r) => { const all = (r.asset.sheets || {})['ESG Hardcoded'] || {}; const hit = Object.entries(all).find(([hd, x]) => ks.includes(nk(x.label)) || ks.includes(nk(hd))); return hit && hit[1].value !== null && hit[1].value !== undefined ? hit[1].value : ''; }; };
    /** The workbook's Output shows spreads and fees in basis points: a percentage (below 20) × 100, a decimal rate (below 0.5) × 10,000 (Settings › spread unit sets it for all). */
    const su = ((res.config || {}).spreadUnit) || 'auto';
    // the unit is read for the column as a whole: when most of its values are percentages (0.5 to 20), a small one (0.35) is a percentage too (35 bps), not a decimal rate
    const bps = (get) => {
      let unitOf = null;
      const column = () => { if (unitOf) return unitOf; let pct = 0, rate = 0; for (const x of res.rows || []) { let v; try { v = get(x); } catch (e) { continue; } v = typeof v === 'number' ? v : toNum(v); if (!isNum(v) || v === 0) continue; const a = Math.abs(v); if (a < 0.5) rate++; else if (a < 20) pct++; } unitOf = pct > rate ? 'percent' : 'each'; return unitOf; };
      return Object.assign((r) => { const raw = get(r), v = typeof raw === 'number' ? raw : toNum(raw); if (!isNum(v) || v === 0) return raw; if (su === 'bps') return v; if (su === 'percent' || (column() === 'percent' && Math.abs(v) < 20)) return v * 100; return Math.abs(v) < 0.5 ? v * 10000 : Math.abs(v) < 20 ? v * 100 : v; }, { found: get.found });
    };
    const col = (label, get, opts) => Object.assign({ label, get, type: 'text', group: 'Output' }, get && get.found === false ? { exists: false } : {}, get && get.holdingsHeader ? { holdingsHeader: get.holdingsHeader } : {}, opts || {});
    const m = (source) => ({ type: 'number', unitLabel: `${disp} m`, source, sum: true });
    const R = (r, k) => (r.asset && r.asset.rating ? r.asset.rating[k] : '');
    const out = [
      col('Code name', (r) => r.code_name, { source: 'Scope: the asset (Calculations DD); the workbook heads this column with the view\'s name' }),
      col('Project name', (r) => r.name, { source: 'Scope: Mapping › Security Mapping R (a column of Scope\'s own, not in the workbook\'s Output)', scopeOnly: true }),
      col(`Selection exposure (${disp})`, (r) => r.exposure_m, Object.assign(m('Calculations DI ÷ 1,000,000'), { aliases: ['Selection exposure'] })),
      col(`Selection drawn amount (${disp})`, (r) => r.drawn_m, Object.assign(m('Calculations FA ÷ 1,000,000'), { aliases: ['Selection exposure - drawn', 'Selection drawn amount'] })),
      col('IC date', (r) => r.asset.attrs.ic_date, { type: 'date', source: 'Calculations HQ' }),
      col('Chronological order', (r) => r.asset.attrs.chronological_order, { type: 'number', source: 'Calculations HE' }),
      col('Country', hv('Country code'), { source: 'Calculations AI', aliases: ['Country Code'] }),
      col('Jurisdiction Tier', anyHc('jurisdiction'), { source: 'Calculations HX' }),
      col('Sector', hv('Sector'), { source: 'Calculations AL' }), col('Subsector', hcv('Subsector'), { source: 'Calculations HF' }), col('Business Model', hcv('Cashflow Type'), { source: 'Calculations HG', aliases: ['Cashflow Type'] }),
      col('Brownfield / Greenfield', hv('Brownfield / Greenfield'), { source: 'Calculations AR' }), col('Primary / Secondary', hv('Primary / Secondary'), { source: 'Calculations AA' }),
      col('Currency', (r) => r.currency, { source: 'Calculations AG' }), col('Bullet', hv('Bullet / Amortizing'), { source: 'Calculations AJ', aliases: ['Bullet / Amortizing'] }), col('Maturity date', (r) => r.maturity_date, { type: 'date', source: 'Calculations AM' }),
      col('Fixed / Floating', (r) => r.fixed_floating, { source: 'Calculations AP' }), col('Description', hcv('Description'), { source: 'Calculations HJ' }), col('Listed / Unlisted', hv('Listed / Unlisted'), { source: 'Calculations X' }),
      col('Format', hv('Format'), { source: 'Calculations AN' }), col('Shareholders', hcv('Shareholders'), { source: 'Calculations IM' }), col('Origination', hcv('Origination'), { source: 'Calculations HK' }),
      col('Staff Closing', hcv('Staff Closing'), { source: 'Calculations HL' }), col('Staff Monitoring', hv('Staff Monitoring'), { source: 'Calculations S' }), col('MO monitoring', hv('FMCG monitoring'), { source: 'Calculations CG', aliases: ['FMCG monitoring'] }),
      col('Infra code', hv('Infra code'), { source: 'Calculations Q' }), col('Project name', hv('Project code'), { source: 'Calculations J', aliases: ['Project code'] }), col('Borrower name', hv('Borrower Name'), { source: 'Calculations AO' }),
    ];
    // the three investor blocks of the workbook's Output (AuM, Drawn, Undrawn): the totals, the group and third parties,
    // each investor in the sheet's order, then the look-through ("Incl. part in Funds") views. Undrawn = exposure − drawn.
    const attr = (res.config || {}).attribution_label || 'Group', groupView = (res.inputs && res.inputs.views || []).find((v) => v.def === 'group');
    const groupLabel = (groupView && groupView.view) || attr, groupAlso = [attr, 'Group'].filter((x) => nk(x) !== nk(groupLabel));
    const ltBase = (p) => p.lookThroughOf || p.id.replace(/\s*incl.*$/i, ''); // the workbook may head a look-through column with the investor's name alone
    const ltName = (p) => p.id.replace(/\s*incl.*$/i, '') + ' Incl. part in Funds';
    const pv = (r, p, k) => ((r.asset.platform[p.id] || {})[k] || 0) / unit, inv = (r, k, label) => (r[k] || {})[label] || 0;
    const A = { group: 'AuM' }, D = { group: 'Drawn' }, U2 = { group: 'Undrawn' };
    out.push(col('Total exposure', (r) => r.total_nominal_m, Object.assign(m('Calculations DL'), { aliases: ['Infrastructure debt platform'] }, A)),
      col('Commitment', (r) => r.total_commitment_m, Object.assign(m('Calculations DK'), { aliases: ['Initial commitment (QC)', 'commitment (QC)'] }, A)),
      col(groupLabel, (r) => r.group_nominal_m, Object.assign(m('Calculations EO: each investor column × its ' + attr + ' ownership'), { aliases: groupAlso }, A)),
      col('Third Parties', (r) => r.third_party_nominal_m, Object.assign(m('Total exposure − ' + groupLabel), A)));
    const viewSrc = (label) => m('the view "' + label + '" (several investor columns added up): ' + ((viewsDef[label] || {}).formula || ''));
    for (const label of investorCols) out.push(regionOf.has(label) ? col(label, (r) => pv(r, regionOf.get(label), 'nominal'), Object.assign(viewSrc(label), { view: label }, A)) : col(label, (r) => inv(r, 'investors', label), Object.assign(m('Calculations DM:EN'), { investor: label }, A)));
    for (const p of lts) out.push(col(ltName(p), (r) => pv(r, p, 'nominal'), Object.assign(m('Calculations EQ:ES · ' + (viewsDef[p.id].formula || '')), { aliases: [p.id, ltBase(p)], lookThrough: p.id }, A)));
    out.push(col('Drawn amounts', (r) => r.total_drawn_m, Object.assign(m('Calculations FC'), D)),
      col('Drawn %age', (r) => (r.total_nominal_m ? r.total_drawn_m / r.total_nominal_m : ''), Object.assign({ type: 'number', decimals: 4, source: 'Drawn amounts ÷ Total exposure (1 = 100%)' }, D)),
      col(groupLabel, (r) => r.group_drawn_m, Object.assign(m('Calculations GF'), { aliases: groupAlso }, D)),
      col('Third Parties', (r) => r.third_party_drawn_m, Object.assign(m('Drawn amounts − ' + groupLabel), D)));
    for (const label of investorCols) out.push(regionOf.has(label) ? col(label, (r) => pv(r, regionOf.get(label), 'drawn'), Object.assign(viewSrc(label), { view: label, aliases: [label + ' (drawn)'] }, D)) : col(label, (r) => inv(r, 'investors_drawn', label), Object.assign(m('Calculations FD:GE'), { investor: label, aliases: [label + ' (drawn)'] }, D)));
    for (const p of lts) out.push(col(ltName(p), (r) => pv(r, p, 'drawn'), Object.assign(m('Calculations GH:GJ · ' + (viewsDef[p.id].formula || '')), { aliases: [p.id, ltBase(p), ltBase(p) + ' draw'], lookThrough: p.id }, D)));
    out.push(col('Amount', (r) => r.total_nominal_m - r.total_drawn_m, Object.assign(m('Total exposure − Drawn amounts'), U2)),
      col(groupLabel, (r) => r.group_nominal_m - r.group_drawn_m, Object.assign(m(groupLabel + ': exposure − drawn'), { aliases: groupAlso }, U2)),
      col('Third Parties', (r) => r.third_party_nominal_m - r.third_party_drawn_m, Object.assign(m('Third Parties: exposure − drawn'), U2)));
    for (const label of investorCols) out.push(regionOf.has(label) ? col(label, (r) => pv(r, regionOf.get(label), 'nominal') - pv(r, regionOf.get(label), 'drawn'), Object.assign(m('the view\'s exposure − its drawn amount'), { view: label }, U2)) : col(label, (r) => inv(r, 'investors', label) - inv(r, 'investors_drawn', label), Object.assign(m('the investor\'s exposure − its drawn amount'), { investor: label }, U2)));
    for (const p of lts) out.push(col(ltName(p), (r) => pv(r, p, 'nominal') - pv(r, p, 'drawn'), Object.assign(m('the view\'s exposure − its drawn amount'), { aliases: [p.id, ltBase(p)], lookThrough: p.id }, U2)));
    const T = { group: 'Terms' };
    out.push(col('All-in spread (bps)', bps(hv('All-in spread (bps)')), Object.assign({ type: 'number', source: 'Calculations N' }, T)), col('Spread %', bps(hv('Spread')), Object.assign({ type: 'number', source: 'Calculations T', aliases: ['Spread'] }, T)),
      col('Upfront', bps(hcv('Upfront')), Object.assign({ type: 'number', source: 'Calculations HM' }, T)), col('Floored', hv('Floored'), Object.assign({ source: 'Calculations AS' }, T)), col('Yield', hv('Yield'), Object.assign({ type: 'number', source: 'Calculations AB' }, T)),
      col('Prepayment protection (1)', hcv('Prepayment protection (1)'), Object.assign({ source: 'Calculations HN' }, T)), col('Prepayment protection (2)', hcv('Prepayment protection (2)'), Object.assign({ source: 'Calculations HO' }, T)),
      col('End of NC / MW', hcv('End of NC / MW'), Object.assign({ source: 'Calculations HV' }, T)), col('% of time protected', (r) => (isNum(r.asset.protected_life_fraction) ? r.asset.protected_life_fraction : ''), Object.assign({ type: 'number', decimals: 4, source: 'Calculations HW' }, T)),
      col('Current Maturity', hv('Current Maturity'), Object.assign({ source: 'Calculations R' }, T)), col('Maturity at inception', (r) => workbookTenor(r.asset, r.asset && r.asset.maturity_date), Object.assign({ type: 'number', decimals: 2, source: 'Calculations ID' }, T)),
      col('Current WAL', hv('Current WAL'), Object.assign({ type: 'number', source: 'Calculations AT' }, T)), col('WAL at inception', anywhere('WAL at inception'), Object.assign({ type: 'number', source: 'the workbook\'s own column' }, T)),
      col('Current duration', hv('Current duration'), Object.assign({ type: 'number', source: 'Calculations Z' }, T)), col('Duration at inception', anywhere('Duration at inception'), Object.assign({ type: 'number', source: 'the workbook\'s own column' }, T)),
      col('IC date', (r) => r.asset.attrs.ic_date, Object.assign({ type: 'date', source: 'Calculations HQ' }, T)), col('Financial Close', hv('Financial Close'), Object.assign({ source: 'Calculations AF' }, T)),
      col('Funding date', (r) => workbookFunding(r.asset, r.funding_date), Object.assign({ type: 'date', source: 'Calculations HR' }, T)), col('Expected COD if greenfield', hcv('Expected COD if greenfield'), Object.assign({ source: 'Calculations HS' }, T)),
      col('Total debt offering', (r) => r.asset.attrs.total_transaction_size, Object.assign({ type: 'number', source: 'Calculations HT' }, T)));
    const G = { group: 'Ratings' };
    out.push(col('Current rating', (r) => r.rating, Object.assign({ source: 'Calculations GY' }, G)), col('Current rating calculation', (r) => r.rating_numeric, Object.assign({ type: 'number', source: 'Calculations HA', aliases: ['Current calc'] }, G)),
      col('Internal rating', (r) => r.internal_grade, Object.assign({ source: 'Calculations U' }, G)), col('Internal rating calculation', (r) => R(r, 'internal_numeric'), Object.assign({ type: 'number', source: 'Calculations GZ', aliases: ['Internal calc'] }, G)),
      col('External rating', (r) => r.external_grade, Object.assign({ source: 'Calculations GX' }, G)), col('External rating calculation', (r) => R(r, 'external_numeric'), Object.assign({ type: 'number', source: 'Calculations GW', aliases: ['External calc'] }, G)),
      col('External Rating Fitch', (r) => R(r, 'fitch'), Object.assign({ source: 'Calculations GQ' }, G)), col('External Rating Moodys', (r) => R(r, 'moodys'), Object.assign({ source: 'Calculations GR' }, G)), col('External Rating S&P', (r) => R(r, 'sp'), Object.assign({ source: 'Calculations GS' }, G)),
      col('IG / Sub IG', (r) => (r.rating_status === 'rated' ? r.ig_label : 'NR'), Object.assign({ source: 'Calculations HB', aliases: ['INVGRD'] }, G)), col('Initial rating', hv('Initial Rating'), Object.assign({ source: 'Calculations AV' }, G)),
      col('Country rating', anywhere('Country rating'), Object.assign({ source: 'the workbook\'s own column' }, G)), col('Country rating calculation', anywhere('Country rating calculation'), Object.assign({ type: 'number', source: 'the workbook\'s own column' }, G)), col('Country rating category', anywhere('Country rating category'), Object.assign({ source: 'the workbook\'s own column' }, G)),
      col('Watchlist', hcv('Watchlist'), Object.assign({ source: 'Calculations HU' }, G)), col('Lock-up', anywhere('Lock-up'), Object.assign({ source: 'the workbook\'s own column' }, G)), col('Default', anywhere('Default'), Object.assign({ source: 'the workbook\'s own column' }, G)));
    const C = { group: 'Covenants' };
    // the Output lists the covenant columns in the Calculations order except that Leverage lock-up comes before Leverage covenant
    const covenantLabels = HOLDINGS_LABELS.slice(HOLDINGS_LABELS.indexOf('DSCR - 1 year'), HOLDINGS_LABELS.indexOf('LTV trend') + 1);
    const li = covenantLabels.indexOf('Leverage covenant'); if (li >= 0 && covenantLabels[li + 1] === 'Leverage lock-up') { covenantLabels[li] = 'Leverage lock-up'; covenantLabels[li + 1] = 'Leverage covenant'; }
    for (const label of covenantLabels) out.push(col(label === 'Latest leverage' ? 'Latest reported leverage' : label, hv(label), Object.assign({ source: 'Calculations AZ:CF' }, label === 'Latest leverage' ? { aliases: ['Latest leverage'] } : {}, C)));
    // the ESG columns of the workbook's Output, read from ESG Hardcoded (else Hardcoded) by their names
    const E = { group: 'ESG', source: 'ESG Hardcoded' }, greenLabel = (() => { const c = ((((res.inputs || {}).sheets || {})['ESG Hardcoded'] || {}).columns || []).find((x) => /green label/i.test(x.output || '') || /green label/i.test(x.header || '')); return c ? (c.output || c.header) : 'Green label'; })();
    out.push(col('E Rating', esg('E Rating'), E), col('S Rating', esg('S Rating'), E), col('G Rating', esg('G Rating'), E), col('Country Rating', esg('Country Rating'), E), col('ESG Rating', esg('ESG Rating', ['ESG Score']), E),
      col('Aligned', esg('Aligned', ['Aligned Sector']), Object.assign({ aliases: ['Aligned Sector'] }, E)), col('Sector', esgExact(['Sector', 'Taxonomy Sector', 'CBI Sector']), E), col('Subsector', esg('Subsector'), E), col('Subsubsector', esg('Subsubsector', ['Subsubsecotr', 'Sub subsector']), Object.assign({ aliases: ['Subsubsecotr'] }, E)), col('Asset type', esg('Asset type'), E), col('Asset specific', esg('Asset specific'), E),
      col(greenLabel, esg('Green label'), E), col('Scope 1', esg('Scope 1'), Object.assign({ type: 'number' }, E)), col('Scope 2', esg('Scope 2'), Object.assign({ type: 'number' }, E)), col('Scope 3', esg('Scope 3'), Object.assign({ type: 'number' }, E)),
      col('Scope 1+2', esg('Scope 1+2', ['Scope 12', 'Scope 1 + 2']), Object.assign({ type: 'number' }, E)), col('All Scopes', esg('All Scopes'), Object.assign({ type: 'number' }, E)));
    const X = { group: 'Classification' }, CL = classificationLabels(res);
    out.push(col(CL['Part of Global Strategy'], hasIn('Hardcoded', 'global strategy') ? anyHc('global strategy') : (r) => (r.asset && r.asset.group_nominal > 0 ? 'TRUE' : ''), Object.assign({ source: hasIn('Hardcoded', 'global strategy') ? 'Hardcoded' : `no Hardcoded column of this name: TRUE when ${attr} holds part of the asset (its exposure is above 0)` }, X)), col(CL['Jurisdiction Tier'], anyHc('jurisdiction'), Object.assign({ source: 'Calculations HX' }, X)),
      col('STEC', anyHc('stec'), Object.assign({ source: 'Hardcoded' }, X)), col('Spread / STEC', anyHc('spread / stec'), Object.assign({ source: 'Hardcoded' }, X)), col(CL.Compartment, anyHc('compartment'), Object.assign({ source: 'Hardcoded' }, X)),
      col(CL.Classification, (r) => { const all = (r.asset.sheets || {}).Hardcoded || {}; const hit = Object.entries(all).find(([hd, x]) => /classification$/i.test(hd) && !/sector/i.test(hd)); return hit ? (hit[1].value === null ? '' : hit[1].value) : ''; }, Object.assign({ source: 'Calculations HY' }, X)),
      col(CL['Sector classification'], (r) => { const all = (r.asset.sheets || {}).Hardcoded || {}; const hit = Object.entries(all).find(([hd]) => /sector classification/i.test(hd)); return hit ? (hit[1].value === null ? '' : hit[1].value) : ''; }, Object.assign({ source: 'Calculations HZ' }, X)),
      col('TICCS Code', anyHc('ticcs code'), Object.assign({ source: 'Calculations IA' }, X)), col('TICCS Sector', anyHc('ticcs sector'), Object.assign({ source: 'Hardcoded' }, X)), col('TICCS Subsector', anyHc('ticcs subsector'), Object.assign({ source: 'Hardcoded' }, X)),
      col(CL['Sector classification (investor)'], (r) => { const all = (r.asset.sheets || {}).Hardcoded || {}; const hits = Object.entries(all).filter(([hd]) => /sector classification/i.test(hd)); return hits.length > 1 ? (hits[1][1].value === null ? '' : hits[1][1].value) : ''; }, Object.assign({ source: 'Calculations IB' }, X)),
      col(CL['Country Tier'], anyHc('country tier'), Object.assign({ source: 'Calculations IC' }, X)));
    return out;
  }


  Scope.workbookLayout = { positionColumns, assetColumns, outputColumns, isNum, toNum, nk, colName, colIndex };
})(typeof window !== 'undefined' ? window : globalThis);
