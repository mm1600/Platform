/* Scope · checking Scope's figures against your own data (js/analysis/tieout.js).
 *
 * Registers Scope.tieout. Two kinds of check, both run on the workbook you have loaded (never on the demo or test files):
 *
 *   tieout.compare(res, ref)   the tie-out: Scope's result against the workbook's own Output and Calculations sheets,
 *                              when the workbook was loaded with those tabs. They are read for this comparison only and
 *                              never feed the calculation. Output: asset by asset, every column Scope also produces.
 *                              Calculations: position by position (rows 5 onwards, matched by the backend identifier in C)
 *                              and asset by asset in the per-asset split (DB to GK, matched by the code name in DB).
 *   tieout.internal(res, LT)   checks that hold for any workbook: every position counted or excluded with a reason, the
 *                              investor columns add up to each asset, the group share, each view and the Output rows add
 *                              up, the headline figures equal the sum of the rows, look-through reconciles, and the
 *                              workbook formula checks (Data › Checks) passed.
 *   tieout.context(grid, res)  the view and currency the workbook's Output sheet was saved on (Output!G8 and G6), so the
 *                              caller can run Scope on the same view and currency before comparing.
 *
 * Each check returns { id, area, title, status: 'pass' | 'fail' | 'warn' | 'skip', detail, compared, differences,
 * examples: [{ where, item, workbook, scope, diff }] }. Amounts are compared to one currency unit (0.000001 in millions);
 * other numbers to 0.0001%; text ignoring capitals and spaces, with blank, 0 and Excel errors read as the same empty value
 * (Excel shows an empty looked-up cell as 0).
 */
(function (global) {
  'use strict';
  const Scope = global.Scope;
  const TO = (Scope.tieout = {});
  const isNum = (v) => typeof v === 'number' && isFinite(v);
  const nk = (s) => String(s === null || s === undefined ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');
  const EXCEL_ERR = /^#(n\/a|ref!|value!|div\/0!|name\?|null!|num!|spill!|calc!|getting_data)$/i;
  const isErr = (v) => typeof v === 'string' && EXCEL_ERR.test(v.trim());
  const colName = (i) => { let s = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const colIndex = (l) => String(l).toUpperCase().split('').reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
  const MAX_EXAMPLES = 25;
  TO.REFERENCE_SHEETS = ['Output', 'Calculations'];

  // ---------- reading cells ----------
  const cell = (g, r, c) => { const row = g && g.rows && g.rows[r]; const v = row ? row[c] : undefined; return v === undefined ? null : v; };
  const blank = (v) => v === null || v === undefined || (typeof v === 'string' && (v.trim() === '' || EXCEL_ERR.test(v.trim())));
  /** A number from a cell (numbers typed as text too: "1,234.5", "(5)"), else null. */
  function num(v) {
    if (isNum(v)) return v;
    if (typeof v !== 'string') return null;
    let s = v.trim().replace(/[\s,€£$]/g, '');
    if (!s) return null;
    let neg = false; if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return null;
    return neg ? -+s : +s;
  }
  /** 'yyyy-mm-dd' from an Excel date number, a Date or date text; '' when there is none. */
  function isoDay(v) {
    if (blank(v)) return '';
    if (isNum(v)) return v > 20000 && v < 80000 ? new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000).toISOString().slice(0, 10) : String(v);
    const d = Scope.util.parseDate(v);
    return d ? d.toISOString().slice(0, 10) : String(v).trim();
  }
  /** Text as compared: blank, 0 and Excel errors are one empty value; capitals and runs of spaces ignored. */
  // flags: No, N, FALSE, 0 and a blank are the same (off); Yes, Y and TRUE are the same (on)
  const text = (v) => { if (blank(v) || v === 0 || v === '0' || v === false) return ''; if (v === true) return 'yes'; const t = String(v).trim().replace(/\s+/g, ' ').toLowerCase(); return /^(false|no|n)$/.test(t) ? '' : /^(true|yes|y)$/.test(t) ? 'yes' : t; };

  /**
   * Compare one value. `kind` is 'amount' (tolerance `unitTol`), 'number', 'date' or 'text'.
   * Returns null when they agree, else { workbook, scope, diff }.
   */
  function same(wb, sc, kind, unitTol) {
    if (kind === 'amount' || kind === 'number') {
      const a = num(wb), b = isNum(sc) ? sc : num(sc);
      if (a === null && b === null) return null;
      if ((a === null || a === 0) && (b === null || b === 0)) return null; // an empty amount and 0 are the same
      if (a === null || b === null) return { workbook: wb, scope: sc, diff: null };
      const tol = kind === 'amount' ? unitTol : 1e-6 * Math.max(Math.abs(a), Math.abs(b)) + 1e-9;
      return Math.abs(a - b) <= tol ? null : { workbook: a, scope: b, diff: b - a };
    }
    if (kind === 'date') { const none = (v) => (v === 0 || (typeof v === 'string' && /^0(\.0+)?$/.test(v.trim())) ? '' : v); const a = isoDay(none(wb)), b = isoDay(none(sc)); /* a date of 0 is an empty cell */ return a === b ? null : { workbook: a || '(blank)', scope: b || '(blank)', diff: null }; }
    const a = text(wb), b = text(isNum(sc) ? String(sc) : sc);
    if (a === b) return null;
    const an = num(wb), bn = isNum(sc) ? sc : num(sc); // "565" against 565
    if (an !== null && bn !== null && Math.abs(an - bn) <= 1e-6 * Math.max(Math.abs(an), Math.abs(bn)) + 1e-9) return null;
    return { workbook: blank(wb) ? '(blank)' : wb, scope: blank(sc) ? '(blank)' : sc, diff: null };
  }

  /** A check result with its counters; `add` records one comparison. */
  function newCheck(id, area, title, material) {
    const ck = { id, area, title, material: !!material, status: 'pass', detail: '', compared: 0, differences: 0, examples: [], maxDiff: 0 };
    ck.add = (where, item, d) => {
      ck.compared++;
      if (!d) return;
      ck.differences++;
      if (isNum(d.diff)) ck.maxDiff = Math.max(ck.maxDiff, Math.abs(d.diff));
      if (ck.examples.length < MAX_EXAMPLES) ck.examples.push({ where, item, workbook: d.workbook, scope: d.scope, diff: d.diff });
    };
    return ck;
  }
  function close(ck) {
    delete ck.add;
    if (ck.status === 'skip') return ck;
    if (ck.differences) ck.status = ck.material ? 'fail' : 'warn';
    if (!ck.detail) ck.detail = ck.differences ? `${ck.differences} of ${ck.compared} differ` : `${ck.compared} compared, all agree`;
    return ck;
  }
  const skip = (id, area, title, why) => ({ id, area, title, status: 'skip', detail: why, compared: 0, differences: 0, examples: [] });

  // ---------- the view and currency the workbook's Output was saved on ----------
  const SYMBOL = { '€': 'EUR', '£': 'GBP', $: 'USD', '¥': 'JPY' };
  /**
   * { view, viewCell, currency, currencyCell, platformId }: Output!G8 and Output!G6 as the workbook has them. When G8 is not
   * a view Scope knows, the first cell of rows 1 to 12 naming one is used instead. platformId is Scope's view of that name.
   */
  TO.context = function (grid, res) {
    const out = { view: '', viewCell: '', currency: '', currencyCell: '', platformId: null };
    if (!grid || !grid.rows) return out;
    const byKey = new Map((res.platforms || []).map((p) => [nk(p.id), p.id]).concat((res.platforms || []).map((p) => [nk(p.label), p.id])));
    const g8 = cell(grid, 7, 6);
    if (!blank(g8)) { out.view = String(g8).trim(); out.viewCell = 'G8'; out.platformId = byKey.get(nk(g8)) || null; }
    if (!out.platformId) {
      // a cell of rows 1 to 12 naming a view, but never one of a header row (a row naming several views or investors: the Output's own column heads)
      const invKey = new Set((res.investorColumns || []).map(nk));
      for (let r = 0; r < 12 && !out.platformId; r++) {
        const row = grid.rows[r] || []; let named = 0;
        for (let c = 0; c < row.length; c++) { const v = cell(grid, r, c); if (!blank(v) && typeof v === 'string' && (byKey.has(nk(v)) || invKey.has(nk(v)))) named++; }
        if (named > 1) continue;
        for (let c = 0; c < row.length; c++) {
          const v = cell(grid, r, c);
          if (!blank(v) && typeof v === 'string' && byKey.has(nk(v))) { out.view = v.trim(); out.viewCell = colName(c) + (r + 1); out.platformId = byKey.get(nk(v)); break; }
        }
      }
    }
    if (!out.platformId) { // no cell names the view (a values-only copy): the view whose amounts the "Selection exposure" column carries
      const hit = viewByAmounts(grid, res);
      if (hit) { out.platformId = hit.id; out.view = hit.label; out.viewCell = hit.where; out.inferred = true; }
    }
    const g6 = cell(grid, 5, 6);
    if (!blank(g6)) {
      const s = String(g6).trim(), up = s.toUpperCase();
      out.currency = /^[A-Z]{3}$/.test(up) ? up : SYMBOL[s.charAt(0)] || '';
      out.currencyCell = 'G6';
    }
    return out;
  };

  // ---------- matching rows ----------
  /** The column (index) of `grid` rows [r0, r1) whose values best match `keys` (a Map of nk(value) → record). */
  function keyColumn(grid, r0, r1, keys, onlyCols) {
    let best = null;
    const width = Math.max(0, ...grid.rows.slice(r0, r1).map((r) => (r ? r.length : 0)));
    for (let c = 0; c < width; c++) {
      if (onlyCols && !onlyCols.includes(c)) continue;
      let filled = 0, hit = 0;
      for (let r = r0; r < r1; r++) { const v = cell(grid, r, c); if (blank(v) || v === 0) continue; filled++; if (keys.has(nk(v))) hit++; }
      if (hit && (!best || hit > best.hit)) best = { col: c, hit, filled };
    }
    return best && best.hit >= Math.max(1, best.filled * 0.5) ? best : null;
  }

  /** The view whose per-asset amounts match the Output's "Selection exposure" column on the most rows (at least half), or null. */
  function viewByAmounts(grid, res) {
    let hr = -1, ec = -1;
    for (let r = 0; r < Math.min(40, grid.rows.length) && hr < 0; r++) (grid.rows[r] || []).forEach((v, c) => { if (hr < 0 && typeof v === 'string' && nk(v).indexOf('selectionexposure') === 0 && nk(v).indexOf('drawn') < 0) { hr = r; ec = c; } });
    if (hr < 0) return null;
    const assets = res.assets || [], keys = new Map();
    for (const a of assets) for (const v of [a.code_name, a.name, a.code]) if (!blank(v) && !keys.has(nk(v))) keys.set(nk(v), a);
    const kc = keyColumn(grid, hr + 1, grid.rows.length, keys); if (!kc) return null;
    const unit = (res.config || {}).unit || 1e6; let best = null, rows = 0;
    const score = new Map((res.platforms || []).map((p) => [p.id, 0]));
    for (let r = hr + 1; r < grid.rows.length; r++) {
      const a = keys.get(nk(cell(grid, r, kc.col))), w = num(cell(grid, r, ec)); if (!a || w === null) continue; rows++;
      for (const p of res.platforms || []) { const x = ((a.platform || {})[p.id] || {}).nominal; if (isNum(x) && Math.abs(x / unit - w) <= 1e-6 * Math.max(1, Math.abs(w))) score.set(p.id, score.get(p.id) + 1); }
    }
    for (const p of res.platforms || []) if (!best || score.get(p.id) > score.get(best.id)) best = p;
    return best && rows && score.get(best.id) >= rows / 2 ? { id: best.id, label: best.label || best.id, where: `the amounts of column ${colName(ec)}, ${score.get(best.id)} of ${rows} assets` } : null;
  }

  // ---------- the Output sheet ----------
  const AMOUNT_COL = (c) => c.type === 'number' && /\bm$/.test(c.unitLabel || '');
  /** Columns whose differences come from a decision Scope makes on purpose, with the reason shown beside them. */
  const DESIGN = {
    fixedfloating: 'Scope reads the Rate Type text itself (e.g. "EURIBOR 6M" is Floating) and shows "Mixed" when tranches differ; the workbook copies the Holdings value.',
    currency: 'Scope shows "Multi" when an asset\'s tranches are in different currencies; the workbook shows the first tranche\'s.',
    invgrd: 'Scope shows "NR" for an unrated asset; the workbook shows "IG" (a score of 0 is not above the threshold).',
    igsubig: 'Scope shows "NR" for an unrated asset; the workbook shows "IG" (a score of 0 is not above the threshold).',
    maturityatinception: 'Scope\'s sheet pages use the workbook\'s formula, YEARFRAC(Hardcoded funding date, maturity): a blank date counts from 1900, a mistyped number is read as the date Excel reads. A difference left here means the two were worked out from different funding or maturity dates.',
    fundingdate: 'Scope\'s Output page shows the Hardcoded funding date as it is typed (blank when blank). A difference left here means the Hardcoded sheet loaded is not the one the workbook\'s Output was made from.',
  };

  function compareOutput(res, grid, checks) {
    const L = Scope.workbookLayout;
    const cols = L.outputColumns(res, grid).filter((c) => !c.scopeOnly); // Scope's own extra column (Project name, after the code name) is not in the workbook
    const labels = new Map(); cols.forEach((c) => { for (const name of [c.label].concat(c.aliases || [])) { const k = nk(name); if (!k) continue; if (!labels.has(k)) labels.set(k, []); if (!labels.get(k).includes(c)) labels.get(k).push(c); } });
    // the header row: the row of the first 40 with the most Scope Output labels
    let hr = -1, bestScore = 0;
    for (let r = 0; r < Math.min(40, grid.rows.length); r++) {
      const seen = new Set();
      for (const v of grid.rows[r] || []) if (!blank(v) && labels.has(nk(v))) seen.add(nk(v));
      if (seen.size > bestScore) { bestScore = seen.size; hr = r; }
    }
    if (hr < 0 || bestScore < 3) { checks.push(skip('output-header', 'Output: assets and amounts', 'Output sheet layout', 'No header row with the Output column names was found in the first 40 rows of the Output tab.')); return; }
    // asset rows: matched by whichever workbook column holds Scope's code names, names or IDs
    const rows = res.rows || [];
    const keys = new Map();
    for (const r of rows) for (const v of [r.code_name, r.name, r.code]) if (!blank(v) && !keys.has(nk(v))) keys.set(nk(v), r);
    const r0 = hr + 1, r1 = grid.rows.length;
    const kc = keyColumn(grid, r0, r1, keys);
    if (!kc) { checks.push(skip('output-rows', 'Output: assets and amounts', 'Output rows', 'No column of the Output tab holds the assets\' code names, names or identification IDs, so its rows cannot be matched to Scope\'s.')); return; }
    const keyLabel = String(cell(grid, hr, kc.col) || colName(kc.col));
    // workbook column → Scope column. The workbook repeats names (an investor in the AuM, Drawn and Undrawn blocks; Sector under ESG),
    // so a name is paired with the Scope column of the block the sheet is in at that point; a name met a second time inside
    // one investor block is a view of that name (the investor's look-through) and is paired below.
    const BLOCKS = ['AuM', 'Drawn', 'Undrawn'];
    const taken = new Set(), map = [], again = []; let cur = null;
    (grid.rows[hr] || []).forEach((v, c) => {
      const k = nk(v); if (!k || !labels.has(k)) return;
      const all = labels.get(k), free = all.filter((x) => !taken.has(x) && !(c === kc.col && x.type === 'number')); // the asset column is headed with the view's name, which can be an amount column's earlier name
      let sc = free.find((x) => x.group === cur);
      if (!sc && BLOCKS.includes(cur) && all.some((x) => x.group === cur)) { again.push({ c, k, block: cur }); return; }
      sc = sc || free[0]; if (!sc) return;
      taken.add(sc); cur = sc.group; map.push({ c, sc });
    });
    for (let i = map.length - 1; i >= 0; i--) if (map[i].c === kc.col && map[i].sc.type === 'number') map.splice(i, 1); // the workbook heads its asset column with the view's name, which can also be an amount column's earlier name
    const rowsCk = newCheck('output-rows', 'Output: assets and amounts', 'Assets listed on the Output sheet', true);
    const matched = new Map();
    for (let r = r0; r < r1; r++) {
      const v = cell(grid, r, kc.col);
      if (blank(v) || v === 0) continue;
      const sr = keys.get(nk(v));
      const exp = map.find((m) => nk(m.sc.label).indexOf('selectionexposure') === 0);
      if (!sr) { rowsCk.add(`row ${r + 1}`, String(v), { workbook: 'listed' + (exp && num(cell(grid, r, exp.c)) !== null ? ` (${num(cell(grid, r, exp.c))}m)` : ''), scope: 'not on Scope\'s Output', diff: null }); continue; }
      if (matched.has(sr)) { rowsCk.add(`row ${r + 1}`, String(v), { workbook: 'listed twice', scope: `row ${matched.get(sr) + 1}`, diff: null }); continue; }
      matched.set(sr, r); rowsCk.add(`row ${r + 1}`, String(v), null);
    }
    for (const sr of rows) if (!matched.has(sr)) rowsCk.add('Scope rank ' + sr.rank, sr.code_name || sr.name, { workbook: 'not listed', scope: `on Scope's Output (${(+sr.exposure_m).toFixed(3)}m)`, diff: null });
    rowsCk.detail = `${matched.size} of ${rows.length} Scope assets matched by the workbook's "${keyLabel}" column (header row ${hr + 1})` + (rowsCk.differences ? `; ${rowsCk.differences} listed on one side only` : '');
    checks.push(close(rowsCk));
    // the columns still unpaired: a view's column inside an investor block, a name one column out of step with its neighbours,
    // or a name written slightly differently (a prefix, a missing word, a typing slip)
    const unit = (res.config || {}).unit || 1e6, disp = res.displayCurrency || '';
    const hasData = (c) => { for (let r = r0; r < r1; r++) if (!blank(cell(grid, r, c)) && cell(grid, r, c) !== 0) return true; return false; };
    const blockAt = (c) => { let g = null; for (const m of map) if (m.c < c && (!g || m.c > g.c)) g = m; return g ? g.sc.group : null; };
    const viewCol = (label, p, block) => ({ label, group: block, type: 'number', unitLabel: disp + ' m', view: p.id,
      get: (r) => { const x = ((r.asset || {}).platform || {})[p.id] || {}; return (block === 'Drawn' ? x.drawn || 0 : block === 'Undrawn' ? (x.nominal || 0) - (x.drawn || 0) : x.nominal || 0) / unit; } });
    const invKeys = new Set((res.investorColumns || []).map(nk));
    const words = (t) => String(t).toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
    const lev = (x, y) => { const d = Array.from({ length: x.length + 1 }, (_, i) => [i]); for (let j = 1; j <= y.length; j++) d[0][j] = j; for (let i = 1; i <= x.length; i++) for (let j = 1; j <= y.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (x[i - 1] === y[j - 1] ? 0 : 1)); return d[x.length][y.length]; };
    const near = (h, l) => { const x = nk(h), y = nk(l); if (!x || !y) return false; const [sh, lg] = x.length <= y.length ? [x, y] : [y, x];
      if (sh.length >= 6 && lg.includes(sh)) return true;
      const wa = words(h), wb = words(l), [ws, wl] = wa.length <= wb.length ? [wa, wb] : [wb, wa]; if (ws.length >= 2 && ws.every((w) => wl.includes(w))) return true;
      return sh.length >= 8 && lg.length - sh.length <= 2 && lev(x, y) <= 2; };
    // A name that heads an investor's own column on the sheet can be the name of its look-through view in Scope (the investor
    // itself spelt differently in Mapping). The first such column of a block is then the investor's own: the amounts say which.
    // It is paired with the free investor column of that block that agrees on more assets than the look-through does.
    const tol0 = 1 / unit, agreeing = (c, sc) => { let n = 0; for (const [sr, r] of matched) { const wv = cell(grid, r, c); if (isErr(wv)) continue; let sv; try { sv = sc.get(sr); } catch (e) { continue; } if ((num(wv) || 0) === 0 && (num(sv) || 0) === 0) continue; if (!same(wv, sv, 'amount', tol0)) n++; } return n; };
    for (const mm of map) {
      if (!mm.sc.lookThrough || nk(cell(grid, hr, mm.c)) === nk(mm.sc.label) || nk(cell(grid, hr, mm.c)) === nk(mm.sc.lookThrough)) continue;
      const mine = agreeing(mm.c, mm.sc); let best = null;
      for (const x of cols) { if (!x.investor || x.group !== mm.sc.group || taken.has(x)) continue; const n = agreeing(mm.c, x); if (n > mine && (!best || n > best.n)) best = { x, n }; }
      if (!best) continue;
      taken.delete(mm.sc); taken.add(best.x); again.push({ c: mm.c, k: nk(cell(grid, hr, mm.c)), block: mm.sc.group, own: best.x });
    }
    for (let i = map.length - 1; i >= 0; i--) { const g = again.find((x) => x.own && x.c === map[i].c); if (g) map[i] = { c: g.c, sc: g.own, how: `Scope's investor column "${g.own.label}", by its amounts (the name is also its look-through view's)` }; }
    for (const g of again) { // the investor's name a second time: its look-through view
      if (g.own) continue;
      const lt = cols.find((x) => x.lookThrough && x.group === g.block && !taken.has(x) && [x.label].concat(x.aliases || []).some((a) => nk(a) === g.k));
      if (lt) { taken.add(lt); map.push({ c: g.c, sc: lt }); continue; }
      const p = (res.platforms || []).find((x) => x.lookThroughOf && nk(x.lookThroughOf) === g.k) || (res.platforms || []).find((x) => nk(x.id) !== g.k && nk(x.id).indexOf(g.k) === 0 && /incl|lookthrough|funds/.test(nk(x.id).slice(g.k.length)));
      if (p) map.push({ c: g.c, sc: viewCol(String(cell(grid, hr, g.c)), p, g.block), how: `Scope's view "${p.id}"` });
    }
    const isPaired = () => new Set(map.map((x) => x.c));
    let paired = isPaired();
    (grid.rows[hr] || []).forEach((v, c) => { // a view that is not an investor column (a region, a fund of funds) inside an investor block
      const k = nk(v), block = blockAt(c); if (!k || paired.has(c) || c === kc.col || !BLOCKS.includes(block) || invKeys.has(k)) return;
      const p = (res.platforms || []).find((x) => nk(x.id) === k || nk(x.label) === k) || (res.platforms || []).find((x) => nk(x.id).indexOf(k) === 0 && /^(incl|lookthrough)/.test(nk(x.id).slice(k.length)));
      if (p) map.push({ c, sc: viewCol(String(v), p, block), how: `Scope's view "${p.id}"` });
    });
    paired = isPaired();
    const free = () => cols.filter((c, i) => i > 0 && !taken.has(c));
    const at = (c) => map.find((m) => m.c === c);
    (grid.rows[hr] || []).forEach((v, c) => { // one name out of step between two neighbours that are next but one to each other in Scope's order
      if (blank(v) || paired.has(c) || c === kc.col) return;
      const L0 = at(c - 1), R0 = at(c + 1); if (!L0 || !R0 || L0.sc.group !== R0.sc.group) return;
      const i = cols.indexOf(L0.sc), j = cols.indexOf(R0.sc); if (i < 0 || j !== i + 2 || taken.has(cols[i + 1]) || cols[i + 1].group !== L0.sc.group) return;
      taken.add(cols[i + 1]); map.push({ c, sc: cols[i + 1], how: `Scope's "${cols[i + 1].label}", by its place between its neighbours` }); paired.add(c);
    });
    (grid.rows[hr] || []).forEach((v, c) => {
      if (blank(v) || paired.has(c) || c === kc.col) return;
      const block = blockAt(c), cands = free().filter((sc) => [sc.label].concat(sc.aliases || []).some((l) => near(v, l)) && (!BLOCKS.includes(sc.group) || sc.group === block));
      if (cands.length === 1) { taken.add(cands[0]); map.push({ c, sc: cands[0], how: `Scope's "${cands[0].label}", the nearest name` }); paired.add(c); }
    });
    map.sort((x, y) => x.c - y.c);
    // A view's column of an investor block (a region, a look-through) that does not agree with the view it was paired with by
    // name: the workbook may mean the view without its part in the funds, or with it. Each view, and each view's members alone
    // (its investor columns held in full), is tried; one that agrees on every asset (98% at least) is compared instead, and said.
    const pickOf = (block) => (x) => (!x ? 0 : block === 'Drawn' ? x.drawn || 0 : block === 'Undrawn' ? (x.nominal || 0) - (x.drawn || 0) : x.nominal || 0) / unit;
    const differing = (c, get) => { let n = 0; for (const [sr, r] of matched) { const wv = cell(grid, r, c); if (isErr(wv)) continue; let sv; try { sv = get(sr); } catch (e) { sv = NaN; } if (same(wv, sv, 'amount', tol0)) n++; } return n; };
    for (const mm of map) {
      const sc = mm.sc; if (!BLOCKS.includes(sc.group) || !(sc.view || sc.lookThrough) || !matched.size) continue;
      const now = differing(mm.c, sc.get); if (!now) continue;
      const pick = pickOf(sc.group), cands = [];
      for (const p of res.platforms || []) {
        cands.push([`Scope's view "${p.id}"`, (sr) => pick((sr.asset.platform || {})[p.id])]);
        const full = (p.composition || []).filter((t) => t.label !== '*' && Math.abs((isNum(t.weight) ? t.weight : 1) - 1) < 1e-9 && (res.investorColumns || []).includes(t.label));
        if (full.length >= 2 && full.length < (p.composition || []).length) cands.push([`${full.map((t) => t.label).join(' + ')} (the members of Scope's view "${p.id}", without its part in the funds)`, (sr) => full.reduce((s, t) => s + pick(sr.asset.byInvestor && sr.asset.byInvestor.get(t.label)), 0)]);
      }
      let best = null; for (const [name, get] of cands) { const n = differing(mm.c, get); if (n < now && (!best || n < best.n)) best = { name, get, n }; }
      if (best && best.n <= matched.size * 0.02) { mm.sc = Object.assign({}, sc, { get: best.get }); mm.how = `${best.name}, by its amounts`; }
    }
    // what was paired with what, so the match can be read: the workbook's headed columns Scope has no column for, and Scope's columns the sheet does not head
    paired = isPaired();
    const left = []; (grid.rows[hr] || []).forEach((v, c) => { if (!blank(v) && c !== kc.col && !paired.has(c) && hasData(c)) left.push({ where: 'Output ' + colName(c), item: String(v), workbook: 'headed on the sheet', scope: 'no column of this name', diff: null }); });
    const absent = free().map((c) => ({ where: c.group || '', item: c.label, workbook: 'no header of this name', scope: 'on Scope\'s Output', diff: null }));
    const loose = map.filter((m) => m.how).map((m) => ({ where: 'Output ' + colName(m.c), item: String(cell(grid, hr, m.c)), workbook: 'headed on the sheet', scope: 'compared with ' + m.how, diff: null }));
    checks.push({ id: 'output-pairing', area: 'Output: descriptive columns', title: 'Columns paired by their header (row ' + (hr + 1) + ')', material: false, status: left.length || absent.length ? 'warn' : 'pass', detail: `${map.length} columns paired` + (loose.length ? ` (${loose.length} not by the exact name, listed below)` : '') + (left.length ? `; ${left.length} of the sheet's columns not compared` : '') + (absent.length ? `; ${absent.length} of Scope's columns not on the sheet` : ''), compared: map.length, differences: left.length + absent.length, examples: left.concat(absent, loose).slice(0, 80) });
    /**
     * What an investor-block column of the workbook holds, when it is not what Scope compared it with: each portfolio code
     * alone, each investor column, each view, and the compared investor without one of its portfolio codes are tried, and
     * the one that agrees with the workbook on (nearly) every asset is named. '' when none does better than `now` assets.
     */
    function explain(c, sc, now) {
      const block = sc.group, pick = (x) => (!x ? 0 : block === 'Drawn' ? x.drawn || 0 : block === 'Undrawn' ? (x.nominal || 0) - (x.drawn || 0) : x.nominal || 0) / unit;
      const list = Array.from(matched), byCode = new Map(), codesOf = new Map();
      for (const [sr] of list) { const m = new Map(); for (const p of (sr.asset && sr.asset.positions) || []) { const k = String(p.investor_id); const x = m.get(k) || { nominal: 0, drawn: 0 }; x.nominal += p.nominal_base || 0; x.drawn += p.drawn_base || 0; m.set(k, x); if (!codesOf.has(p.investor_label)) codesOf.set(p.investor_label, new Set()); codesOf.get(p.investor_label).add(k); } byCode.set(sr, m); }
      const cands = [];
      for (const k of new Set([].concat(...Array.from(codesOf.values()).map((x) => Array.from(x))))) cands.push([`portfolio code ${k} alone`, (sr) => pick(byCode.get(sr).get(k))]);
      for (const label of res.investorColumns || []) if (label !== sc.investor) cands.push([`Scope's investor column "${label}"`, (sr) => pick(sr.asset.byInvestor && sr.asset.byInvestor.get(label))]);
      for (const p of res.platforms || []) if (p.id !== sc.view && p.id !== sc.lookThrough) cands.push([`Scope's view "${p.id}"`, (sr) => pick((sr.asset.platform || {})[p.id])]);
      if (sc.investor && codesOf.has(sc.investor) && codesOf.get(sc.investor).size > 1) for (const k of codesOf.get(sc.investor)) cands.push([`"${sc.investor}" without portfolio code ${k}`, (sr) => pick(sr.asset.byInvestor && sr.asset.byInvestor.get(sc.investor)) - pick(byCode.get(sr).get(k))]);
      let best = null;
      for (const [name, f] of cands) { let n = 0; for (const [sr, r] of list) { const wv = cell(grid, r, c); if (isErr(wv)) continue; let v; try { v = f(sr); } catch (e) { v = NaN; } if (Math.abs((num(wv) || 0) - v) <= 1 / unit) n++; } if (n > now && (!best || n > best.n)) best = { name, n }; }
      const mine = sc.investor && codesOf.has(sc.investor) ? ` Scope's column for "${sc.investor}" adds the portfolio codes mapped to it: ${Array.from(codesOf.get(sc.investor)).join(', ')}.` : '';
      if (!best || best.n < list.length * 0.98) return mine ? 'No single portfolio code, investor column or view of Scope reproduces the workbook\'s column.' + mine : '';
      return `The workbook's column holds ${best.name}: that agrees on ${best.n} of ${list.length} assets.` + mine;
    }
    // every column both produce, value by value
    const unitTol = 1 / ((res.config || {}).unit || 1e6); // one currency unit, in the Output's millions
    const byLabel = new Map();
    for (const { c, sc } of map) {
      if (sc.exists === false) continue; // a Holdings column this extract does not carry: Scope shows it blank
      const kind = AMOUNT_COL(sc) ? 'amount' : sc.type === 'date' ? 'date' : sc.type === 'number' ? 'number' : 'text';
      const title = String(cell(grid, hr, c));
      const ck = newCheck('output-col-' + colName(c), AMOUNT_COL(sc) ? 'Output: assets and amounts' : 'Output: descriptive columns', `${title} (Output ${colName(c)})`, AMOUNT_COL(sc));
      let wbSum = 0, scSum = 0;
      let errs = 0, filled = 0; const rowsNote = [];
      for (const [sr, r] of matched) {
        let sv; try { sv = sc.get(sr); } catch (e) { sv = ''; }
        const wv = cell(grid, r, c);
        if (isErr(wv)) { errs++; continue; } // #N/A and the like: the workbook's own lookup failed, nothing to compare with
        if (!blank(wv) && wv !== 0) filled++;
        if (kind === 'amount') { wbSum += num(wv) || 0; scSum += num(sv) || 0; }
        const dd = same(wv, sv, kind, unitTol); ck.add(sr.code_name || sr.name, title, dd);
        // a Holdings column that differs: what each Holdings row of the asset says, so the row the workbook took can be seen
        if (dd && sc.holdingsHeader && rowsNote.length < 3) { const ps = (res.positions || []).filter((p) => String(p.asset_code) === String(sr.code)).sort((x, y) => (x.line || 0) - (y.line || 0)); rowsNote.push(`${sr.code_name || sr.name}: ` + ps.slice(0, 12).map((p) => `Holdings row ${p.line} "${p.sheet && p.sheet[sc.holdingsHeader] !== null && p.sheet[sc.holdingsHeader] !== undefined ? p.sheet[sc.holdingsHeader] : ''}"${p.excluded ? ' (not counted: ' + p.exclusionReason + ')' : ''}`).join(', ') + (ps.length > 12 ? `, and ${ps.length - 12} more` : '')); }
      }
      if (rowsNote.length) ck.note = [ck.note, `The asset's Holdings rows in "${sc.holdingsHeader}", in sheet order (the workbook takes the first): ` + rowsNote.join('; ') + '.'].filter(Boolean).join(' ');
      if (errs) ck.detail = `${errs} cell${errs === 1 ? ' is' : 's are'} a formula error (#N/A) in the workbook and not compared` + (ck.compared ? '' : ': nothing to compare');
      if (!filled && ck.differences) { ck.note = 'The workbook\'s column is empty on every asset, so its own lookup found nothing; Scope has values.'; ck.material = false; }
      if (kind === 'amount') { ck.totals = { workbook: wbSum, scope: scSum }; if (!ck.differences && !errs) ck.detail = `${ck.compared} assets agree; total ${scSum.toFixed(3)}m`; }
      const why = DESIGN[nk(sc.label)]; if (why && ck.differences) { ck.note = why; ck.material = false; }
      if (ck.differences && !ck.note && sc.group === 'ESG') ck.note = 'Blank in the workbook where Scope has a value: the workbook\'s lookup did not find the asset\'s ESG Hardcoded row; Scope finds it by the identification ID or by one of the asset\'s Holdings IDs.';
      if (kind === 'amount' && ck.differences && BLOCKS.includes(sc.group)) { const why2 = explain(c, sc, ck.compared - ck.differences); if (why2) ck.note = [ck.note, why2].filter(Boolean).join(' '); }
      byLabel.set(nk(title), true);
      checks.push(close(ck));
    }
  }

  // ---------- the Calculations sheet ----------
  /** Labels of a workbook column in its header rows 1 to 4, compared form. */
  const headLabels = (grid, c) => [0, 1, 2, 3].map((r) => nk(cell(grid, r, c))).filter(Boolean);
  /** Plain names for Calculations columns whose row-3 label is a formula or blank. */
  const LETTER_NAMES = { CJ: 'reporting currency flag', CL: 'FX rate used', CN: 'display currency rate per EUR', CP: 'nominal in the display currency', CR: 'drawn in the display currency', CT: 'commitment in the display currency',
    DB: 'code name', DC: 'identification ID', DD: 'assets with exposure in the view', DE: 'listed asset number', DF: 'running number', DI: 'nominal in the selected view', FA: 'drawn in the selected view' };
  const MATERIAL_POS = new Set(['A', 'B', 'C', 'D', 'E', 'K', 'CI', 'CK', 'CL', 'CN', 'CO', 'CP', 'CQ', 'CR', 'CS', 'CT', 'CY', 'GW', 'GX', 'GY', 'GZ', 'HA']);
  /** Does Scope's column definition `sc` describe workbook column `c`? A formula label (=…) or a blank label is taken on its letters. */
  const labelOk = (grid, c, sc) => { const k = nk(sc.label); return !k || /^=/.test(String(sc.label)) || headLabels(grid, c).includes(k) || (sc.accept && [0, 1, 2, 3].some((r) => sc.accept.test(String(cell(grid, r, c) || '')))); };

  function comparePositions(res, grid, checks) {
    const L = Scope.workbookLayout;
    const cxHead = [0, 1, 2, 3].map((r) => cell(grid, r, colIndex('CX'))).find((v) => !blank(v) && typeof v === 'string');
    const cols = L.positionColumns(res, { cxLabel: cxHead || '' }).filter((c) => /^[A-Z]{1,3}$/.test(c.letters || ''));
    const C = colIndex('C');
    // the rows: from row 5, each with a backend identifier (investor code x Security ID) in C
    const byKey = new Map();
    for (const p of res.positions || []) { const k = nk(p.key); if (!byKey.has(k)) byKey.set(k, []); byKey.get(k).push(p); }
    const pairs = [], only = newCheck('calc-rows', 'Calculations: positions', 'Positions on the Calculations sheet', true);
    const taken = new Map();
    for (let r = 4; r < grid.rows.length; r++) {
      const v = cell(grid, r, C);
      if (blank(v) || /^0?x0?$/i.test(String(v).trim())) continue; // padded formula rows read "0x0"
      const list = byKey.get(nk(v)), n = taken.get(nk(v)) || 0;
      if (!list || !list[n]) { only.add(`row ${r + 1}`, String(v), { workbook: 'present', scope: 'no such position', diff: null }); continue; }
      taken.set(nk(v), n + 1); pairs.push([list[n], r]); only.add(`row ${r + 1}`, String(v), null);
    }
    if (!pairs.length) { checks.push(skip('calc-rows', 'Calculations: positions', 'Positions on the Calculations sheet', 'No row from row 5 down has a backend identifier (column C) that matches a Scope position.')); return; }
    for (const [k, list] of byKey) { const n = taken.get(k) || 0; for (const p of list.slice(n)) only.add('Holdings row ' + p.line, p.key, { workbook: 'missing', scope: 'position', diff: null }); }
    only.detail = `${pairs.length} positions matched by column C` + (only.differences ? `; ${only.differences} on one side only` : '');
    checks.push(close(only));
    const unlabelled = [];
    for (const sc of cols) {
      const c = colIndex(sc.letters);
      if (c === C || sc.table) continue; // CU:CW hold the six-row rate table, not a value per position
      if (!labelOk(grid, c, sc)) { unlabelled.push(`${sc.letters} (Scope: "${sc.label}", workbook: "${[0, 1, 2, 3].map((r) => cell(grid, r, c)).filter((x) => !blank(x)).join(' / ') || 'blank'}")`); continue; }
      const kind = sc.type === 'number' ? (/^C[O-T]$|^CY$/.test(sc.letters) ? 'amount' : 'number') : sc.type === 'date' ? 'date' : 'text';
      const ck = newCheck('calc-' + sc.letters, MATERIAL_POS.has(sc.letters) ? 'Calculations: positions' : 'Calculations: other position columns', `${sc.letters} ${sc.label && !/^=/.test(sc.label) ? sc.label : LETTER_NAMES[sc.letters] || ''}`.trim(), MATERIAL_POS.has(sc.letters));
      let errs = 0, filled = 0, onlyScope = 0;
      for (const [p, r] of pairs) {
        let sv; try { sv = sc.get(p); } catch (e) { sv = ''; }
        const wv = cell(grid, r, c);
        if (isErr(wv)) { errs++; continue; } // the workbook's own lookup failed: nothing to compare with
        if (!blank(wv) && wv !== 0) filled++;
        const d = same(wv, sv, kind, 1); if (d && (blank(wv) || wv === 0)) onlyScope++;
        ck.add(`row ${r + 1} · ${p.key}`, sc.letters, d);
      }
      if (errs) ck.detail = `${errs} cell${errs === 1 ? ' is' : 's are'} a formula error (#N/A) in the workbook and not compared`;
      if (ck.differences && !filled) { ck.note = 'The workbook\'s column is empty on every position, so its own lookup found nothing (the name it looks for is probably not in row 2 of the source sheet); Scope has values.'; ck.material = false; }
      else if (ck.differences && onlyScope === ck.differences && /Hardcoded|ESG/.test(sc.group || '')) ck.note = 'Every difference is a blank (or 0) in the workbook where Scope has a value. Scope\'s page already looks the row up as Excel does (the identification ID, exactly as stored: a number does not match text). So the workbook\'s formula for this column must look somewhere else or over a shorter range: the formula of one of these cells would settle it.';
      else if (ck.differences && sc.letters === 'ID') ck.note = DESIGN.maturityatinception;
      checks.push(close(ck));
    }
    if (unlabelled.length) checks.push({ id: 'calc-labels', area: 'Calculations: positions', title: 'Columns not compared because their label differs', status: 'warn', detail: `${unlabelled.length} column(s): the workbook's label is not the one Scope expects at that letter, so the column may have moved`, compared: unlabelled.length, differences: unlabelled.length, examples: unlabelled.slice(0, MAX_EXAMPLES).map((x) => ({ where: x, item: '', workbook: '', scope: '', diff: null })) });
  }

  function compareAssetSplit(res, grid, checks) {
    const L = Scope.workbookLayout;
    const cols = L.assetColumns(res);
    const DB = colIndex('DB');
    const assets = (res.assets || []).filter((a) => a.inActiveList);
    const keys = new Map(); for (const a of assets) if (!blank(a.code_name) && !keys.has(nk(a.code_name))) keys.set(nk(a.code_name), a);
    const pairs = [], rowsCk = newCheck('split-rows', 'Calculations: per-asset split', 'Assets in the per-asset split (DB)', true);
    const seen = new Set();
    for (let r = 4; r < grid.rows.length; r++) {
      const v = cell(grid, r, DB);
      if (blank(v) || v === 0) continue;
      const a = keys.get(nk(v));
      if (!a) { rowsCk.add(`row ${r + 1}`, String(v), { workbook: 'present', scope: 'not in Active Assets', diff: null }); continue; }
      if (seen.has(a)) continue;
      seen.add(a); pairs.push([a, r]); rowsCk.add(`row ${r + 1}`, String(v), null);
    }
    if (!pairs.length) { checks.push(skip('split-rows', 'Calculations: per-asset split', 'Per-asset split (DB to GK)', 'No code name in column DB from row 5 down matches an asset of Mapping › Active Assets.')); return; }
    for (const a of assets) if (!seen.has(a)) rowsCk.add(a.code_name, a.code, { workbook: 'missing', scope: 'in Active Assets', diff: null });
    checks.push(close(rowsCk));
    for (const sc of cols) {
      let c = null;
      if (/^[A-Z]{1,3}$/.test(sc.letters)) { c = colIndex(sc.letters); if (!labelOk(grid, c, sc)) c = null; }
      else { // a range such as DM…EN: the column of that range whose header names the investor or view
        const [a, b] = sc.letters.split('…').map(colIndex);
        const plain = nk(String(sc.label).replace(/ draw$/i, '').replace(/\s*(incl\.?|including)\s.*$/i, '')); // the workbook heads a look-through column (EQ:ES, GH:GJ) with the plain name
        for (let x = a; x <= b && c === null; x++) if (headLabels(grid, x).includes(nk(sc.label))) c = x;
        if (c === null && /^(EQ|GH)/.test(sc.letters)) for (let x = a; x <= b && c === null; x++) if (headLabels(grid, x).includes(plain)) c = x;
      }
      if (c === null || c === DB || /^D[DE]$/.test(sc.letters)) continue; // DD / DE are a FILTER spill (compacted), not values on the asset's own row
      const amount = sc.type === 'number' && sc.sum !== false;
      const ck = newCheck('split-' + colName(c), 'Calculations: per-asset split', `${colName(c)} ${sc.label && !/^=/.test(sc.label) ? sc.label : LETTER_NAMES[colName(c)] || ''}`.trim() + (sc.group && /Drawn/.test(sc.group) ? ' (drawn)' : ''), amount);
      for (const [a, r] of pairs) { let sv; try { sv = sc.get(a); } catch (e) { sv = ''; } ck.add(a.code_name, colName(c), same(cell(grid, r, c), sv, amount ? 'amount' : sc.type === 'number' ? 'number' : 'text', 1)); }
      checks.push(close(ck));
    }
  }

  /**
   * The tie-out. `ref` = { Output: grid, Calculations: grid } (either may be missing); `res` must be Scope's result on the
   * workbook's own view and display currency (see TO.context). Returns a list of checks.
   */
  TO.compare = function (res, ref) {
    const checks = [];
    if (ref && ref.Output && ref.Output.rows) compareOutput(res, ref.Output, checks);
    else checks.push(skip('output', 'Output: assets and amounts', 'Output sheet', 'The workbook was loaded without its Output tab.'));
    if (ref && ref.Calculations && ref.Calculations.rows) { comparePositions(res, ref.Calculations, checks); compareAssetSplit(res, ref.Calculations, checks); }
    else checks.push(skip('calculations', 'Calculations: positions', 'Calculations sheet', 'The workbook was loaded without its Calculations tab.'));
    return checks;
  };

  // ---------- checks that hold for any workbook ----------
  /** Internal consistency of Scope's result on your data. `LT` = Scope.engine.lookthrough when loaded. */
  TO.internal = function (res, LT) {
    const checks = [], unit = (res.config || {}).unit || 1e6;
    const eq = (a, b) => Math.abs((a || 0) - (b || 0)) <= 1 + 1e-9 * Math.max(Math.abs(a || 0), Math.abs(b || 0)); // within one currency unit
    const d = (w, s) => (eq(w, s) ? null : { workbook: w, scope: s, diff: (s || 0) - (w || 0) });
    // 1. every position is counted or excluded with a reason
    const c1 = newCheck('positions-accounted', 'Your data', 'Every Holdings row with a Security ID is counted or excluded with a reason', true);
    for (const p of res.positions || []) c1.add('Holdings row ' + p.line, p.key, p.excluded && !p.exclusionReason ? { workbook: 'excluded', scope: 'no reason given', diff: null } : null);
    c1.detail = `${(res.stats || {}).included || 0} counted, ${(res.stats || {}).excluded || 0} excluded with a reason` + (c1.differences ? `; ${c1.differences} without one` : '');
    checks.push(close(c1));
    // 2. the counted positions add up to the assets
    const c2 = newCheck('positions-to-assets', 'Your data', 'Counted positions add up to the asset totals', true);
    const sumPos = new Map();
    for (const p of res.positions || []) if (!p.excluded && !p.filteredOut && p.asset_code) { const s = sumPos.get(p.asset_code) || { n: 0, d: 0, c: 0 }; s.n += p.nominal_base || 0; s.d += p.drawn_base || 0; s.c += p.commitment_base || 0; sumPos.set(p.asset_code, s); }
    for (const a of res.assets || []) { const s = sumPos.get(a.code) || { n: 0, d: 0, c: 0 }; c2.add(a.code_name || a.code, 'nominal', d(s.n, a.nominal)); c2.add(a.code_name || a.code, 'drawn', d(s.d, a.drawn)); c2.add(a.code_name || a.code, 'commitment', d(s.c, a.commitment)); }
    checks.push(close(c2));
    // 3. the investor columns add up to each asset; the group share recomputed from the ownership
    const own = new Map((res.investors || []).map((i) => [i.label, isNum(i.group_weight) ? i.group_weight : 0]));
    const c3 = newCheck('investors-to-assets', 'Your data', 'Investor columns add up to each asset (unmapped codes included)', true);
    const c4 = newCheck('group-share', 'Your data', 'Group attributed = Σ investor column × its Group ownership; third party = the rest', true);
    for (const a of res.assets || []) {
      let n = 0, dr = 0, cm = 0, g = 0;
      for (const [label, v] of a.byInvestor || []) { n += v.nominal || 0; dr += v.drawn || 0; cm += v.commitment || 0; g += (v.nominal || 0) * (own.get(label) || 0); }
      c3.add(a.code_name || a.code, 'nominal', d(n, a.nominal)); c3.add(a.code_name || a.code, 'drawn', d(dr, a.drawn)); c3.add(a.code_name || a.code, 'commitment', d(cm, a.commitment));
      c4.add(a.code_name || a.code, 'group', d(g, a.group_nominal)); c4.add(a.code_name || a.code, 'third party', d(a.nominal - a.group_nominal, a.third_party_nominal));
    }
    checks.push(close(c3), close(c4));
    // 4. every view of every asset = Σ weight × investor column
    const c5 = newCheck('views', 'Your data', 'Each view\'s amount = Σ weight × investor column, for every view and asset', true);
    for (const pl of res.platforms || []) {
      const comp = pl.composition || [], star = comp.filter((t) => t.label === '*').reduce((s, t) => s + (isNum(t.weight) ? t.weight : 1), 0);
      for (const a of res.assets || []) {
        let n = 0; for (const [label, v] of a.byInvestor || []) { const w = comp.filter((t) => t.label === label).reduce((s, t) => s + (isNum(t.weight) ? t.weight : 1), 0) + star; n += (v.nominal || 0) * w; }
        c5.add(`${pl.label} · ${a.code_name || a.code}`, 'nominal', d(n, (a.platform[pl.id] || {}).nominal || 0));
      }
    }
    c5.detail = c5.differences ? `${c5.differences} of ${c5.compared} differ` : `${(res.platforms || []).length} views × ${(res.assets || []).length} assets agree`;
    checks.push(close(c5));
    // 5. the Output rows and the headline figures
    const c6 = newCheck('output-rows-internal', 'Your data', 'Output rows = each asset\'s amount in the view; headline figures = Σ rows', true);
    const rows = res.rows || [];
    const assetByCode = new Map((res.assets || []).map((a) => [a.code, a]));
    for (const r of rows) { const a = assetByCode.get(r.code); c6.add(r.code_name || r.code, 'exposure', d(((a && a.platform[res.platformId]) || {}).nominal || 0, r.exposure_m * unit)); }
    const expected = (res.assets || []).filter((a) => a.inActiveList && ((a.platform[res.platformId] || {}).nominal || 0) > 0).length;
    c6.add('Output', 'number of rows', expected === rows.length ? null : { workbook: expected, scope: rows.length, diff: rows.length - expected });
    const sumExp = rows.reduce((s, r) => s + (r.exposure_m || 0), 0), sumDr = rows.reduce((s, r) => s + (r.drawn_m || 0), 0);
    const m = res.metrics || {};
    c6.add('Headline', 'total exposure', Math.abs(sumExp - (m.total_exposure_m || 0)) <= 1e-6 ? null : { workbook: sumExp, scope: m.total_exposure_m, diff: (m.total_exposure_m || 0) - sumExp });
    if (isNum(m.total_drawn_m)) c6.add('Headline', 'total drawn', Math.abs(sumDr - m.total_drawn_m) <= 1e-6 ? null : { workbook: sumDr, scope: m.total_drawn_m, diff: m.total_drawn_m - sumDr });
    c6.detail = c6.differences ? `${c6.differences} of ${c6.compared} differ` : `${rows.length} rows, total ${sumExp.toFixed(3)}m, agree with the headline figures`;
    checks.push(close(c6));
    // 6. look-through reconciles
    if (LT && LT.compute && (res.fundRegister || []).length) {
      let lt = null; try { lt = LT.compute(res, res.fundRegister || []); } catch (e) { lt = null; }
      if (lt) checks.push({ id: 'lookthrough', area: 'Your data', title: 'Look-through: ultimate holders + external fund holders = the direct book', material: true, status: lt.reconciles ? 'pass' : 'fail', detail: lt.reconciles ? 'reconciles' : `differs by ${(lt.totals.difference.nominal / unit).toFixed(6)}m (nominal)`, compared: 1, differences: lt.reconciles ? 0 : 1, examples: [] });
    }
    // 7. the workbook's own formula columns and EUR amounts (Data › Checks)
    for (const c of ((res.inputs || {}).checks || [])) {
      checks.push({ id: 'wb-' + c.id, area: 'Your workbook\'s own columns', title: c.label, material: true, status: c.status === 'ok' ? 'pass' : c.status === 'skipped' ? 'skip' : c.status === 'warn' ? 'warn' : 'fail', detail: c.status === 'skipped' ? 'not compared: every workbook value is a formula error' : `${c.matched} of ${c.total} agree`, compared: c.total || 0, differences: (c.total || 0) - (c.matched || 0),
        examples: (c.examples || []).slice(0, MAX_EXAMPLES).map((x) => ({ where: x.cell || '', item: '', workbook: x.workbook, scope: x.scope, diff: null })) });
    }
    return checks;
  };

  /** Areas in reading order: amounts and keys first, descriptive columns last. */
  TO.AREAS = ['Output: assets and amounts', 'Calculations: positions', 'Calculations: per-asset split', 'Output: descriptive columns', 'Calculations: other position columns', 'Your data', 'Your workbook\'s own columns'];

  /** Totals of a list of checks: { pass, fail, warn, skip, verdict }. */
  TO.summary = function (checks) {
    const s = { pass: 0, fail: 0, warn: 0, skip: 0 };
    for (const c of checks) s[c.status] = (s[c.status] || 0) + 1;
    s.verdict = s.fail ? 'fail' : s.warn ? 'warn' : s.pass ? 'pass' : 'skip';
    return s;
  };

  /** The checks as CSV rows (one per check, then one per example difference). */
  TO.csvRows = function (checks) {
    const out = [];
    for (const c of checks) {
      out.push({ area: c.area, check: c.title, status: c.status, detail: c.detail, compared: c.compared, differences: c.differences, where: '', item: '', workbook: '', scope: '', difference: '' });
      for (const x of c.examples || []) out.push({ area: c.area, check: c.title, status: '', detail: '', compared: '', differences: '', where: x.where, item: x.item, workbook: x.workbook, scope: x.scope, difference: isNum(x.diff) ? x.diff : '' });
    }
    return out;
  };
})(typeof window !== 'undefined' ? window : globalThis);
