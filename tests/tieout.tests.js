/* Scope tests · Check my data (js/analysis/tieout.js): the tie-out against a workbook's own Output and Calculations sheets,
 * and the checks that hold for any workbook. The workbook's sheets are built here from the demo's own result in the
 * workbook's layout (Output: view in G8, currency in G6, header row 10; Calculations: labels in row 3, data from row 5), so a
 * clean copy must agree everywhere and every planted difference must be found. Runs in the browser and in Node. */
(function (global) {
  'use strict';
  const Scope = global.Scope, AUM = Scope.calc.aum, TO = Scope.tieout, L = Scope.workbookLayout;
  const T = (Scope.tests = Scope.tests || { cases: [], files: null });
  T.add = T.add || ((name, fn) => T.cases.push({ name, fn }));
  const assert = (c, msg) => { if (!c) throw new Error(msg || 'assertion failed'); };
  const put = (g, r, c, v) => { while (g.length <= r) g.push([]); g[r][c] = v; };
  const serial = (v) => (v instanceof Date ? Math.round(v / 86400000) + 25569 : v);

  /** The demo's result and a workbook Output / Calculations built from it in the workbook's layout. */
  function book() {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group', currency: 'EUR' });
    const out = []; put(out, 5, 6, 'EUR'); put(out, 7, 6, 'Group');
    const oc = L.outputColumns(res).slice(1); // the workbook has no "Code name" column of Scope's: it starts with Project name
    oc.forEach((c, i) => put(out, 9, i + 1, c.label));
    res.rows.forEach((r, k) => oc.forEach((c, i) => { let v = serial(c.get(r)); if (c.type === 'text' && (v === '' || v === null || v === undefined)) v = 0; put(out, 10 + k, i + 1, v); })); // Excel shows an empty looked-up cell as 0
    const calc = [];
    const pc = L.positionColumns(res).filter((c) => /^[A-Z]{1,3}$/.test(c.letters));
    pc.forEach((c) => put(calc, 2, L.colIndex(c.letters), c.label));
    res.positions.forEach((p, k) => pc.forEach((c) => { let v; try { v = c.get(p); } catch (e) { v = ''; } put(calc, 4 + k, L.colIndex(c.letters), serial(v)); }));
    const ac = L.assetColumns(res), next = {};
    const at = ac.map((c) => { if (/^[A-Z]{1,3}$/.test(c.letters)) return L.colIndex(c.letters); const a = c.letters.split('…')[0]; next[a] = next[a] || 0; return L.colIndex(a) + next[a]++; });
    ac.forEach((c, i) => { if (c.label && !/^=/.test(c.label)) put(calc, 2, at[i], c.label); });
    res.assets.filter((a) => a.inActiveList).forEach((a, k) => ac.forEach((c, i) => { let v; try { v = c.get(a); } catch (e) { v = ''; } put(calc, 4 + k, at[i], v); }));
    return { res, out, calc };
  }
  const failing = (checks) => checks.filter((c) => c.status === 'fail' || c.status === 'warn');

  T.add('check my data: the view and currency are read from Output!G8 and G6', () => {
    const { res, out } = book();
    const ctx = TO.context({ rows: out }, res);
    assert(ctx.platformId === 'Group' && ctx.viewCell === 'G8' && ctx.currency === 'EUR', JSON.stringify(ctx));
    out[7][6] = 'Not a view'; out[2] = []; out[2][3] = 'Region A'; // G8 unknown: the first cell of rows 1 to 12 naming a view
    const c2 = TO.context({ rows: out }, res);
    assert(c2.platformId === 'Region A' && c2.viewCell === 'D3', JSON.stringify(c2));
    out[5][6] = '£'; assert(TO.context({ rows: out }, res).currency === 'GBP', 'a currency symbol is read as its code');
  });

  T.add('check my data: a clean copy of the workbook ties out everywhere', () => {
    const { res, out, calc } = book();
    const checks = TO.compare(res, { Output: { rows: out }, Calculations: { rows: calc } });
    const bad = failing(checks).concat(checks.filter((c) => c.status === 'skip'));
    assert(!bad.length, bad.map((c) => `${c.title}: ${c.detail} ${JSON.stringify(c.examples[0] || '')}`).join('; '));
    const exp = checks.find((c) => /^Selection exposure \(/.test(c.title));
    assert(exp && exp.compared === res.rows.length && exp.material, 'the Output exposure column is compared for every asset');
    assert(checks.some((c) => c.id === 'calc-CP' && c.compared === res.positions.length), 'Calculations CP is compared for every position');
    assert(checks.some((c) => /Investor 1$/.test(c.title) && c.area === 'Calculations: per-asset split'), 'the per-asset investor split is compared');
  });

  T.add('check my data: planted differences are each found, with the amount', () => {
    const { res, out, calc } = book();
    const hdr = out[9];
    out[12][hdr.findIndex((x) => /^Selection exposure \(/.test(String(x)))] += 0.5;                       // one asset's exposure 0.5m off
    calc[7][L.colIndex('CP')] *= 1.01;                                      // one position's converted nominal 1% off
    calc[5][L.colIndex('DM')] = (calc[5][L.colIndex('DM')] || 0) + 1000;    // one investor split 1,000 off
    const extra = []; extra[hdr.indexOf('Project name')] = 'Zeta Phantom'; out.push(extra); // an asset only the workbook lists
    out[14][hdr.indexOf('Sector')] = 'Something else';                       // a descriptive column
    const checks = TO.compare(res, { Output: { rows: out }, Calculations: { rows: calc } });
    const by = (re) => checks.find((c) => re.test(c.title));
    const exp = by(/^Selection exposure \(/);
    assert(exp.status === 'fail' && exp.differences === 1 && Math.abs(exp.examples[0].diff + 0.5) < 1e-9, 'exposure: ' + JSON.stringify(exp.examples[0]));
    const cp = checks.find((c) => c.id === 'calc-CP');
    assert(cp.status === 'fail' && cp.differences === 1, 'CP: ' + cp.detail);
    const dm = checks.find((c) => c.area === 'Calculations: per-asset split' && /Investor 1$/.test(c.title));
    assert(dm.status === 'fail' && dm.examples[0].diff === -1000, 'DM: ' + JSON.stringify(dm.examples[0]));
    const rows = checks.find((c) => c.id === 'output-rows');
    assert(rows.status === 'fail' && rows.examples.some((x) => x.item === 'Zeta Phantom'), 'an asset only the workbook lists');
    const sec = by(/^Sector \(/);
    assert(sec.status === 'warn' && !sec.material, 'a descriptive column differs as "to look at", not as a failed amount');
    assert(failing(checks).length === 5, failing(checks).map((c) => c.title).join(', '));
  });

  T.add('check my data: a moved Calculations column is not compared, and is listed', () => {
    const { res, out, calc } = book();
    calc[2][L.colIndex('CO')] = 'Something moved here';
    const checks = TO.compare(res, { Output: { rows: out }, Calculations: { rows: calc } });
    assert(!checks.some((c) => c.id === 'calc-CO'), 'CO is not compared under the wrong label');
    const lab = checks.find((c) => c.id === 'calc-labels');
    assert(lab && lab.examples.some((x) => /^CO /.test(x.where)), 'the moved column is listed');
  });

  T.add('check my data: without the Output and Calculations tabs part 1 is not run', () => {
    const { res } = book();
    const checks = TO.compare(res, {});
    assert(checks.length === 2 && checks.every((c) => c.status === 'skip'), JSON.stringify(checks.map((c) => c.status)));
  });

  T.add('check my data: Scope\'s figures add up on the demo, and a broken total is caught', () => {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group' });
    const internal = TO.internal(res, Scope.engine.lookthrough);
    assert(!failing(internal).length, failing(internal).map((c) => c.title + ': ' + c.detail).join('; '));
    assert(internal.some((c) => c.id === 'lookthrough' && c.status === 'pass'), 'look-through reconciles');
    res.assets[0].group_nominal += 5; res.rows[0].exposure_m += 1; // break two figures
    const again = TO.internal(res, Scope.engine.lookthrough);
    assert(again.find((c) => c.id === 'group-share').status === 'fail', 'a group share that is not Σ column × ownership is caught');
    assert(again.find((c) => c.id === 'output-rows-internal').status === 'fail', 'an Output row that is not the asset\'s amount in the view is caught');
  });

  T.add('tie-out fixes: a workbook-column check counts its mismatches as differences; the position sum check skips filtered-out positions; the Output shows NR for an unrated asset', () => {
    const res = T.demo({ platform: 'Group', adjustments: [] }), ck = res.inputs.checks.find((c) => c.total > 0); // a result of its own: its check is changed below
    ck.matched = ck.total - 1; ck.status = 'warn';
    const wb = TO.internal(res, Scope.engine.lookthrough).find((c) => c.id === 'wb-' + ck.id);
    assert(wb && wb.differences === 1, 'one difference: ' + JSON.stringify(wb && { d: wb.differences, s: wb.status }));
    const some = new Set(res.positions.filter((p) => !p.excluded).slice(0, 60).map((p) => p.line));
    const c2 = TO.internal(T.demo({ platform: 'Group', includeLines: some }), Scope.engine.lookthrough).find((c) => c.id === 'positions-to-assets');
    assert(c2 && c2.status === 'pass', 'a filtered result still adds up: ' + (c2 && c2.status + ' ' + c2.detail));
    const inv = L.outputColumns(res).find((c) => c.label === 'IG / Sub IG');
    assert(inv && inv.get({ ig_label: 'IG', rating_status: 'NR' }) === 'NR' && inv.get({ ig_label: 'IG', rating_status: 'rated' }) === 'IG', 'IG / Sub IG: NR for an unrated asset');
  });

  T.add('Output columns: the workbook\'s names and order; Scope\'s extra Project name is not matched; earlier names still match; the investor order follows a loaded Output sheet', () => {
    const L = Scope.workbookLayout, res = T.demo(), cols = L.outputColumns(res), names = cols.map((c) => c.label);
    const assert = (c, m) => { if (!c) throw new Error(m || 'assertion failed'); };
    assert(names[0] === 'Code name' && names[1] === 'Project name' && cols[1].scopeOnly && /^Selection exposure \(/.test(names[2]) && /^Selection drawn amount \(/.test(names[3]), 'the first columns: ' + names.slice(0, 4).join(' | '));
    for (const n of ['Country', 'Business Model', 'Bullet', 'MO monitoring', 'Borrower name', 'Spread %', 'WAL at inception', 'Duration at inception', 'Current rating calculation', 'IG / Sub IG', 'Country rating', 'Lock-up', 'Default', 'Latest reported leverage', 'E Rating', 'ESG Rating', 'Scope 1+2', 'All Scopes']) assert(names.includes(n), 'has ' + n);
    for (const old of ['Country Code', 'Cashflow Type', 'FMCG monitoring', 'INVGRD', 'Current calc']) assert(!names.includes(old) && cols.some((c) => (c.aliases || []).includes(old)), old + ' is an earlier name, still matched');
    const i = (n) => names.indexOf(n);
    assert(i('Country') < i('Sector') && i('Business Model') < i('Currency') && i('Watchlist') < i('Lock-up') && i('LTV trend') < i('E Rating') && i('All Scopes') < i('STEC'), 'order as in the workbook');
    // a loaded Output sheet lists the investors in its own order
    const inv = res.investorColumns.slice(), rev = inv.slice().reverse();
    const ordered = L.outputColumns(res, { rows: [['x'], ['Code'].concat(rev)] }).filter((c) => c.investor && c.group === 'AuM').map((c) => c.label);
    assert(ordered.join('|') === rev.join('|') && L.outputColumns(res).filter((c) => c.investor && c.group === 'AuM').map((c) => c.label).join('|') === inv.join('|'), 'investor order: the sheet\'s when loaded, else Mapping\'s');
    // the three investor blocks: AuM, Drawn, Undrawn, each with its totals, the group, third parties, every investor, the look-through views
    const blk = (g) => cols.filter((c) => c.group === g), au = blk('AuM'), dr = blk('Drawn'), un = blk('Undrawn');
    assert(au[0].label === 'Total exposure' && au[1].label === 'Commitment' && au[3].label === 'Third Parties' && dr[0].label === 'Drawn amounts' && dr[1].label === 'Drawn %age' && dr[3].label === 'Third Parties' && un[0].label === 'Amount' && un[2].label === 'Third Parties', 'block heads: ' + [au, dr, un].map((b) => b.slice(0, 4).map((c) => c.label).join(',')).join(' | '));
    assert(au[2].label === dr[2].label && dr[2].label === un[1].label, 'the group column carries one name in the three blocks');
    assert(au.slice(4).map((c) => c.label).join('|') === dr.slice(4).map((c) => c.label).join('|') && dr.slice(4).map((c) => c.label).join('|') === un.slice(3).map((c) => c.label).join('|'), 'the same investors and look-through views in each block');
    assert(au.some((c) => / Incl\. part in Funds$/.test(c.label)) && !names.some((n) => / \(drawn\)$| draw$/.test(n)), 'look-through views named as the workbook does');
    const i2 = (n) => names.indexOf(n); assert(i2('Borrower name') < i2('Total exposure') && i2('Total exposure') < i2('Drawn amounts') && i2('Drawn amounts') < i2('Amount') && i2('Amount') < i2('All-in spread (bps)'), 'blocks sit between the borrower and the loan data');
    const near = (a, b) => Math.abs(a - b) < 1e-9;
    for (const r of res.rows) {
      assert(near(au[2].get(r) + au[3].get(r), au[0].get(r)) && near(dr[2].get(r) + dr[3].get(r), dr[0].get(r)), 'group + third parties = the total, ' + r.code_name);
      assert(near(un[0].get(r), au[0].get(r) - dr[0].get(r)) && near(un[1].get(r) + un[2].get(r), un[0].get(r)), 'undrawn = exposure − drawn, ' + r.code_name);
      au.slice(4).forEach((c, k) => assert(near(un[3 + k].get(r), c.get(r) - dr[4 + k].get(r)), 'undrawn per column, ' + c.label));
      const sumInv = au.filter((c) => c.investor).reduce((t, c) => t + c.get(r), 0); assert(Math.abs(sumInv - au[0].get(r)) < 1e-6, 'the investor columns add up to Total exposure, ' + r.code_name);
      assert(dr[1].get(r) === '' || near(dr[1].get(r), dr[0].get(r) / au[0].get(r)), 'Drawn %age');
    }
    assert(names.includes('Aligned') && names.filter((n) => n === 'Sector').length === 2, 'ESG: Aligned and Sector are two columns');
  });

  T.add('check my data: the workbook\'s real Output layout (earlier names on a light row above, the asset column headed with the view\'s name, three investor blocks) ties out', () => {
    const { res } = book(), cols = L.outputColumns(res).filter((c) => !c.scopeOnly).slice(1), out = [];
    put(out, 5, 6, 'EUR'); put(out, 7, 6, 'Infrastructure debt platform'); // G8: the view's name over the code names; also the earlier name of Total exposure
    cols.forEach((c, i) => { put(out, 2, 7 + i, (c.aliases || [])[0] || (c.exists === false ? '' : c.label)); put(out, 7, 7 + i, c.label); });
    res.rows.forEach((r, k) => { put(out, 10 + k, 6, r.code_name); cols.forEach((c, i) => { let v = serial(c.get(r)); if (c.type === 'text' && (v === '' || v === null || v === undefined)) v = 0; put(out, 10 + k, 7 + i, v); }); });
    const checks = TO.compare(res, { Output: { rows: out } }).filter((c) => /^Output/.test(c.area));
    const bad = failing(checks).concat(checks.filter((c) => c.status === 'skip'));
    assert(!bad.length, bad.map((c) => `${c.title}: ${c.detail} ${JSON.stringify(c.examples[0] || '')}`).join('; '));
    const rowsCk = checks.find((c) => c.id === 'output-rows'); assert(/header row 8/.test(rowsCk.detail), rowsCk.detail);
    assert(checks.filter((c) => /^Third Parties/.test(c.title)).length === 3 && checks.some((c) => /^Drawn %age/.test(c.title)) && checks.some((c) => /^Amount \(/.test(c.title)), 'the three blocks are each compared');
    assert(!checks.some((c) => /^Infrastructure debt platform/.test(c.title)), 'the asset column is not compared as an amount');
    // an undrawn figure changed in the workbook is caught in the Undrawn block, not the AuM one
    const ui = cols.findIndex((c) => c.group === 'Undrawn' && c.investor); out[10][7 + ui] = (out[10][7 + ui] || 0) + 5;
    const again = TO.compare(res, { Output: { rows: out } }).filter((c) => c.status === 'fail');
    assert(again.length === 1 && again[0].id === 'output-col-' + L.colName(7 + ui), again.map((c) => c.title).join('; '));
  });

  T.add('check my data: a values-only Output copy (heads on row 1, no cell naming the view, look-through columns headed with the investor\'s name, a name spelt a little differently, #N/A cells) is compared on the right view', () => {
    const base = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group', currency: 'EUR' });
    const total = base.platforms.find((p) => p.id !== 'Group' && base.assets.every((a) => Math.abs(a.platform[p.id].nominal - a.nominal) < 1e-6));
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: total.id, currency: 'EUR' });
    const cols = L.outputColumns(res).filter((c) => !c.scopeOnly), out = [];
    const lt = cols.filter((c) => / Incl\. part in Funds$/.test(c.label)), slip = cols.find((c) => c.label === 'Maturity date');
    cols.forEach((c, i) => put(out, 0, i, lt.includes(c) ? c.label.replace(/ Incl\. part in Funds$/, '') : c === slip ? 'Maturty date' : c.label)); // the look-through under the investor's own name; one typing slip
    res.rows.forEach((r, k) => cols.forEach((c, i) => { let v = serial(c.get(r)); if (c.group === 'ESG') v = '#N/A'; else if (c.type === 'text' && (v === '' || v === null || v === undefined)) v = 0; put(out, 1 + k, i, v); }));
    const ctx = TO.context({ rows: out }, base);
    assert(ctx.platformId === total.id && ctx.inferred, 'the view is found from the amounts, not from a column head: ' + JSON.stringify(ctx));
    const checks = TO.compare(res, { Output: { rows: out } }).filter((c) => /^Output/.test(c.area));
    const bad = checks.filter((c) => c.status === 'fail' || c.status === 'skip');
    assert(!bad.length, bad.map((c) => `${c.title}: ${c.detail} ${JSON.stringify(c.examples[0] || '')}`).join('; '));
    const pair = checks.find((c) => c.id === 'output-pairing');
    assert(pair.status === 'pass' && /not by the exact name/.test(pair.detail), pair.detail + ' ' + JSON.stringify(pair.examples.slice(0, 3)));
    assert(checks.filter((c) => /formula error/.test(c.detail)).length >= 5, '#N/A cells are counted, not compared');
    // a look-through figure changed in the Drawn block is caught there
    const di = cols.findIndex((c) => c.group === 'Drawn' && lt.includes(c)); out[1][di] += 3;
    const again = TO.compare(res, { Output: { rows: out } }).filter((c) => c.status === 'fail');
    assert(again.length === 1 && again[0].id === 'output-col-' + L.colName(di), again.map((c) => c.title).join('; '));
  });

  T.add('check my data: an investor\'s own column headed with the name Scope knows only as its look-through view is paired with the investor by its amounts; a date of 0 is an empty date', () => {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group', currency: 'EUR' });
    const unit = res.config.unit, lts = res.platforms.filter((p) => p.lookThroughOf);
    const p = lts.find((x) => res.assets.some((a) => Math.abs(((a.platform[x.id] || {}).nominal || 0) - ((a.byInvestor.get(x.lookThroughOf) || {}).nominal || 0)) > unit / 1000));
    assert(p, 'the demo has a look-through view that differs from its investor');
    const inv = p.lookThroughOf; p.lookThroughOf = 'Zed Holdings'; // Scope now knows this name only as the look-through view's
    const cols = L.outputColumns(res).filter((c) => !c.scopeOnly), out = [];
    cols.forEach((c, i) => put(out, 0, i, c.investor === inv || c.lookThrough === p.id ? 'Zed Holdings' : c.label)); // the investor's own column and its look-through, both under the one name
    res.rows.forEach((r, k) => cols.forEach((c, i) => { let v = serial(c.get(r)); if (c.type === 'date' && (v === '' || v === null || v === undefined)) v = 0; put(out, 1 + k, i, v); }));
    const checks = TO.compare(res, { Output: { rows: out } }).filter((c) => /^Output/.test(c.area));
    const bad = checks.filter((c) => c.status === 'fail' || c.status === 'skip');
    assert(!bad.length, bad.map((c) => `${c.title}: ${c.detail} ${JSON.stringify(c.examples[0] || '')}`).join('; '));
    const pair = checks.find((c) => c.id === 'output-pairing');
    assert(pair.examples.filter((e) => /by its amounts/.test(e.scope)).length === 3, 'the investor\'s own column is found by its amounts in the three blocks: ' + JSON.stringify(pair.examples.slice(0, 4)));
    const dates = checks.filter((c) => /date/i.test(c.title) && c.differences);
    assert(!dates.length, 'a date of 0 on the sheet is an empty date: ' + dates.map((c) => c.title + ' ' + c.detail).join('; '));
  });

  T.add('Output: a small spread in a column of percentages is a percentage; Part of the group\'s strategy falls back to whether the group holds the asset', () => {
    const res = T.demo(), cols = L.outputColumns(res), up = cols.find((c) => c.label === 'Upfront');
    const saved = res.rows.map((r) => r.asset.sheets.Hardcoded);
    try {
      res.rows.forEach((r, i) => { r.asset.sheets.Hardcoded = { t: { label: 'Upfront', value: i === 0 ? 0.35 : 1.5 } }; });
      const fresh = L.outputColumns(res).find((c) => c.label === 'Upfront');
      assert(Math.abs(fresh.get(res.rows[0]) - 35) < 1e-9 && Math.abs(fresh.get(res.rows[1]) - 150) < 1e-9, 'a column of percentages: 0.35 is 35 bps, not 3,500: ' + fresh.get(res.rows[0]));
      res.rows.forEach((r) => { r.asset.sheets.Hardcoded = { t: { label: 'Upfront', value: 0.0035 } }; });
      assert(Math.abs(L.outputColumns(res).find((c) => c.label === 'Upfront').get(res.rows[0]) - 35) < 1e-9, 'a column of decimal rates is still × 10,000');
    } finally { res.rows.forEach((r, i) => { r.asset.sheets.Hardcoded = saved[i]; }); }
    assert(up, 'Upfront is an Output column');
    const gs = cols.find((c) => /global strategy/i.test(c.label)), hasCol = ((((res.inputs || {}).sheets || {}).Hardcoded || {}).columns || []).some((c) => /global strategy/i.test(c.output + ' ' + c.header));
    if (!hasCol) for (const r of res.rows) assert(gs.get(r) === (r.asset.group_nominal > 0 ? 'TRUE' : ''), 'TRUE when the group holds part of the asset: ' + r.code_name);
  });

  T.add('check my data: an investor column that differs says what the workbook\'s column holds instead (another investor column, a view or one portfolio code)', () => {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group', currency: 'EUR' });
    const cols = L.outputColumns(res).filter((c) => !c.scopeOnly), out = [];
    const inv = cols.filter((c) => c.investor && c.group === 'AuM'), a = inv[0], b = inv.find((c) => res.rows.some((r) => Math.abs(c.get(r) - a.get(r)) > 0.001));
    cols.forEach((c, i) => put(out, 0, i, c.label));
    res.rows.forEach((r, k) => cols.forEach((c, i) => put(out, 1 + k, i, serial((c === a ? b : c).get(r))))); // the sheet's first investor column holds the other investor's amounts
    const ck = TO.compare(res, { Output: { rows: out } }).find((c) => c.id === 'output-col-' + L.colName(cols.indexOf(a)));
    assert(ck.status === 'fail' && ck.note && (ck.note.includes(`investor column "${b.label}"`) || /portfolio code \S+ alone/.test(ck.note)) && /agrees on 47 of 47/.test(ck.note), 'the differing column is explained: ' + ck.note);
    assert(/adds the portfolio codes mapped to it/.test(ck.note), 'and the portfolio codes behind Scope\'s own column are listed: ' + ck.note);
  });

  T.add('Output: a region (a view of several investors that has a look-through) has its own column among the investors in the three blocks, in the sheet\'s order; the sheet\'s two columns of its name are the region and its look-through', () => {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group', currency: 'EUR' });
    const lt = res.platforms.find((p) => p.lookThroughOf && !res.investorColumns.includes(p.lookThroughOf)), region = lt.lookThroughOf, unit = res.config.unit;
    const plain = L.outputColumns(res).filter((c) => c.label === region);
    assert(plain.length === 3 && plain.map((c) => c.group).join() === 'AuM,Drawn,Undrawn' && plain.every((c) => c.view === region && !c.lookThrough), 'the region has a column of its own in each block');
    const r0 = res.rows.find((r) => (r.asset.platform[region] || {}).nominal > 0);
    assert(Math.abs(plain[0].get(r0) - r0.asset.platform[region].nominal / unit) < 1e-9 && Math.abs(plain[2].get(r0) - (r0.asset.platform[region].nominal - r0.asset.platform[region].drawn) / unit) < 1e-9, 'its amounts are the view\'s');
    // the sheet as the workbook has it: the region between two investors, its look-through under the same name at the end of the block
    const base = L.outputColumns(res).filter((c) => !c.scopeOnly), inv = base.filter((c) => c.group === 'AuM' && c.investor).map((c) => c.label);
    const order = inv.slice(0, 3).concat([region], inv.slice(3)), out = [];
    const hdr = base.filter((c) => !(c.group === 'AuM' && (c.investor || c.view === region))).map((c) => c.label); // header row with the AuM investors in the sheet's own order
    const cols = L.outputColumns(res, { rows: [order] }).filter((c) => !c.scopeOnly);
    assert(JSON.stringify(cols.filter((c) => c.group === 'AuM' && (c.investor || c.view === region)).map((c) => c.label).slice(0, 5)) === JSON.stringify(order.slice(0, 5)), 'the region sits where the sheet has it');
    cols.forEach((c, i) => put(out, 0, i, c.lookThrough ? c.label.replace(/ Incl\. part in Funds$/, '') : c.label));
    res.rows.forEach((r, k) => cols.forEach((c, i) => put(out, 1 + k, i, serial(c.get(r)))));
    const checks = TO.compare(res, { Output: { rows: out } }).filter((c) => /^Output/.test(c.area)), bad = checks.filter((c) => c.status === 'fail' || c.status === 'skip');
    assert(!bad.length, bad.map((c) => `${c.title}: ${c.detail}`).join('; '));
    const named = checks.filter((c) => c.title.indexOf(region + ' (Output') === 0);
    assert(named.length === 6 && named.every((c) => c.status === 'pass'), `the region and its look-through, in three blocks, all agree: ${named.length}`);
    assert(hdr.length > 0, 'fixture');
  });

  T.add('check my data: a view\'s column of an investor block that holds another view\'s amounts (the region with or without its part in the funds) is compared with the view that agrees on every asset, and the page says so', () => {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group', currency: 'EUR' });
    const lt = res.platforms.find((p) => p.lookThroughOf && !res.investorColumns.includes(p.lookThroughOf)), region = lt.lookThroughOf;
    const cols = L.outputColumns(res).filter((c) => !c.scopeOnly), out = [];
    const plain = cols.find((c) => c.group === 'AuM' && c.view === region), through = cols.find((c) => c.group === 'AuM' && c.lookThrough === lt.id);
    assert(res.rows.some((r) => Math.abs(plain.get(r) - through.get(r)) > 0.001), 'fixture: the look-through differs from the region on some asset');
    cols.forEach((c, i) => put(out, 0, i, c.lookThrough ? c.label.replace(/ Incl\. part in Funds$/, '') : c.label));
    res.rows.forEach((r, k) => cols.forEach((c, i) => put(out, 1 + k, i, serial((c === plain ? through : c).get(r))))); // the sheet's region column carries the look-through amounts
    const checks = TO.compare(res, { Output: { rows: out } }), ck = checks.find((c) => c.id === 'output-col-' + L.colName(cols.indexOf(plain)));
    assert(ck.status === 'pass', 'compared with the view its amounts are: ' + ck.status + ' ' + ck.detail);
    const pairing = checks.find((c) => c.id === 'output-pairing');
    assert(pairing.examples.some((x) => x.where === 'Output ' + L.colName(cols.indexOf(plain)) && x.scope.includes(lt.id) && /by its amounts/.test(x.scope)), 'and the pairing list names the view used');
    // an investor's own column is never re-paired this way: a wrong investor column stays a failure (see the test above)
  });

  T.add('Mapping column H written as the workbook writes it (a name a second time, then "Incl. part in Funds") gives the look-through views; the per-asset split finds a look-through column under the plain name', () => {
    const sheets = JSON.parse(JSON.stringify((global.SCOPE_DEMO || {}).sheets)), M = sheets.Mapping.rows || sheets.Mapping;
    const base = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Total platform', currency: 'EUR' }), inv = base.investorColumns;
    const H = ['Split Calculations AUM', 'Commitment', 'Total platform'].concat(inv.slice(0, 3), ['Region A'], inv.slice(3), ['Group', 'Investor 1', 'Investor 2', 'Region A', 'Incl. part in Funds']);
    for (let r = 3; r < Math.max(M.length, 3 + H.length); r++) { M[r] = M[r] || []; M[r][7] = H[r - 3] === undefined ? null : H[r - 3]; }
    const res = AUM.run({ sheets, adjustments: [], platform: 'Total platform', currency: 'EUR' });
    const lts = res.platforms.filter((p) => p.lookThroughOf).map((p) => p.lookThroughOf).sort().join();
    assert(lts === 'Investor 1,Investor 2,Region A', 'the three repeated names are look-through views: ' + lts);
    assert(!res.platforms.some((p) => /^incl/i.test(p.id)), 'the title "Incl. part in Funds" is not a view');
    for (const p of res.platforms.filter((x) => x.lookThroughOf)) { const b = base.platforms.find((x) => x.lookThroughOf === p.lookThroughOf), a0 = res.assets.find((a) => (a.platform[p.id] || {}).nominal > 0); assert(a0 && Math.abs(a0.platform[p.id].nominal - base.assets.find((a) => a.code === a0.code).platform[b.id].nominal) < 1e-6, 'same amounts as when the list names it in full: ' + p.id); }
    // the split: look-through columns headed with the plain name in EQ:ES are found and compared
    const calc = [], ac = L.assetColumns(res), next = {};
    const at = ac.map((c) => { if (/^[A-Z]{1,3}$/.test(c.letters)) return L.colIndex(c.letters); const a = c.letters.split('…')[0]; next[a] = next[a] || 0; return L.colIndex(a) + next[a]++; });
    ac.forEach((c, i) => { if (c.label && !/^=/.test(c.label)) put(calc, 1, at[i], c.label.replace(/ draw$/, '').replace(/\s*incl\..*$/i, '')); });
    res.assets.filter((a) => a.inActiveList).forEach((a, k) => ac.forEach((c, i) => { let v; try { v = c.get(a); } catch (e) { v = ''; } put(calc, 4 + k, at[i], v); }));
    const checks = TO.compare(res, { Calculations: { rows: calc } }).filter((c) => c.area === 'Calculations: per-asset split');
    assert(['EQ', 'ER', 'ES', 'GH', 'GI', 'GJ'].every((l) => checks.some((c) => c.id === 'split-' + l && c.status === 'pass')), 'EQ:ES and GH:GJ compared: ' + checks.filter((c) => /split-(E[QRS]|G[HIJ])/.test(c.id)).map((c) => c.id + ' ' + c.status).join(', '));
  });

  T.add('the sheet pages mirror the workbook: a blank Hardcoded funding date counts from 1900 and shows no funding date, an ESG row not keyed by the identification ID is blank, a Holdings column whose row 2 is #N/A is blank', () => {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Total platform', currency: 'EUR' });
    const r = res.rows.find((x) => x.asset.hardcoded_funding_date && x.asset.maturity_date), a = r.asset, p = a.positions[0];
    const pc = (l) => L.positionColumns(res).find((c) => c.letters === l), oc = (l) => L.outputColumns(res).find((c) => c.label === l);
    const keep = { raw: a.hardcoded_funding_raw, d: a.hardcoded_funding_date, ex: a.sheetExact, kr: a.sheetKeyRaw };
    try {
      assert(Math.abs(pc('ID').get(p) - Scope.util.yearfrac(a.hardcoded_funding_date, p.maturity_date)) < 1e-9, 'a dated asset counts from its funding date');
      a.hardcoded_funding_raw = 0; a.hardcoded_funding_date = null;
      const m = p.maturity_date, want = (m.getUTCFullYear() - 1900) + m.getUTCMonth() / 12 + m.getUTCDate() / 360;
      assert(Math.abs(pc('ID').get(p) - want) < 1e-9 && want > 100, 'blank funding date: years from 1900, as Excel: ' + pc('ID').get(p));
      assert(Math.abs(oc('Maturity at inception').get(r) - ((a.maturity_date.getUTCFullYear() - 1900) + a.maturity_date.getUTCMonth() / 12 + a.maturity_date.getUTCDate() / 360)) < 1e-9 && oc('Funding date').get(r) === '', 'the Output shows the same, and no funding date');
      assert(isFinite(a.initial_tenor) && a.initial_tenor < 60, 'Scope\'s own figure is untouched: ' + a.initial_tenor);
      a.hardcoded_funding_raw = 'tbc'; assert(pc('ID').get(p) === 0, 'text: 0 (IFERROR)');
      assert(pc('II').get(p) !== '', 'fixture: an E score'); a.sheetExact = { Hardcoded: true, 'ESG Hardcoded': false }; a.sheetKeyRaw = {};
      assert(pc('II').get(p) === '' && pc('IM').get(p) !== undefined, 'ESG row found only through a Holdings ID: blank, as the workbook\'s MATCH');
    } finally { a.hardcoded_funding_raw = keep.raw; a.hardcoded_funding_date = keep.d; a.sheetExact = keep.ex; a.sheetKeyRaw = keep.kr; }
    const hc = res.inputs.sheets.Holdings.columns, c0 = hc.find((c) => /^#/.test(String(c.output || '')) && /portfolio name/i.test(c.header));
    if (c0) assert(pc('Y').get(res.positions[0]) === '', 'Portfolio name: row 2 is #N/A, so the workbook finds no column');
  });

  T.add('the sheet pages against Excel\'s own rules, worked out from the raw sheets (not from Scope): a mistyped funding serial, a blank funding date, an ESG key stored as a number where Mapping has text, and a Holdings column with #N/A in row 2', () => {
    const sheets = JSON.parse(JSON.stringify((global.SCOPE_DEMO || {}).sheets)), rowsOf = (n) => sheets[n].rows || sheets[n];
    const HC = rowsOf('Hardcoded'), ESG = rowsOf('ESG Hardcoded'), HO = rowsOf('Holdings');
    const hcHdr = HC.findIndex((r) => r && r.includes('Security ID')), kc = HC[hcHdr].indexOf('Security ID'), fc = HC[hcHdr].indexOf('Funding Date');
    const esHdr = ESG.findIndex((r) => r && r.includes('Security ID')), ekc = ESG[esHdr].indexOf('Security ID'), eCol = ESG[esHdr - 1].indexOf('E score');
    const hoHdr = HO.findIndex((r) => r && r.includes('Portfolio Name')), pn = HO[hoHdr].indexOf('Portfolio Name');
    assert(/^#/.test(String(HO[hoHdr - 1][pn])), 'fixture: row 2 above Portfolio Name is #N/A');
    const A = HC[hcHdr + 1], B = HC[hcHdr + 2], C = ESG[esHdr + 3];
    A[fc] = 420000; B[fc] = null; C[ekc] = +C[ekc]; // as the real file has them
    const res = AUM.run({ sheets, adjustments: [], platform: 'Total platform', currency: 'EUR' });
    const pc = (l) => L.positionColumns(res).find((c) => c.letters === l), oc = (l) => L.outputColumns(res).find((c) => c.label === l && (c.group === 'Terms' || l !== 'IC date'));
    const U2 = Scope.util, pos = (id) => res.positions.filter((p) => String(p.asset_code) === String(id)), row = (id) => res.rows.find((r) => String(r.code) === String(id));
    // Excel: YEARFRAC(420000, maturity), basis 0, whichever date comes first
    const far = new Date(Date.UTC(1899, 11, 30) + 420000 * 86400000);
    for (const p of pos(A[kc])) { const want = U2.yearfrac(p.maturity_date, far); assert(want > 900 && Math.abs(pc('ID').get(p) - want) < 1e-9, `mistyped serial: ${pc('ID').get(p)} against ${want}`); }
    assert(pos(A[kc]).length > 0 && oc('Funding date').get(row(A[kc])) === 420000 && oc('Maturity at inception').get(row(A[kc])) > 900, 'the Output shows the number as typed and the same years');
    for (const p of pos(B[kc])) { const m = p.maturity_date, want = (m.getUTCFullYear() - 1900) + m.getUTCMonth() / 12 + m.getUTCDate() / 360; assert(Math.abs(pc('ID').get(p) - want) < 1e-9, 'blank funding date: from 1900'); }
    assert(pos(B[kc]).length > 0 && oc('Funding date').get(row(B[kc])) === '', 'and no funding date on the Output');
    // Excel: MATCH(text id, column of ids) does not find the same digits stored as a number
    const cPos = pos(C[ekc]); assert(cPos.length > 0 && cPos.every((p) => pc('II').get(p) === ''), 'ESG key of another type: blank, value there was ' + C[eCol]);
    const other = res.positions.find((p) => p.asset_code && String(p.asset_code) !== String(C[ekc]) && pc('II').get(p) !== ''); assert(other, 'the other assets keep their ESG values');
    assert(res.assets.find((x) => String(x.code) === String(C[ekc])).sheets['ESG Hardcoded'], 'Scope itself still finds the ESG row for its own pages');
    { // the other way round: Mapping stores a number, ESG Hardcoded text
      const s2 = JSON.parse(JSON.stringify((global.SCOPE_DEMO || {}).sheets)), M = s2.Mapping.rows || s2.Mapping, mh = M.findIndex((r) => r && r.includes('Identification ID')), ic = M[mh].indexOf('Identification ID');
      const id = M[mh + 2][ic]; for (const r of M) if (r && r[ic] === id) r[ic] = +id;
      const r2 = AUM.run({ sheets: s2, adjustments: [], platform: 'Total platform', currency: 'EUR' }), ii = L.positionColumns(r2).find((c) => c.letters === 'II');
      const mine = r2.positions.filter((p) => String(p.asset_code) === String(id)); assert(mine.length > 0 && mine.every((p) => ii.get(p) === '') && r2.positions.some((p) => ii.get(p) !== ''), 'a number in Mapping does not match text in ESG Hardcoded');
    }
    // Excel: MATCH("Portfolio name", Holdings!2:2) finds nothing
    assert(res.positions.every((p) => pc('Y').get(p) === ''), 'Portfolio name is blank on every row');
    assert(res.positions.some((p) => pc('AH').get(p) !== ''), 'a column with a row-2 name is still read');
  });

  T.add('Output: an asset\'s Holdings values are those of its first Holdings row in sheet order, counted or not, as the workbook\'s lookup takes them; a difference lists the asset\'s rows', () => {
    const sheets = JSON.parse(JSON.stringify((global.SCOPE_DEMO || {}).sheets)), HO = sheets.Holdings.rows || sheets.Holdings;
    const hh = HO.findIndex((r) => r && r.includes('Quotation Currency')), idc = HO[hh].indexOf('Security ID'), sc = HO[hh - 1].indexOf('Sector'), cc = HO[hh - 1].indexOf('Currency');
    const base = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Total platform', currency: 'EUR' });
    const a = base.assets.find((x) => x.positions.length >= 2 && base.rows.some((r) => r.code === x.code)), l0 = Math.min(...a.positions.map((p) => p.line));
    const r0 = HO[l0 - 1]; assert(String(r0[idc]) === String(a.positions.find((p) => p.line === l0).holding_id), 'fixture: the row of the first position');
    r0[sc] = 'Renewable Power'; r0[HO[hh - 1].indexOf('Nominal')] = 'n/a'; // the first row says something else and is one Scope does not count
    const res = AUM.run({ sheets, adjustments: [], platform: 'Total platform', currency: 'EUR' });
    const p0 = res.positions.find((p) => p.line === l0); assert(p0.excluded, 'fixture: that row is not counted');
    const row = res.rows.find((r) => r.code === a.code), cols = L.outputColumns(res).filter((c) => !c.scopeOnly), sector = cols.find((c) => c.label === 'Sector' && c.group === 'Output');
    assert(sector.get(row) === 'Renewable Power', 'the first row in sheet order: ' + sector.get(row));
    const out = []; cols.forEach((c, i) => put(out, 0, i, c.label)); res.rows.forEach((r, k) => cols.forEach((c, i) => put(out, 1 + k, i, serial(c === sector && r === row ? 'Something else' : c.get(r)))));
    const ck = TO.compare(res, { Output: { rows: out } }).find((c) => c.id === 'output-col-' + L.colName(cols.indexOf(sector)));
    assert(ck.differences === 1 && /Holdings row \d+ "Renewable Power" \(not counted: /.test(ck.note || ''), 'the rows are listed: ' + ck.note);
  });

  T.add('a view added as "the whole platform without some investors" is the total minus their holdings, asset by asset, unmapped codes kept', () => {
    const base = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Total platform', currency: 'EUR' }), out = [base.investorColumns[2], base.investorColumns[5], base.investorColumns[9]], nm = 'Platform without three';
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: nm, currency: 'EUR', overrides: { exceptViews: { [nm]: out.concat(['Not an investor']) } } });
    assert(res.platformId === nm && res.platforms.some((p) => p.id === nm), 'the view is offered and chosen');
    for (const a of res.assets) { const b = base.assets.find((x) => x.code === a.code), cut = out.reduce((s2, l) => s2 + ((b.byInvestor.get(l) || {}).nominal || 0), 0), cutD = out.reduce((s2, l) => s2 + ((b.byInvestor.get(l) || {}).drawn || 0), 0);
      assert(Math.abs(a.platform[nm].nominal - (b.nominal - cut)) < 1e-6 && Math.abs(a.platform[nm].drawn - (b.drawn - cutD)) < 1e-6, 'asset by asset: ' + a.code_name); }
    assert(res.issues.some((i) => /Not an investor/.test(i.message)), 'a name that is not an investor column is said, not silently ignored');
    assert(res.inputs.views.find((v) => v.view === nm).except.length === 3, 'the view says what it leaves out');
    assert(TO.internal(res, null).every((c) => c.status !== 'fail'), 'the internal checks hold on such a view');
  });

  T.add('a built-in "platform without …" view is offered only when the workbook has one of its investors, found by the mark of any of their names, and is the total minus their holdings', () => {
    const run = (platform) => AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform, currency: 'EUR' }), base = run('Total platform'), keep = AUM.CONFIG.builtinViews;
    assert(!base.platforms.some((p) => /minus/i.test(p.id)), 'not offered when no investor of the workbook is one of its investors');
    assert(AUM.nameMark('Investor  3') === AUM.nameMark('investor-3') && AUM.nameMark('Investor 3') !== AUM.nameMark('Investor 13'), 'the mark ignores capitals, spaces and punctuation');
    try {
      const out = [base.investorColumns[1], base.investorColumns[7]];
      AUM.CONFIG.builtinViews = [{ name: 'Platform minus two', without: out.map(AUM.nameMark).concat([AUM.nameMark('Nobody here')]) }];
      const res = run('Platform minus two'), cut = base.assets.reduce((t2, a) => t2 + out.reduce((s2, l) => s2 + ((a.byInvestor.get(l) || {}).nominal || 0), 0), 0) / base.config.unit;
      assert(res.platformId === 'Platform minus two' && Math.abs(res.metrics.total_exposure_m - (base.metrics.total_exposure_m - cut)) < 1e-6 && cut > 0, `total minus the two: ${res.metrics.total_exposure_m}`);
      assert(JSON.stringify(res.inputs.views.find((v) => v.view === 'Platform minus two').except) === JSON.stringify(out), 'the view says which investors it leaves out');
      AUM.CONFIG.builtinViews = [{ name: 'Platform minus two', without: out.map(AUM.nameMark) }, { name: 'The two', only: out.map(AUM.nameMark) }];
      const two = run('The two'), minus = run('Platform minus two');
      assert(two.platformId === 'The two' && Math.abs(two.metrics.total_exposure_m - cut) < 1e-6 && Math.abs(two.metrics.total_exposure_m + minus.metrics.total_exposure_m - base.metrics.total_exposure_m) < 1e-6, `the two together, and the two views add up to the platform: ${two.metrics.total_exposure_m}`);
    } finally { AUM.CONFIG.builtinViews = keep; }
  });

  T.add('Calculations CX: without an FX Exception column, the Hardcoded column named as the sheet\'s own CX header is read', () => {
    const res = AUM.run({ sheets: (global.SCOPE_DEMO || {}).sheets, adjustments: [], platform: 'Group', currency: 'EUR' });
    const p = res.positions.find((x) => !x.excluded && x.asset_code), a = res.assets.find((x) => x.code === p.asset_code), saved = a.sheets.Hardcoded, savedEx = res.inputs.fxException;
    try {
      res.inputs.fxException = [];
      a.sheets.Hardcoded = Object.assign({}, saved, { zz: { label: 'Client rate GBP', value: 0.87 } });
      const cx = (hint) => L.positionColumns(res, hint).find((c) => c.letters === 'CX').get(p);
      assert(cx() === '' && cx({ cxLabel: 'Client rate GBP' }) === 0.87, 'read by the name the Calculations sheet gives CX: ' + cx({ cxLabel: 'Client rate GBP' }));
      a.sheets.Hardcoded = Object.assign({}, saved, { zz: { label: 'Client FX GBP', value: 0.86 } });
      assert(cx() === 0.86, 'a Hardcoded column whose name says FX needs no hint');
    } finally { a.sheets.Hardcoded = saved; res.inputs.fxException = savedEx; }
  });

  T.add('Output shows spreads and fees in basis points whatever the sheet holds; index codes are floating; twin Hardcoded labels are kept apart', () => {
    const res = T.demo(), cols = L.outputColumns(res), col = (n) => cols.find((c) => c.label === n);
    const r0 = res.rows[0], a0 = r0.asset, pos = a0.positions[0];
    const keep = JSON.stringify(pos.raw_row || null), sp = col('All-in spread (bps)').get(r0);
    assert(typeof sp === 'number' && sp >= 20, 'the demo holds basis points and they are left alone: ' + sp);
    assert(['STIB3M', 'CIBO03M', 'CIBO06M', 'EUR006M', 'NIBOR3M'].every((x) => AUM.rateKind(x) === 'Floating') && AUM.rateKind('Fixed') === 'Fixed' && AUM.rateKind('Fixed to 2030') === 'Fixed', 'index codes read as floating');
    const fake = { asset: { positions: [], sheets: { Hardcoded: { a: { label: 'Upfront', value: 0.0075 } } } } };
    assert(Math.abs(col('Upfront').get(fake) - 75) < 1e-9, 'a fee held as a decimal rate shows in basis points');
    const pc = L.positionColumns(res), hp = pc.find((c) => c.letters === 'HP'), hv = pc.find((c) => c.letters === 'HV');
    assert(hp.label === 'End of NC/MW' && hv.label === 'End of NC / MW', hp.label + ' | ' + hv.label);
    const p = Object.assign({}, res.positions[0]), a = res.assets.find((x) => x.code === p.asset_code), saved = a.sheets.Hardcoded;
    a.sheets.Hardcoded = { X: { label: 'End of NC / MW', value: 47573 } };
    const got = [hp.get(p), hv.get(p)]; a.sheets.Hardcoded = saved;
    assert(got[0] === '' && got[1] === 47573, 'each of the two takes only the column of its exact name: ' + JSON.stringify(got));
    assert(pc.filter((c) => c.table).map((c) => c.letters).join() === 'CU,CV,CW', 'the rate table columns are not compared position by position');
  });

})(typeof window !== 'undefined' ? window : globalThis);
