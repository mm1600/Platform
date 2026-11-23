/* Scope tests · Ask Scope (js/analysis/ask.js): questions in plain words on the demo. Every figure in an answer must be
 * the calculation's own (metrics, distributions, the pivot), each part of a question must be read as written, follow-ups
 * must build on the last answer, and the links must reproduce the answer elsewhere. Runs in the browser and in Node. */
(function (global) {
  'use strict';
  const Scope = global.Scope, T = Scope.tests, ASK = Scope.engine.ask, P = Scope.pivot, DS = Scope.engine.dataset;
  const assert = (c, msg) => { if (!c) throw new Error(msg || 'assertion failed'); };
  const near = (a, b, msg) => assert(Math.abs(a - b) < 1e-6 * Math.max(1, Math.abs(b)), `${msg || ''} expected ${b}, got ${a}`);
  const eq = (a, b, msg) => { const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) throw new Error(`${msg || ''} expected ${y}, got ${x}`); };
  const res = () => T.demo();
  const parse = (q, prev) => ASK.parse(res(), q, prev);
  const filt = (q) => q.filters.map((f) => `${f.field} ${f.op} ${[].concat(f.value).join(',')}`).sort();
  /** Exposure (full units) of the records a set of filters keeps, as the Explorer and the page filters count it. */
  const exposureOf = (filters) => { const ds = DS.build(res()); return P.aggregate(P.applyFilters(ds.records, ds.fieldById, [{ field: 'excluded', op: 'in', value: ['No'] }].concat(filters)), 'exposure', 'sum', ds.fieldById); };

  T.add('ask: figures are the calculation\'s own (total, a country, a split by sector, the average margin, an asset count)', () => {
    const r = res(), m = r.metrics, unit = r.config.unit;
    const total = ASK.answer(r, 'What is the total exposure?');
    assert(total.kind === 'value' && total.headline === `EUR ${m.total_exposure_m.toLocaleString('en-GB', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}m`, total.headline);
    const top = r.distributions.country[0];
    const one = ASK.parse(r, `exposure in ${top.label}`); near(exposureOf(one.filters) / unit, top.exposure_m, 'one country');
    const split = ASK.answer(r, 'exposure by sector');
    eq(split.table.rows.map((x) => x[0].text).sort(), r.distributions.sector.map((d) => d.label).sort(), 'every sector');
    for (const d of r.distributions.sector) { const row = split.table.rows.find((x) => x[0].text === d.label); assert(row[1] === `EUR ${d.exposure_m.toLocaleString('en-GB', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}m`, `${d.label}: ${row[1]}`); }
    eq(ASK.answer(r, 'average margin').headline, `${Math.round(m.w_margin_bps)} bps`, 'exposure-weighted margin');
    eq(ASK.answer(r, 'how many assets').headline, String(m.n_assets), 'asset count');
    eq(ASK.answer(r, 'average rating').headline, m.w_rating_label, 'average rating as a grade');
  });

  T.add('ask: a question is read as written (values from the data, "not", years, thresholds per asset, top N, counts, a view)', () => {
    eq(filt(parse('German exposure excluding offshore wind')), ['country in Germany', 'subsector notIn Offshore wind']);
    eq(filt(parse('exposure to solar')), ['subsector in Solar PV'], 'the first word of a value names it');
    eq(filt(parse('average margin of sub-investment grade assets')), ['ig_label in SUB IG']);
    eq(filt(parse('a loan rated A in the UK')), ['country in United Kingdom', 'rating in A'], '"A" is a grade only as a capital; "a" the word is not');
    eq(filt(parse('which assets mature before 2030')), ['maturity_year lt 2030']);
    eq(filt(parse('exposure maturing between 2030 and 2035')), ['maturity_year between 2030,2035']);
    eq(filt(parse('how many assets are on the watchlist')), ['watchlist in Watch,Intensive']);
    const th = parse('assets with margin above 2.5% and over 100m');
    eq(th.having.map((x) => `${x.field} ${x.op} ${x.value}`), ['margin_bps gt 250', 'exposure gt 100000000'], 'thresholds in their units');
    const a = ASK.run(res(), th);
    for (const row of a.table.rows) { const code = decodeURIComponent(row[0].href.split('/').pop()); const ds = DS.build(res()); const rs = ds.records.filter((x) => x.asset_code === code && x.excluded === 'No'); assert(P.aggregate(rs, 'margin_bps', 'wavg', ds.fieldById) > 250 && P.aggregate(rs, 'exposure', 'sum', ds.fieldById) > 1e8, `${row[0].text} passes both`); }
    const t5 = parse('top 5 deals by margin'); eq([t5.intent, t5.measure, t5.top.n, t5.top.dir], ['list', 'margin_bps', 5, 'desc']);
    const big = parse('biggest country'); eq([big.intent, big.groupBy, big.top.n], ['breakdown', 'country', 1]);
    eq(parse('how many sponsors in Germany').measure, 'count:sponsor');
    const vs = parse('Germany vs France'); eq([vs.intent, vs.groupBy], ['breakdown', 'country'], 'two values of one field are compared');
    const v = parse('exposure in Region A'); assert(v.view && v.view.label === 'Region A' && !v.filters.length, 'a view is offered as a switch, not read as rating A');
    const who = ASK.answer(res(), 'Who holds Aurora Offshore?'); eq([who.kind, who.query.groupBy, who.query.filters[0].field], ['breakdown', 'investor_label', 'asset_code']);
  });

  T.add('ask: follow-ups keep the last question and change only what they name; a part can be dropped', () => {
    const r = res();
    const q1 = parse('Exposure in Germany');
    const q2 = parse('what about France', q1); eq(filt(q2), ['country in France'], 'replaces the country'); assert(q2.followUp);
    const q3 = parse('by sector', q2); eq([q3.intent, q3.groupBy, filt(q3)], ['breakdown', 'sector', ['country in France']]);
    const q4 = parse('only floating', q3); eq(filt(q4), ['country in France', 'fixed_floating in Floating']);
    const q5 = parse('list them', q4); eq(q5.intent, 'list');
    const a5 = ASK.run(r, q5);
    assert(a5.table.rows.every((x) => x[2] === 'France'), 'still France');
    const fresh = parse('how many countries', q4); assert(!fresh.followUp && fresh.measure === 'count:country', 'a full question starts afresh');
    const dropped = ASK.drop(q4, 'filter:0'); eq(filt(dropped), ['fixed_floating in Floating']);
    const a = ASK.run(r, q4), tag = a.read.find((x) => x.k === 'Country'); assert(tag && tag.part === 'filter:0', 'each part is listed with its key');
  });

  T.add('ask: help, terms, data issues, the shared folder, and nothing understood', () => {
    const r = res();
    const hlp = ASK.answer(r, 'How do I load a new month?'); eq([hlp.kind, hlp.actions[0].href], ['help', '#/data/setup']);
    eq(ASK.answer(r, 'where do I change the fx quote').actions[0].href, '#/data/views');
    const wal = ASK.answer(r, 'what is WAL'); eq([wal.kind, wal.headline], ['define', 'WAL']);
    eq(ASK.answer(r, 'what is the WAL in Italy').kind, 'value', 'a figure, not a definition');
    const iss = ASK.answer(r, 'any data issues?'); eq(iss.headline, `${r.issueCounts.error} errors · ${r.issueCounts.warn} warnings · ${r.issueCounts.info} notes`);
    eq(ASK.answer(r, 'who saved last').headline, 'No shared folder');
    const sh = ASK.answer(r, 'who saved last', null, { shared: { connected: true, head: { v: 7, by: 'Sam', at: '2026-11-05T14:05:00Z', note: 'October' }, version: 6, behind: true, unsaved: 2 } });
    assert(sh.headline === 'Version 7' && /Sam/.test(sh.sentence) && /Refresh/.test(sh.sentence) && /2 unsaved/.test(sh.sentence), sh.sentence);
    const none = ASK.answer(r, 'zzqx blorp'); eq(none.kind, 'none'); assert(none.suggest.length > 0, 'suggests something to ask');
    assert(ASK.examples(r).every((q) => ASK.answer(r, q).kind !== 'none'), 'every example has an answer');
  });

  T.add('ask: the links reproduce the answer (Explorer view, filters for every page, asset page)', () => {
    const r = res(), unit = r.config.unit;
    const a = ASK.answer(r, 'exposure in Spain at floating rates over 100m');
    const exp = a.actions.find((x) => /Explorer/.test(x.label)), flt = a.actions.find((x) => x.kind === 'filter');
    const tok = exp.href.split('/').pop(), b64 = tok.replace(/-/g, '+').replace(/_/g, '/');
    const view = JSON.parse(typeof Buffer !== 'undefined' ? Buffer.from(b64, 'base64').toString('utf8') : decodeURIComponent(escape(atob(b64 + '='.repeat((4 - (b64.length % 4)) % 4)))));
    eq(view.t, 'pivot'); eq(view.p.filters.slice(1), flt.filters, 'the Explorer gets the same filters');
    assert(flt.filters.some((f) => f.field === 'asset_code'), 'a threshold travels as the assets it kept');
    eq(`EUR ${(exposureOf(flt.filters) / unit).toLocaleString('en-GB', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}m`, a.headline, 'the page filters give the same figure');
    const card = ASK.answer(r, 'AURO01'); eq([card.kind, card.actions[0].href], ['asset', '#/asset/100200']);
  });

  T.add('ask: a bare year, "at least / at most", "us" and "vintages" are read as written', () => {
    eq(filt(parse('exposure maturing 2031')), ['maturity_year in 2031'], 'a bare year is the year, not its place in the text');
    const al = parse('exposure at least 100m'); eq(al.having.map((x) => `${x.field} ${x.op} ${x.value}`), ['exposure gte 100000000']); assert(!al.top, '"at least" is a threshold, not a bottom-N');
    const am = parse('exposure at most 50m in Germany'); eq(am.having.map((x) => `${x.field} ${x.op} ${x.value}`), ['exposure lte 50000000']); eq(filt(am), ['country in Germany']);
    const least = parse('least exposed country'); assert(least.top && least.top.dir === 'asc' && !least.having.length, '"least" on its own is still a bottom-N');
    eq(filt(parse('give us exposure by sector')), [], '"us" the pronoun is no country'); eq(filt(parse('exposure in the US')), ['country in United States'], '"US" in capitals is the country');
    eq(filt(parse('exposure in 2019 vintages')), ['deal_year in 2019']);
  });

  T.add('ask: one asset in detail, "its" follow-ups, yes / no, a misspelt name, similar deals', () => {
    const r = res(), row = r.rows.slice().sort((a, b) => b.exposure_m - a.exposure_m)[0], name = row.name;
    const mat = ASK.answer(r, `when does ${name} mature`);
    assert(mat.kind === 'asset' && mat.headline.startsWith('Maturity: ') && mat.sentence.includes(row.maturity_date instanceof Date ? Scope.util.isoDate(row.maturity_date) : String(row.maturity_date)), `maturity: ${mat.headline} | ${mat.sentence}`);
    const rat = ASK.answer(r, 'and its rating?', mat.query);
    assert(rat.kind === 'asset' && rat.query.detail.join() === 'rating' && rat.sentence.includes(`rated ${row.rating}`), `its rating: ${rat.sentence}`);
    const yn = ASK.answer(r, 'is it on the watchlist', rat.query), on = !/^(no|none)?$/i.test(String(row.watchlist || ''));
    assert(yn.kind === 'yesno' && yn.headline === (on ? 'Yes' : 'No') && yn.sentence.includes(String(row.watchlist)), `watchlist: ${yn.sentence}`);
    const other = r.rows.find((x) => x.country && x.country !== row.country);
    const no = ASK.answer(r, `is ${name} in ${other.country}`);
    assert(no.headline === 'No' && no.sentence.includes(row.country), `country: ${no.sentence}`);
    // a new yes / no question does not take the last question's filters
    const spain = ASK.answer(r, `are any assets in ${other.country}`, no.query);
    assert(spain.kind === 'yesno' && spain.headline === 'Yes' && !spain.query.followUp, `any in: ${spain.sentence}`);
    // a long word of the name with a letter dropped is still the asset
    const w = name.split(' ').find((x) => x.length >= 7) || name.split(' ')[0], typo = w.slice(0, 3) + w.slice(4);
    const sp = ASK.answer(r, `tell me about ${name.replace(w, typo)}`);
    assert(sp.kind === 'asset' && sp.headline === name && sp.read.some((x) => x.k === 'Spelling'), `spelling ${typo}: ${sp.kind} ${sp.headline}`);
    const like = ASK.answer(r, 'similar deals in its sector', mat.query);
    assert(like.kind === 'list' && like.table.rows.every((x) => x[0].text !== name && x[1] === row.sector), 'similar: same sector, without it');
  });

  T.add('ask: what changed against the month before (new, exited, downgrades, movers), only when that month is given; the digest counts what the rows hold', () => {
    const r = res(), first = r.rows[0], down = r.rows.find((x) => x !== first && x.rating_numeric > 500);
    const before = Object.assign({}, r, { rows: r.rows.slice(1).map((x) => (x === down ? Object.assign({}, x, { rating: 'A', rating_numeric: x.rating_numeric - 100 }) : x)) });
    const ctx = { previous: { res: before, name: 'Sep 2026' }, currentName: 'Oct 2026' };
    const q = ASK.parse(r, 'what changed since last month');
    assert(q.intent === 'change' && ASK.needsPrevious(q), 'a change question');
    assert(/No earlier month/.test(ASK.run(r, q, {}).headline), 'without the month before it says how to get it');
    const nw = ASK.run(r, ASK.parse(r, 'new deals'), ctx);
    assert(nw.headline === '1 new' && nw.table.rows[0][0].text === first.name, `new: ${nw.sentence}`);
    const dg = ASK.run(r, ASK.parse(r, 'any downgrades?'), ctx);
    assert(dg.kind === 'change' && dg.headline === '1 downgrade' && dg.sentence.includes(`A → ${down.rating}`), `downgrade: ${dg.sentence}`);
    const ex = ASK.run(r, ASK.parse(r, 'what exited'), { previous: { res: r, name: 'Sep' }, currentName: 'Oct' });
    assert(ex.headline === '0 exited', 'same month: nothing exited');
    const d = ASK.run(r, ASK.parse(r, 'anything I should worry about?'), {});
    const watch = r.rows.filter((x) => x.watchlist && !/^(no|none|n)$/i.test(String(x.watchlist))).length;
    assert(d.kind === 'digest' && d.table.rows.find((x) => x[0] === 'Watchlist')[1].startsWith(watch ? `${watch} asset` : 'nothing'), `digest: ${JSON.stringify(d.table.rows[0])}`);
  });

  T.add('ask: other ways of asking (our own list) are read as the question they mean, and say so; nonsense is not taken as a follow-up', () => {
    const r = res(), row = r.rows.slice().sort((a, b) => b.exposure_m - a.exposure_m)[0], name = row.name, cty = r.distributions.country[0].label;
    const lo = ASK.answer(r, `give me the lowdown on ${name}`);
    assert(lo.kind === 'asset' && lo.headline === name, `lowdown: ${lo.kind}`);
    const left = ASK.answer(r, `how long is left on ${name}`);
    assert(left.kind === 'asset' && left.query.detail.join() === 'maturity' && left.read[0].k === 'Understood as', `how long left: ${left.headline}`);
    eq(ASK.parse(r, 'what are we earning').measure, 'margin_bps', 'earning → margin');
    eq(ASK.parse(r, 'how good is the book').measure, 'rating_numeric', 'how good → average rating');
    eq(ASK.parse(r, 'what keeps you up at night').intent, 'digest', 'worry');
    const pl = ASK.parse(r, 'problem loans');
    assert(pl.intent === 'list' && pl.filters.some((f) => f.field === 'watchlist'), 'problem loans → the watchlist');
    eq(ASK.parse(r, 'what paid off').change, 'exited', 'paid off → exited');
    // after a question, nonsense is not read as its follow-up, and a re-read question starts fresh
    const first = ASK.parse(r, 'exposure in Renewables');
    eq(ASK.parse(r, 'pizza order for friday', first).intent, 'none', 'nonsense');
    eq(filt(ASK.parse(r, `what do we have in ${cty}`, first)), [`country in ${cty}`], 'a fresh question');
    // a word that is near a name but starts differently is left alone ("weather" is not "water")
    assert(!ASK.parse(r, 'what is the weather like').fixes, 'no spelling fix');
  });

  T.add('ask: an asset named in part (one word of a long name, a code, "Project X", "the X deal") is found; two assets sharing the word are asked about; a sector word stays a sector', () => {
    const REN = { 'Delta Water': 'Project Orla Care Holdings Ltd', 'Beacon Airports': 'Tarn Rail (Tranche A)', 'Cascade Telecom': 'A1 Motorway S.p.A.', 'Aurora Offshore': 'Project Kestrel Wind' };
    const sh = T.demoSheets();
    for (const g of Object.values(sh)) for (const row of g.rows || g) if (row) for (let c = 0; c < row.length; c++) if (typeof row[c] === 'string') for (const [k, v] of Object.entries(REN)) if (row[c].includes(k)) row[c] = row[c].split(k).join(v);
    const r = T.demo({ sheets: sh }), head = (q) => { const a = ASK.answer(r, q); return a.kind + ':' + a.headline; };
    for (const q of ['tell me about Orla', 'tell me about Project Orla', 'tell me about orla care', 'tell me about the Orla deal']) eq(head(q), 'asset:Project Orla Care Holdings Ltd', q);
    eq(head('tell me about Tarn'), 'asset:Tarn Rail (Tranche A)'); eq(head('tell me about A1'), 'asset:A1 Motorway S.p.A.');
    eq(head('tell me about Kestrel Wind'), 'asset:Project Kestrel Wind', 'Wind is part of the name here, not the sector');
    const k = ASK.answer(r, 'who holds kestrel');
    assert(k.headline === 'Which one?' && k.suggest.length === 2 && k.suggest.every((x) => /^who holds (Project Kestrel Wind|Kestrel Battery)$/.test(x)), 'two Kestrels: ' + JSON.stringify(k.suggest));
    const yn = ASK.answer(r, 'is Tarn on the watchlist');
    assert(yn.kind === 'yesno' && yn.read.some((x) => x.k === 'Matched' && /Tarn Rail/.test(x.v)), 'yes / no about the asset named in part');
    assert(ASK.parse(r, 'tell me about wind').filters.some((f) => f.field === 'subsector' || f.field === 'sector'), 'a sector word alone stays the sector');
    for (const q of ['sum of drawn', 'gran total', 'max exposure']) assert(!ASK.parse(r, q).filters.some((f) => f.field === 'asset_code'), `"${q}" names no asset`);
    eq(ASK.parse(r, 'what changed in mapping').intent === 'change', false, 'not a month comparison');
  });

  T.add('ask: the write-ups feed the answers (an asset\'s description, events and ratios; lock-ups and breaches; what they mention; the digest)', () => {
    if (!Scope.report || !Scope.report.linkWriteups) return; // the report scripts are not on this page
    const r = res(), byExp = r.rows.slice().sort((a, b) => b.exposure_m - a.exposure_m), A1 = byExp[0], B1 = byExp[1], C1 = byExp[2];
    const items = [
      { name: A1.name, description: 'Operates a regulated network. Refinanced in March 2025.', events: ['Results ahead of budget.', 'Neutral impact: no rating change'], metrics: [{ label: 'DSCR', actual: '1.45x', lockup: '1.20x', covenant: '1.10x' }], rating: 'BBB' },
      { name: B1.name, description: 'Regional business.', events: ['Lock-up triggered at the June test date.'], metrics: [{ label: 'ICR', actual: '1.80x', lockup: '2.00x', covenant: '1.50x' }], rating: 'BBB-' },
      { name: C1.name, description: 'Another business.', events: ['Covenant waiver agreed with lenders.'], metrics: [{ label: 'Net debt / EBITDA', actual: '7.4x', lockup: '6.5x', covenant: '7.0x' }], rating: 'BB+' }];
    const ctx = { writeups: { name: 'Write-ups.xlsx', items, links: {} } }, ask = (q, prev) => ASK.run(r, ASK.parse(r, q, prev), ctx);
    const prof = ask(`tell me about ${A1.name}`);
    assert(prof.kind === 'asset' && /Operates a regulated network/.test(prof.sentence) && /Results ahead of budget/.test(prof.sentence) && prof.writeups && prof.writeups.length === 1, 'profile with the write-up: ' + prof.sentence);
    const ev = ask('what is new with it', prof.query);
    assert(ev.query.detail.includes('events') && /Recent events: Results ahead of budget/.test(ev.sentence), 'events: ' + ev.sentence);
    const cov = ask('its covenants', prof.query);
    assert(/DSCR 1.45x, lock-up 1.20x, covenant 1.10x/.test(cov.sentence), 'ratios: ' + cov.sentence);
    eq(ask(`is ${B1.name} in lock-up`).headline, 'Yes', 'ICR below its lock-up'); eq(ask(`is ${B1.name} breaching covenants`).headline, 'No', 'but above its covenant');
    eq(ask(`is ${A1.name} in lock-up`).headline, 'No', 'DSCR above both');
    const lk = ask('which assets are in lock-up');
    assert(lk.kind === 'list' && lk.headline === '2 past the lock-up, 1 past the covenant' && lk.table.rows[0][0].text === C1.name, 'lock-ups, breaches first: ' + lk.headline);
    const m = ask('which write-ups mention refinancing');
    assert(m.headline === '1 write-up' && m.table.rows[0][0].text === A1.name, 'search: ' + m.sentence);
    const d = ask('anything I should worry about');
    assert(d.table.rows.some((x) => x[0] === 'Covenants (write-ups)' && /2 assets past the lock-up, 1 past the covenant/.test(x[1])), 'digest');
    assert(/No write-ups are loaded/.test(ASK.run(r, ASK.parse(r, `what is new with ${A1.name}`), {}).sentence), 'without write-ups it says so');
    // the ratios as data: one asset's, a list with a threshold, the lowest, the average weighted by exposure, the headroom
    const one = ask(`what is ${A1.name}'s DSCR`);
    assert(one.headline === 'DSCR: 1.45x' && /32% inside the covenant/.test(one.sentence), 'one ratio: ' + one.sentence);
    eq(ask(`${B1.name} dscr`).headline, 'DSCR: not in the write-up');
    const low = ask('which assets have DSCR below 1.5');
    assert(low.kind === 'list' && low.table.rows.length === 1 && low.table.rows[0][0].text === A1.name, 'threshold');
    eq(ask('lowest ICR').headline, `${B1.name}: 1.80x`, 'lowest');
    eq(ask('average DSCR').headline, '1.45x', 'average over the write-ups that have one');
    const hd = ask('covenant headroom');
    assert(hd.table.rows[0][0].text === C1.name && /past the covenant/.test(hd.sentence), 'tightest first: ' + hd.sentence);
    eq(ASK.parse(r, 'leverage above 6x').having, [], 'a multiple is not an amount');
    { // the way a ratio is good is told by its levels first: a lock-up above the covenant means higher is better, whatever the name says
      const lv = { writeups: { items: [{ name: A1.name, description: 'x', events: [], metrics: [{ label: 'FFO / Net Debt', actual: '13.2%', lockup: '6.00%', covenant: '4%' }, { label: 'Net Debt / EBITDA', actual: 'FY25: 5.0x', lockup: '6.0x', covenant: '7.0x' }, { label: 'Odd ratio', actual: '9x', lockup: '5x', covenant: '6x' }], rating: 'BBB' }], links: {} } };
      const H = ASK.covenantHeadroom(r, lv.writeups), row = H.rows[0]; // the only asset with a write-up here (as its transaction group, when it is in one)
      assert(row && row.ratios.length === 3 && row.ratios[0].way === 'up' && row.ratios[0].state === 'ok' && Math.abs(row.ratios[0].toLockup - 1.2) < 1e-9 && Math.abs(row.ratios[0].toCovenant - 2.3) < 1e-9, 'cash flow over debt: higher is better, 120% inside the lock-up');
      assert(row.ratios[1].way === 'down' && row.ratios[1].state === 'ok' && Math.abs(row.ratios[1].toLockup - 1 / 6) < 1e-9, 'the figure with its unit is read, not the year: ' + row.ratios[1].toLockup);
      assert(row.ratios[2].way === 'down' && row.ratios[2].state === 'breach', 'no name to go by: the levels say lower is better');
      assert(row.lockup.label === 'Odd ratio' && Math.abs(row.toLockup + 0.8) < 1e-9 && row.covenant.label === 'Odd ratio' && Math.abs(row.toCovenant + 0.5) < 1e-9 && row.state === 'breach', 'the asset is as close as its closest ratio');
      assert(H.average.lockup.n === 1 && Math.abs(H.average.lockup.flat + 0.8) < 1e-9 && Math.abs(H.average.lockup.weighted + 0.8) < 1e-9, 'averages over the assets with a level');
      assert(ASK.covenantHeadroom(r, null) === null, 'no write-ups: nothing');
    }
    // which way a ratio is good, as set on Asset write-ups; on the level counts as past it
    const flat = { writeups: { items: [{ name: A1.name, description: 'x', events: [], metrics: [{ label: 'Coverage test', actual: '1.10x', lockup: '1.30x', covenant: '1.10x' }, { label: 'Plain ratio', actual: '9x', lockup: '5x', covenant: '' }], rating: 'BBB' }], links: {} } };
    const lk0 = ASK.run(r, ASK.parse(r, 'which assets are in lock-up'), flat);
    assert(lk0.headline === '1 past the lock-up, 1 past the covenant' && lk0.table.rows.length === 1, 'on its covenant is past it; a ratio with no way is not judged: ' + lk0.headline);
    { // a write-up of an asset that is not in the view (no exposure there: exited, inactive or filtered out) is not reported
      const one = { writeups: { items: [{ name: A1.name, description: 'x', events: [], metrics: [{ label: 'DSCR', actual: '0.90x', lockup: '1.15x', covenant: '1.05x' }], rating: 'BBB' }], links: {} } };
      assert(ASK.run(r, ASK.parse(r, 'which assets are in lock-up'), one).table.rows.length === 1, 'held: listed');
      const gone = Object.assign({}, r, { rows: r.rows.filter((x) => x.code !== A1.code) });
      const none = ASK.run(gone, ASK.parse(gone, 'which assets are in lock-up'), one);
      assert(!none.table || !none.table.rows.length, 'not in the view: not listed: ' + none.headline);
      assert(ASK.covenantHeadroom(gone, one.writeups).rows.length === 0, 'nor in the headroom table');
      // an asset with several write-ups (a transaction group has one per deal) is one asset, each ratio once
      const m = { label: 'DSCR', actual: '0.90x', lockup: '1.15x', covenant: '1.05x' }, wu = (ref) => ({ ref, name: A1.name, description: 'x', events: [], metrics: [m], rating: 'BBB' });
      const many = { writeups: { items: [wu('a'), wu('b'), wu('c')], links: {} } }, lk3 = ASK.run(r, ASK.parse(r, 'which assets are in lock-up'), many), H3 = ASK.covenantHeadroom(r, many.writeups);
      assert(lk3.headline === '1 past the lock-up, 1 past the covenant' && H3.rows.length === 1 && H3.rows[0].ratios.length === 1, 'three write-ups, one asset: ' + lk3.headline + ' / ' + H3.rows.length + ' / ' + (H3.rows[0] || {ratios:[]}).ratios.length);
      assert(H3.rows.filter((x) => x.state !== 'ok').length === 1, 'the list and the headroom table agree on how many are past a level');
      // lock-ups and covenants are read per transaction whatever the page's switch: deals of one transaction group are one line
      const GRP = Scope.grouping.apply(r), tg = GRP.rows.find((x) => Scope.grouping.isGroup(x.code) && Scope.grouping.members(GRP, x.code).length >= 2);
      if (tg) { const ms = Scope.grouping.members(GRP, tg.code), two = { writeups: { items: ms.slice(0, 2).map((d, i) => ({ ref: 'd' + i, name: d.name, description: 'x', events: [], metrics: [m], rating: 'BBB' })), links: {} } };
        const lkG = ASK.run(r, ASK.parse(r, 'which assets are in lock-up'), two), HG = ASK.covenantHeadroom(r, two.writeups);
        assert(!r.grouped && lkG.headline === '1 past the lock-up, 1 past the covenant' && HG.rows.length === 1 && HG.rows[0].code === tg.code, 'two deals of one group, grouping off on the page: one line: ' + lkG.headline + ' / ' + HG.rows.map((x) => x.code).join()); }
    }
    flat.writeups.ways = { 'plain ratio': 'down', 'coverage test': 'none' };
    const lk1 = ASK.run(r, ASK.parse(r, 'which assets are in lock-up'), flat);
    assert(lk1.table.rows.length === 1 && lk1.table.rows[0][1] === 'Plain ratio', 'as set: lower is better for Plain ratio, Coverage test not judged');
  });

  T.add('ask: a value named by one of its words or with a possessive s is read as that value, and said so (a deal lead, a sponsor); the assets are listed', () => {
    const r = res(), ds = DS.build(r), lead = ds.records.map((x) => x.deal_lead).find((x) => x && / /.test(x)), word = lead.split(' ').pop().toLowerCase();
    const want = exposureOf([{ field: 'deal_lead', op: 'in', value: [lead] }]);
    for (const q of [`${word}s assets`, `${word}'s assets`, `what does ${word} look after`, `deals led by ${word}`]) {
      const p = ASK.parse(r, q), a = ASK.run(r, p);
      eq(filt(p), [`deal_lead in ${lead}`], q);
      assert(a.kind === 'list' && !p.understoodAs, `${q}: a list of that lead's assets, not a known phrase (${a.kind})`);
      near(P.aggregate(P.applyFilters(ds.records, ds.fieldById, [{ field: 'excluded', op: 'in', value: ['No'] }].concat(p.filters)), 'exposure', 'sum', ds.fieldById), want, q);
    }
    const a = ASK.answer(r, `${word}s assets`);
    assert(a.read.some((x) => x.k === 'Matched' && x.v.includes(lead)), 'the match is said under the answer');
    near(exposureOf(ASK.parse(r, `how much is ${word} responsible for`).filters), want, 'a figure for the lead');
    const sp = ds.records.map((x) => x.sponsor).find((x) => x && / /.test(x)), sw = sp.split(' ')[0].toLowerCase();
    eq(filt(parse(`${sw}s deals`)), [`sponsor in ${sp}`], 'a sponsor by its first word with an s');
    assert(ASK.answer(r, 'tell me about Beacon').kind === 'asset', 'a word of an asset is still the asset');
  });

  T.add('ask: a word that names nothing is never dropped in silence: alone it is not answered for the whole book; next to a filter it is flagged as not used', () => {
    const r = res();
    for (const q of ['zorblaxs assets', 'exposure by sector for zorblax', 'show me the zorblax deals']) {
      const a = ASK.answer(r, q);
      assert(a.kind === 'none' && /zorblax/.test(a.headline) && !a.table, `${q}: not answered for the whole book (${a.kind}: ${a.headline})`);
      assert(/could not find/.test(a.sentence), 'says what was not found');
    }
    const b = ASK.answer(r, 'german deals for zorblax');
    assert(b.kind !== 'none' && b.read.some((x) => x.k === 'Not used' && /zorblax/.test(x.v)) && /zorblax/.test(b.note), 'with a filter read: answered, and the unread word flagged');
    eq(filt(b.query), ['country in Germany']);
    for (const q of ['what is the total exposure', 'exposure by sector', 'top 10 assets', 'how many deals do we have', 'which countries are we in', 'average margin of sub-investment grade assets', 'show me the biggest exposures', 'how big is the book']) {
      const a = ASK.answer(r, q); assert(a.kind !== 'none' && !a.query.unread, `${q}: every word read (${(a.query.unread || []).join(',')})`);
    }
  });

  T.add('ask: superlatives sort the list by their figure; "who leads" splits by deal lead; a field not filled in, a share of the view and the average per asset are read', () => {
    const r = res(), ds = DS.build(r);
    const order = (q) => { const a = ASK.answer(r, q); assert(a.kind === 'list' && a.table.rows.length > 1, q + ': a list'); return a; };
    const perAsset = (id) => { const m = new Map(), f = ds.fieldById[id]; for (const x of P.applyFilters(ds.records, ds.fieldById, [{ field: 'excluded', op: 'in', value: ['No'] }])) { if (!m.has(x.asset_code)) m.set(x.asset_code, []); m.get(x.asset_code).push(x); } return Array.from(m, ([code, rs]) => ({ name: rs[0]._asset.name, v: P.aggregate(rs, f, f.agg, ds.fieldById) })).filter((x) => typeof x.v === 'number' && !isNaN(x.v)); };
    const top = (id, dir) => perAsset(id).sort((a, b) => dir * (a.v - b.v))[0].v, first = (a, id) => perAsset(id).find((x) => x.name === a.table.rows[0][0].text).v;
    near(first(order('longest dated loans'), 'remaining_years'), top('remaining_years', -1), 'longest dated: the most years left first');
    near(first(order('shortest dated deals'), 'remaining_years'), top('remaining_years', 1), 'shortest dated');
    near(first(order('cheapest deals'), 'margin_bps'), top('margin_bps', 1), 'cheapest: the lowest margin first');
    near(first(order('riskiest deals'), 'rating_numeric'), top('rating_numeric', -1), 'riskiest: the weakest rating first');
    const who = ASK.answer(r, 'who leads the most deals'); eq([who.kind, who.query.groupBy], ['breakdown', 'deal_lead']);
    eq(filt(parse('assets without a sponsor')), ['sponsor blank '], 'a field not filled in');
    const share = ASK.answer(r, 'what percent of the book is in France'), d = r.distributions.country.find((x) => x.label === 'France');
    eq(share.headline, Scope.util.fmt.pct(d.exposure_m / r.metrics.total_exposure_m), 'a share of the view as the headline');
    const tick = ASK.answer(r, 'average ticket size'), unit = r.config.unit;
    eq(tick.headline, `EUR ${(r.metrics.total_exposure_m / r.metrics.n_assets).toLocaleString('en-GB', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}m`, 'exposure over the number of assets');
  });

  // ---------- the reader by meaning (js/analysis/ask-nlu.js, data/ask-model.js) ----------
  const NLU = Scope.engine.askNlu;
  T.add('ask: the reader by meaning is Scope\'s own small model: loaded from numbers, names and amounts never reach it, the same question always reads the same', () => {
    const r = res(), m = NLU.model();
    assert(NLU.ready() && m && m.heads.length === 8, 'the model is loaded');
    const weights = m.E.q.length + m.W1.q.length + m.heads.reduce((n, h) => n + h.W.q.length, 0);
    assert(m.E.q.length === m.B * m.D && weights < 330000, `one byte per weight, under 330 KB (${weights})`);
    const q = ASK.parse(r, "Rossi's assets in Germany for Fund 1 over 100m before 2030");
    eq(q.nlu.words.join(' '), 'xperson assets in xplace for xinvestor over xnum before xyear', 'every name, amount and year is replaced by its kind before the model reads');
    assert(!/rossi|germany|fund|100|2030/.test(JSON.stringify(q.nlu.words)), 'no name or number in what the model sees');
    eq(ASK.parse(r, 'exposure by sector').nlu.heads, ASK.parse(r, 'exposure by sector').nlu.heads, 'the same reading every time');
    const typo = NLU.read('exposre by sectr', []); eq(typo.fixed.map((x) => x[1]), ['exposure', 'sector'], 'a misspelt word is read as the word it knows');
    ASK.rulesOnly = true; try { assert(!ASK.parse(r, 'exposure by sector').nlu, 'the rules alone, when asked'); } finally { ASK.rulesOnly = false; }
  });

  T.add('ask: questions the rules read wrongly or not at all are read by meaning, and said so; names, filters and figures stay the rules\' and the calculation\'s own', () => {
    const r = res(), ds = DS.build(r);
    const by = (a) => a.read.some((x) => x.k === 'Read by meaning');
    const fl = ASK.answer(r, 'floating rate deals');
    assert(fl.kind === 'list' && by(fl), 'a list, read by meaning (the rules alone give the total)');
    eq(filt(fl.query), ['fixed_floating in Floating']);
    const sp = ASK.answer(r, 'granite hydro who sponsors it'); eq([sp.kind, sp.query.detail], ['asset', ['sponsor']], 'one asset, its sponsor');
    const lt = ASK.answer(r, 'sponsor league table'); eq([lt.kind, lt.query.groupBy, lt.query.top.dir], ['breakdown', 'sponsor', 'desc']);
    assert(lt.headline.startsWith(r.distributions.sponsor.slice().sort((a, b) => b.exposure_m - a.exposure_m)[0].label), 'the largest sponsor, from the calculation');
    eq(ASK.answer(r, 'risks i should know about').kind, 'digest');
    const tk = ASK.answer(r, 'avg ticket by sector'), sec = r.distributions.sector.map((d) => ({ label: d.label, avg: d.exposure_m / P.aggregate(P.applyFilters(ds.records, ds.fieldById, [{ field: 'excluded', op: 'in', value: ['No'] }, { field: 'sector', op: 'in', value: [d.label] }]), 'assets', 'countDistinct', ds.fieldById) })).sort((a, b) => b.avg - a.avg);
    eq([tk.kind, tk.table.rows[0][0].text, tk.table.columns[2].label], ['breakdown', sec[0].label, 'Average per asset'], 'the average ticket per sector, highest first');
    eq(tk.table.rows[0][2], `EUR ${sec[0].avg.toLocaleString('en-GB', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}m`, 'exposure over the number of assets');
    for (const q of ['should we sell the uk book', 'write me a poem about toll roads', 'tell me a joke']) { const a = ASK.answer(r, q); assert(a.kind === 'none' && !a.table && /not look like a question about/.test(a.sentence), `${q}: not answered with a figure`); }
    const fb = ASK.answer(r, 'can you flibber me the exposure by sector');
    assert(fb.kind === 'breakdown' && fb.read.some((x) => x.k === 'Not used' && /flibber/.test(x.v)), 'an unknown word in passing: answered, and shown as not used');
    for (const q of ['zorblaxs assets', 'margin by zorblax', 'tell me about zorblax']) assert(ASK.answer(r, q).kind === 'none', `${q}: an unknown word that is the thing asked about is not answered`);
  });

  T.add('ask: of 700 questions written independently (made-up names), at least 89 in 100 are read right in every part; the rules alone read under 80 in 100', () => {
    const r = res(), set = global.SCOPE_ASK_QUESTIONS; assert(set && set.length === 700, 'the questions are loaded');
    const MM = { margin: 'margin_bps', wal: 'wal_years', tenor: 'initial_tenor', rating: 'rating_numeric', esg: 'esg_score', emissions: 'ghg_scope12_t', fees: 'upfront_fee_bps', count_assets: 'assets', count_investors: 'investors', avg_ticket: 'per_asset' }, GM = { ig: 'ig_label', investor: 'investor_label', vintage: 'deal_year' };
    const figure = (i) => i === 'value' || i === 'breakdown' || i === 'list', grp = (g) => (/^(maturity_(bucket|year)|remaining_years_band|wal_band)$/.test(g || '') ? 'maturity' : g || 'none');
    const want = ([, intent, m0, g0, sort, detail, change]) => { const m = MM[m0] || m0; return { intent, measure: figure(intent) ? (m === 'none' ? 'exposure' : m) : 'none', group: figure(intent) ? GM[g0] || g0 : 'none', sort: figure(intent) ? sort : 'none', detail: intent === 'asset' ? detail : 'none', change: intent === 'change' ? change : 'none' }; };
    const got = (q) => {
      const intent = { define: 'help', intro: 'help', shared: 'help', issues: 'help', writeups: 'list' }[q.intent] || q.intent; let m = q.measure || 'exposure', g = q.groupBy;
      const one = q.filters.find((f) => f.field === 'asset_code' && f.op === 'in' && f.value.length === 1), other = q.filters.find((f) => f !== one);
      if (q.yesno && one && (intent === 'value' || intent === 'list')) return { intent: 'asset', measure: 'none', group: 'none', sort: 'none', detail: !other ? 'profile' : ({ watchlist: 'watchlist', fixed_floating: 'rate', ig_label: 'rating', rating: 'rating', country: 'country', sector: 'sector', sponsor: 'sponsor', currency: 'currency', deal_lead: 'lead' }[other.field] || 'profile'), change: 'none' };
      if (/^count:/.test(m)) { g = m.slice(6); m = 'count_group'; } if (q.perAsset) m = 'per_asset';
      return { intent, measure: figure(intent) ? m : 'none', group: figure(intent) ? grp(g) : 'none', sort: figure(intent) && q.top ? q.top.dir : 'none', detail: intent === 'asset' ? ((q.detail || [])[0] || 'profile') : 'none', change: intent === 'change' ? q.change || 'summary' : 'none' };
    };
    const right = (a, b) => a.intent === b.intent && (a.intent === 'none' || (a.measure === b.measure && a.group === b.group && a.sort === b.sort && a.detail === b.detail && a.change === b.change));
    let both = 0, rules = 0;
    for (const x of set) {
      const w = want(x);
      if (right(got(ASK.parse(r, x[0], null)), w)) both++;
      ASK.rulesOnly = true; try { if (right(got(ASK.parse(r, x[0], null)), w)) rules++; } finally { ASK.rulesOnly = false; }
    }
    assert(both / set.length >= 0.89, `read right in every part: ${both} of ${set.length}`);
    assert(rules / set.length < 0.80 && both - rules >= 70, `the rules alone: ${rules} of ${set.length}`);
  });

  T.add('ask and watchlist: Yes (or Watch, Intensive) is on the watchlist, No and a blank are off; a question about the watchlist keeps the values of this data that mean on', () => {
    const r = res(), on = Scope.calc.aum.onWatchlist, ds = DS.build(r);
    eq([on('Yes'), on('yes'), on('TRUE'), on('Watch'), on('Intensive'), on('No'), on('no'), on(''), on(null), on('FALSE')], [true, true, true, true, true, false, false, false, false, false], 'yes is on; no and blank are off');
    const want = Array.from(new Set(ds.records.map((x) => x.watchlist).filter((w) => on(w)))).sort();
    eq(parse('which assets are on the watchlist').filters.find((f) => f.field === 'watchlist').value.slice().sort(), want, 'the values of this data that mean on the watchlist');
  });

})(typeof window !== 'undefined' ? window : globalThis);
