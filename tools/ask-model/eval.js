#!/usr/bin/env node
/* node tools/ask-model/eval.js <questions.json> [--model data/ask-model.js] [--show]
 *
 * Scores Ask Scope on labelled questions ([{ q, intent, measure, group, sort, detail, change }]) on the demo data, three
 * ways: the rules alone, the reader by meaning alone, and both together as the app runs them. A question is right when
 * the kind of answer, the figure, the grouping and the order all match (and the detail or the change, where asked).
 */
'use strict';
const path = require('path'), fs = require('fs');
const ROOT = path.join(__dirname, '..', '..');
globalThis.window = globalThis;
const src = fs.readFileSync(path.join(ROOT, 'tests/run-node.js'), 'utf8');
const files = [...src.matchAll(/'((?:js|data|tests)\/[^']+\.js)'/g)].map((m) => m[1]).filter((f) => !/tests\/(?!aum\.tests)/.test(f) && !/ask-model\.js$/.test(f));
for (const f of files) require(path.join(ROOT, f));
if (!globalThis.Scope.engine.askNlu) require(path.join(ROOT, 'js/analysis/ask-nlu.js'));
const arg = (k, d) => { const i = process.argv.indexOf('--' + k); return i > 0 ? process.argv[i + 1] : d; };
require(path.resolve(ROOT, arg('model', 'data/ask-model.js')));
const S = globalThis.Scope, ASK = S.engine.ask, NLU = S.engine.askNlu, res = S.tests.demo();
const set = JSON.parse(fs.readFileSync(process.argv[2], 'utf8')), show = process.argv.includes('--show');

const MM = { margin: 'margin_bps', wal: 'wal_years', tenor: 'initial_tenor', rating: 'rating_numeric', esg: 'esg_score', emissions: 'ghg_scope12_t', fees: 'upfront_fee_bps', count_assets: 'assets', count_investors: 'investors', avg_ticket: 'per_asset' };
const GM = { ig: 'ig_label', investor: 'investor_label', maturity: 'maturity', vintage: 'deal_year' };
const figure = (i) => ['value', 'breakdown', 'list'].includes(i);
function want(x) {
  const m = MM[x.measure] || x.measure, g = GM[x.group] || x.group;
  return { intent: x.intent, measure: figure(x.intent) ? (m === 'none' ? 'exposure' : m) : 'none', group: figure(x.intent) ? g : 'none', sort: figure(x.intent) ? x.sort : 'none', detail: x.intent === 'asset' ? x.detail : 'none', change: x.intent === 'change' ? x.change : 'none' };
}
const INT = { define: 'help', intro: 'help', shared: 'help', issues: 'help', writeups: 'list' };
const grp = (g) => (/^(maturity_(bucket|year)|remaining_years_band|wal_band)$/.test(g || '') ? 'maturity' : g || 'none');
function fromQuery(q) {
  let intent = INT[q.intent] || q.intent, m = q.measure || 'exposure', g = q.groupBy;
  // a yes / no about one named asset answers that asset's detail ("is X on the watchlist")
  const one = (q.filters || []).find((f) => f.field === 'asset_code' && f.op === 'in' && f.value.length === 1), other = (q.filters || []).find((f) => f !== one);
  if (q.yesno && one && (intent === 'value' || intent === 'list')) return { intent: 'asset', measure: 'none', group: 'none', sort: 'none', detail: !other ? 'profile' : ({ watchlist: 'watchlist', fixed_floating: 'rate', ig_label: 'rating', rating: 'rating', country: 'country', sector: 'sector', sponsor: 'sponsor', currency: 'currency', deal_lead: 'lead' }[other.field] || 'profile'), change: 'none' };
  if (/^count:/.test(m)) { g = m.slice(6); m = 'count_group'; }
  if (q.perAsset) m = 'per_asset';
  return { intent, measure: figure(intent) ? m : 'none', group: figure(intent) ? grp(g) : 'none', sort: figure(intent) && q.top ? q.top.dir : 'none', detail: intent === 'asset' ? ((q.detail || [])[0] || 'profile') : 'none', change: intent === 'change' ? q.change || 'summary' : 'none' };
}
function fromNlu(n) {
  if (!n) return null; const h = (k) => n.heads[k][0].label;
  const intent = INT[h('intent')] || h('intent');
  return { intent, measure: figure(intent) ? (h('measure') === 'none' ? 'exposure' : h('measure')) : 'none', group: figure(intent) ? grp(h('group')) : 'none', sort: figure(intent) ? h('sort') : 'none', detail: intent === 'asset' ? h('detail') : 'none', change: intent === 'change' ? h('change') : 'none' };
}
const same = (a, b) => a && a.intent === b.intent && (a.intent === 'none' || (a.measure === b.measure && a.group === b.group && a.sort === b.sort && a.detail === b.detail && a.change === b.change)) || (a && b.intent === 'none' && a.intent === 'help' && false);
const KEYS = ['intent', 'measure', 'group', 'sort', 'detail', 'change'];
const tally = () => ({ all: 0, intent: 0, n: 0 });
const T = { rules: tally(), model: tally(), both: tally() };
const miss = [];
for (const x of set) {
  const w = want(x);
  ASK.rulesOnly = true; const a = fromQuery(ASK.parse(res, x.q, null)); ASK.rulesOnly = false;
  const qb = ASK.parse(res, x.q, null), b = fromQuery(qb), c = fromNlu(qb.nlu);
  for (const [k, v] of [['rules', a], ['model', c], ['both', b]]) { T[k].n++; if (v && v.intent === w.intent) T[k].intent++; if (same(v, w)) T[k].all++; }
  const who = arg('who', 'both'), g0 = who === 'model' ? c : who === 'rules' ? a : b;
  if (!same(g0, w)) miss.push({ q: x.q, want: w, got: g0 || {}, model: c, rules: a, p: qb.nlu ? +qb.nlu.heads.intent[0].p.toFixed(2) : null, words: qb.nlu ? qb.nlu.words.join(' ') : '', by: qb.byMeaning ? 'model' : 'rules' });
}
const pc = (a, n) => (100 * a / n).toFixed(1) + '%';
for (const k of Object.keys(T)) console.log(`${k.padEnd(6)} kind of answer right ${pc(T[k].intent, T[k].n)} · every part right ${pc(T[k].all, T[k].n)}  (${T[k].n} questions)`);
if (show) for (const m of miss) { const d = KEYS.filter((k) => m.want[k] !== m.got[k]).map((k) => `${k}: want ${m.want[k]}, got ${m.got[k]}${m.model ? ` (model ${m.model[k]})` : ''}`).join('; '); console.log(`- [${m.by} ${m.p}] ${m.q}\n    ${m.words}\n    ${d}`); }
