#!/usr/bin/env node
/* node tools/ask-model/train.js [--n 300000] [--seed 11] [--B 8192] [--D 24] [--H 64] [--epochs 5] [--out data/ask-model.js]
 *
 * Trains Ask Scope's reader by meaning from nothing and writes it to data/ask-model.js.
 *   1. generate.js makes the questions (made-up names only), each with its labels;
 *   2. each is put in Scope's words (ASK.prepare), its names replaced by their kind (NLU.mask) and turned into table rows
 *      (NLU.features): exactly what the browser does to a typed question;
 *   3. a small network learns the labels (plain JS, no library): a table of B rows by D numbers, one hidden layer of H,
 *      one output per question part; Adagrad, one question at a time, some rows dropped at random each time;
 *   4. the weights are rounded to whole numbers from -127 to 127 (one byte each) and checked again as rounded, on
 *      questions kept aside, with the same code the browser runs (NLU.forward).
 * The same arguments always give the same file. No data, no names and no network access are involved.
 */
'use strict';
const path = require('path'), fs = require('fs');
const ROOT = path.join(__dirname, '..', '..');
globalThis.window = globalThis;
for (const f of ['js/core/util.js', 'js/analysis/ask-nlu.js', 'js/analysis/ask.js']) require(path.join(ROOT, f));
const { generate, lexicon, HEADS, rng } = require('./generate.js');
const NLU = globalThis.Scope.engine.askNlu, ASK = globalThis.Scope.engine.ask;

const arg = (k, d) => { const i = process.argv.indexOf('--' + k); return i > 0 ? process.argv[i + 1] : d; };
const N = +arg('n', 300000), SEED = +arg('seed', 11), B = +arg('B', 8192), D = +arg('D', 24), H = +arg('H', 64), EPOCHS = +arg('epochs', 5), OUT = arg('out', 'data/ask-model.js');
const LR = +arg('lr', 0.08), DROP = +arg('drop', 0.15), SMOOTH = 0.05;

// ---- the questions, as the browser would see them
const t0 = process.hrtime.bigint();
const lex = lexicon(), raw = generate(N, SEED, ASK.words());
const seen = new Set(), data = [], vocab = new Set();
for (const s of raw) {
  const words = NLU.mask(ASK.prepare(s.text), lex), key = words.join(' ');
  if (!words.length || seen.has(key)) continue; seen.add(key);
  for (const w of words) if (!NLU.SLOTS.has(w)) vocab.add(w);
  data.push({ ids: Int32Array.from(NLU.features(words, B)), y: Object.keys(HEADS).map((h) => { const i = HEADS[h].indexOf(s.y[h]); if (i < 0) throw new Error(`label ${h}=${s.y[h]}`); return i; }), text: key });
}
const rand = rng(SEED * 7919 + 1);
for (let i = data.length - 1; i > 0; i--) { const j = Math.floor(rand() * (i + 1)); const t = data[i]; data[i] = data[j]; data[j] = t; }
const nHold = Math.min(8000, Math.floor(data.length * 0.05)), hold = data.slice(0, nHold), train = data.slice(nHold);
console.log(`${raw.length} generated, ${data.length} different, ${train.length} to learn from, ${hold.length} kept aside; ${vocab.size} words`);

// ---- the network
const heads = Object.keys(HEADS).map((name) => ({ name, labels: HEADS[name], n: HEADS[name].length }));
const init = (n, s) => { const a = new Float32Array(n); for (let i = 0; i < n; i++) a[i] = (rand() * 2 - 1) * s; return a; };
const P = { E: init(B * D, 0.5 / Math.sqrt(D)), W1: init(H * D, Math.sqrt(6 / (H + D))), b1: new Float32Array(H) };
heads.forEach((h, k) => { P['W' + k] = init(h.n * H, Math.sqrt(6 / (h.n + H))); P['b' + k] = new Float32Array(h.n); });
const A = {}; for (const k of Object.keys(P)) A[k] = new Float32Array(P[k].length).fill(1e-6); // Adagrad's running sums
const step = (k, i, g) => { A[k][i] += g * g; P[k][i] -= LR * g / Math.sqrt(A[k][i]); };

const hv = new Float32Array(D), z = new Float32Array(H), dz = new Float32Array(H), dh = new Float32Array(D), lg = new Float32Array(64);
function learn(s) {
  // rows switched on, some dropped
  const ids = []; for (const id of s.ids) if (rand() >= DROP) ids.push(id); if (!ids.length) ids.push(s.ids[0]);
  if (rand() < 0.3) { const k = 1 + Math.floor(rand() * 5); for (let i = 0; i < k; i++) ids.push(Math.floor(rand() * B)); } // rows of words never seen, so an odd word does not throw the reading
  const sc = 1 / Math.sqrt(ids.length);
  hv.fill(0); for (const id of ids) { const o = id * D; for (let d = 0; d < D; d++) hv[d] += P.E[o + d]; } for (let d = 0; d < D; d++) hv[d] *= sc;
  for (let j = 0; j < H; j++) { let v = P.b1[j]; const o = j * D; for (let d = 0; d < D; d++) v += P.W1[o + d] * hv[d]; z[j] = v > 0 ? v : 0; }
  dz.fill(0); let loss = 0;
  heads.forEach((h, k) => {
    const W = P['W' + k], b = P['b' + k]; let mx = -Infinity;
    for (let c = 0; c < h.n; c++) { let v = b[c]; const o = c * H; for (let j = 0; j < H; j++) v += W[o + j] * z[j]; lg[c] = v; if (v > mx) mx = v; }
    let sum = 0; for (let c = 0; c < h.n; c++) { lg[c] = Math.exp(lg[c] - mx); sum += lg[c]; }
    for (let c = 0; c < h.n; c++) {
      const p = lg[c] / sum, t = c === s.y[k] ? 1 - SMOOTH + SMOOTH / h.n : SMOOTH / h.n, g = p - t;
      if (c === s.y[k]) loss -= Math.log(Math.max(p, 1e-9));
      const o = c * H;
      for (let j = 0; j < H; j++) { dz[j] += W[o + j] * g; if (z[j] !== 0) step('W' + k, o + j, g * z[j]); }
      step('b' + k, c, g);
    }
  });
  dh.fill(0);
  for (let j = 0; j < H; j++) { if (z[j] <= 0) continue; const g = dz[j], o = j * D; for (let d = 0; d < D; d++) { dh[d] += P.W1[o + d] * g; step('W1', o + d, g * hv[d]); } step('b1', j, g); }
  for (const id of ids) { const o = id * D; for (let d = 0; d < D; d++) step('E', o + d, dh[d] * sc); }
  return loss;
}

/** The weights as one byte each, in the shape the browser reads. */
function pack() {
  const mat = (a) => { let mx = 0; for (const v of a) if (Math.abs(v) > mx) mx = Math.abs(v); const s = mx / 127 || 1, q = new Int8Array(a.length); for (let i = 0; i < a.length; i++) q[i] = Math.max(-127, Math.min(127, Math.round(a[i] / s))); return { q, s }; };
  return { B, D, H, E: mat(P.E), W1: mat(P.W1), b1: Array.from(P.b1), heads: heads.map((h, k) => ({ name: h.name, labels: h.labels, W: mat(P['W' + k]), b: Array.from(P['b' + k]) })), vocab };
}
function score(m, set) {
  const ok = heads.map(() => 0); let all = 0;
  for (const s of set) { const out = NLU.forward(m, s.ids); let every = true; heads.forEach((h, k) => { if (out[h.name][0].label === h.labels[s.y[k]]) ok[k]++; else every = false; }); if (every) all++; }
  return { heads: Object.fromEntries(heads.map((h, k) => [h.name, +(100 * ok[k] / set.length).toFixed(2)])), all: +(100 * all / set.length).toFixed(2) };
}

for (let e = 0; e < EPOCHS; e++) {
  for (let i = train.length - 1; i > 0; i--) { const j = Math.floor(rand() * (i + 1)); const t = train[i]; train[i] = train[j]; train[j] = t; }
  let loss = 0; for (const s of train) loss += learn(s);
  console.log(`round ${e + 1}/${EPOCHS}: loss ${(loss / train.length).toFixed(4)}; kept-aside all parts right ${score(pack(), hold).all}%`);
}
const model = pack(), sc = score(model, hold);
console.log('kept aside, as shipped (rounded weights):', JSON.stringify(sc));

// ---- write data/ask-model.js
const b64 = (q) => Buffer.from(q.buffer, q.byteOffset, q.length).toString('base64');
const r4 = (a) => a.map((v) => +v.toFixed(4));
const m2 = (m) => ({ s: +m.s.toPrecision(7), q: b64(m.q) });
const out = { version: 1, trained: { questions: train.length, seed: SEED, rounds: EPOCHS, keptAside: sc }, B, D, H, E: m2(model.E), W1: m2(model.W1), b1: r4(model.b1), heads: model.heads.map((h) => ({ name: h.name, labels: h.labels, W: m2(h.W), b: r4(h.b) })), vocab: Array.from(vocab).sort() };
const js = `/* Scope · the weights of Ask Scope's reader by meaning. Written by tools/ask-model/train.js: do not edit by hand.\n * Numbers only (one byte per weight, in base64) and the list of words it learned from; read by js/analysis/ask-nlu.js.\n * Trained from nothing on ${train.length} generated questions with made-up names (seed ${SEED}); nothing here comes from outside. */\n(typeof window !== 'undefined' ? window : globalThis).SCOPE_ASK_MODEL = ${JSON.stringify(out)};\n`;
fs.writeFileSync(path.resolve(ROOT, OUT), js);
console.log(`wrote ${OUT}: ${(js.length / 1024).toFixed(0)} KB in ${(Number(process.hrtime.bigint() - t0) / 1e9).toFixed(0)} s`);
