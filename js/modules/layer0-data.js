/* Module: Layer 0 · Data & validation — the four AUM input sheets, how the calculation read them, and every check,
 * issue and correction.
 *
 * Registers the 'data' page (route #/data/<tab>, sidebar Layer 0). It works without a result (needsData: false)
 * because this is where the inputs are loaded. The AUM inputs are exactly four sheets of the workbook: Holdings,
 * Mapping, Hardcoded and ESG Hardcoded. They arrive by dropping the workbook (or one CSV per sheet) or by pasting a
 * range copied from Excel; Scope.inputs (js/inputs/workbook.js) turns them into cell grids and Scope.store keeps them.
 * The calculation (js/calc/aum.js) finds columns by header name and reports how everything resolved in
 * result.inputs. An optional fifth sheet, Ownership, is one grid of who owns what share of whom: the group's row is
 * its ownership of each investor column (the Group view), an investor's own row is its "incl. part in funds" view,
 * any other row is a view of its own. Precedence: the grid changed here > the Ownership sheet > the older Scope
 * Settings sheet (still read for the FX exception and a few settings) > §1 defaults in aum.js.
 * The tabs show that report:
 *   Setup              guided steps: load (and monthly Holdings updates), columns, mapping gaps (rows added here),
 *                      the Ownership grid (editable in place: cells, add or remove a name, undo, download), checks
 *   Inputs             drop zone, one card per sheet (status, source, size, header row, paste, CSV), how it works
 *   Columns            the column each calculation role reads, with a per-browser choice; every column of the sheet
 *   Mapping            the six Mapping tables: where each was found, with a preview of its first rows
 *   Views & investors  the views and investors in force (read-only; edited in the grid), the FX quote and rates
 *   Formulas           every calculation step with its workbook cell; the parameters, editable
 *   Checks             the workbook's own formula columns reproduced by the calculation, cell by cell
 *   Issues             every data issue, by severity and sheet, with links to asset pages
 *   Corrections        the manual-correction audit trail, with revert
 *   Settings           CONFIG (§1 of the calculation file), read-only, with the parameters changed here marked
 * Changes made here (settings.calcOverrides: column choices `roles`, the grid `ownershipGrid`, parameters `settings`,
 * the FX quote `fxQuote`; the older groups `names` / `investors` / `views` are only cleared) are saved in this browser
 * and apply at once; nothing is sent anywhere. Calls into Scope.inputs and the sheet-building functions of the
 * calculation are guarded, so the page still renders without them.
 * Page styles: css/data.css (dp- classes; og- for the grid).
 */
(function (global) {
  'use strict';
  const Scope = global.Scope, U = Scope.util, F = U.fmt, UI = Scope.ui, h = UI.h, store = Scope.store;
  const SHEETS = ['Holdings', 'Mapping', 'Hardcoded', 'ESG Hardcoded'];
  const KEYED = ['Holdings', 'Hardcoded', 'ESG Hardcoded']; // sheets with a header row and column roles
  const TABS = [['setup', 'Setup'], ['inputs', 'Inputs'], ['columns', 'Columns'], ['mapping', 'Mapping'], ['views', 'Views & investors'], ['formulas', 'Formulas'], ['checks', 'Checks'], ['tieout', 'Check my data'], ['issues', 'Issues'], ['corrections', 'Corrections'], ['settings', 'Settings']];
  const ALIASES = { overview: 'inputs', adjustments: 'corrections', config: 'settings', start: 'setup' }; // earlier tab names keep working
  const SEV = { error: 'error', warn: 'warning', info: 'info' };
  const STATUS = { ok: ['reproduced', 'ok'], warn: ['minor differences', 'warn'], error: ['differs', 'error'], skipped: ['skipped', 'muted'] };
  // override groups counted as "changes made here" besides the grid: `settings` (the Formulas tab) and the older groups that
  // earlier versions wrote (`names`, `investors`, `views`), still honoured by the calculation and cleared with the rest
  const SETTINGS_GROUPS = ['names', 'investors', 'views', 'settings'];
  const STEP_STATUS = { done: ['done', 'ok'], attention: ['needs attention', 'warn'], optional: ['optional', 'muted'], waiting: ['after step 1', 'muted'] };
  const STEP_ALIASES = { 'look-through': 'weights', lookthrough: 'weights', funds: 'weights', investors: 'weights', views: 'weights', workbook: 'load', mapping: 'gaps' }; // #/data/setup/<step>
  const SETTINGS_TABLES = { investors: 'Investors', views: 'Views', fxException: 'FX Exception', settings: 'Settings' };
  const QUOTES = { auto: 'Automatic (tested against the RC column)', ccy_per_eur: 'Units per EUR: amount ÷ rate (workbook formula)', eur_per_ccy: 'EUR per unit: amount × rate' };
  const QUOTE_SHORT = { ccy_per_eur: 'units per EUR (amount ÷ rate)', eur_per_ccy: 'EUR per unit (amount × rate)' };
  const SHEET_INFO = {
    Holdings: { short: 'position extract', hint: 'Security ID, Security Name, Model Portfolio',
      need: 'The position extract: headers in row 3 from column B (Security ID, Model Portfolio, Portfolio, currency, FX rate, nominal, drawn and the rest), output names in row 2.' },
    Mapping: { short: 'six lookup tables', hint: '',
      need: 'Six tables side by side, titles in row 2 and headers in row 3: References, Active Assets, Security Mapping, Funding Name, Investment Grade Mapping and Fund Check.' },
    Hardcoded: { short: 'manual deal fields', hint: 'Security ID, Project Name, Code Name',
      need: 'One row per asset keyed by Security ID, headers in row 3 from column C: subsector, watchlist, funding date, shareholders and the other deal fields.' },
    'ESG Hardcoded': { short: 'ESG data', hint: 'Security ID, Project Name, ESG Score',
      need: 'One row per asset keyed by Security ID: E, S, G and ESG scores, CHI sector and subsector, GHG scopes 1 to 3.' },
  };
  const TABLE_INFO = {
    references: ['References', 'Holdings header to output name (fills Holdings row 2)'],
    activeAssets: ['Active Assets', 'the views (column H) and security name to asset (I to J): the assets in the Output'],
    securityMapping: ['Security Mapping', 'holding ID to code name, project name, identification ID and transaction group'],
    fundingName: ['Funding Name', 'investor code to fund name and investor column'],
    investmentGrade: ['Investment Grade Mapping', 'rating to score, compared with the IG threshold'],
    fundCheck: ['Fund Check', 'fund names checked against the investor columns'],
  };
  const COL_LABEL = { holdingsColumn: 'Columns in Holdings tab', outputName: 'Output Names', views: 'Views', list: 'List', mapping: 'Mapping', activeOutput: 'Active Assets Output',
    selected: 'Selected Assets', number: 'Number', codeName: 'Code Name', holdingsName: 'Holdings Name', identificationId: 'Identification ID', holdingId: 'Holding ID',
    transactionGroup: 'Transaction Group', fundName: 'Fund Name', holdingsId: 'Holdings ID', rating: 'Rating', score: 'Score', extra: 'Scale', holdings: 'Holdings' };
  const CONFIG_INFO = {
    baseCurrency: 'every amount is converted to this currency first',
    fxQuote: 'how Holdings FX rates are quoted; auto tests both directions against the RC column',
    igThreshold: 'a rating score above this is sub-investment grade (higher score = weaker)',
    singleToken: 'Model Portfolio value meaning "use Portfolio as the investor code"',
    unit: 'Output amounts are divided by this (1,000,000 = millions)',
    maturityBuckets: 'remaining-life bands in years',
    attributionLabel: 'name of the attributed investor group in labels',
    spreadUnit: 'bps, percent, or auto (values below 20 are read as percent)',
  };
  const CONFIG_TITLES = { views: 'Views', investors: 'Investors', fxOverrides: 'FX exception', regions: 'Regions', thresholds: 'Concentration thresholds (illustrative)' };

  // Page state that survives re-renders within the session.
  // focus: data-focus key of the edited cell (put back after a save re-renders); anchorPending / lastHash: scroll to a
  // Setup step once per navigation.
  const state = { sev: 'all', issueSheet: 'all', open: new Set(), lastLoad: null, tab: null, focus: null, anchorPending: true, lastHash: null };
  global.addEventListener('hashchange', () => { state.anchorPending = true; });

  // ---------- small helpers ----------
  /** The calculation module (Scope.calc.aum; older builds exposed it as Scope.engine.aum). */
  const calc = () => (Scope.calc && Scope.calc.aum) || (Scope.engine && Scope.engine.aum) || {};
  /** CONFIG (§1 of the calculation file), or an empty object. */
  const cfg = () => calc().CONFIG || {};
  /** Calculation overrides saved in this browser. */
  const overrides = () => store.state.settings.calcOverrides || {};
  /** The result's input diagnostics (empty without a result). */
  const diag = (res) => (res && res.inputs) || {};
  /** A Scope.inputs function by name, or null when the workbook reader is not loaded. */
  const IN = (fn) => (Scope.inputs && typeof Scope.inputs[fn] === 'function' ? Scope.inputs[fn] : null);
  /** Icon element for buttons and badges. */
  const ic = (name, size) => Scope.icon(name, { size: size || 14 });
  /** Excel column letters to a 0-based index (-1 when not letters). */
  const colIndex = (l) => (/^[A-Z]+$/i.test(String(l || '')) ? String(l).toUpperCase().split('').reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0) - 1 : -1);
  /** 0-based index to Excel column letters (0 = A, 27 = AB). */
  const colName = (i) => { let s = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  /** Integers a..b inclusive (empty when b < a). */
  const range = (a, b) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);
  /** Weight as short text (1, 0.35, 0.3333). */
  const fmtW = (w) => (U.isNum(+w) ? String(+(+w).toFixed(4)) : String(w));
  /** FX rate as short text (six significant digits). */
  const fmtRate = (v) => (U.isNum(v) ? String(+v.toPrecision(6)) : '–');
  /** ISO timestamp as "yyyy-mm-dd hh:mm". */
  const when = (iso) => (iso ? String(iso).replace('T', ' ').slice(0, 16) : '');
  /** Today as yyyy-mm-dd, for file names. */
  const today = () => new Date().toISOString().slice(0, 10);
  /** Cell value as display text. */
  const cellText = (v) => (v === null || v === undefined ? '' : v instanceof Date ? U.isoDate(v) : String(v));
  /** True for plain objects and arrays. */
  const isObj = (v) => v !== null && typeof v === 'object';
  /** Plural helper: "1 sheet", "2 sheets". */
  const plural = (n, word) => `${n} ${word}${n === 1 ? '' : 's'}`;
  /** Name of the optional ownership sheet (Scope.calc.aum.OWNERSHIP_SHEET). */
  const settingsName = () => calc().OWNERSHIP_SHEET || 'Ownership';
  /** Name of the older settings sheet, still read for the FX exception and a few settings (Scope.calc.aum.SETTINGS_SHEET). */
  const legacyName = () => calc().SETTINGS_SHEET || 'Scope Settings';
  /** Every sheet the page loads: the four inputs, then the optional settings sheet. */
  const allSheets = () => SHEETS.concat([settingsName()]);
  /** Comparison form of a name, as the calculation compares them (lower case, letters and digits only). */
  const nk = (s) => (calc().norm || ((x) => String(x === null || x === undefined ? '' : x).toLowerCase().replace(/[^a-z0-9]/g, '')))(s);
  /** An investor's workbook name (Funding Name column Z); builds without display names only report the label. */
  const origOf = (i) => (i ? String(i.original || i.label || '') : '');
  /** The attribution label used in the result ("Group" by default). */
  const attrLabel = (res) => (res && res.config && res.config.attribution_label) || cfg().attributionLabel || 'Group';
  /** Escape text for an attribute selector. */
  const cssEsc = (s) => (global.CSS && global.CSS.escape ? global.CSS.escape(String(s)) : String(s).replace(/["\\]/g, '\\$&'));
  /** The current result (fresh at click time), or null. */
  const currentRes = () => { try { return Scope.app && Scope.app.safeResult ? Scope.app.safeResult() : store.result(); } catch (e) { return null; } };

  /** Change several overrides in one update (one recalculation): fn edits a copy of calcOverrides; empty groups are dropped. */
  function writeOverrides(fn) {
    const ov = JSON.parse(JSON.stringify(overrides()));
    fn(ov);
    for (const k of Object.keys(ov)) if (isObj(ov[k]) && !Array.isArray(ov[k]) && !Object.keys(ov[k]).length) delete ov[k];
    store.setSetting('calcOverrides', ov);
  }
  /**
   * Save after the current event has finished (so Tab, Enter or a click has moved focus first), then put back the focus
   * and the scroll positions that the re-render loses. fn makes the store change; the page re-renders inside it.
   */
  function deferSave(fn) {
    setTimeout(() => {
      const main = document.querySelector('.main'), top = main ? main.scrollTop : 0, want = state.focus;
      const scrolls = Array.from(document.querySelectorAll('[data-keep-scroll]')).map((e) => [e.dataset.keepScroll, e.scrollLeft, e.scrollTop]);
      try { fn(); } catch (e) { console.error(e); UI.toast(`Could not save: ${(e && e.message) || e}`, 'warn'); }
      if (main) main.scrollTop = top;
      for (const [k, l, t] of scrolls) { const e = document.querySelector(`[data-keep-scroll="${cssEsc(k)}"]`); if (e) { e.scrollLeft = l; e.scrollTop = t; } }
      if (want) {
        const e = document.querySelector(`[data-focus="${cssEsc(want)}"]`);
        if (e && document.activeElement !== e) { try { e.focus({ preventScroll: true }); } catch (x) { e.focus(); } if (e.select) e.select(); }
      }
    }, 0);
  }
  /** Remember which editable cell has focus, so it can be focused again after a save re-renders the page. */
  function trackFocus(root) {
    root.addEventListener('focusin', (e) => { const t = e.target; state.focus = (t && t.dataset && t.dataset.focus) || null; });
    root.addEventListener('focusout', (e) => { const t = e.relatedTarget; if (!t || !root.contains(t) || !(t.dataset && t.dataset.focus)) state.focus = null; });
  }
  /** Excel-like keys in an editable table: Enter or Down moves to the cell below, Shift+Enter or Up above, Escape undoes the typing. */
  function cellKeys(e) {
    const t = e.target;
    if (e.key === 'Escape') { t.value = t.dataset.text || ''; if (t.select) t.select(); return; }
    const down = (e.key === 'Enter' && !e.shiftKey) || e.key === 'ArrowDown', up = (e.key === 'Enter' && e.shiftKey) || e.key === 'ArrowUp';
    if (!down && !up) return;
    e.preventDefault();
    const table = t.closest('table'); if (!table) return;
    const col = Array.from(table.querySelectorAll(`input[data-c="${cssEsc(t.dataset.c)}"]`));
    const next = col[col.indexOf(t) + (down ? 1 : -1)];
    if (next) next.focus(); else t.blur();
  }

  const sizeCache = new WeakMap();
  /** Rows up to the last non-blank row and columns up to the last used column of a grid (cached per grid). */
  function gridSize(g) {
    if (!g || !g.rows) return { rows: 0, cols: 0 };
    if (sizeCache.has(g.rows)) return sizeCache.get(g.rows);
    let rows = 0, cols = 0;
    g.rows.forEach((row, r) => {
      if (!row) return;
      for (let c = row.length - 1; c >= 0; c--) { const v = row[c]; if (v !== null && v !== undefined && v !== '') { rows = r + 1; if (c + 1 > cols) cols = c + 1; break; } }
    });
    const out = { rows, cols };
    sizeCache.set(g.rows, out);
    return out;
  }

  /** One line saying where a sheet came from. */
  function sourceText(src) {
    if (!src) return '–';
    if (src.kind === 'demo') return 'Synthetic demo';
    const period = src.period !== undefined ? ` (${/^h:/.test(String(src.period)) ? 'Holdings folder' : 'data folder'}, ${Scope.source ? Scope.source.label(src.period) : src.period})` : '';
    if (src.kind === 'xlsx') return `${src.file || 'workbook'}, tab "${src.sheetName || ''}"${period}`;
    if (src.kind === 'csv' && period) return (src.file || 'CSV file') + period;
    if (src.kind === 'csv') return src.file || 'CSV file';
    if (src.kind === 'paste') return `Pasted${src.origin && src.origin !== 'A1' ? ' at ' + src.origin : ''}`;
    return src.file || src.kind || '–';
  }

  /** Number of overrides saved in this browser: column choices, the Ownership grid, parameters, the FX quote (and the older groups). */
  function countOverrides() {
    const ov = overrides();
    return ['roles'].concat(SETTINGS_GROUPS).reduce((n, k) => n + Object.keys(ov[k] || {}).length, 0) + (ov.fxQuote ? 1 : 0) + (ov.ownershipGrid ? 1 : 0);
  }
  /** Number of changes made here other than column choices: the Ownership grid, parameters, the FX quote (and the older groups). */
  function countSettingsChanges() {
    const ov = overrides();
    return SETTINGS_GROUPS.reduce((n, k) => n + Object.keys(ov[k] || {}).length, 0) + (ov.fxQuote ? 1 : 0) + (ov.ownershipGrid ? 1 : 0);
  }

  /** Required sheets holding the synthetic demo that are not part of a load of `supplied`. */
  const demoSheetsKept = (supplied) => SHEETS.filter((n) => !supplied.includes(n) && store.sheet(n) && (store.state.sources[n] || {}).kind === 'demo');
  /** True when any required sheet is still the synthetic demo. */
  const demoLoaded = () => SHEETS.some((n) => store.sheet(n) && (store.state.sources[n] || {}).kind === 'demo');
  /** Warning that some sheets are still the synthetic demo (empty string when none). */
  function demoWarning(kept) {
    if (!kept.length) return '';
    const one = kept.length === 1;
    return `${kept.join(', ')} ${one ? 'is' : 'are'} still the synthetic demo ${one ? 'sheet' : 'sheets'}: load ${one ? 'it' : 'them'} too, or use Clear all sheets to start from blank.`;
  }
  /**
   * Notes after a load, given the demo sheets in place before it: loading your own sheets removes the demo ones, so say
   * which required sheets are still to load (or, with a store that keeps them, which are still the demo).
   */
  function afterLoadWarnings(demoBefore) {
    const out = [], cleared = demoBefore.filter((n) => !store.sheet(n)), kept = demoBefore.filter((n) => store.sheet(n));
    if (cleared.length) {
      const one = cleared.length === 1;
      out.push(`${cleared.join(', ')} ${one ? 'is' : 'are'} not loaded yet: the synthetic demo ${one ? 'sheet was' : 'sheets were'} removed so your data does not mix with ${one ? 'it' : 'them'}. Load ${one ? 'it' : 'them'} too.`);
    }
    const other = store.missingSheets().filter((n) => !cleared.includes(n));
    if (other.length) out.push(`Still to load: ${other.join(', ')}.`);
    if (kept.length) out.push(demoWarning(kept));
    return out;
  }
  /** Ask before a settings sheet alone replaces the synthetic demo (the store removes demo sheets when your own data arrives). */
  function confirmSettingsOverDemo(supplied) {
    if (supplied.some((n) => SHEETS.includes(n)) || !demoLoaded()) return true;
    return global.confirm(`The loaded sheets are the synthetic demo. Loading your own ${settingsName()} sheet removes the demo sheets, so drop your workbook next. Continue?`);
  }

  /** Placeholder for tabs that need loaded sheets. */
  const noData = () => UI.section({ title: 'Nothing to show', body: h('div', { class: 'empty' }, 'No sheets are loaded. ', h('a', { href: Scope.href('data', 'inputs') }, 'Load the workbook on the Inputs tab'), '.') });
  /** Notice that one sheet is not loaded, with a link to the Inputs tab. */
  const missingNotice = (name) => h('div', { class: 'notice' }, h('b', {}, `${name} is not loaded. `), 'Drop the workbook or paste the sheet on the ', h('a', { href: Scope.href('data', 'inputs') }, 'Inputs'), ' tab.');

  // ---------- page ----------
  /** Tab bar, with a count badge where something needs attention. */
  function tabBar(active, res) {
    const D = diag(res), counts = (res && res.issueCounts) || {};
    const missing = store.missingSheets().length;
    const rolesMissing = (D.roles || []).filter((r) => r.required && !r.letter).length;
    const checksOff = (D.checks || []).filter((c) => c.status === 'warn' || c.status === 'error').length;
    const nIssues = res && res.issues ? res.issues.length : 0, nAdj = store.activeAdjustments().length;
    let todo = 0;
    try { const st = setupFacts(res).status; todo = Object.values(st).filter((s) => s === 'attention').length; } catch (e) { todo = 0; }
    const badge = {
      setup: todo ? UI.badge(String(todo), 'warn', `${plural(todo, 'step')} needing attention`) : null,
      inputs: missing ? UI.badge(`${missing} missing`, 'error') : null,
      columns: rolesMissing ? UI.badge(String(rolesMissing), 'error', 'required columns not found') : null,
      checks: checksOff ? UI.badge(String(checksOff), 'warn', 'checks with differences') : null,
      issues: nIssues ? UI.badge(String(nIssues), counts.error ? 'error' : counts.warn ? 'warn' : 'muted') : null,
      corrections: store.pendingAdjustments().length ? UI.badge(`${store.pendingAdjustments().length} to review`, 'warn', 'corrections made for another month: keep them for this month or not') : nAdj ? UI.badge(String(nAdj), 'muted', 'corrections in force') : null,
    };
    return h('div', { class: 'tabs dp-tabs' }, TABS.map(([id, label]) => h('a', { class: 'tab' + (active === id ? ' active' : ''), href: Scope.href('data', id) }, label, badge[id] || null)));
  }

  Scope.registerModule({
    id: 'data', layer: 0, order: 1, title: 'Data & validation', status: 'built', icon: 'database', needsData: false,
    /** Page head, tab bar and the active tab (no tab or an unknown one shows Setup). */
    render(el, ctx) {
      const res = ctx.result;
      let tab = ALIASES[ctx.params[0]] || ctx.params[0];
      if (!TABS.some((t) => t[0] === tab)) tab = 'setup';
      el.appendChild(Scope.app.pageHead({ title: 'Data & validation', sub: 'Layer 0: the four input sheets and the optional Ownership sheet, how the calculation read them, and every check, issue and correction' }));
      el.appendChild(tabBar(tab, res));
      if (state.tab && state.tab !== tab) { const main = document.querySelector('.main'); if (main) main.scrollTop = 0; } // a new tab starts at the top
      state.tab = tab;
      const body = h('div', { class: 'dp-page' });
      el.appendChild(body);
      try { TAB_RENDER[tab](body, res, ctx.params); }
      catch (e) { console.error(e); body.appendChild(h('div', { class: 'notice error' }, h('b', {}, 'This tab could not be shown: '), String((e && e.message) || e))); }
    },
  });

  // =====================================================================================================================
  // Setup
  // =====================================================================================================================
  /** Where the settings in force come from, as a short phrase ("from your workbook's Ownership sheet"). */
  function settingsSourceText(res) {
    const name = settingsName(), S = diag(res).ownership || {}, src = store.state.sources[name] || S.source || null;
    if (S.edited && !store.sheet(name)) return 'from the grid changed here (saved in this browser)';
    if (!(S.present || store.sheet(name))) return (diag(res).settings || {}).present ? `from the older ${legacyName()} sheet` : 'from the calculation file';
    if (src && src.kind === 'demo') return `from the demo workbook's ${name} sheet`;
    if (src && src.kind === 'csv') return `from ${src.file || name + '.csv'}`;
    if (src && src.kind === 'paste') return `from the pasted ${name} sheet`;
    const wb = store.state.sources.Holdings;
    if (src && src.file && !(wb && wb.file === src.file)) return `from the ${name} sheet in ${src.file}`;
    return `from your workbook's ${name} sheet`;
  }
  /** "Views 27 columns, 4 rows · FX Exception 2 rows · Settings 8 rows" for the tables of the settings sheet. */
  function settingsTablesText(res) {
    const O = (diag(res).ownership || {}).tables || {}, T = (diag(res).settings || {}).tables || {};
    const parts = O.found ? [`grid of ${plural(O.columns || 0, 'name')} across, ${plural(O.rows || 0, 'row')} down`] : [];
    if ((diag(res).settings || {}).present) parts.push(`older ${legacyName()} sheet: ` + Object.keys(SETTINGS_TABLES).filter((k) => T[k] && T[k].found).map((k) => SETTINGS_TABLES[k]).join(', '));
    return parts.join(' · ');
  }
  /** Workbook checks as one phrase: "5 of 5 compared reproduce the workbook, 2 skipped". */
  function checkSummaryText(checks) {
    const skipped = checks.filter((c) => c.status === 'skipped').length, compared = checks.length - skipped, ok = checks.filter((c) => c.status === 'ok').length;
    return `${ok} of ${compared} reproduce the workbook${skipped ? `, ${skipped} skipped` : ''}`;
  }

  /** Everything the Setup steps and their status badges are built from. */
  function setupFacts(res) {
    const D = diag(res), missing = store.missingSheets();
    const req = (D.roles || []).filter((r) => r.required), reqOk = req.filter((r) => r.letter).length;
    const checks = D.checks || [], differs = checks.filter((c) => c.status === 'warn' || c.status === 'error'), skipped = checks.filter((c) => c.status === 'skipped');
    const gaps = D.gaps || { securities: [], investors: [], inactive: [] }, nGaps = gaps.securities.length + gaps.investors.length + gaps.inactive.length;
    const wt = wtModel(D, res);
    const status = !res ? { load: 'attention', columns: 'waiting', gaps: 'waiting', weights: 'waiting', checks: 'waiting' } : {
      load: !missing.length && !res.fatal ? 'done' : 'attention',
      columns: req.length && reqOk === req.length ? 'done' : 'attention',
      gaps: nGaps ? 'attention' : 'done',
      weights: wt.status,
      checks: !checks.length ? 'optional' : differs.length ? 'attention' : 'done',
    };
    return { D, missing, req, reqOk, checks, differs, skipped, gaps, nGaps, wt, status };
  }

  /** Setup tab: the Ownership card, then five numbered steps from loading the workbook to the checks. */
  function setupTab(el, res, params) {
    const S = setupFacts(res);
    const dn = diagnosisNotice(res); if (dn) el.appendChild(dn);
    el.appendChild(settingsIntro(res));
    const steps = h('div', { class: 'dp-steps' }, loadStep(res, S), columnsStep(res, S), gapsStep(res, S), weightsStep(res, S), checksStep(res, S));
    trackFocus(steps);
    el.appendChild(steps);
    const id = STEP_ALIASES[params[1]] || params[1];
    scrollToStep(id);
  }

  /** Bring a step into view when the route names one (#/data/setup/lookthrough), once per navigation. */
  function scrollToStep(id) {
    const fresh = state.anchorPending || state.lastHash !== location.hash;
    state.anchorPending = false; state.lastHash = location.hash;
    if (!id || !fresh) return;
    setTimeout(() => {
      const e = document.getElementById('dp-step-' + id), main = document.querySelector('.main'); if (!e) return;
      if (!main) { if (e.scrollIntoView) e.scrollIntoView({ block: 'start' }); return; }
      const bar = document.querySelector('.navbar'), barH = bar && getComputedStyle(bar).position === 'sticky' ? bar.getBoundingClientRect().height : 0;
      main.scrollTop += e.getBoundingClientRect().top - main.getBoundingClientRect().top - barH - 16; // clear the sticky top bar
    }, 0);
  }

  /** One numbered step: number, title, one-line explanation, status badge and body. */
  function stepCard(n, id, title, status, line, body) {
    const st = STEP_STATUS[status] || STEP_STATUS.optional;
    return h('section', { class: `section dp-step dp-step-${status}`, id: 'dp-step-' + id },
      h('div', { class: 'section-head dp-step-head' },
        h('span', { class: 'dp-step-num', 'aria-hidden': 'true' }, String(n)),
        h('div', { class: 'dp-step-titles' }, h('h2', {}, title), h('p', { class: 'section-sub' }, line)),
        h('div', { class: 'section-actions' }, UI.badge(st[0], st[1]))),
      h('div', { class: 'dp-step-body' }, body));
  }
  /** Placeholder body for a step that needs the workbook first. */
  const waitBody = () => h('p', { class: 'small muted dp-step-wait' }, 'Load the workbook in step 1 first.');

  /** The diagnostics report (headers, columns, tables, samples, issues; no amounts) as text, or '' without a result. */
  function diagnosticsText() { const res = currentRes(), A = calc(); if (!res || typeof A.diagnosticsText !== 'function') return ''; try { return A.diagnosticsText(res.base || res); } catch (e) { console.error(e); return ''; } }
  /** Buttons: copy the diagnostics report, or download it as a text file, to send when something is read wrongly. */
  function diagnosticsButtons() {
    return [h('button', { class: 'btn btn-sm', title: 'What Scope read: header rows, columns, Mapping tables with sample IDs, settings, issues. No amounts.', onClick: () => { const t = diagnosticsText(); if (!t) { UI.toast('Load the workbook first', 'warn'); return; } copyText(t).then((ok) => UI.toast(ok ? 'Diagnostics copied: paste them where you need help' : 'The browser did not allow copying; use Download', ok ? '' : 'warn')); } }, ic('clipboard'), 'Copy diagnostics'),
      h('button', { class: 'btn btn-sm', onClick: () => { const t = diagnosticsText(); if (!t) { UI.toast('Load the workbook first', 'warn'); return; } UI.downloadText(`scope-diagnostics-${today()}.txt`, t, 'text/plain;charset=utf-8'); } }, ic('download'), 'Download diagnostics')];
  }
  /** The plain-language diagnosis when most keys failed, with the diagnostics actions. */
  function diagnosisNotice(res) {
    const list = (diag(res).diagnosis || []);
    if (!list.length) return null;
    return h('div', { class: 'notice error dp-diagnosis' }, h('div', {}, h('b', {}, 'Most positions could not be matched. '), list.map((m) => h('p', { class: 'dp-diagnosis-line' }, m)),
      h('p', { class: 'small' }, 'Copy the diagnostics and send them to whoever maintains Scope: they show which column was read and what it was compared with, without any amounts.')),
      h('div', { class: 'dp-row-actions' }, diagnosticsButtons()));
  }

  /** The Ownership card at the top of Setup: what the sheet is, where the settings in force come from, and its actions. */
  function settingsIntro(res) {
    const n = countSettingsChanges(), A = calc();
    const canBuild = !!(res && typeof A.ownershipGrid === 'function');
    const picker = h('input', { type: 'file', accept: '.xlsx,.xlsm,.csv', class: 'hidden', 'aria-label': 'Ownership sheet file',
      onChange: (e) => { const files = Array.from(e.target.files || []); e.target.value = ''; loadSettingsFile(files); } });
    return UI.section({ class: 'dp-intro', title: settingsName(), subtitle: 'one grid: who owns what share of whom',
      body: h('div', {},
        h('p', { class: 'dp-intro-text' }, `An optional fifth tab, ${settingsName()}: the names down column A from A2 and the same names across row 1 from B1. Each cell is the share the row owns of the column (1, 0.45, 45% or 9/20; blank = 0). The ${attrLabel(res)} row is the ${attrLabel(res)}'s ownership, and the ${attrLabel(res)} view = Σ ownership × column. A column's own row with other cells filled gives "<name> incl. part in funds" when the workbook's view list (Mapping column H) names that view; any other row (a region) is a view of its own. Every other view takes its columns at 100%. Download it pre-filled with your names and fill in the shares.`),
        h('div', { class: 'dp-intro-status' }, h('b', {}, 'Settings: '), h('span', {}, settingsSourceText(res)),
          n ? [h('span', { class: 'muted' }, ' · '), UI.badge(`${n} changed here`, 'manual', 'saved in this browser; they take precedence over the sheet')] : null),
        h('div', { class: 'dp-intro-actions' },
          h('button', { class: 'btn btn-primary btn-sm', disabled: !canBuild, onClick: () => downloadSettings('xlsx') }, ic('download'), `Download ${settingsName()} sheet (.xlsx)`),
          h('button', { class: 'btn btn-sm', disabled: !canBuild, onClick: () => downloadSettings('csv') }, ic('download'), 'Download as CSV'),
          h('button', { class: 'btn btn-sm', onClick: () => picker.click() }, ic('upload'), `Load ${settingsName()} sheet`), picker,
          h('button', { class: 'btn btn-sm btn-danger', disabled: !n, onClick: clearSettingsChanges }, ic('x'), 'Clear changes made here'),
          h('span', { class: 'dp-spacer' }), diagnosticsButtons()),
        canBuild ? null : h('p', { class: 'small muted dp-intro-note' }, res ? 'This copy of the calculation cannot write the settings sheet.' : 'Load the workbook to download a pre-filled sheet.')) });
  }

  /** The settings in force laid out as the Ownership sheet (grid), or null when the calculation cannot build it. */
  function settingsGridNow() {
    const A = calc(), res = currentRes();
    if (!res || typeof A.ownershipGrid !== 'function') return null;
    try { const g = A.ownershipGrid(res.base || res); return g && g.rows ? g : null; }
    catch (e) { console.error(e); return null; }
  }

  /** Download the pre-filled Ownership sheet as a one-tab workbook or as CSV (named so it loads back by name). */
  function downloadSettings(kind) {
    const grid = settingsGridNow(), name = settingsName();
    if (!grid) { UI.toast(`The ${name} sheet cannot be built: load the workbook first`, 'warn'); return; }
    if (kind === 'csv') {
      const toCsv = IN('gridToCsv');
      if (!toCsv) { UI.toast('The CSV writer is not available in this copy of Scope', 'warn'); return; }
      UI.downloadText(`${name}.csv`, '﻿' + toCsv(grid), 'text/csv;charset=utf-8');
      return;
    }
    const write = IN('writeXlsx'), save = IN('downloadBytes');
    if (!write || !save) { UI.toast('The workbook writer is not available in this copy of Scope', 'warn'); return; }
    try { save(`${name}.xlsx`, write({ [name]: grid })); UI.toast(`${name}.xlsx downloaded: copy its tab into your workbook, or drop it with the workbook`); }
    catch (e) { UI.toast(`Could not write the sheet: ${(e && e.message) || e}`, 'warn'); }
  }

  /** Load a settings file (a workbook with an Ownership tab or Ownership.csv (an older Scope Settings tab is still accepted)); only that sheet is taken. */
  async function loadSettingsFile(files) {
    if (!files.length) return;
    const read = IN('readFiles'), name = settingsName(), from = files.map((f) => f.name).join(', ');
    if (!read) { UI.toast('The workbook reader is not available in this copy of Scope', 'warn'); return; }
    let out;
    try { out = await read(files); } catch (e) { UI.toast(`Could not read ${from}: ${(e && e.message) || e}`, 'warn'); return; }
    const legacy = calc().SETTINGS_SHEET || 'Scope Settings';
    const g = out && out.sheets && (out.sheets[name] || out.sheets[legacy]);
    if (!g) { UI.toast(`No ${name} sheet in ${from}: use a workbook with a tab called "${name}", or a CSV file named "${name}.csv"`, 'warn'); return; }
    if (!out.sheets[name]) {
      if (!confirmSettingsOverDemo([legacy])) return;
      const before0 = demoSheetsKept([legacy]);
      store.setSheets({ [legacy]: g }, { [legacy]: (out.sources && out.sources[legacy]) || { kind: 'csv', file: from } }, { merge: true });
      state.lastLoad = { at: new Date().toISOString(), from: `from ${from}`, sheets: [legacy], warnings: afterLoadWarnings(before0) };
      UI.toast(`The older ${legacy} sheet loaded from ${from}`); return;
    }
    if (!confirmSettingsOverDemo([name])) return;
    const others = SHEETS.filter((n) => out.sheets[n]), before = demoSheetsKept([name]);
    const src = (out.sources && out.sources[name]) || { kind: 'csv', file: from };
    state.lastLoad = { at: new Date().toISOString(), from: `from ${src.file || from}`, sheets: [name], warnings: others.length ? [`Only the ${name} sheet was taken from ${from}; drop the workbook in step 1 to load ${others.join(', ')} as well.`] : [] };
    store.setSheets({ [name]: g }, { [name]: src }, { merge: true });
    if (!store.sheet(name)) { UI.toast(`This copy of Scope cannot keep the ${name} sheet`, 'warn'); return; }
    const notes = afterLoadWarnings(before);
    if (notes.length) { state.lastLoad.warnings = state.lastLoad.warnings.concat(notes); Scope.app.render(true); }
    const n = countSettingsChanges();
    UI.toast(`${name} loaded from ${src.file || from}${n ? `; the ${plural(n, 'change')} made here still take precedence` : ''}`, n ? 'warn' : '');
  }

  /** Remove every change made here that the settings sheet can hold (column choices are kept), after confirmation. */
  function clearSettingsChanges() {
    const n = countSettingsChanges(); if (!n) return;
    if (!global.confirm(`Clear the ${plural(n, 'change')} made here (the Ownership grid, calculation parameters, the FX quote)? The ${settingsName()} sheet, or the calculation file's defaults, apply again. Column choices are kept.`)) return;
    writeOverrides((ov) => { SETTINGS_GROUPS.forEach((k) => { delete ov[k]; }); delete ov.fxQuote; delete ov.ownershipGrid; });
    UI.toast('Changes made here cleared');
  }

  // ---------- step 1: load ----------
  /** Step 1: compact drop zone, the four sheets' status and where the settings come from. */
  function loadStep(res, S) {
    const name = settingsName(), D = S.D, setG = store.sheet(name), setO = D.ownership || {};
    const list = h('div', { class: 'dp-sheetlist' });
    for (const n of SHEETS) {
      const g = store.sheet(n), src = store.state.sources[n];
      list.append(UI.badge(g ? 'loaded' : 'missing', g ? 'ok' : 'error'), h('span', { class: 'dp-sl-name' }, n), h('span', { class: 'dp-sl-src' }, g ? sourceText(src) : SHEET_INFO[n].short));
    }
    const tables = setG && res ? settingsTablesText(res) : '';
    list.append(UI.badge(setG ? 'loaded' : 'optional', setG ? 'ok' : 'muted'), h('span', { class: 'dp-sl-name' }, name),
      h('span', { class: 'dp-sl-src' }, setG ? sourceText(store.state.sources[name]) : 'not in the workbook: settings come from the calculation file', tables ? h('span', { class: 'dp-sl-tables' }, tables) : null));
    const n = countSettingsChanges();
    const fatal = res && res.fatal && store.sheet('Holdings')
      ? h('div', { class: 'notice error dp-step-notice' }, h('b', {}, 'Holdings cannot be valued: '), 'a required column was not found. See step 2.') : null;
    const line = 'Drop the AUM workbook: the four sheets are picked by name, and an Ownership tab, if present, sets who owns what.';
    return stepCard(1, 'load', 'Load the workbook', S.status.load, line, h('div', {},
      state.lastLoad ? lastLoadNotice() : null, fatal, loadBoxes(true), list, holdingsVersion(res),
      h('div', { class: 'dp-step-foot' },
        h('span', {}, h('b', {}, 'Settings: '), settingsSourceText(res), n ? ` · ${n} changed here` : '', setO.present === false && setG ? h('span', { class: 'muted' }, ' (the sheet was loaded but no grid was found in it)') : null),
        h('a', { href: Scope.href('data', 'inputs') }, 'Inputs tab: paste a sheet, download the sheets'))));
  }

  /** The Holdings sheet in use (source, date, size), how to load a new month, the previous month's undo, and the working-workbook download. */
  function holdingsVersion(res) {
    const g = store.sheet('Holdings'); if (!g) return null;
    const src = store.state.sources.Holdings, size = gridSize(g), prev = store.state.previousHoldings, edits = (store.state.edits || []).length;
    const base = res && res.base ? res.base : res;
    return h('div', { class: 'dp-month' },
      h('div', {}, h('b', {}, 'Holdings in use: '), sourceText(src), src && src.loadedAt ? `, loaded ${when(src.loadedAt)}` : '', base && base.reportingDate ? `, reporting date ${F.date(base.reportingDate)}` : '', `, ${F.int(size.rows)} rows.`),
      h('div', { class: 'small muted' }, 'New month? Put its file in the Holdings folder and pick it in the Holdings box above (or drop just the new Holdings sheet: a workbook with a Holdings tab, or Holdings.csv). Mapping, Hardcoded, ESG Hardcoded, the rows added in step 3 and every setting stay as they are, and the previous Holdings is kept for one step of undo.'),
      prev ? h('div', { class: 'dp-month-prev' }, h('span', {}, `Previous Holdings kept: ${sourceText(prev.source)}, replaced ${when(prev.replacedAt)}. `),
        h('button', { class: 'btn btn-sm', onClick: () => { if (global.confirm('Put back the previous Holdings sheet? The current one is dropped.')) { store.restorePreviousHoldings(); UI.toast('Previous Holdings restored'); } } }, ic('refresh-cw'), 'Restore previous Holdings')) : null,
      h('div', { class: 'dp-step-tools' }, downloadWorkingBtn(res), h('span', { class: 'small muted' }, `The file to keep: the four sheets as loaded${edits ? ` plus the ${plural(edits, 'row')} added here` : ''}, with the ${settingsName()} sheet.`)));
  }

  // ---------- step 2: columns ----------
  /** Step 2: how many required inputs were matched to a column, with the ones that were not. */
  function columnsStep(res, S) {
    const line = 'Every input the calculation needs is found by its column name in Holdings, Hardcoded and ESG Hardcoded.';
    if (!res) return stepCard(2, 'columns', 'Columns', S.status.columns, line, waitBody());
    const miss = S.req.filter((r) => !r.letter);
    return stepCard(2, 'columns', 'Columns', S.status.columns, line, h('div', {},
      h('p', { class: 'dp-step-fig' }, h('b', {}, `${S.reqOk} of ${S.req.length}`), ' required inputs resolved', miss.length ? '' : '.'),
      miss.length ? h('ul', { class: 'dp-step-list' }, miss.map((r) => h('li', {}, UI.badge('not found', 'error'), ' ', h('b', {}, r.sheet), `: ${r.label}`))) : null,
      h('a', { class: 'btn btn-sm', href: Scope.href('data', 'columns', miss.length ? miss[0].sheet : 'Holdings') }, ic('columns'), 'Review columns')));
  }

  // ---------- step 3: mapping gaps ----------
  /** Step 3: securities, investor codes and assets that Holdings uses but Mapping does not know, each with an Add button that appends the row here. */
  function gapsStep(res, S) {
    const line = 'Every Security ID must be in Security Mapping, every investor code in Funding Name and every asset in Active Assets. Whatever is missing can be added here: the row is appended to Mapping, kept with the workbook, and read like any other row.';
    if (!res) return stepCard(3, 'gaps', 'Mapping gaps', S.status.gaps, line, waitBody());
    const G = S.gaps, n = G.securities.length + G.investors.length + G.inactive.length, edits = store.state.edits || [];
    const body = h('div', {});
    const fmtAmt = (g) => `${g.currency || ''} ${F.int(g.nominal)}`.trim();
    if (!n) body.appendChild(h('p', { class: 'dp-step-fig' }, h('b', {}, 'Every Holdings row is mapped.'), edits.length ? ` ${plural(edits.length, 'row')} added here.` : ' Nothing to add.'));
    else body.appendChild(h('p', { class: 'dp-step-fig' }, h('b', {}, plural(n, 'gap')), ' to close: ', [G.securities.length ? plural(G.securities.length, 'security') : '', G.investors.length ? plural(G.investors.length, 'investor code') : '', G.inactive.length ? plural(G.inactive.length, 'asset') + ' outside Active Assets' : ''].filter(Boolean).join(', '), '.'));
    if (G.securities.length) body.appendChild(gapSection('Securities not in Security Mapping', 'positions excluded until the Security ID is mapped to an asset', UI.table({ rows: G.securities, compact: true, filter: false, pageSize: 200, columns: [
      { key: 'holdingId', label: 'Security ID', class: 'mono strong' }, { key: 'securityName', label: 'Security name', class: 'wrap' },
      { key: 'investors', label: 'Held by', class: 'wrap', format: (v) => v.join(', ') }, { key: 'positions', label: 'Positions', align: 'right' },
      { key: 'nominal', label: 'Nominal', align: 'right', render: (g) => h('span', {}, fmtAmt(g)) },
      { key: '_a', label: '', render: (g) => h('div', { class: 'dp-row-actions' }, h('button', { class: 'btn btn-sm btn-primary', onClick: () => addSecurityModal(g, res) }, ic('plus'), 'Add to Security Mapping')) }] })));
    if (G.investors.length) body.appendChild(gapSection('Investor codes not in Funding Name', 'positions counted in asset totals but in no investor column', UI.table({ rows: G.investors, compact: true, filter: false, pageSize: 200, columns: [
      { key: 'investorId', label: 'Investor code', class: 'mono strong' }, { key: 'portfolioName', label: 'Portfolio name', class: 'wrap' },
      { key: 'securities', label: 'Holds', class: 'wrap', format: (v) => v.slice(0, 4).join(', ') + (v.length > 4 ? ', …' : '') }, { key: 'positions', label: 'Positions', align: 'right' },
      { key: 'nominal', label: 'Nominal', align: 'right', render: (g) => h('span', {}, fmtAmt(g)) },
      { key: '_a', label: '', render: (g) => h('div', { class: 'dp-row-actions' }, h('button', { class: 'btn btn-sm btn-primary', onClick: () => addInvestorModal(g, res) }, ic('plus'), 'Add to Funding Name')) }] })));
    if (G.inactive.length) body.appendChild(gapSection('Assets held but not in Active Assets', 'left out of the Output, as in the workbook, until listed in column J', UI.table({ rows: G.inactive, compact: true, filter: false, pageSize: 200, columns: [
      { key: 'codeName', label: 'Code name', class: 'strong' }, { key: 'securityNames', label: 'Security names', class: 'wrap', format: (v) => v.join(', ') },
      { key: 'positions', label: 'Positions', align: 'right' }, { key: 'nominal', label: 'Nominal', align: 'right', render: (g) => h('span', {}, fmtAmt(g)) },
      { key: '_a', label: '', render: (g) => h('div', { class: 'dp-row-actions' }, h('button', { class: 'btn btn-sm btn-primary', onClick: () => addActive(g) }, ic('plus'), 'Add to Active Assets')) }] })));
    if (edits.length) body.appendChild(editsSection(edits, res));
    body.appendChild(h('div', { class: 'dp-step-tools' }, downloadWorkingBtn(res), h('span', { class: 'small muted' }, 'The workbook as it is now: the four sheets with the rows added here, plus the settings sheet.')));
    return stepCard(3, 'gaps', 'Mapping gaps', S.status.gaps, line, body);
  }
  /** A titled block inside the gaps step. */
  const gapSection = (title, sub, table) => h('div', { class: 'dp-gap' }, h('h3', { class: 'dp-gap-title' }, title, h('span', { class: 'dp-gap-sub' }, sub)), table);

  /** Dialog: add a Security ID to Security Mapping, as a new asset or as another holding of an existing asset. */
  function addSecurityModal(g, res) {
    const assets = (res.assets || []).slice().sort((a, b) => String(a.code_name).localeCompare(String(b.code_name)));
    const code = h('input', { class: 'input', value: suggestCode(g.securityName, res), 'aria-label': 'Code name', spellcheck: 'false' });
    const name = h('input', { class: 'input', value: g.securityName || '', 'aria-label': 'Project name' });
    const ident = h('input', { class: 'input mono', value: g.holdingId, 'aria-label': 'Identification ID', spellcheck: 'false' });
    const tg = h('input', { class: 'input', value: '', placeholder: 'optional', 'aria-label': 'Transaction group' });
    const active = h('input', { type: 'checkbox', checked: true });
    const existing = h('select', { class: 'input', 'aria-label': 'Existing asset', onChange: (e) => {
      const a = assets.find((x) => x.code === e.target.value);
      if (a) { ident.value = a.code; code.value = a.code_name || ''; name.value = a.name || ''; tg.value = (a.attrs && a.attrs.transaction_group) || ''; }
      else { ident.value = g.holdingId; code.value = suggestCode(g.securityName, res); name.value = g.securityName || ''; }
    } }, h('option', { value: '' }, 'A new asset'), assets.map((a) => h('option', { value: a.code }, `${a.code_name || a.code} · ${a.name || ''}`)));
    const field = (label, el, note) => h('div', { class: 'dp-form-row' }, h('label', {}, label), el, note ? h('span', { class: 'small muted' }, note) : null);
    const m = UI.modal({ title: `Add Security ID ${g.holdingId} to Security Mapping`, body: h('div', {},
      h('p', { class: 'small' }, `${g.securityName || 'This security'} is held by ${g.investors.join(', ')} (${plural(g.positions, 'position')}). The row is appended to Mapping › Security Mapping and kept with the workbook; it is not written to the original file.`),
      field('Belongs to', existing, 'another holding of an asset already mapped, or a new asset'),
      field('Code name', code, 'Mapping column Q'), field('Project name', name, 'column R'), field('Identification ID', ident, 'column S: the asset key, equal to the Security ID for a new asset'), field('Transaction group', tg, 'column U'),
      h('label', { class: 'dp-check' }, active, ' Also list it in Active Assets, so the asset appears in the Output')),
      actions: [h('button', { class: 'btn', onClick: () => m.close() }, 'Cancel'), h('button', { class: 'btn btn-primary', onClick: () => {
        const codeName = code.value.trim(), identificationId = ident.value.trim();
        if (!codeName || !identificationId) { UI.toast('Code name and identification ID are needed', 'warn'); return; }
        const list = [{ table: 'securityMapping', values: { codeName, holdingsName: name.value.trim(), identificationId, holdingId: g.holdingId, transactionGroup: tg.value.trim() }, note: `Security ID ${g.holdingId} added on Data › Setup` }];
        if (active.checked) list.push({ table: 'activeAssets', values: { list: g.securityName || g.holdingId, mapping: codeName }, note: `${codeName} listed in Active Assets on Data › Setup` });
        m.close(); store.addEdits(list); UI.toast(`${g.holdingId} mapped to ${codeName}`);
      } }, ic('check'), 'Add')] });
  }
  /** A code name suggestion for a new asset: the first word of its name in capitals plus a number not yet used. */
  function suggestCode(securityName, res) {
    const used = new Set((res.assets || []).map((a) => String(a.code_name || '').toUpperCase()));
    const stem = (String(securityName || 'NEW').match(/[A-Za-z]+/) || ['NEW'])[0].toUpperCase().slice(0, 4).padEnd(4, 'X');
    for (let i = 1; i < 1000; i++) { const c = stem + String(i).padStart(2, '0'); if (!used.has(c)) return c; }
    return stem + Date.now() % 1000;
  }
  /** Dialog: add an investor code to Funding Name, as a new investor column or under an existing one. */
  function addInvestorModal(g, res) {
    const inv = diag(res).investors || [];
    const stem = String(g.portfolioName || '').replace(/\s*(portfolio|mandate|fund|units?)\s*$/i, '').trim();
    const fund = h('input', { class: 'input', value: g.portfolioName || '', 'aria-label': 'Fund name' });
    const colNew = h('input', { class: 'input', value: stem, placeholder: 'Name of the new investor column', 'aria-label': 'New investor column' });
    const colSel = h('select', { class: 'input', 'aria-label': 'Investor column', onChange: (e) => { colNew.disabled = !!e.target.value; } },
      h('option', { value: '' }, 'A new investor column'), inv.map((i) => h('option', { value: origOf(i) }, i.label)));
    const field = (label, el, note) => h('div', { class: 'dp-form-row' }, h('label', {}, label), el, note ? h('span', { class: 'small muted' }, note) : null);
    const m = UI.modal({ title: `Add investor code ${g.investorId} to Funding Name`, body: h('div', {},
      h('p', { class: 'small' }, `Code ${g.investorId}${g.portfolioName ? ' (' + g.portfolioName + ')' : ''} holds ${plural(g.positions, 'position')}. The row is appended to Mapping › Funding Name and kept with the workbook.`),
      field('Investor column', colSel, 'column Z: the column these positions count in'), field('New column name', colNew, 'when it is a new column; give it its shares in the Ownership grid (step 4) afterwards'),
      field('Fund name', fund, 'column Y'), field('Holdings ID', h('input', { class: 'input mono', value: g.investorId, readonly: true }), 'column AA: the investor code')),
      actions: [h('button', { class: 'btn', onClick: () => m.close() }, 'Cancel'), h('button', { class: 'btn btn-primary', onClick: () => {
        const holdingsName = colSel.value || colNew.value.trim();
        if (!holdingsName) { UI.toast('Name the investor column', 'warn'); return; }
        m.close();
        store.addEdit({ table: 'fundingName', values: { fundName: fund.value.trim() || holdingsName, holdingsName, holdingsId: g.investorId }, note: `Investor code ${g.investorId} added on Data › Setup` });
        UI.toast(colSel.value ? `${g.investorId} now counts in ${holdingsName}` : `${holdingsName} added: give it its shares in the Ownership grid (step 4)`, colSel.value ? '' : 'warn');
      } }, ic('check'), 'Add')] });
  }
  /** List an asset's security names in Active Assets (column I → J), so the asset enters the Output. */
  function addActive(g) {
    const names = g.securityNames.length ? g.securityNames : [g.codeName];
    store.addEdits(names.map((n) => ({ table: 'activeAssets', values: { list: n, mapping: g.codeName }, note: `${g.codeName} listed in Active Assets on Data › Setup` })));
    UI.toast(`${g.codeName} listed in Active Assets`);
  }
  /** The rows added here, with Undo. */
  function editsSection(edits, res) {
    const tableName = { securityMapping: 'Security Mapping', fundingName: 'Funding Name', activeAssets: 'Active Assets' };
    const unapplied = new Set(((store.effectiveSheets() || {}).unapplied || []).map((e) => e.id));
    const rows = edits.slice().reverse().map((e) => ({ e, table: tableName[e.table] || e.table, values: Object.entries(e.values || {}).map(([k, v]) => `${COL_LABEL[k] || k}: ${v}`).join(' · '), at: when(e.at), ok: !unapplied.has(e.id) }));
    return gapSection(`Rows added here (${edits.length})`, 'appended below the table in Mapping; part of the downloaded workbook', UI.table({ rows, compact: true, filter: false, pageSize: 200, columns: [
      { key: 'table', label: 'Mapping table', class: 'strong' }, { key: 'values', label: 'Row', class: 'wrap' }, { key: 'at', label: 'Added', class: 'dim' },
      { key: 'ok', label: '', render: (r) => (r.ok ? h('span') : UI.badge('table not found', 'error', 'the Mapping table this row belongs to was not located, so the row is not applied')) },
      { key: '_a', label: '', render: (r) => h('div', { class: 'dp-row-actions' }, h('button', { class: 'btn btn-sm btn-ghost', title: 'Remove this added row', onClick: () => { store.removeEdit(r.e.id); UI.toast('Row removed'); } }, ic('x'), 'Undo')) }] }));
  }
  /** Button: download the working workbook (the sheets with the app's additions, plus the settings sheet). */
  function downloadWorkingBtn(res) {
    return h('button', { class: 'btn btn-sm', disabled: !store.sheet('Holdings'), onClick: downloadWorkingWorkbook }, ic('download'), 'Download working workbook (.xlsx)');
  }
  /** The four sheets with the rows added here, plus the Ownership sheet as it is in force, as one .xlsx. */
  function downloadWorkingWorkbook() {
    const sheets = Object.assign({}, store.effectiveSheets());
    const grid = settingsGridNow(); if (grid) sheets[settingsName()] = grid;
    const legacy = calc().SETTINGS_SHEET || 'Scope Settings'; if (store.sheet(legacy)) sheets[legacy] = store.sheet(legacy); // its FX exception and settings travel too
    downloadWorkbook(sheets, `Scope-workbook-${today()}.xlsx`);
  }

  // ---------- step 4: the Ownership grid ----------
  /**
   * The ownership in force, for the step status and the Formulas tab: one entry per investor column with its share
   * owned by the group, where it came from, and whether any view is still undefined.
   */
  function wtModel(D, res) {
    const inv = D.investors || [], attr = attrLabel(res);
    const cols = inv.map((i) => ({ label: i.label, key: origOf(i), type: i.group || 'Unclassified', weight: U.isNum(+i.weight) ? +i.weight : 0, weightText: i.weightText || '', source: i.source }));
    const undefinedViews = (D.views || []).filter((v) => v.kind === 'undefined').map((v) => v.view);
    const groupSource = cols.some((c) => c.source === 'override') ? 'override' : cols.some((c) => c.source === 'sheet' || c.source === 'grid') ? 'sheet' : cols.some((c) => c.source === 'settings') ? 'settings' : 'default';
    const unclassified = cols.filter((c) => c.type === 'Unclassified');
    const status = !cols.length ? 'attention' : unclassified.length || undefinedViews.length || groupSource === 'default' ? 'attention' : 'done';
    return { cols, attr, groupSource, unclassified, undefinedViews, status };
  }

  /** Step 4: the Ownership grid, editable in place (see gridEditor). */
  function weightsStep(res, S) {
    const attr = attrLabel(res);
    const line = `One grid, as in the ${settingsName()} tab: each cell is the share the row owns of the column. The ${attr} row is the ${attr} view; any other row with shares is a view too. It only defines views: your four sheets are never changed.`;
    if (!res) return stepCard(4, 'weights', 'Ownership and views', S.status.weights, line, waitBody());
    if (!(diag(res).investors || []).length) return stepCard(4, 'weights', 'Ownership and views', 'attention', line, UI.empty('No investor columns: the Funding Name table of Mapping (columns Y to AA) is empty or was not found.'));
    return stepCard(4, 'weights', 'Ownership and views', S.status.weights, line, gridEditor(res));
  }

  // ---------- the Ownership grid, edited in the app ----------
  /** The grid in force: as changed here, else the one built from the ownership and views in force (the sheet's, if loaded). */
  function gridNow(res) {
    const ov = overrides();
    if (ov.ownershipGrid && Array.isArray(ov.ownershipGrid.rows) && ov.ownershipGrid.rows.length) return JSON.parse(JSON.stringify(ov.ownershipGrid.rows));
    const g = typeof calc().ownershipGrid === 'function' ? calc().ownershipGrid(res.base || res) : null;
    return g && g.rows ? g.rows.map((r) => Array.from(r || [], (v) => (v === undefined ? null : v))) : [];
  }
  /** Save the grid as changed here. Ownership and views changed the older way are dropped: the grid already shows them. */
  function saveGrid(rows, msg) {
    deferSave(() => { writeOverrides((ov) => { ov.ownershipGrid = { rows, at: new Date().toISOString() }; delete ov.investors; delete ov.views; }); if (msg) UI.toast(msg); });
  }
  /** A share as shown in a cell: what was typed (9/20, 45%), else a percentage. */
  const shareText = (v) => (v === null || v === undefined || v === '' ? '' : typeof v === 'number' ? `${+(v * 100).toPrecision(6)}%` : String(v));
  /** The editable grid: names down and across, each cell the share the row owns of the column; add or remove names. */
  function gridEditor(res) {
    const rows = gridNow(res), attr = attrLabel(res), D = diag(res);
    if (!rows.length) return UI.empty('The grid cannot be built from this copy of the calculation.');
    const names = rows[0].slice(1).map((x) => String(x === null || x === undefined ? '' : x));
    const n = names.length, key = (x) => String(x || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const columnsSet = new Set((D.investors || []).flatMap((i) => [key(i.original), key(i.label)]));
    const groupIdx = rows.slice(1).findIndex((r) => key(r[0]) === key(attr)); // −1 when the grid has no group row
    const edited = !!(overrides().ownershipGrid);
    const cellIn = (r, c) => {
      const v = (rows[r + 1] || [])[c + 1], text = shareText(v);
      if (key(rows[r + 1][0]) === key(names[c])) return h('td', { class: 'og-self', title: 'a name owns itself' }, columnsSet.has(key(names[c])) ? '100%' : '–');
      return h('td', { class: text ? 'og-on' : '' }, h('input', { type: 'text', class: 'og-in', value: text, autocomplete: 'off', spellcheck: 'false', // no decimal keypad: shares may be typed as 9/20 or 45%
        'aria-label': `Share ${rows[r + 1][0]} owns of ${names[c]}`, title: `${rows[r + 1][0]} owns … of ${names[c]} (1, 0.45, 45% or 9/20)`,
        dataset: { focus: `og|${r}|${c}`, text, c: String(c) }, onFocus: (e) => e.target.select(), onKeydown: cellKeys,
        onChange: (e) => {
          const t = e.target.value.trim(), prev = e.target.dataset.text || '';
          if (t === prev) return;
          let val = null;
          if (t !== '') { const w = calc().parseWeight(t); if (!isFinite(w) || w < 0) { UI.toast('Enter a share such as 1, 0.45, 45% or 9/20', 'warn'); e.target.value = prev; return; } val = /[%/]/.test(t) ? t : w; }
          const next = JSON.parse(JSON.stringify(rows)); while (next[r + 1].length <= c + 1) next[r + 1].push(null); next[r + 1][c + 1] = val;
          e.target.dataset.text = t; saveGrid(next);
        } }));
    };
    const removeName = (k) => { const next = rows.filter((_, i) => i !== k + 1).map((r) => r.filter((_, j) => j !== k + 1)); saveGrid(next, `${names[k]} removed from the grid`); };
    const head = h('thead', {}, h('tr', {}, h('th', { class: 'og-corner', scope: 'col' }, 'owner ↓ · owns →'), names.map((nm) => h('th', { class: 'og-col' + (columnsSet.has(key(nm)) ? '' : ' og-view'), scope: 'col' }, h('span', {}, nm)))));
    const body = h('tbody', {}, rows.slice(1).map((r, k) => h('tr', { class: k === groupIdx ? 'og-group' : '' },
      h('th', { class: 'og-row', scope: 'row' }, h('span', {}, String(r[0] || '')), k === groupIdx ? UI.badge(`${attr} view`, 'info') : null,
        !columnsSet.has(key(r[0])) && k !== groupIdx ? h('button', { class: 'btn btn-sm btn-ghost og-x', title: `Remove ${r[0]} (its row and column)`, 'aria-label': `Remove ${r[0]}`, onClick: () => removeName(k) }, ic('x')) : null),
      names.map((_, c) => cellIn(k, c)))));
    const table = h('div', { class: 'og-wrap', dataset: { keepScroll: 'og' } }, h('table', { class: 'og', 'aria-label': `${settingsName()} grid: owner down, owned across` }, head, body)); // focus is tracked by the steps container
    // add a name: a new row and column; give it shares of others and it becomes a view
    const addIn = h('input', { type: 'text', class: 'input', placeholder: 'New name, e.g. Region B or a new owner', 'aria-label': 'New name', style: { width: '260px' } });
    const add = () => {
      const nm = addIn.value.trim(); if (!nm) { UI.toast('Type a name first', 'warn'); return; }
      if (names.some((x) => key(x) === key(nm))) { UI.toast(`${nm} is already in the grid`, 'warn'); return; }
      const next = rows.map((r, i) => r.concat([i === 0 ? nm : null])); next.push([nm].concat(names.map(() => null), [null]));
      saveGrid(next, `${nm} added: fill in its row with the shares it owns, and it becomes a view`);
    };
    addIn.addEventListener('keydown', (e) => { if (e.key === 'Enter') add(); });
    // a view of the whole platform without some investors ("Platform without X"): a row holding 100% of every investor column but those ticked
    const exName = h('input', { type: 'text', class: 'input', placeholder: 'Name of the view, e.g. Platform without Investor 3', 'aria-label': 'Name of the view', style: { width: '320px' } });
    const invIdx = names.map((nm, c) => c).filter((c) => columnsSet.has(key(names[c])));
    const exBoxes = invIdx.map((c) => h('label', { class: 'og-ex-opt' }, h('input', { type: 'checkbox', dataset: { c: String(c) } }), ' ', names[c]));
    const exNow = overrides().exceptViews || {};
    const exAdd = () => {
      const nm = exName.value.trim(), out = exBoxes.map((l) => l.querySelector('input')).filter((i) => i.checked).map((i) => names[+i.dataset.c]);
      if (!nm) { UI.toast('Type a name for the view first', 'warn'); return; }
      if (names.some((x) => key(x) === key(nm)) || (D.views || []).some((v) => key(v.view) === key(nm))) { UI.toast(`${nm} is already a view or a name of the grid`, 'warn'); return; }
      if (!out.length) { UI.toast('Tick the investors to leave out', 'warn'); return; }
      deferSave(() => { writeOverrides((ov) => { ov.exceptViews = Object.assign({}, ov.exceptViews || {}, { [nm]: out }); }); UI.toast(`${nm} added: the whole platform without ${out.join(', ')}. Pick it in the View list at the top.`); });
    };
    const exRemove = (nm) => deferSave(() => { writeOverrides((ov) => { const next = Object.assign({}, ov.exceptViews || {}); delete next[nm]; if (Object.keys(next).length) ov.exceptViews = next; else delete ov.exceptViews; }); UI.toast(`${nm} removed`); });
    const exList = Object.keys(exNow).length ? h('div', { class: 'og-views' }, h('b', {}, 'Views added this way: '), Object.entries(exNow).map(([nm, out]) => h('span', { class: 'og-view-chip' }, h('b', {}, nm), ' = the whole platform without ' + out.join(', ') + ' ', h('button', { class: 'btn btn-sm btn-ghost og-x', title: `Remove the view ${nm}`, 'aria-label': `Remove the view ${nm}`, onClick: () => exRemove(nm) }, ic('x'))))) : null;
    const exPanel = h('details', Object.assign({ class: 'og-ex' }, Object.keys(exNow).length ? { open: 'open' } : {}), h('summary', {}, ic('filter'), ' Add a view: the whole platform without some investors'),
      h('div', { class: 'og-ex-body' }, h('div', { class: 'dp-step-tools' }, exName, h('button', { class: 'btn btn-sm btn-primary', onClick: exAdd }, ic('plus'), 'Add this view')),
        h('p', { class: 'small muted' }, 'Tick the investors to leave out. The view is the platform total minus the ticked investors\' holdings, asset by asset; it then appears in the View list like any other. Saved in this browser with your other changes.'),
        h('div', { class: 'og-ex-list' }, exBoxes), exList));
    const views = (D.views || []).filter((v) => v.def === 'list' || v.def === 'group');
    return h('div', {},
      h('div', { class: 'dp-step-tools' }, addIn, h('button', { class: 'btn btn-sm btn-primary', onClick: add }, ic('plus'), 'Add name'), h('span', { class: 'dp-spacer' }),
        h('button', { class: 'btn btn-sm', onClick: () => downloadSettings('xlsx') }, ic('download'), `Download as ${settingsName()}.xlsx`),
        edited ? h('button', { class: 'btn btn-sm btn-danger', onClick: () => { if (global.confirm(`Undo every change made to the grid here? The ${settingsName()} sheet applies again.`)) writeOverrides((ov) => { delete ov.ownershipGrid; delete ov.investors; delete ov.views; }); } }, ic('refresh-cw'), 'Undo changes made here') : null),
      h('p', { class: 'small muted dp-step-hint' }, `Row = owner, column = owned. Type 1, 0.45, 45% or 9/20; blank = 0; Enter moves down. ${edited ? 'Changed here (saved in this browser; download it to keep it with the workbook).' : `From ${settingsSourceText(res).replace(/^from /, '')}.`}`),
      exPanel,
      table,
      views.length ? h('div', { class: 'og-views' }, h('b', {}, 'Views this grid makes: '), views.map((v) => h('span', { class: 'og-view-chip' }, h('b', {}, v.view), ' = ', v.def === 'group' ? `Σ ${attr} ownership × column` : v.formula))) : null);
  }

  // ---------- step 5: checks ----------
  /** Step 5: the workbook formula checks in brief, with a link to the Checks tab. */
  function checksStep(res, S) {
    const line = 'The workbook\'s own formula columns (Holdings B to E and row 2, Hardcoded D and E) worked out again and compared cell by cell.';
    if (!res) return stepCard(5, 'checks', 'Checks', S.status.checks, line, waitBody());
    if (!S.checks.length) return stepCard(5, 'checks', 'Checks', 'optional', line, UI.empty('None of the workbook\'s formula columns were found, so there is nothing to compare.'));
    const ok = S.checks.filter((c) => c.status === 'ok').length;
    const figs = h('div', { class: 'dp-check-sum' },
      h('span', {}, UI.badge(String(ok), 'ok'), ' reproduce the workbook'),
      h('span', {}, UI.badge(String(S.differs.length), S.differs.length ? 'warn' : 'muted'), ' differ'),
      h('span', {}, UI.badge(String(S.skipped.length), 'muted'), ' skipped because the workbook\'s formulas returned errors'));
    const list = h('ul', { class: 'dp-step-list' }, S.checks.map((c) => {
      const i = c.label.indexOf(' = '), name = i > 0 ? c.label.slice(0, i) : c.label, st = STATUS[c.status] || [c.status, 'muted'];
      return h('li', {}, UI.badge(st[0], st[1]), ' ', name, h('span', { class: 'muted' }, c.status === 'skipped' ? ` (${F.int(c.failed || 0)} formula errors in the workbook)` : ` (${F.int(c.matched)} of ${F.int(c.total)} cells)`));
    }));
    return stepCard(5, 'checks', 'Checks', S.status.checks, line, h('div', {}, figs, list,
      h('a', { class: 'btn btn-sm', href: Scope.href('data', 'checks') }, ic('check-circle'), 'Open the checks')));
  }

  /** The Ownership card on the Inputs tab: status, source, tables read, and Paste / Download. */
  function settingsSheetCard(res) {
    const name = settingsName(), g = store.sheet(name), src = store.state.sources[name];
    const loaded = !!(g && g.rows && g.rows.length), size = gridSize(g), n = countSettingsChanges();
    const pairs = [['Source', loaded ? sourceText(src) : 'Not loaded (optional)'], ['Size', loaded ? `${F.int(size.rows)} rows × ${F.int(size.cols)} columns` : '–']];
    if (loaded && res) pairs.push(['Tables', settingsTablesText(res) || '–']);
    pairs.push(['Settings', `${settingsSourceText(res)}${n ? `, ${n} changed here` : ''}`]);
    if (loaded && src && src.loadedAt) pairs.push(['Loaded', when(src.loadedAt)]);
    return UI.section({
      class: 'dp-sheet' + (loaded ? '' : ' dp-optional'), title: name, subtitle: 'optional: one grid of who owns what share of whom',
      actions: [UI.badge(loaded ? 'loaded' : 'optional', loaded ? 'ok' : 'muted')],
      body: h('div', {}, UI.dl(pairs), h('div', { class: 'dp-sheet-actions' },
        h('button', { class: 'btn btn-sm', onClick: () => pasteModal(name) }, ic('clipboard'), 'Paste'),
        h('button', { class: 'btn btn-sm', disabled: !res, title: 'The settings in force, laid out as the sheet', onClick: () => downloadSettings('xlsx') }, ic('download'), 'Download pre-filled'),
        h('a', { class: 'btn btn-sm btn-ghost', href: Scope.href('data', 'setup') }, 'Setup'))),
    });
  }

  // =====================================================================================================================
  // Inputs
  // =====================================================================================================================
  /** Inputs tab: last-load report, drop zone, one card per sheet, how it works and the dataset summary. */
  function inputsTab(el, res) {
    const D = diag(res), H = (D.sheets || {}).Holdings;
    if (state.lastLoad) el.appendChild(lastLoadNotice());
    if (res && res.fatal && store.sheet('Holdings')) {
      const why = H && !H.headerRow ? 'its header row was not found' : 'a required column (Security ID, nominal or currency) was not found';
      el.appendChild(h('div', { class: 'notice error' }, h('b', {}, 'Holdings cannot be valued: '), why + '. ', h('a', { href: Scope.href('data', 'columns', 'Holdings') }, 'See the Columns tab'), '.'));
    }
    el.appendChild(loadSection());
    el.appendChild(h('div', { class: 'dp-sheets' }, SHEETS.map((n) => sheetCard(n, res, D)), settingsSheetCard(res)));
    el.appendChild(h('div', { class: 'grid-2 dp-grid' }, howSection(), datasetSection(res)));
  }

  /** Report of the last load: which sheets came from where, and any reader warnings (shown until dismissed). */
  function lastLoadNotice() {
    const L = state.lastLoad;
    return h('div', { class: 'notice dp-notice' + (L.warnings.length ? '' : ' info') },
      h('div', { class: 'dp-notice-head' },
        h('div', {}, h('b', {}, L.sheets.length ? `Loaded ${L.sheets.join(', ')}` : 'No sheet loaded'), ` ${L.from} at ${when(L.at).slice(11)}.`),
        h('button', { class: 'btn btn-ghost btn-sm', title: 'Dismiss', 'aria-label': 'Dismiss', onClick: () => { state.lastLoad = null; Scope.app.render(true); } }, ic('x'))),
      L.warnings.length ? h('ul', { class: 'dp-notice-list' }, L.warnings.map((w) => h('li', {}, w))) : null);
  }

  /**
   * Drop zone with a file picker for the workbook, per-sheet CSVs or the Ownership sheet. compact: a one-line
   * version for the Setup tab. Both read files with loadFiles().
   */
  function dropZone(compact, others) {
    const idle = others ? 'Mapping, Hardcoded, ESG Hardcoded, Ownership' : 'Drop the AUM workbook here';
    const title = h('div', { class: 'dp-drop-title' }, idle);
    const picker = h('input', { type: 'file', multiple: true, accept: '.xlsx,.xlsm,.csv,.tsv,.txt', class: 'hidden',
      onChange: (e) => { const files = Array.from(e.target.files || []); e.target.value = ''; loadFiles(files, ui); } });
    const sub = others
      ? 'Drop the files here or choose them: the AUM workbook, or one CSV per sheet named after it (Mapping.csv, Hardcoded.csv, ESG Hardcoded.csv, Ownership.csv). A workbook\'s Holdings tab loads too; to take Holdings month by month, use the Holdings box.'
      : compact
      ? 'The .xlsx or .xlsm workbook (Holdings, Mapping, Hardcoded, ESG Hardcoded and, if you have it, Ownership), or one CSV per sheet named after it.'
      : 'The .xlsx or .xlsm workbook with its four sheets and the optional Ownership sheet, or one CSV per sheet named after it (Holdings.csv, Mapping.csv, Hardcoded.csv, ESG Hardcoded.csv, Ownership.csv). Other tabs are ignored (the workbook\'s Output and Calculations sheets are loaded on the Check my data tab).';
    const drop = h('div', {
      class: 'dp-drop' + (compact ? ' dp-drop-compact' : ''),
      onDragOver: (e) => { e.preventDefault(); if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy'; drop.classList.add('over'); },
      onDragLeave: (e) => { if (!drop.contains(e.relatedTarget)) drop.classList.remove('over'); },
      onDrop: (e) => { e.preventDefault(); drop.classList.remove('over'); loadFiles(Array.from((e.dataTransfer && e.dataTransfer.files) || []), ui); },
    },
    h('div', { class: 'dp-drop-icon' }, ic('upload', compact ? 22 : 30)),
    h('div', { class: 'dp-drop-text' }, title, h('div', { class: 'dp-drop-sub' }, sub)),
    h('div', { class: 'dp-drop-actions' }, h('button', { class: 'btn btn-primary' + (compact ? ' btn-sm' : ''), onClick: () => picker.click() }, ic('folder'), 'Choose files'), picker));
    // Busy state while a large workbook is read; the page re-renders once the sheets are loaded.
    const ui = {
      busy: (text) => { drop.classList.add('busy'); title.textContent = text; },
      idle: () => { drop.classList.remove('busy'); title.textContent = idle; },
    };
    return drop;
  }

  /**
   * The two load boxes side by side: the file box for Mapping, Hardcoded, ESG Hardcoded and Ownership (a whole workbook
   * still works), and the Holdings folder box. The data folder (one folder per month) is folded away under them, open when
   * one is in use.
   */
  function loadBoxes(compact) {
    const list = Scope.source && Scope.source.cached();
    return h('div', {},
      h('div', { class: 'dp-load2' }, dropZone(compact, true), holdingsBox(compact)),
      Scope.source ? h('details', { class: 'dp-more', open: list && list.configured ? true : null },
        h('summary', {}, 'Or a data folder: one folder per month holding every input'), folderPicker()) : null);
  }

  /**
   * The Holdings box: a folder where every input file is one month's Holdings (Sep 2026.xlsx, Oct 2026.csv). Picking it loads
   * the newest month; choosing another month in the list loads it straight away. Compare periods on the AUM overview reads the
   * other months from the same folder, each only when picked. Only the Holdings sheet is taken from its files.
   */
  function holdingsBox(compact) {
    const HS = Scope.source && Scope.source.holdings;
    if (!HS) return null;
    const box = h('div', { class: 'dp-drop dp-hold' + (compact ? ' dp-drop-compact' : '') });
    const load = async (m) => {
      box.classList.add('busy');
      const t = box.querySelector('.dp-hold-status'); if (t) t.textContent = `Reading ${m.name}…`;
      try { const out = await Scope.source.read(m.id); applyRead(out, `${m.label} (Holdings folder)`, { busy: () => {}, idle: () => {} }); }
      catch (e) { UI.toast(`Could not load ${m.name}: ${(e && e.message) || e}`, 'warn'); box.classList.remove('busy'); if (t) t.textContent = ''; }
    };
    const act = (fn, then) => async () => {
      let l; try { l = await fn(); } catch (e) { UI.toast(`The Holdings folder could not be opened: ${(e && e.message) || e}`, 'warn'); return; }
      draw(l); if (then) then(l);
    };
    const loadNewest = () => { const m = HS.latest(); if (m) load(m); };
    const draw = (l) => {
      box.innerHTML = ''; box.classList.remove('busy');
      if (!l) return;
      const loaded = (store.state.sources.Holdings || {}).period, months = (l.months || []).filter((m) => !m.future).reverse().concat((l.months || []).filter((m) => m.future)); // newest first; names read as dates still to come last
      const choose = h('button', { class: 'btn ' + (l.configured ? 'btn-sm' : 'btn-primary' + (compact ? ' btn-sm' : '')), title: 'The folder holding one Holdings file a month', onClick: act(HS.choose, loadNewest) }, ic('folder', 13), l.configured ? 'Change folder' : 'Choose Holdings folder…');
      const text = [];
      let actions = [];
      if (!l.configured) {
        text.push(h('div', { class: 'dp-drop-title' }, 'Holdings, one file a month'),
          h('div', { class: 'dp-drop-sub' }, l.canPick ? `Pick the folder with the monthly Holdings files (Sep 2026.xlsx, Oct 2026.csv, …). Scope loads the newest month and lets you pick another. Compare periods reads the other months from the same folder, only when you pick one.${l.canRemember ? ' Scope remembers the folder in this browser.' : ''}` : 'This browser cannot pick folders: open Scope in Edge or Chrome, or drop a Holdings file in the box beside.'));
        actions = l.canPick ? [choose] : [];
      } else {
        const forget = h('button', { class: 'btn btn-ghost btn-sm', title: 'Stop using this folder', 'aria-label': 'Forget the Holdings folder', onClick: act(HS.forget) }, ic('x', 13));
        const rescan = h('button', { class: 'btn btn-ghost btn-sm', title: 'Look in the folder again (a new month)', 'aria-label': 'Rescan the Holdings folder', onClick: act(() => HS.list(true)) }, ic('refresh-cw', 13));
        text.push(h('div', { class: 'dp-drop-title' }, 'Holdings · ', h('span', { title: l.name }, l.name)));
        if (l.needsPermission) {
          text.push(h('div', { class: 'dp-drop-sub' }, 'The browser asks before Scope reads the folder again (choose "Allow on every visit" to skip this).'));
          actions = [h('button', { class: 'btn btn-primary btn-sm', onClick: act(HS.reconnect) }, ic('refresh-cw', 13), 'Reconnect'), forget];
        } else if (!months.length) {
          text.push(h('div', { class: 'dp-drop-sub' }, l.error || 'No Holdings file in the folder yet.'));
          actions = [rescan, choose, forget];
        } else {
          const here = months.find((m) => m.id === loaded);
          const sel = h('select', { class: 'input dp-folder-select', 'aria-label': 'Holdings month', onChange: (e) => { const m = months.find((x) => x.id === e.target.value); if (m) load(m); } },
            here ? null : h('option', { value: '', selected: true, disabled: true }, 'Pick a month…'),
            months.map((m, i) => h('option', { value: m.id, selected: m.id === loaded ? true : null }, `${m.label}${m.future ? ' (date not clear)' : i === 0 ? ' (newest)' : ''}${m.id === loaded ? ' · loaded' : ''}`)));
          const newest = months[0], line = [];
          if (here) line.push(`Loaded: ${here.label}.`);
          else line.push(loaded !== undefined || store.sheet('Holdings') ? 'The Holdings loaded now is not from this folder.' : 'No Holdings loaded yet.');
          const behind = !here || here.id !== newest.id;
          text.push(h('div', { class: 'dp-drop-sub dp-hold-status' }, line.join(' '), ` ${months.length} month${months.length === 1 ? '' : 's'} in the folder.`));
          if (l.warning) text.push(h('div', { class: 'notice warn', style: { textAlign: 'left' } }, l.warning));
          actions = [h('label', { class: 'small ink2 dp-hold-month' }, 'Month ', sel), behind ? h('button', { class: 'btn btn-primary btn-sm', onClick: () => load(newest) }, ic('download', 13), `Load ${newest.label}`) : null, rescan, choose, forget];
        }
      }
      box.append(h('div', { class: 'dp-drop-icon' }, ic('calendar', compact ? 22 : 30)), h('div', { class: 'dp-drop-text' }, text), h('div', { class: 'dp-drop-actions' }, actions));
    };
    draw(HS.cached() || { configured: false, canPick: true, months: [] });
    HS.list(true).then(draw).catch(() => {}); // looked at again on every visit: a new month shows up
    return box;
  }

  /**
   * Load a period from the data folder: a top-folder select (the quarter), a period select inside it (the month, or the
   * quarter folder's own files) and Load. The folder is picked here in the browser (remembered by Edge and Chrome, so
   * index.html opened as a file is enough), or named in scope.config.json when served by tools/serve.js. With no folder
   * it is one button; the file drop stays as it is.
   */
  function folderPicker() {
    const host = h('div', { class: 'dp-folder' });
    const SRC = Scope.source;
    if (!SRC) return host;
    const draw = (list) => {
      host.innerHTML = '';
      if (!list) return;
      // a folder picked in the browser: choose, reconnect (asked once per session), change, forget
      const act = (fn) => async () => { try { draw(await fn()); } catch (e) { UI.toast(`The data folder could not be opened: ${(e && e.message) || e}`, 'warn'); } };
      const choose = h('button', { class: 'btn btn-sm', title: 'Pick the folder above your period folders (e.g. Quarterly data)', onClick: act(SRC.choose) }, ic('folder', 13), list.configured ? 'Change folder' : 'Choose data folder…');
      const forget = h('button', { class: 'btn btn-ghost btn-sm', title: 'Stop using this folder', 'aria-label': 'Forget the data folder', onClick: act(SRC.forget) }, ic('x', 13));
      if (!list.configured) {
        host.appendChild(list.canPick
          ? h('div', { class: 'dp-folder-row' }, choose, h('span', { class: 'small muted' }, 'Load dated copies of the workbook (one folder per quarter or month) without dropping them: pick the folder above them. ',
            list.canRemember ? 'Scope remembers it in this browser.' : 'This browser reads it until the page closes; Edge and Chrome remember it.', list.error ? ' ' + list.error : ''))
          : h('div', { class: 'small muted' }, ic('folder', 13), ' Load dated copies of the workbook without dropping them: name the folder above your period folders in ',
            h('code', {}, 'scope.config.json'), ' next to index.html, e.g. ', h('code', {}, '{ "dataFolder": "S:/Team/AUM/Quarterly data" }'), '.', list.error ? ' ' + list.error : ''));
        return;
      }
      if (list.needsPermission) {
        host.appendChild(h('div', { class: 'dp-folder-row' },
          h('span', { class: 'dp-folder-label' }, ic('folder', 14), ' ', h('b', {}, list.name)),
          h('button', { class: 'btn btn-primary btn-sm', onClick: act(SRC.reconnect) }, ic('refresh-cw', 13), 'Reconnect'),
          h('span', { class: 'small muted' }, 'The browser asks before Scope reads the folder again (choose "Allow on every visit" to skip this).'), forget));
        return;
      }
      const groups = SRC.groups();
      const current = (store.state.sources.Holdings || {}).period;
      const cur = SRC.find(current) ? current : (groups[0] && groups[0].periods[0] && groups[0].periods[0].id);
      const curTop = cur !== undefined && SRC.find(cur) ? SRC.find(cur).parts[0] || '' : '';
      const sub = h('select', { class: 'input dp-folder-select', 'aria-label': 'Period' });
      const fillSub = (top) => {
        sub.innerHTML = '';
        const g = groups.find((x) => x.top === top);
        for (const p of g ? g.periods : []) sub.appendChild(h('option', { value: p.id, selected: p.id === cur ? true : null }, p.parts.length <= 1 ? `${p.parts[0] || list.name} (folder itself)` : p.parts.slice(1).join(' · ')));
        sub.disabled = !g || g.periods.length < 2 ? true : null;
      };
      const top = h('select', { class: 'input dp-folder-select', 'aria-label': 'Folder', onChange: (e) => fillSub(e.target.value) },
        groups.map((g) => h('option', { value: g.top, selected: g.top === curTop ? true : null }, g.top || list.name)));
      fillSub(curTop);
      const status = h('span', { class: 'small muted' });
      const go = h('button', { class: 'btn btn-primary btn-sm', disabled: groups.length ? null : true, onClick: async () => {
        const id = sub.value;
        go.disabled = true; status.textContent = `Reading ${SRC.label(id)}…`;
        try { const out = await SRC.read(id); applyRead(out, `${SRC.label(id)} (data folder)`, { busy: () => {}, idle: () => {} }); }
        catch (e) { UI.toast(`Could not load ${SRC.label(id)}: ${(e && e.message) || e}`, 'warn'); status.textContent = ''; go.disabled = null; }
      } }, ic('download', 13), 'Load');
      host.appendChild(
        h('div', { class: 'dp-folder-row' },
          h('span', { class: 'dp-folder-label', title: list.folder }, ic('folder', 14), ' ', h('b', {}, list.name)),
          groups.length ? [top, sub, go] : h('span', { class: 'small muted' }, list.error || 'No folder in it holds a workbook (.xlsx, .xlsm) or sheet CSVs yet.'),
          h('button', { class: 'btn btn-ghost btn-sm', title: 'Look in the data folder again (new periods)', 'aria-label': 'Rescan the data folder', onClick: async () => draw(await SRC.periods(true)) }, ic('refresh-cw', 13)),
          list.local ? [choose, forget] : null,
          status));
      if (current !== undefined && SRC.find(current)) host.appendChild(h('div', { class: 'small muted' }, `Loaded now: ${SRC.label(current)}. The file drop below still works for any other workbook.`));
      host.appendChild(layoutPicker(list));
    };
    if (SRC.cached()) draw(SRC.cached());
    SRC.periods(true).then(draw); // asked again on every visit: a new period folder, or a data folder just set, shows up
    return host;
  }

  /**
   * How the data folder is laid out (shared with the team): one folder per month holding every input (the default), or each
   * input from its own place: Holdings from a folder where every file is one month (or one file), Mapping, Hardcoded, ESG
   * Hardcoded and Ownership each from a file chosen here (a workbook may serve several). js/core/source.js turns the choice into
   * the months offered by Load and Compare periods.
   */
  function layoutPicker(list) {
    const SRC = Scope.source, L = SRC.layout(), folders = SRC.folders();
    const pick = (split) => store.setSetting('dataLayout', split ? (SRC.layout() || SRC.guessLayout()) : null);
    const radio = (on, label, hint, split) => h('label', { class: 'dp-layout-opt' }, h('input', { type: 'radio', name: 'dp-layout', checked: on ? true : null, onChange: () => pick(split) }), ' ', h('b', {}, label), h('span', { class: 'small muted' }, ' ' + hint));
    const box = h('div', { class: 'dp-layout' }, h('div', { class: 'dp-layout-head' }, 'How the folder is laid out'),
      radio(!L, 'One folder per month', 'each month\'s folder holds every input (Quarterly data/Q2 2026/May/…)', false),
      radio(!!L, 'Each input in its own place', 'Holdings files in one folder, one file per month; Mapping, Hardcoded and ESG each in a file of their own', true));
    if (!L) return box;
    const fileOpts = (cur) => folders.map((f) => h('optgroup', { label: SRC.folderLabel(f.id) }, f.files.map((x) => {
      const v = JSON.stringify({ folder: f.id, file: x.name });
      return h('option', { value: v, selected: cur === v ? true : null }, x.name);
    })));
    const set = (sh, v) => { const next = JSON.parse(JSON.stringify(SRC.layout() || { mode: 'split', sheets: {} })); if (v) next.sheets[sh] = JSON.parse(v); else delete next.sheets[sh]; store.setSetting('dataLayout', next); };
    const rows = SRC.LAYOUT_SHEETS.map((sh) => {
      const c = L.sheets[sh], cur = c ? JSON.stringify(c.file ? { folder: c.folder || '', file: c.file } : { folder: c.folder || '' }) : '';
      const sel = h('select', { class: 'input dp-layout-select', 'aria-label': `Where ${sh} comes from`, onChange: (e) => set(sh, e.target.value) },
        h('option', { value: '', selected: cur ? null : true }, sh === 'Holdings' ? 'Choose…' : sh === 'Ownership' ? 'Not from the folder (optional)' : 'Not from the folder (keep what is loaded)'),
        sh === 'Holdings' ? h('optgroup', { label: 'A folder: each file in it is one month' }, folders.map((f) => { const v = JSON.stringify({ folder: f.id }); return h('option', { value: v, selected: cur === v ? true : null }, `${SRC.folderLabel(f.id)} (${f.files.length} file${f.files.length === 1 ? '' : 's'})`); })) : null,
        sh === 'Holdings' ? h('optgroup', { label: 'One file (the same every month)' }) : null, fileOpts(cur));
      let note = '';
      if (sh === 'Holdings' && list && list.split) note = list.periods.length ? `${list.periods.length} month${list.periods.length === 1 ? '' : 's'}: ${list.periods.map((p) => p.label).slice(-4).join(', ')}${list.periods.length > 4 ? ' …' : ''}` : (list.error || '');
      return h('tr', {}, h('th', {}, sh), h('td', {}, sel), h('td', { class: 'small muted' }, note));
    });
    box.append(h('table', { class: 'tbl dp-layout-tbl' }, h('tbody', {}, rows)),
      h('div', { class: 'small muted' }, 'A new month\'s Holdings file only adds a month to the pickers; the refresh notice comes only when a file you have loaded changes. Saved with the team\'s data when you use a shared folder.'));
    return box;
  }

  /** The drop zone with the reset, clear and download actions. */
  function loadSection() {
    const demo = global.SCOPE_DEMO;
    const drop = loadBoxes(false);
    const anyLoaded = allSheets().some((n) => store.sheet(n));
    return UI.section({
      title: 'Load the input sheets', subtitle: 'Mapping, Hardcoded, ESG Hardcoded and the optional Ownership sheet from their files; Holdings from its folder, one file a month',
      actions: [
        h('button', { class: 'btn btn-sm', title: 'Forget the loaded sheets and use the synthetic demo workbook', onClick: () => { state.lastLoad = null; Scope.app.resetToDemo(); } }, ic('refresh-cw'), 'Reset to demo'),
        anyLoaded ? h('button', { class: 'btn btn-sm btn-danger', title: 'Remove every sheet, to build up a workbook sheet by sheet', onClick: clearSheets }, ic('x'), 'Clear all sheets') : null,
      ],
      body: h('div', {}, drop, h('div', { class: 'dp-downloads' },
        h('button', { class: 'btn btn-sm', disabled: !(demo && demo.sheets), onClick: () => downloadWorkbook(demo.sheets, 'Scope-demo-workbook.xlsx') }, ic('download'), 'Download demo workbook (.xlsx)'),
        h('button', { class: 'btn btn-sm', disabled: !anyLoaded, onClick: downloadWorkingWorkbook }, ic('download'), 'Download working workbook (.xlsx)'),
        h('span', { class: 'small muted' }, `The demo workbook shows the expected layout of every sheet, including ${settingsName()} (synthetic data).`))),
    });
  }

  /**
   * Read dropped or chosen files (a workbook, or CSVs named after their sheets) and load the sheets found, including the
   * optional Ownership sheet. Sheets not supplied are kept, so CSVs can arrive one at a time; the summary and any
   * reader warnings stay on the page until dismissed.
   */
  async function loadFiles(files, ui) {
    if (!files.length) return;
    const read = IN('readFiles');
    if (!read) { UI.toast('The workbook reader is not available in this copy of Scope', 'warn'); return; }
    const names = files.map((f) => f.name), from = names.length === 1 ? names[0] : plural(names.length, 'file');
    ui.busy(`Reading ${names.join(', ')}…`);
    await new Promise((r) => setTimeout(r, 30)); // let the busy state paint before a large workbook is parsed
    let out;
    try { out = await read(files); }
    catch (e) { ui.idle(); UI.toast(`Could not read ${from}: ${(e && e.message) || e}`, 'warn'); return; }
    applyRead(out, from, ui);
  }

  /** Load the sheets one read found (files dropped, or a period of the data folder): from names where they came from. */
  function applyRead(out, from, ui) {
    const found = allSheets().concat([legacyName()], store.REFERENCE_SHEETS || []).filter((n) => out && out.sheets && out.sheets[n]); // an older Scope Settings tab comes too, and the workbook's Output and Calculations tabs (kept only for Check my data)
    const warnings = ((out && out.warnings) || []).slice();
    if (!found.length) {
      ui.idle();
      state.lastLoad = { at: new Date().toISOString(), from: `from ${from}`, sheets: [], warnings: warnings.length ? warnings : [`No sheet called Holdings, Mapping, Hardcoded, ESG Hardcoded or ${settingsName()} was found.`] };
      Scope.app.render(true);
      UI.toast(`No input sheet found in ${from}`, 'warn');
      return;
    }
    if (!confirmSettingsOverDemo(found)) { ui.idle(); return; }
    const before = demoSheetsKept(found);
    const used = U.uniq(found.map((n) => (out.sources && out.sources[n] && out.sources[n].file) || '').filter(Boolean)); // the files that supplied sheets
    const usedText = used.length ? used.join(', ') + (out.period !== undefined && Scope.source ? ` (${Scope.source.label(out.period)})` : '') : from;
    const sheets = {}, sources = {};
    for (const n of found) { sheets[n] = out.sheets[n]; if (out.sources && out.sources[n]) sources[n] = out.sources[n]; }
    state.lastLoad = { at: new Date().toISOString(), from: `from ${usedText}`, sheets: found, warnings: warnings.slice() };
    store.setSheets(sheets, sources, { merge: true });
    if (found.includes(settingsName()) && !store.sheet(settingsName())) warnings.push(`The ${settingsName()} sheet was read but this copy of Scope cannot keep it; its settings do not apply.`);
    const all = warnings.concat(afterLoadWarnings(before));
    if (all.length !== state.lastLoad.warnings.length) { state.lastLoad.warnings = all; Scope.app.render(true); }
    summaryToast(found, usedText, state.lastLoad.warnings.length);
  }

  // the change notice's Refresh (js/core/source.js) loads the period again exactly as Load does
  if (Scope.source) Scope.source.onApply = (out, from) => applyRead(out, from, { busy: () => {}, idle: () => {} });

  /** Toast summarising a load: sheets read, positions valued, and the errors and warnings the calculation raised. */
  function summaryToast(sheets, from, nNotes) {
    let r = null;
    try { r = Scope.app && Scope.app.safeResult ? Scope.app.safeResult() : store.result(); } catch (e) { r = null; }
    const parts = [`${sheets.join(', ')} loaded from ${from}`];
    if (r && r.stats) parts.push(`${F.int(r.stats.included)} positions valued`, `${plural(r.issueCounts.error || 0, 'error')}, ${plural(r.issueCounts.warn || 0, 'warning')}`);
    if (nNotes) parts.push(plural(nNotes, 'note') + ' on the Data page');
    UI.toast(parts.join(' · '), nNotes || (r && r.issueCounts && r.issueCounts.error) ? 'warn' : '');
  }

  /** Remove every loaded sheet (after confirmation), so a workbook can be built up sheet by sheet. */
  function clearSheets() {
    if (!global.confirm(`Remove every sheet (the four input sheets and ${settingsName()}) from this browser? The demo stays available through Reset to demo.`)) return;
    state.lastLoad = null;
    store.setSheets({}, {}, { merge: false });
    if (store.clearSavedSheets) store.clearSavedSheets();
    UI.toast('All sheets cleared');
  }

  /** One input sheet: status, source, size, header row, required columns, issues, and the Paste / Download CSV actions. */
  function sheetCard(name, res, D) {
    const g = store.sheet(name), src = store.state.sources[name], d = (D.sheets || {})[name] || {};
    const loaded = !!(g && g.rows && g.rows.length), size = gridSize(g);
    const pairs = [['Source', loaded ? sourceText(src) : 'Not loaded'], ['Size', loaded ? `${F.int(size.rows)} rows × ${F.int(size.cols)} columns` : '–']];
    if (name === 'Mapping') {
      const tables = Object.values(D.tables || {}), ok = tables.filter((t) => t.rows > 0).length;
      pairs.push(['Tables', !loaded || !res ? '–' : h('a', { href: Scope.href('data', 'mapping') }, ok === 6 ? '6 of 6 found' : UI.badge(`${ok} of 6 found`, 'warn'))]);
    } else {
      pairs.push(['Header row', !loaded || !res ? '–' : d.headerRow ? `row ${d.headerRow}, data from row ${d.dataStart}` : UI.badge('not found', 'error')]);
      if (loaded && d.headerRow) {
        const req = (D.roles || []).filter((r) => r.sheet === name && r.required), miss = req.filter((r) => !r.letter).length;
        pairs.push(['Required columns', h('a', { href: Scope.href('data', 'columns', name) }, miss ? UI.badge(`${miss} of ${req.length} missing`, 'error') : `${req.length} of ${req.length} found`)]);
      }
    }
    if (loaded && res) {
      const iss = (res.issues || []).filter((i) => i.table === name), ne = iss.filter((i) => i.severity === 'error').length, nw = iss.filter((i) => i.severity === 'warn').length;
      pairs.push(['Issues', iss.length ? h('a', { href: Scope.href('data', 'issues'), onClick: () => { state.issueSheet = name; state.sev = 'all'; } }, `${plural(ne, 'error')}, ${plural(nw, 'warning')}, ${iss.length - ne - nw} info`) : 'none']);
    }
    if (loaded && src && src.loadedAt) pairs.push(['Loaded', when(src.loadedAt)]);
    return UI.section({
      class: 'dp-sheet' + (loaded ? '' : ' dp-missing'), title: name, subtitle: SHEET_INFO[name].short,
      actions: [UI.badge(loaded ? 'loaded' : 'missing', loaded ? 'ok' : 'error')],
      body: h('div', {}, UI.dl(pairs), h('div', { class: 'dp-sheet-actions' },
        h('button', { class: 'btn btn-sm', onClick: () => pasteModal(name) }, ic('clipboard'), 'Paste'),
        h('button', { class: 'btn btn-sm', disabled: !loaded, onClick: () => downloadCsv(name) }, ic('download'), 'Download CSV'))),
    });
  }

  /** Paste dialog for one sheet: Excel clipboard text (or CSV) placed at a start cell, then loaded as that sheet. */
  function pasteModal(name) {
    const ta = h('textarea', { class: 'input dp-paste', placeholder: `Paste the ${name} sheet here (Ctrl+V, or Cmd+V on a Mac)`, spellcheck: 'false', wrap: 'off', 'aria-label': `${name} cells` });
    const origin = h('input', { class: 'input dp-origin', value: 'A1', maxlength: '8', 'aria-label': 'Pasted range starts at cell' });
    const info = h('span', { class: 'small muted' }, 'Nothing pasted yet');
    /** Line count and format of the pasted text. */
    const count = () => {
      const t = ta.value;
      if (!t) { info.textContent = 'Nothing pasted yet'; return; }
      const lines = t.split(/\r\n|\r|\n/), cells = lines[0].split('\t').length;
      info.textContent = `${F.int(lines.length)} lines${cells > 1 ? `, ${cells} tab-separated cells in the first line (copied from Excel)` : ''}`;
    };
    ta.addEventListener('input', U.debounce(count, 200));
    /** Fill the box from the clipboard where the browser allows it. */
    const readClipboard = async () => {
      try {
        if (!navigator.clipboard || !navigator.clipboard.readText) throw new Error('unavailable');
        ta.value = await navigator.clipboard.readText(); count();
      } catch (e) { UI.toast('The browser did not allow reading the clipboard: click in the box and press Ctrl+V (Cmd+V on a Mac)', 'warn'); ta.focus(); }
    };
    /** Parse the text at the start cell and load it as this sheet (other sheets are kept). */
    const apply = () => {
      const parse = IN('parseText');
      if (!parse) { UI.toast('The paste reader is not available in this copy of Scope', 'warn'); return; }
      if (!ta.value.trim()) { UI.toast('Nothing to load: paste the copied cells first', 'warn'); ta.focus(); return; }
      const start = (origin.value || '').trim().toUpperCase() || 'A1';
      let grid;
      try { grid = parse(ta.value, { origin: start, name }); }
      catch (e) { UI.toast(String((e && e.message) || e), 'warn'); origin.focus(); return; }
      const size = gridSize(grid);
      if (!size.rows) { UI.toast('The pasted text holds no cells', 'warn'); return; }
      if (!confirmSettingsOverDemo([name])) return;
      const before = demoSheetsKept([name]);
      state.lastLoad = { at: new Date().toISOString(), from: `(pasted at ${start})`, sheets: [name], warnings: [] };
      m.close();
      store.setSheets({ [name]: { name, rows: grid.rows } }, { [name]: { kind: 'paste', origin: start } }, { merge: true });
      const notes = afterLoadWarnings(before);
      if (notes.length) { state.lastLoad.warnings = notes; Scope.app.render(true); }
      UI.toast(`${name} pasted: ${F.int(size.rows)} rows × ${F.int(size.cols)} columns`, notes.length ? 'warn' : '');
    };
    const m = UI.modal({
      title: `Paste ${name}`, wide: true,
      body: h('div', {},
        h('p', { class: 'small' }, `In Excel, open the ${name} sheet, select every cell (Ctrl+A, or the corner button above row 1), copy, then paste below. ${name === settingsName() ? 'Names are read down column A from A2 and across row 1 from B1' : 'Headers are found by name'}; the start cell keeps cell references such as ${name}!B4 identical to the workbook.`),
        h('div', { class: 'dp-field-row' }, h('label', { class: 'strong' }, 'Pasted range starts at cell'), origin, h('span', { class: 'small muted' }, 'A1 when the whole sheet was copied')),
        ta, h('div', { class: 'dp-paste-foot' }, info)),
      actions: [
        h('button', { class: 'btn', onClick: readClipboard }, ic('clipboard'), 'Paste from clipboard'), h('span', { class: 'dp-spacer' }),
        h('button', { class: 'btn', onClick: () => m.close() }, 'Cancel'),
        h('button', { class: 'btn btn-primary', onClick: apply }, ic('check'), `Load as ${name}`),
      ],
    });
    setTimeout(() => ta.focus(), 0);
  }

  /** Download one loaded sheet as CSV (UTF-8 with a byte-order mark, so Excel keeps accents and currency signs). */
  function downloadCsv(name) {
    const g = store.sheet(name), toCsv = IN('gridToCsv');
    if (!g) return;
    if (!toCsv) { UI.toast('The CSV writer is not available in this copy of Scope', 'warn'); return; }
    UI.downloadText(`${name}.csv`, '\ufeff' + toCsv(g), 'text/csv;charset=utf-8');
  }

  /** Download sheets ({ name: grid }) as one .xlsx workbook, tabs in the canonical order (the settings sheet last). */
  function downloadWorkbook(sheets, filename) {
    const write = IN('writeXlsx'), save = IN('downloadBytes');
    if (!write || !save) { UI.toast('The workbook writer is not available in this copy of Scope', 'warn'); return; }
    const ordered = {};
    for (const n of allSheets()) if (sheets && sheets[n] && sheets[n].rows) ordered[n] = { name: n, rows: sheets[n].rows };
    if (!Object.keys(ordered).length) { UI.toast('No sheets to download', 'warn'); return; }
    try { save(filename, write(ordered)); }
    catch (e) { UI.toast(`Could not write the workbook: ${(e && e.message) || e}`, 'warn'); }
  }

  /** Short guide: how to bring the four sheets in, what each must contain, and that nothing leaves the browser. */
  function howSection() {
    return UI.section({ class: 'dp-how', title: 'How it works', body: h('div', {},
      h('ol', {},
        h('li', {}, h('b', {}, 'Bring in the four sheets. '), 'Drop the whole AUM workbook, or copy each sheet in Excel (select all, copy) and use Paste on its card. CSV files named after their sheet work too.'),
        h('li', {}, h('b', {}, 'Columns are found by name. '), 'Headers are matched by name, not position, so columns can move or be added. The Columns tab shows what each name resolved to and lets you choose another column.'),
        h('li', {}, h('b', {}, 'Settings travel with the workbook. '), `An optional fifth sheet, ${settingsName()}, is one grid of who owns what share of whom: the ${attrLabel(currentRes())} row is its ownership of each investor column, an investor's own row is its "incl. part in funds" view, any other row (a region) is a view of its own. Download it pre-filled on the `, h('a', { href: Scope.href('data', 'setup') }, 'Setup'), ' tab, adjust it in Excel and keep it in the workbook.'),
        h('li', {}, h('b', {}, 'Month after month. '), 'Drop just the new Holdings sheet: the other sheets, the rows you added to Mapping and the settings stay. Download the working workbook whenever you want the file itself.'),
        h('li', {}, h('b', {}, 'Check the result. '), 'The Checks tab compares the workbook\'s own formula columns with this calculation; the Issues tab lists anything that could not be read.'),
        h('li', {}, h('b', {}, 'Nothing leaves the browser. '), 'Files are read on this computer and kept in this browser until you reset to the demo; when you use a shared folder (Shared folder page), Save keeps one copy there for the team.')),
      h('div', { class: 'dp-need-title' }, 'What each sheet must contain'),
      h('dl', { class: 'dl dp-need' }, SHEETS.map((n) => [h('dt', {}, n), h('dd', {}, SHEET_INFO[n].need)]),
        h('dt', {}, `${settingsName()} (optional)`), h('dd', {}, 'One grid: the names down column A from A2 and across row 1 from B1; each cell the share the row owns of the column (1, 0.45, 45% or 9/20; blank = 0). Download it pre-filled on the Setup tab.'))) });
  }

  /** What the calculation made of the loaded sheets: dataset, reporting date, positions, assets, issues and checks. */
  function datasetSection(res) {
    if (!res) return UI.section({ title: 'Dataset', body: UI.empty('Nothing loaded yet. Drop the workbook above, or use Reset to demo.') });
    const base = res.base || res, s = base.stats || {}, counts = res.issueCounts || {}, checks = diag(res).checks || [];
    const label = store.state.datasetLabel || 'Dataset', synthetic = /synthetic/i.test(label), nOv = countOverrides();
    return UI.section({ title: 'Dataset', subtitle: 'what the calculation made of the loaded sheets', body: UI.dl([
      ['Dataset', h('span', {}, UI.badge(label, synthetic ? 'synthetic' : 'primary'), synthetic ? h('span', { class: 'small muted' }, ' no real investors, assets or amounts') : null)],
      ['Reporting date', res.reportingDate ? `${F.date(res.reportingDate)}${res.quarter ? ' (' + res.quarter + ')' : ''}` : '–'],
      ['Holdings', `${F.int(s.holdingsRows)} rows read, ${F.int(s.positions)} positions, ${F.int(s.included)} valued, ${F.int(s.excluded)} excluded`],
      ['Assets', `${F.int(s.assetsMapped)} mapped, ${F.int(s.assetsActive)} with exposure, ${F.int(s.assetsSelected)} in ${base.platform ? base.platform.label : 'the view'}`],
      ['Issues', h('a', { href: Scope.href('data', 'issues') }, `${plural(counts.error || 0, 'error')}, ${plural(counts.warn || 0, 'warning')}, ${counts.info || 0} info`)],
      ['Workbook checks', checks.length ? h('a', { href: Scope.href('data', 'checks') }, checkSummaryText(checks)) : 'no formula columns to compare'],
      ['Settings', h('a', { href: Scope.href('data', 'setup') }, `${settingsSourceText(res)}${nOv ? `, ${nOv} changed here` : ''}`)],
      ['Calculation time', U.isNum(res.computeMs) ? `${res.computeMs.toFixed(0)} ms` : '–'],
    ]) });
  }

  // =====================================================================================================================
  // Columns
  // =====================================================================================================================
  /** The column a role resolves to without an override (the calculation's order: row-2 name, row-3 header, pattern). */
  function autoColumn(sheet, role, cols) {
    const def = ((calc().ROLES || {})[sheet] || {})[role];
    if (!def) return null;
    const n = calc().norm || ((s) => String(s === null || s === undefined ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''));
    const byOut = () => { for (const o of def.out || []) { const c = cols.find((x) => x.output && n(x.output) === n(o)); if (c) return c; } return null; };
    const byHdr = () => { for (const hd of def.hdr || []) { const c = cols.find((x) => n(x.header) === n(hd)); if (c) return c; } return null; };
    const first = def.hdrFirst ? byHdr() || byOut() : byOut() || byHdr(); if (first) return first; // key roles: the header before the output name, as the calculation resolves them
    for (const re of def.re || []) { const c = cols.find((x) => re.test(n(x.header))); if (c) return c; }
    return null;
  }

  /** Columns tab: per sheet, the column each calculation role reads (with a choice per browser), then every column. */
  function columnsTab(el, res, params) {
    const D = diag(res), sheet = KEYED.includes(params[1]) ? params[1] : 'Holdings';
    el.appendChild(h('div', { class: 'chips dp-subnav' }, KEYED.map((n) => {
      const miss = (D.roles || []).filter((r) => r.sheet === n && r.required && !r.letter).length;
      return UI.chip(miss ? `${n} (${miss} missing)` : n, n === sheet, () => Scope.navigate('data', 'columns', n));
    })));
    const d = (D.sheets || {})[sheet];
    if (!res || !d || !d.present) { el.appendChild(missingNotice(sheet)); return; }
    if (!d.columns) {
      el.appendChild(h('div', { class: 'notice error' }, h('b', {}, `Header row not found in ${sheet}. `), `The calculation looks in the first 15 rows for the row holding headers such as ${SHEET_INFO[sheet].hint}. Check that the sheet was pasted at cell A1, or paste it again on the `, h('a', { href: Scope.href('data', 'inputs') }, 'Inputs'), ' tab.'));
      return;
    }
    const cols = d.columns, hr = d.headerRow, saved = overrides().roles || {};
    const freq = new Map();
    cols.forEach((c) => freq.set(c.header, (freq.get(c.header) || 0) + 1));
    const valueOf = (c) => (freq.get(c.header) > 1 ? c.letter : c.header); // a repeated header is chosen by its letter
    const rows = (D.roles || []).filter((r) => r.sheet === sheet).map((r) => {
      const id = `${sheet}.${r.role}`, sv = saved[id];
      return Object.assign({}, r, { id, saved: sv, manual: r.via === 'override', stale: !!sv && r.via !== 'override', auto: autoColumn(sheet, r.role, cols) });
    });
    const nManual = rows.filter((r) => r.manual || r.stale).length;
    const reqMissing = rows.filter((r) => r.required && !r.letter).length;
    if (reqMissing) el.appendChild(h('div', { class: 'notice error' }, h('b', {}, `${plural(reqMissing, 'required column')} not found in ${sheet}. `), 'Choose the column in the table below; the choice is saved in this browser.'));
    el.appendChild(UI.section({
      title: `Column roles · ${sheet}`,
      subtitle: `Header row ${hr}, data from row ${d.dataStart}, ${cols.length} columns. Each role is matched by its output name in row ${hr - 1} first, then by its header in row ${hr}.`,
      actions: nManual ? [h('button', { class: 'btn btn-sm', onClick: () => resetSheetRoles(sheet) }, ic('refresh-cw'), 'All back to automatic')] : null,
      body: UI.table({ rows, compact: true, filter: false, pageSize: 500, columns: [
        { key: 'label', label: 'Role', render: (r) => h('div', {}, h('div', { class: 'strong' }, r.label), h('code', { class: 'dp-key' }, r.role)) },
        { key: 'required', label: 'Required', sortValue: (r) => (r.required ? 0 : 1), render: (r) => (r.required ? UI.badge('required', r.letter ? 'info' : 'error') : h('span', { class: 'dim' }, 'optional')) },
        { key: 'letter', label: 'Column', sortValue: (r) => (r.letter ? colIndex(r.letter) : 1e9), render: (r) => (r.letter ? colCell(r, hr) : h('div', {}, UI.badge('not found', r.required ? 'error' : 'muted'), h('div', { class: 'small muted dp-wrap' }, `looked for ${U.uniq(r.candidates || []).join(', ') || 'a pattern'}`))) },
        { key: 'via', label: 'Found by', render: (r) => (r.manual ? UI.badge('manual', 'manual', 'chosen on this page (saved in this browser)') : h('span', {}, r.via || '–', r.stale ? [' ', UI.badge(`saved choice "${r.saved}" not in this sheet`, 'warn')] : null)) },
        { key: 'id', label: 'Choose column', render: (r) => roleSelect(r, cols, valueOf) },
      ] }),
    }));
    const used = new Map();
    rows.forEach((r) => { if (r.letter) used.set(r.letter, (used.get(r.letter) || []).concat(r.label)); });
    const colRows = cols.map((c) => ({ letter: c.letter, index: c.index, output: c.output, header: c.header, used: (used.get(c.letter) || []).join(', ') }));
    el.appendChild(UI.section({ title: `All columns · ${sheet}`, subtitle: `every non-blank header in row ${hr}, with the output name above it and the roles that read it`,
      body: UI.table({ rows: colRows, compact: true, pageSize: 1000, filterPlaceholder: 'Search columns…', exportName: `${sheet} columns.csv`, columns: [
        { key: 'letter', label: 'Column', sortValue: (r) => r.index, render: (r) => h('span', { class: 'dp-letter' }, r.letter) },
        { key: 'output', label: `Row ${hr - 1} (output name)`, format: (v) => v || '' },
        { key: 'header', label: `Row ${hr} (header)`, class: 'strong' },
        { key: 'used', label: 'Read by the calculation as', class: 'wrap' },
      ] }) }));
  }

  /** A resolved column: letter, header, and the row-2 output name when it differs. */
  function colCell(r, hr) {
    const n = calc().norm || ((s) => String(s || '').toLowerCase());
    return h('span', { class: 'dp-col' }, h('span', { class: 'dp-letter' }, r.letter), ' ', r.header || '',
      r.output && n(r.output) !== n(r.header) ? h('span', { class: 'muted small' }, ` (row ${hr - 1}: ${r.output})`) : null);
  }

  /** Column picker for one role: Automatic (the name match) or any header of the sheet; manual choices get a reset. */
  function roleSelect(r, cols, valueOf) {
    const current = r.manual ? cols.find((c) => c.letter === r.letter) : null;
    const sel = h('select', { class: 'input dp-select', 'aria-label': `Column for ${r.label}`, onChange: (e) => chooseRole(r, e.target.value) },
      h('option', { value: '', selected: !current }, r.auto ? `Automatic: ${r.auto.letter}, ${r.auto.header}` : 'Automatic: not found'),
      cols.map((c) => h('option', { value: valueOf(c), selected: !!current && c.letter === current.letter }, `${c.letter}   ${c.header}${c.output && c.output !== c.header ? ' (' + c.output + ')' : ''}`)));
    return h('div', { class: 'dp-pick' }, sel, r.manual || r.stale ? h('button', { class: 'btn btn-sm btn-ghost', title: 'Back to automatic', onClick: () => chooseRole(r, '') }, ic('refresh-cw'), 'Reset') : null);
  }

  /** Save or remove a column choice; choosing the automatic column removes the override. */
  function chooseRole(r, value) {
    const isAuto = !value || (r.auto && (value === r.auto.header || value === r.auto.letter));
    store.setOverride('roles', r.id, isAuto ? null : value);
    UI.toast(isAuto ? `${r.label}: automatic` : `${r.label}: reads ${value}`);
  }

  /** Remove every column choice of one sheet in a single update. */
  function resetSheetRoles(sheet) {
    const ov = JSON.parse(JSON.stringify(overrides()));
    for (const k of Object.keys(ov.roles || {})) if (k.slice(0, k.lastIndexOf('.')) === sheet) delete ov.roles[k];
    store.setSetting('calcOverrides', ov);
    UI.toast(`${sheet}: every role back to automatic`);
  }

  // =====================================================================================================================
  // Mapping
  // =====================================================================================================================
  /** Mapping tab: where each of the six tables was found, each expandable to a preview of its first rows. */
  function mappingTab(el, res) {
    const D = diag(res), g = store.sheet('Mapping');
    if (!g) { el.appendChild(missingNotice('Mapping')); return; }
    if (!res) { el.appendChild(noData()); return; }
    if (res.fatal && store.sheet('Holdings')) el.appendChild(h('div', { class: 'notice' }, h('b', {}, 'Holdings cannot be valued. '), 'Required Holdings columns are chosen on the ', h('a', { href: Scope.href('data', 'columns', 'Holdings') }, 'Columns'), ' tab.'));
    const tables = D.tables || {};
    const keys = Object.keys(TABLE_INFO).filter((k) => tables[k]).concat(Object.keys(tables).filter((k) => !TABLE_INFO[k]));
    const tbody = h('tbody');
    for (const key of keys) {
      const t = tables[key], info = TABLE_INFO[key] || [t.title, ''], open = state.open.has(key);
      const holder = h('td', { colspan: '8' }, open ? previewGrid(g, t) : null);
      const detail = h('tr', { class: 'dp-preview-row' + (open ? '' : ' hidden') }, holder);
      const btn = h('button', { class: 'btn btn-sm btn-ghost dp-toggle' + (open ? ' dp-open' : ''), 'aria-expanded': String(open), title: 'Preview the first 20 rows',
        onClick: () => {
          const now = !state.open.has(key);
          if (now) state.open.add(key); else state.open.delete(key);
          btn.classList.toggle('dp-open', now); btn.setAttribute('aria-expanded', String(now)); detail.classList.toggle('hidden', !now);
          if (now && !holder.firstChild) holder.appendChild(previewGrid(g, t));
        } }, ic('chevron-down'));
      const cols = Object.entries(t.columns || {});
      tbody.append(h('tr', {},
        h('td', {}, btn),
        h('td', {}, h('div', { class: 'strong' }, t.title || info[0]), h('div', { class: 'small muted dp-wrap' }, info[1])),
        h('td', {}, /by position/.test(t.foundBy) ? UI.badge('columns by position', 'warn', 'none of the headers was recognised: columns taken in the workbook\'s order') : t.foundBy === 'title' ? UI.badge('title', 'ok', 'found by its title') : UI.badge('default column', 'warn', 'title not found: read at the workbook\'s usual column')),
        h('td', { class: 'mono' }, t.titleCell || '–'),
        h('td', { class: 'num' }, t.headerRow ? String(t.headerRow) : '–'),
        h('td', {}, cols.length ? h('div', { class: 'dp-cols-list' }, cols.map(([k, l]) => h('span', { title: t.samples && t.samples[k] && t.samples[k].length ? 'e.g. ' + t.samples[k].join(', ') : null }, h('span', { class: 'dp-letter' }, l), ' ', COL_LABEL[k] || k))) : UI.badge('no headers found', 'error'),
          t.headersSeen && t.headersSeen.length ? h('div', { class: 'small muted dp-wrap' }, 'headers in the sheet: ', t.headersSeen.join(', ')) : null),
        h('td', { class: 'num' }, t.rows ? F.int(t.rows) : UI.badge('empty', 'warn')),
        h('td', { class: 'mono' }, t.range || '–')), detail);
    }
    const head = h('thead', {}, h('tr', {}, ['', 'Table', 'Found by', 'Title cell', 'Header row', 'Columns', 'Rows', 'Range'].map((l, i) => h('th', { class: i === 4 || i === 6 ? 'num' : '' }, l))));
    el.appendChild(UI.section({ title: 'Mapping tables', subtitle: 'six tables side by side, each found by its title in row 2 with headers on the next row; a table whose title is missing is read at the workbook\'s usual column',
      body: keys.length ? h('div', { class: 'tbl-scroll' }, h('table', { class: 'tbl dp-maptable' }, head, tbody)) : UI.empty('No Mapping table was found') }));
    const fc = D.fundCheck || [];
    if (fc.length) el.appendChild(UI.section({ title: 'Fund Check', subtitle: 'each fund in the Fund Check table should be an investor column of Funding Name', body: UI.table({ rows: fc, compact: true, filter: false, columns: [
      { key: 'row', label: 'Row', align: 'right' }, { key: 'mapping', label: 'Mapping' }, { key: 'holdings', label: 'Holdings' },
      { key: 'known', label: 'Investor column', render: (r) => (r.known ? UI.badge('found', 'ok') : r.holdings ? UI.badge('not found', 'warn') : h('span', { class: 'dim' }, '–')) }] }) }));
  }

  /** First rows of one Mapping table as a small grid with Excel row numbers and column letters (header row first). */
  function previewGrid(g, t) {
    const idx = Object.values(t.columns || {}).map(colIndex).filter((i) => i >= 0);
    if (!idx.length) return UI.empty('None of this table\'s headers were found, so there is nothing to preview.');
    const tc = colIndex(String(t.titleCell || '').replace(/\d+$/, ''));
    const c0 = Math.min.apply(null, tc >= 0 ? idx.concat([tc]) : idx), c1 = Math.max.apply(null, idx);
    const r0 = Math.max(0, (t.headerRow || 1) - 1), r1 = Math.min(g.rows.length - 1, r0 + 20), cs = range(c0, c1);
    const head = h('tr', {}, h('th', { class: 'dp-rownum' }), cs.map((c) => h('th', {}, colName(c))));
    const body = range(r0, r1).map((r) => h('tr', { class: r === r0 ? 'dp-hdr' : '' }, h('td', { class: 'dp-rownum' }, String(r + 1)),
      cs.map((c) => { const v = cellText(r === r0 ? (g.rows[r] || [])[c] : U.cellDate((g.rows[r0] || [])[c], (g.rows[r] || [])[c])); return h('td', { title: v.length > 24 ? v : null }, v); })));
    return h('div', {}, h('div', { class: 'small muted dp-preview-cap' }, `Rows ${r0 + 1} to ${r1 + 1} of the Mapping sheet; the table spans ${t.range || 'an unknown range'}.`),
      h('div', { class: 'dp-preview' }, h('table', { class: 'tbl' }, h('thead', {}, head), h('tbody', {}, body))));
  }

  // =====================================================================================================================
  // Views & investors
  // =====================================================================================================================
  /** A view's definition changed here, else the calculation file's (CONFIG.views); undefined for neither. */
  function viewDef(name) {
    const ov = overrides().views || {};
    return ov[name] !== undefined ? ov[name] : (cfg().views || {})[name];
  }
  /** How a view is defined: '*' (all investors), 'group' (group weights), 'list', 'column' (an investor column) or null. */
  function viewMode(v) {
    if (v.def === '*' || v.def === 'group' || v.def === 'list' || v.def === 'column') return v.def; // reported by the calculation
    if (v.kind === 'override' || v.kind === 'settings') { const def = viewDef(v.view); if (def === '*' || def === 'group') return def; if (Array.isArray(def)) return 'list'; }
    if (v.kind === 'investor column') return 'column';
    return v.kind === 'undefined' ? null : (v.composition || []).length ? 'list' : null;
  }
  /** A view's composition as text: "all investors", "group weights" or "Investor 1 × 1 + Investor 7 × 0.35". */
  function compositionText(v) {
    const mode = viewMode(v);
    if (mode === '*') return 'all investors';
    if (mode === 'group') return 'group weights';
    const parts = (v.composition || []).map((c) => (c.label === '*' ? 'all investors' : `${c.label} × ${fmtW(c.weight)}`));
    return parts.length ? parts.join(' + ') : 'nothing (not defined)';
  }
  /** True when the Ownership grid in force is the one edited here (so grid-defined views and ownership show as changed here). */
  const gridEdited = (res) => !!((diag(res).ownership || {}).edited);
  /** Badge for how a view is defined. */
  function kindBadge(kind, edited) {
    if (kind === 'settings') return UI.badge('settings', 'muted', '§1 defaults in the calculation file');
    if (kind === 'sheet' && edited) return UI.badge('changed here', 'manual', 'the Ownership grid as changed in this browser');
    if (kind === 'sheet') return UI.badge('from your sheet', 'info', `the ${settingsName()} sheet`);
    if (kind === 'override') return UI.badge('changed here', 'manual', 'saved in this browser');
    if (kind === 'investor column') return UI.badge('investor column', 'info', 'the view name is an investor column');
    return UI.badge('not defined', 'error', 'shows nothing until defined');
  }
  /** Badge for where an investor's type and ownership come from. */
  function sourceBadge(source, edited) {
    if (source === 'override' || (source === 'grid' && edited)) return UI.badge('changed here', 'manual', 'saved in this browser');
    if (source === 'sheet' || source === 'grid') return UI.badge('from your sheet', 'info', `the ${settingsName()} sheet`);
    if (source === 'settings') return UI.badge('settings', 'muted', '§1 defaults in the calculation file');
    return UI.badge('not set', 'warn', 'not in the settings: treated as Unclassified, weight 0');
  }

  /** Views & investors tab: override banner, views, investors and FX. */
  function viewsTab(el, res) {
    if (!res) { el.appendChild(noData()); return; }
    const D = diag(res), attr = attrLabel(res);
    el.appendChild(overridesBar());
    el.appendChild(h('div', { class: 'notice info dp-bar' }, h('div', {}, h('b', {}, 'Edited on the Setup tab: '), 'the Ownership grid defines the views; look-through comes from the "incl. part in funds" rows. The Formulas tab shows every calculation step.'),
      h('div', { class: 'dp-row-actions' }, h('a', { class: 'btn btn-sm', href: Scope.href('data', 'setup', 'weights') }, ic('edit-2'), 'Ownership and views'), h('a', { class: 'btn btn-sm', href: Scope.href('data', 'formulas') }, ic('file-text'), 'Formulas'))));
    const views = (D.views || []).map((v) => {
      const expanded = viewMode(v) === 'group' ? (v.composition || []).map((c) => `${c.label} × ${fmtW(c.weight)}`).join(' + ') : '';
      return { view: v.view, kind: v.kind, text: compositionText(v), expanded, v };
    });
    el.appendChild(UI.section({ title: 'Views', subtitle: 'the view choices listed in Mapping column H (the Output!G8 selector): which investor columns count, and with what weight',
      body: views.length ? UI.table({ rows: views, compact: true, filter: false, pageSize: 500, columns: [
        { key: 'view', label: 'View', class: 'strong' },
        { key: 'kind', label: 'Defined by', render: (r) => kindBadge(r.kind, gridEdited(res)) },
        { key: 'text', label: 'Composition', class: 'wrap', render: (r) => h('span', { title: r.expanded || null }, r.text, r.expanded ? h('span', { class: 'small muted' }, ` (${r.expanded})`) : null) },
        { key: '_actions', label: '', render: (r) => h('div', { class: 'dp-row-actions' },
          h('a', { class: 'btn btn-sm', href: Scope.href('data', 'setup', 'weights') }, ic('edit-2'), 'Edit in the grid'),
          r.kind === 'override' ? h('button', { class: 'btn btn-sm btn-ghost', title: 'Back to the sheet or the calculation file', onClick: () => { store.setOverride('views', r.view, null); UI.toast(`${r.view}: changes made here undone`); } }, ic('refresh-cw'), 'Reset') : null) },
      ] }) : UI.empty('No views: Mapping column H is empty') }));
    const inv = D.investors || [];
    el.appendChild(UI.section({ title: 'Investors', subtitle: `investor columns from the Funding Name table. The ownership is the share the ${attr} holds (1 = wholly owned, 0.1 = an investor or fund the ${attr} owns 10% of, 0 = third party or mandate); it is the ${attr} row of the Ownership grid and only the ${attr} view uses it`,
      body: inv.length ? UI.table({ rows: inv, compact: true, filter: false, pageSize: 500, columns: [
        { key: 'id', label: 'Holdings ID', class: 'mono' },
        { key: 'label', label: 'Investor column', class: 'strong', render: (r) => h('span', { title: origOf(r) !== r.label ? `workbook name: ${origOf(r)}` : null }, r.label) },
        { key: 'fundName', label: 'Fund name' },
        { key: 'group', label: 'Type' },
        { key: 'weight', label: `${attr} ownership`, align: 'right', format: (v) => fmtW(v) },
        { key: 'source', label: 'Source', render: (r) => sourceBadge(r.source, gridEdited(res)) }, // changed in the Ownership grid (Setup step 4); undone there
      ] }) : UI.empty('No investor columns: the Funding Name table is empty') }));
    el.appendChild(fxSection(D));
  }

  /** FX card: quote direction (with the RC-column test behind "automatic"), the rate table and the settings exception. */
  function fxSection(D) {
    const fx = D.fx || {}, t = fx.test || {}, C = cfg(), ov = overrides(), base = C.fxQuote || 'auto', cur = ov.fxQuote || base;
    const sel = h('select', { class: 'input dp-select', 'aria-label': 'FX quote', onChange: (e) => { const v = e.target.value; store.setOverride('fxQuote', null, v === base ? null : v); UI.toast('FX quote: ' + QUOTES[v]); } },
      Object.entries(QUOTES).map(([k, l]) => h('option', { value: k, selected: k === cur }, l)));
    const test = t.tested ? `Checked against the RC column on ${F.int(t.tested)} non-EUR rows: ÷ matched ${F.int(t.divide)}, × matched ${F.int(t.multiply)}.` : 'Not checked: no reference-currency (RC) column was found, or every position is in the base currency.';
    const rates = (fx.table || []).map((r) => ({ currency: r.currency, rate: r.rate, perEur: r.perEur, eurPer: U.isNum(r.perEur) && r.perEur ? 1 / r.perEur : NaN }));
    const exc = Array.isArray(D.fxException) ? D.fxException : C.fxOverrides || []; // the exception in force (sheet or §1)
    return UI.section({ title: 'FX', subtitle: 'Holdings carries a rate on every row; each amount is divided (or multiplied) by it to reach EUR', body: h('div', {},
      h('div', { class: 'dp-field-row' }, h('label', { class: 'strong' }, 'Quote'), sel, ov.fxQuote ? UI.badge('changed here', 'manual') : null),
      h('p', { class: 'small' }, test, ' In use: ', h('b', {}, QUOTE_SHORT[fx.quote] || fx.quote || '–'), '.'),
      rates.length ? UI.table({ rows: rates, compact: true, filter: false, columns: [
        { key: 'currency', label: 'Currency', class: 'strong' },
        { key: 'rate', label: 'Rate in Holdings (most frequent)', align: 'right', format: fmtRate },
        { key: 'perEur', label: 'Units per EUR', align: 'right', format: fmtRate },
        { key: 'eurPer', label: 'EUR per unit', align: 'right', format: fmtRate }] }) : UI.empty('No FX rates found in Holdings'),
      exc.length ? h('div', { class: 'dp-sub' }, h('h3', {}, 'FX exception'), UI.table({ rows: exc.map((x) => Object.assign({}, x, { rateText: x.column ? `Hardcoded "${x.column}" (one rate per asset)` : fmtRate(x.rate) })), compact: true, filter: false, columns: [
        { key: 'investor', label: 'Investor' }, { key: 'currency', label: 'Currency' }, { key: 'view', label: 'View', format: (v) => v || 'every view' },
        { key: 'rateText', label: 'Rate (quoted like the Holdings rates)', align: 'right' }, { key: 'note', label: 'Note', class: 'wrap' }] })) : null) });
  }

  /** Banner for the override tabs: changes apply at once in this browser; keep them in the settings sheet, export or clear them. */
  function overridesBar() {
    const ov = overrides(), n = countOverrides();
    const parts = [['roles', 'column'], ['names', 'display name'], ['views', 'view'], ['investors', 'investor']].map(([k, w]) => { const c = Object.keys(ov[k] || {}).length; return c ? plural(c, w) : null; }).filter(Boolean);
    if (ov.fxQuote) parts.push('FX quote');
    const ns = Object.keys(ov.settings || {}).length; if (ns) parts.push(plural(ns, 'setting'));
    if (ov.ownershipGrid) parts.push('the Ownership grid');
    return h('div', { class: 'notice info dp-bar' },
      h('div', {}, h('b', {}, 'Changes here apply at once and are saved in this browser (and in the shared folder when you save there). '), n ? `In force: ${parts.join(', ')}. ` : 'No overrides in force. ', `The grid can be downloaded as the ${settingsName()} sheet to keep it with the workbook; parameters and the FX quote stay in this browser (or in a ${legacyName()} sheet).`),
      h('div', { class: 'dp-row-actions' },
        h('button', { class: 'btn btn-sm btn-primary', onClick: () => downloadSettings('xlsx') }, ic('download'), `Download ${settingsName()} sheet`),
        h('button', { class: 'btn btn-sm', title: 'The overrides as a snippet for §1 of the calculation file', onClick: exportSettings }, ic('file-text'), 'Export settings'),
        n ? h('button', { class: 'btn btn-sm btn-danger', onClick: clearOverrides }, ic('x'), 'Clear all overrides') : null));
  }

  /** Remove every override (columns, display names, views, investors, FX quote) after confirmation. */
  function clearOverrides() {
    if (!global.confirm(`Remove every override saved in this browser, column choices included? The ${settingsName()} sheet, or the settings in the calculation file, apply again.`)) return;
    store.setSetting('calcOverrides', {});
    UI.toast('All overrides cleared');
  }

  /** JavaScript literal for a settings value (single-quoted strings, arrays and plain objects). */
  function lit(v) {
    if (v === null || v === undefined) return 'null';
    if (typeof v === 'number') return isFinite(v) ? String(v) : 'null';
    if (typeof v === 'boolean') return String(v);
    if (Array.isArray(v)) return '[' + v.map(lit).join(', ') + ']';
    if (typeof v === 'object') return '{ ' + Object.entries(v).map(([k, x]) => `${/^[A-Za-z_$][\w$]*$/.test(k) ? k : lit(k)}: ${lit(x)}`).join(', ') + ' }';
    return "'" + String(v).replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/\r?\n/g, '\\n') + "'";
  }

  /** The overrides as a snippet for CONFIG in js/calc/aum.js §1: merged with the current CONFIG, changes marked. */
  function configSnippet() {
    const C = cfg(), ov = overrides(), I = '    ', out = [];
    const stamp = new Date().toISOString().slice(0, 16).replace('T', ' ');
    out.push(`// Scope settings exported from the Data page on ${stamp} UTC (dataset: ${store.state.datasetLabel || 'none'}).`);
    out.push('// Paste over the matching entries of CONFIG in js/calc/aum.js (§1), then clear the overrides on the Data page.');
    out.push('// Entries marked "changed" or "added" differ from the CONFIG this export was made against.');
    out.push('');
    const fxq = ov.fxQuote || C.fxQuote || 'auto';
    out.push(`${I}fxQuote: ${lit(fxq)},${ov.fxQuote && ov.fxQuote !== C.fxQuote ? `  // changed (was ${lit(C.fxQuote)})` : ''}`);
    /** One object entry of CONFIG (views, investors) with the overrides applied. */
    const block = (key, baseObj, changes) => {
      out.push(`${I}${key}: {`);
      const merged = Object.assign({}, baseObj || {}, changes || {});
      for (const [k, v] of Object.entries(merged)) {
        const changed = !!changes && Object.prototype.hasOwnProperty.call(changes, k);
        const note = !changed ? '' : baseObj && Object.prototype.hasOwnProperty.call(baseObj, k) ? `  // changed (was ${lit(baseObj[k])})` : '  // added';
        out.push(`${I}  ${lit(k)}: ${lit(v)},${note}`);
      }
      out.push(`${I}},`);
    };
    for (const [k, v] of Object.entries(ov.settings || {})) out.push(`${I}${k}: ${lit(v)},  // changed (was ${lit(C[k])})`);
    out.push('');
    out.push(`// Ownership and views are not CONFIG entries: they live in the ${settingsName()} sheet (download it on the Setup tab).`);
    if (ov.views && Object.keys(ov.views).length) block('views', C.views, ov.views); // older groups, kept only while they still hold something
    if (ov.investors && Object.keys(ov.investors).length) block('investors', C.investors, ov.investors);
    const names = Object.entries(ov.names || {});
    if (names.length) {
      out.push('');
      out.push('// Display names changed in an earlier version:');
      for (const [k, v] of names) out.push(`//   ${lit(k)} is shown as ${lit(v)}`);
    }
    const roles = Object.entries(ov.roles || {});
    if (roles.length) {
      out.push('');
      out.push('// Column choices. CONFIG has no entry for these: to make one permanent, put the header first in that role\'s');
      out.push('// list in §2 (ROLES), or rename the column in the workbook.');
      for (const [k, v] of roles) {
        const i = k.lastIndexOf('.'), sheet = k.slice(0, i), role = k.slice(i + 1);
        const def = ((calc().ROLES || {})[sheet] || {})[role];
        out.push(`//   ${sheet}, ${def ? def.label : role} (${role}): ${lit(v)}`);
      }
    }
    out.push('');
    out.push('// Overrides as saved in this browser (audit copy):');
    out.push('// ' + JSON.stringify(ov));
    return out.join('\n') + '\n';
  }

  /** Copy text to the clipboard (Clipboard API, else a hidden text area); resolves true when it worked. */
  async function copyText(text) {
    try { if (navigator.clipboard && navigator.clipboard.writeText) { await navigator.clipboard.writeText(text); return true; } } catch (e) { /* fall back below */ }
    try {
      const ta = h('textarea', { style: { position: 'fixed', left: '-9999px', top: '0' } });
      ta.value = text; document.body.appendChild(ta); ta.select();
      const ok = document.execCommand('copy'); ta.remove(); return !!ok;
    } catch (e) { return false; }
  }

  /** Export the overrides as a CONFIG snippet: copied to the clipboard and shown with Copy and Download. */
  function exportSettings() {
    const text = configSnippet();
    /** Copy and report the outcome. */
    const copy = () => copyText(text).then((ok) => UI.toast(ok ? 'Settings snippet copied to the clipboard' : 'Select the text in the box and copy it', ok ? '' : 'warn'));
    copy();
    const ta = h('textarea', { class: 'input dp-code', readonly: true, wrap: 'off', spellcheck: 'false', 'aria-label': 'Settings snippet' });
    ta.value = text;
    const m = UI.modal({ title: 'Export settings', wide: true,
      body: h('div', {}, h('p', { class: 'small' }, `Paste this over the matching entries of CONFIG in js/calc/aum.js (§1), then clear the overrides here. To keep settings with the workbook instead, download the ${settingsName()} sheet from the Setup tab.`), ta),
      actions: [
        h('button', { class: 'btn', onClick: copy }, ic('clipboard'), 'Copy'),
        h('button', { class: 'btn btn-primary', onClick: () => UI.downloadText(`scope-settings-${today()}.js`, text, 'text/javascript;charset=utf-8') }, ic('download'), 'Download'),
        h('button', { class: 'btn', onClick: () => m.close() }, 'Close'),
      ] });
  }

  // =====================================================================================================================
  // Formulas: every calculation as implemented, next to its workbook cell, with the parameters editable in place
  // =====================================================================================================================
  /** Save a settings scalar typed here (parsed like the Settings table of the sheet); blank removes the change. */
  function commitSetting(sheetKey, ovKey, text, label, el) {
    const spec = (calc().SETTING_KEYS || {})[sheetKey];
    if (!spec) return;
    const t = String(text || '').trim();
    if (!t) { store.setOverride('settings', ovKey, null); UI.toast(`${label}: back to the sheet or the defaults`); return; }
    const v = spec[1](t);
    if (v === null || v === undefined || (typeof v === 'number' && !isFinite(v))) { UI.toast(`"${t}" is not a valid ${label}`, 'warn'); if (el) el.value = el.dataset.text || ''; return; } // the box put back to the value in force
    store.setOverride('settings', ovKey, v);
    UI.toast(`${label}: ${Array.isArray(v) ? v.join(', ') : v}`);
  }
  /** Formulas tab. */
  function formulasTab(el, res) {
    if (!res) { el.appendChild(noData()); return; }
    const D = diag(res), cfg = res.config || {}, attr = attrLabel(res), M = wtModel(D, res), fx = D.fx || {};
    const ovS = overrides().settings || {};
    const changed = (k) => (ovS[k] !== undefined ? UI.badge('changed here', 'manual') : null);
    const text = (sheetKey, ovKey, value, label, width) => h('span', { class: 'dp-param' }, h('input', { type: 'text', class: 'input dp-in' + (ovS[ovKey] !== undefined ? ' dp-changed' : ''), value: value === undefined || value === null ? '' : String(value), 'data-text': value === undefined || value === null ? '' : String(value), style: { width: width || '120px' }, 'aria-label': label,
      onChange: (e) => commitSetting(sheetKey, ovKey, e.target.value, label, e.target), onKeydown: (e) => { if (e.key === 'Enter') e.target.blur(); } }), changed(ovKey));
    const select = (sheetKey, ovKey, value, options, label) => h('span', { class: 'dp-param' }, h('select', { class: 'input dp-select' + (ovS[ovKey] !== undefined ? ' dp-changed' : ''), 'aria-label': label, onChange: (e) => commitSetting(sheetKey, ovKey, e.target.value, label) },
      options.map(([v, l]) => h('option', { value: v, selected: v === value }, l))), changed(ovKey));
    const invNames = (D.investors || []).map((i) => i.label);
    const own = M.cols.filter((c) => c.weight).map((c) => (c.weight === 1 && !c.weightText ? c.label : `${c.weightText || fmtW(c.weight)} × ${c.label}`));
    el.appendChild(h('div', { class: 'notice info dp-bar' }, h('div', {}, h('b', {}, 'Every formula the calculation applies, in the order of the workbook. '), 'Parameters change here at once and are saved in this browser (Export settings on the Settings tab writes them out); the views are the rows of the Ownership grid, step 4.'),
      h('div', { class: 'dp-row-actions' }, h('a', { class: 'btn btn-sm', href: Scope.href('data', 'setup', 'weights') }, ic('edit-2'), 'Ownership and views'), h('button', { class: 'btn btn-sm btn-primary', onClick: () => downloadSettings('xlsx') }, ic('download'), `Download ${settingsName()}`))));
    // 1. views and attribution
    el.appendChild(UI.section({ title: 'Views', subtitle: 'the view selector: each view = its formula, with the fund coefficients of "incl. part in funds" views doubling as the look-through',
      body: h('div', {}, h('div', { class: 'dp-formula-row dp-formula-fixed' }, h('div', { class: 'dp-formula-name' }, h('b', {}, attr), h('span', { class: 'dp-lt-sub' }, 'attributed exposure (Calculations EO, Output AO3:BO3)')), h('div', { class: 'dp-formula-eq' }, '='), h('div', { class: 'dp-formula-text' }, own.length ? own.join(' + ') : h('span', { class: 'muted' }, 'no ownership entered yet'))),
        h('div', { class: 'dp-formula-row dp-formula-fixed' }, h('div', { class: 'dp-formula-name' }, h('b', {}, 'Total platform'), h('span', { class: 'dp-lt-sub' }, 'Calculations DL')), h('div', { class: 'dp-formula-eq' }, '='), h('div', { class: 'dp-formula-text' }, 'every investor column')),
        h('p', { class: 'small muted' }, 'Views are edited in the Ownership grid (Setup step 4).'),
        (diag(res).views || []).filter((v) => v.def === 'list').map((v) => h('div', { class: 'dp-formula-row dp-formula-fixed' }, h('div', { class: 'dp-formula-name' }, h('b', {}, v.view)), h('div', { class: 'dp-formula-eq' }, '='), h('div', { class: 'dp-formula-text' }, v.formula)))) }));
    // 2. the fixed steps with their parameters
    const rows = [
      ['Investor code', `IF(Model Portfolio = "${cfg.single_token}", Portfolio, Model Portfolio)`, 'Holdings C · Calculations A', h('span', {}, 'token ', text('singleportfoliotoken', 'singleToken', cfg.single_token, 'Single portfolio token', '90px'))],
      ['Unique identifier', 'Investor code & "x" & Security ID', 'Holdings B · Calculations C', null],
      ['Asset (identification ID)', 'XLOOKUP(Security ID, Mapping!T, Mapping!S); code name from Q, project name from R', 'Holdings D, E · Calculations D', null],
      ['Investor column', 'XLOOKUP(investor code, Mapping!AA, Mapping!Z)', 'Calculations G', null],
      ['Hardcoded and ESG fields', 'INDEX / MATCH on the asset\'s Security ID in Hardcoded and ESG Hardcoded, columns by their row-2 label', 'Calculations HE:IU', null],
      ['FX rate', fx.source === 'position' ? "each row's own rate" : `one rate per currency: the first ${fx.reference || 'reference investor'} row in that currency${fx.referenceRule && fx.referenceRule !== 'set' ? ' (' + fx.referenceRule + ', as the workbook\'s FX table; change it below)' : ''}; a currency it does not hold uses the row's own rate, with a warning`, 'Calculations CL, CU:CW', h('span', {}, select('fxratesource', 'fxRateSource', fx.source || 'workbook', [['workbook', 'Workbook: one rate per currency'], ['position', "Each position's own rate"]], 'FX rate source'), ' reference ', select('fxreferenceinvestor', 'fxReferenceInvestor', ovS.fxReferenceInvestor !== undefined ? ovS.fxReferenceInvestor : fx.referenceSetting || '', [['', `Automatic: the first column of Funding Name${fx.reference ? ' (' + fx.reference + ')' : ''}`]].concat(invNames.map((n) => [n, n])), 'FX reference investor'))],
      ['Amount in EUR', fx.quote === 'eur_per_ccy' ? 'amount × rate (rate = EUR per unit)' : 'amount ÷ rate (rate = units per EUR)', 'Calculations CP, CR, CT', h('span', {}, 'quote ', h('a', { href: Scope.href('data', 'views') }, 'on the Views & investors tab'))],
      ['Drawn of an "incl. part in funds" view', (cfg.raw && cfg.raw.lookThroughDrawn) === 'show' || ovS.lookThroughDrawn === 'show' ? 'shown: Σ weight × the drawn columns' : 'blank, as in the workbook (its drawn block has no column of that name, so Output!G8 finds none)', 'Calculations FA, GH:GJ', h('span', {}, select('lookthroughdrawn', 'lookThroughDrawn', ovS.lookThroughDrawn || 'blank', [['blank', 'Blank (as the workbook)'], ['show', 'Show it']], 'Drawn of incl. views'))],
      ['Amount columns are in', (() => { const ai = D.amountsIn || {}, L = calc().AMOUNT_IN || {}; const t = ai.detected || {}; return `nominal: ${L[ai.nominal] || ai.nominal || 'quotation currency'}${t.qc !== undefined ? ` (non-EUR rows: ${t.qc} quotation, ${t.rc} already EUR, ${t.pc} portfolio currency)` : ''} · drawn: ${L[ai.drawn] || 'quotation currency'} · commitment: ${L[ai.commitment] || 'quotation currency'}`; })(), 'Calculations CO, CQ, CS', h('span', {}, 'nominal ', select('nominalin', 'nominalIn', ovS.nominalIn !== undefined ? ovS.nominalIn : 'auto', [['auto', 'Automatic (from drawn + unfunded)'], ['qc', 'Quotation currency (the workbook\'s rule)'], ['rc', 'Reporting currency (already EUR)'], ['pc', 'Portfolio currency']], 'Nominal is in'), ' drawn ', select('drawnin', 'drawnIn', ovS.drawnIn !== undefined ? ovS.drawnIn : 'qc', [['qc', 'Quotation currency'], ['rc', 'Reporting currency (already EUR)'], ['pc', 'Portfolio currency']], 'Drawn is in'), ' commitment ', select('commitmentin', 'commitmentIn', ovS.commitmentIn !== undefined ? ovS.commitmentIn : 'qc', [['qc', 'Quotation currency'], ['rc', 'Reporting currency (already EUR)'], ['pc', 'Portfolio currency']], 'Commitment is in'))],
      ['FX exception', (D.fxException || []).length ? (D.fxException || []).map((x) => `${x.investor} in ${x.currency}${x.view ? ' on ' + x.view : ''}: ${x.column ? 'rate per asset from Hardcoded "' + x.column + '"' : 'rate ' + x.rate}`).join(' · ') : 'none', 'Calculations CL, CX', h('span', { class: 'small muted' }, `in the older ${legacyName()} sheet, or §1 of js/calc/aum.js`)],
      ['Rating', "internal rating unless NR, else the worst of Fitch, Moody's and S&P; score = MAX(internal, external) via Mapping › Investment Grade Mapping", 'Calculations GT:HA', null],
      ['IG / Sub-IG', `score > ${cfg.ig_threshold} → SUB IG; unrated → NR (the workbook shows IG)`, 'Calculations HB', h('span', {}, 'threshold ', text('igthreshold', 'igThreshold', cfg.ig_threshold, 'IG threshold', '80px'))],
      ['Exposure per asset and investor column', 'SUMIF(investor column & asset, amount in EUR)', 'Calculations DK:EN, FC:GE', null],
      [`${attr} attributed`, `SUMPRODUCT(investor columns, ${attr} ownership); third party = total − attributed`, 'Calculations EO', h('a', { href: Scope.href('data', 'setup', 'weights') }, 'ownership in step 4')],
      ['Views', 'Σ coefficient × investor column (a view named in a formula is expanded to its columns)', 'Calculations DI, EQ:ES', h('span', { class: 'small muted' }, 'above')],
      ['Look-through', 'from each "<investor> incl. part in funds" formula: its fund coefficients are the investor\'s share of that fund\'s units; the rest is held outside the platform', 'Calculations EQ:ES', null],
      ['Output rows', 'active assets (Mapping › Active Assets) with exposure in the selected view', 'Calculations DD · Output rows', null],
      ['Maturity buckets', (cfg.buckets || []).join(', '), 'Quarterly reporting', h('span', {}, text('maturitybuckets', 'maturityBuckets', (cfg.buckets || []).join(', '), 'Maturity buckets', '200px'))],
      ['Attribution label', cfg.attribution_label, 'every label', h('span', {}, text('attributionlabel', 'attributionLabel', cfg.attribution_label, 'Attribution label', '120px'))],
    ];
    el.appendChild(UI.section({ title: 'Calculation steps', subtitle: 'as implemented in js/calc/aum.js, with the workbook cell each step reproduces; parameters can be changed here',
      body: h('div', { class: 'tbl-scroll' }, h('table', { class: 'tbl dp-steps-table' }, h('thead', {}, h('tr', {}, ['Step', 'Formula', 'Workbook', 'Parameters'].map((l) => h('th', {}, l)))),
        h('tbody', {}, rows.map(([a, b, c, d]) => h('tr', {}, h('td', { class: 'strong' }, a), h('td', { class: 'wrap dp-formula-cell' }, b), h('td', { class: 'dim' }, c), h('td', {}, d || h('span', { class: 'dim' }, 'fixed'))))))) }));
  }

  // =====================================================================================================================
  // Checks
  // =====================================================================================================================
  /** Checks tab: each of the workbook's formula columns recomputed by the calculation file, with the differing cells. */
  function checksTab(el, res) {
    if (!res) { el.appendChild(noData()); return; }
    const checks = diag(res).checks || [];
    el.appendChild(h('div', { class: 'notice info' }, h('b', {}, 'Reconciliation with the workbook. '),
      'These compare the workbook\'s own formula columns (Holdings B to E and row 2, Hardcoded D and E) with the same values worked out by the calculation file, js/calc/aum.js. 100% means the web calculation reproduces the workbook. Blank workbook cells are not compared; up to 25 differing cells are listed per check.'));
    if (!checks.length) { el.appendChild(UI.section({ title: 'Workbook checks', body: UI.empty('None of the workbook\'s formula columns were found, so there is nothing to compare.') })); return; }
    const ok = checks.filter((c) => c.status === 'ok').length, skipped = checks.filter((c) => c.status === 'skipped').length, compared = checks.length - skipped;
    el.appendChild(h('div', { class: 'dp-summary' }, h('b', {}, `${ok} of ${compared}`), ` compared checks reproduce the workbook exactly${ok === compared ? '.' : '; the others list the cells that differ.'}`,
      skipped ? ` ${plural(skipped, 'check')} skipped because the workbook's formulas returned errors (such as #REF!); Scope works these values out itself.` : ''));
    el.appendChild(h('div', { class: 'dp-checks' }, checks.map(checkCard)));
  }

  /** One reconciliation check: name and formula, status, matched / total with a bar, and the differing cells. */
  function checkCard(c) {
    const i = c.label.indexOf(' = '), name = i > 0 ? c.label.slice(0, i) : c.label, formula = i > 0 ? c.label.slice(i + 1).trim() : '';
    const pct = c.total ? c.matched / c.total : 0, st = STATUS[c.status] || [c.status, 'muted'];
    if (c.status === 'skipped') return UI.section({ class: 'dp-check', title: name, actions: [UI.badge(st[0], st[1])], body: h('div', {},
      formula ? h('div', { class: 'dp-formula' }, formula) : null,
      h('div', { class: 'small muted' }, `Not compared: all ${F.int(c.failed || 0)} workbook values are formula errors (such as #REF!, usually a reference to a sheet not exported with the four). Scope works these values out itself.`)) });
    return UI.section({ class: 'dp-check', title: name, actions: [UI.badge(st[0], st[1])], body: h('div', {},
      formula ? h('div', { class: 'dp-formula' }, formula) : null,
      h('div', { class: 'dp-check-figs' }, h('span', { class: 'dp-check-pct' }, pct === 1 ? '100%' : F.pct(Math.floor(pct * 1000) / 1000, 1)), h('span', { class: 'muted' }, `${F.int(c.matched)} of ${F.int(c.total)} cells match`)),
      h('div', { class: 'dp-meter dp-meter-' + c.status }, h('span', { style: { width: (pct * 100).toFixed(1) + '%' } })),
      c.examples && c.examples.length ? UI.table({ rows: c.examples, compact: true, filter: false, columns: [
        { key: 'cell', label: 'Cell', class: 'mono' }, { key: 'workbook', label: 'Workbook value' }, { key: 'scope', label: 'Scope value' }] })
        : h('div', { class: 'small muted' }, 'Every compared cell matches.')) });
  }

  // =====================================================================================================================
  // Check my data: Scope against the workbook's own Output and Calculations sheets, and checks that hold for any workbook
  // =====================================================================================================================
  const TIE_STATUS = { pass: ['agrees', 'ok'], fail: ['differs', 'error'], warn: ['differs (check)', 'warn'], skip: ['not run', 'muted'] };
  let tieMemo = { key: null, value: null };
  /** Run both kinds of check on the loaded workbook (memoised per data version and settings). */
  function runTieout() {
    const TO = Scope.tieout, AUM = calc();
    const key = store.state.version + '|' + JSON.stringify(store.state.settings.calcOverrides || {}) + '|' + store.state.settings.platform + '|' + store.state.settings.currency;
    if (tieMemo.key === key) return tieMemo.value;
    const t0 = Date.now();
    const base = store.baseResult();
    const out = store.sheet('Output'), cal = store.sheet('Calculations');
    const ctx = TO.context(out, base);
    const notes = [];
    // Scope on the view and currency the workbook was saved on, without the manual corrections (the workbook has none)
    const nAdj = store.activeAdjustments().length;
    let wbRes = null;
    if (out || cal) {
      if (out && !ctx.platformId) notes.push(`The workbook's Output view ${ctx.view ? `"${ctx.view}" (${ctx.viewCell})` : '(Output!G8 is blank)'} is not a view Scope knows; Scope's selected view "${base.platform ? base.platform.label : ''}" is compared instead.`);
      if (ctx.inferred) notes.push(`The workbook's Output sheet does not name its view (Output!G8 is not a view), so Scope compares on "${ctx.view}": the view whose amounts match its Selection exposure column (${ctx.viewCell}).`);
      const currency = ctx.currency && (base.currencies || []).includes(ctx.currency) ? ctx.currency : base.displayCurrency;
      if (ctx.currency && currency !== ctx.currency) notes.push(`The workbook's Output currency ${ctx.currency} (${ctx.currencyCell}) has no FX rate in Holdings; amounts are compared in ${currency}.`);
      wbRes = AUM.run(store.computeInput({ adjustments: [], platform: ctx.platformId || store.state.settings.platform, currency }));
      if (nAdj) notes.push(`${plural(nAdj, 'manual correction')} in force ${nAdj === 1 ? 'is' : 'are'} left out of the comparison, because the workbook does not have ${nAdj === 1 ? 'it' : 'them'}.`);
      const hs = store.state.sources.Holdings || {};
      for (const n of ['Output', 'Calculations']) {
        const s = store.state.sources[n]; if (!s || !store.sheet(n)) continue;
        if (hs.file && s.file && hs.file !== s.file) notes.push(`The ${n} tab comes from ${s.file} but Holdings from ${hs.file}: they may be from different months, so differences are expected. Drop the one workbook with all its tabs.`);
        else if (hs.loadedAt && s.loadedAt && s.loadedAt < hs.loadedAt) notes.push(`The ${n} tab was loaded before the current Holdings (a monthly update?): it may belong to the previous month.`);
      }
    }
    const tie = wbRes ? TO.compare(wbRes, { Output: out, Calculations: cal }) : [];
    const internal = TO.internal(base, Scope.engine && Scope.engine.lookthrough);
    const value = { ctx, wbRes, base, tie, internal, notes, ms: Date.now() - t0, at: new Date() };
    tieMemo = { key, value };
    return value;
  }

  /** One area of checks as a table; a check with differences opens to its examples. */
  function tieArea(area, list) {
    const s = Scope.tieout.summary(list);
    const badge = s.fail ? UI.badge(`${s.fail} differ`, 'error') : s.warn ? UI.badge(`${s.warn} to look at`, 'warn') : s.pass ? UI.badge('all agree', 'ok') : UI.badge('not run', 'muted');
    const fmtV = (v) => (typeof v === 'number' ? (Math.abs(v) >= 1000 ? F.n2(v) : String(+v.toFixed(6))) : v === null || v === undefined ? '' : String(v));
    const rows = list.map((c) => h('div', { class: 'to-check to-' + c.status },
      h('div', { class: 'to-head' }, UI.badge((TIE_STATUS[c.status] || [c.status])[0], (TIE_STATUS[c.status] || [0, 'muted'])[1]), h('b', {}, c.title), h('span', { class: 'muted small' }, c.detail)),
      c.note ? h('div', { class: 'small muted to-note' }, h('b', {}, 'Scope\'s choice: '), c.note) : null,
      c.examples && c.examples.length && c.status !== 'pass' ? h('details', { class: 'to-ex' }, h('summary', {}, `Show ${c.examples.length < c.differences ? `the first ${c.examples.length} of ${c.differences}` : plural(c.examples.length, 'difference')}`),
        UI.table({ rows: c.examples, compact: true, filter: false, pageSize: 25, columns: [
          { key: 'where', label: 'Where', class: 'mono' }, { key: 'item', label: 'Item' },
          { key: 'workbook', label: 'Workbook', format: fmtV, align: 'right' }, { key: 'scope', label: 'Scope', format: fmtV, align: 'right' }, { key: 'diff', label: 'Difference', format: fmtV, align: 'right' }] })) : null));
    // long lists of agreeing columns fold away so the differences stand out
    const pass = rows.filter((_, i) => list[i].status === 'pass'), other = rows.filter((_, i) => list[i].status !== 'pass');
    return UI.section({ title: area, actions: [badge], body: h('div', {}, other, pass.length > 6 && other.length ? h('details', { class: 'to-pass' }, h('summary', {}, `${plural(pass.length, 'check')} that agree`), pass) : pass) });
  }

  /**
   * Load the workbook's own Output and Calculations sheets, here on Check my data (they are kept only for this check and never
   * feed the calculation): one workbook with both tabs, two workbooks, or CSVs. only: 'Output' | 'Calculations' takes the
   * file as that sheet (a CSV whatever its name; a workbook's tab of that name); without it, each file's tabs or names say.
   * Only these two sheets are taken, whatever else the files hold.
   */
  async function loadReference(files, only) {
    const read = IN('readFiles'); if (!files.length || !read) return;
    // the check runs on your own workbook: with only the demo open, loading these would clear the demo's sheets
    if (demoLoaded()) { UI.toast('Load your own workbook first (Inputs tab): the check compares Scope with your workbook, not with the demo', 'warn'); return; }
    const got = {}, src = {}, miss = [];
    for (const f of files) {
      const csv = !/\.xls[xm]$/i.test(f.name);
      let out;
      try { out = await read([csv && only ? { name: `${only}.${(/\.([^.]+)$/.exec(f.name) || [, 'csv'])[1]}`, data: new Uint8Array(await f.arrayBuffer()) } : f]); }
      catch (e) { UI.toast(`Could not read ${f.name}: ${(e && e.message) || e}`, 'warn'); return; }
      const names = (only ? [only] : ['Output', 'Calculations']).filter((n) => out.sheets && out.sheets[n]);
      if (!names.length) miss.push(f.name);
      for (const n of names) { got[n] = out.sheets[n]; src[n] = Object.assign({}, out.sources && out.sources[n], { file: f.name, loadedAt: new Date().toISOString() }); }
    }
    if (!Object.keys(got).length) { UI.toast(only ? `${miss.join(', ')} has no tab called ${only}: pick the workbook that has one, or a CSV of that sheet` : `No Output or Calculations sheet found in ${miss.join(', ')}: a workbook needs tabs with those names, a CSV must be called Output.csv or Calculations.csv (or use the two buttons)`, 'warn'); return; }
    store.setSheets(got, src, { merge: true });
    tieMemo = { key: null, value: null };
    UI.toast(`${Object.keys(got).join(' and ')} loaded for the check${miss.length ? `; nothing taken from ${miss.join(', ')}` : ''}`);
    Scope.app.render(true);
  }
  /** The box on Check my data that loads the Output and Calculations sheets: drop or choose both, or each on its own. */
  function referenceBox() {
    const pick = (only) => { const input = h('input', { type: 'file', multiple: only ? null : true, accept: '.xlsx,.xlsm,.csv,.tsv,.txt', class: 'hidden', onChange: (e) => { const files = Array.from(e.target.files || []); input.remove(); loadReference(files, only); } }); document.body.appendChild(input); input.click(); };
    const slot = (n) => { const g = store.sheet(n), sc = store.state.sources[n]; return h('div', { class: 'to-slot' }, UI.badge(g ? 'loaded' : 'not loaded', g ? 'ok' : 'muted'), h('b', {}, ` ${n} `), h('span', { class: 'small muted' }, g ? `${sc && sc.file ? sc.file : ''}${sc && sc.loadedAt ? ' · ' + String(sc.loadedAt).slice(0, 10) : ''}` : ''),
      h('button', { class: 'btn btn-sm', title: `A workbook with a tab called ${n}, or a CSV of that sheet (any name)`, onClick: () => pick(n) }, ic('folder', 13), g ? `Replace ${n}…` : `Choose ${n} file…`)); };
    const drop = h('div', { class: 'dp-drop dp-drop-compact to-drop',
      onDragOver: (e) => { e.preventDefault(); drop.classList.add('over'); }, onDragLeave: (e) => { if (!drop.contains(e.relatedTarget)) drop.classList.remove('over'); },
      onDrop: (e) => { e.preventDefault(); drop.classList.remove('over'); loadReference(Array.from((e.dataTransfer && e.dataTransfer.files) || []), null); } },
      h('div', { class: 'dp-drop-icon' }, ic('upload', 22)),
      h('div', { class: 'dp-drop-text' }, h('div', { class: 'dp-drop-title' }, 'Your workbook\'s Output and Calculations sheets'),
        h('div', { class: 'dp-drop-sub' }, 'Drop or choose them here: one workbook with both tabs, two workbooks, or CSVs (Output.csv, Calculations.csv). Or load each on its own below. They are used only for this check, never for the figures.')),
      h('div', { class: 'dp-drop-actions' }, h('button', { class: 'btn btn-primary btn-sm', onClick: () => pick(null) }, ic('folder'), 'Choose files')));
    return h('div', { class: 'to-load' }, drop, h('div', { class: 'to-slots' }, slot('Output'), slot('Calculations')));
  }

  function tieoutTab(el, res) {
    if (!res) { el.appendChild(noData()); return; }
    const TO = Scope.tieout;
    el.appendChild(referenceBox());
    el.appendChild(h('div', { class: 'notice info' }, h('b', {}, 'Runs on the workbook you have loaded, not on the demo or test files. '),
      'Part 1 compares Scope\'s figures with your workbook\'s own Output and Calculations sheets, asset by asset and position by position; load those two sheets in the box above (they are kept only for this check and never feed the calculation). Part 2 checks that Scope\'s figures add up on your data, whatever the workbook. When both agree, any error left is in the underlying data.'));
    let r;
    try { r = runTieout(); } catch (e) { console.error(e); el.appendChild(h('div', { class: 'notice error' }, h('b', {}, 'The check could not run: '), String((e && e.message) || e))); return; }
    const all = r.tie.concat(r.internal), S = TO.summary(all);
    const hasRef = !!(store.sheet('Output') || store.sheet('Calculations'));
    const material = all.filter((c) => c.status === 'fail').length;
    const verdict = !hasRef ? ['Part 1 not run: load your workbook\'s Output and Calculations sheets in the box above', 'warn']
      : material ? [`${plural(material, 'check')} differ from your workbook or do not add up`, 'error']
        : S.warn ? ['Amounts tie out; some descriptive columns differ (see below)', 'warn'] : ['Ties out: Scope reproduces your workbook and every check adds up', 'ok'];
    el.appendChild(h('div', { class: 'notice ' + (verdict[1] === 'ok' ? 'ok' : verdict[1] === 'error' ? 'error' : 'warn') }, h('b', {}, verdict[0] + '. '),
      `${F.int(S.pass)} agree · ${F.int(S.fail)} differ · ${F.int(S.warn)} to look at · ${F.int(S.skip)} not run. Ran in ${(r.ms / 1000).toFixed(1)} s.`));
    const facts = [];
    for (const n of ['Output', 'Calculations']) { const s = store.state.sources[n]; facts.push([`${n} tab`, store.sheet(n) ? `${s && s.file ? s.file : 'loaded'}${s && s.loadedAt ? ' · loaded ' + s.loadedAt.slice(0, 10) : ''}` : 'not loaded']); }
    if (r.wbRes) facts.push(['Compared on', `view "${r.wbRes.platform ? r.wbRes.platform.label : ''}"${r.ctx.viewCell ? ` (Output!${r.ctx.viewCell})` : ''}, ${r.wbRes.displayCurrency}${r.ctx.currencyCell ? ` (Output!${r.ctx.currencyCell})` : ''}, no global filters`]);
    facts.push(['Tolerance', 'amounts to one currency unit; other numbers to 0.0001%; text ignoring capitals and spaces; blank, 0 and Excel errors count as empty']);
    el.appendChild(UI.section({ title: 'What was compared', actions: [
      h('button', { class: 'btn btn-sm', onClick: () => { tieMemo = { key: null, value: null }; Scope.app.render(true); } }, ic('refresh-cw'), 'Run again'),
      h('button', { class: 'btn btn-sm', onClick: () => UI.downloadText(`scope_check-my-data_${(r.wbRes || r.base).reportingDate ? U.isoDate((r.wbRes || r.base).reportingDate) : 'undated'}.csv`, Scope.csv.serialize(TO.csvRows(all))) }, ic('download'), 'Download report (CSV)')],
    body: h('div', {}, UI.dl(facts), r.notes.length ? h('ul', { class: 'to-notes' }, r.notes.map((n) => h('li', {}, n))) : null) }));
    el.appendChild(h('h3', { class: 'to-part' }, 'Part 1 · Against your workbook\'s Output and Calculations sheets'));
    if (!hasRef) el.appendChild(h('div', { class: 'notice' }, 'No Output or Calculations sheet is loaded yet: choose them in the box at the top of this tab (the view and currency the workbook was saved on are read from Output!G8 and G6).'));
    const areas = (list) => { const m = new Map(), rank = (a) => { const i = TO.AREAS.indexOf(a); return i < 0 ? 99 : i; }; for (const c of list.slice().sort((x, y) => rank(x.area) - rank(y.area))) { if (!m.has(c.area)) m.set(c.area, []); m.get(c.area).push(c); } return m; };
    if (hasRef) for (const [area, list] of areas(r.tie)) el.appendChild(tieArea(area, list));
    el.appendChild(h('h3', { class: 'to-part' }, 'Part 2 · Do Scope\'s figures add up on your data?'));
    for (const [area, list] of areas(r.internal)) el.appendChild(tieArea(area, list));
  }

  // =====================================================================================================================
  // Issues and corrections
  // =====================================================================================================================
  /** Issues tab: every data issue, by severity and sheet; keys link to the asset page when they name an asset or position. */
  function issuesTab(el, res) {
    if (!res) { el.appendChild(noData()); return; }
    const all = res.issues || [];
    const assetCodes = new Set((res.assets || []).map((a) => a.code));
    const posAsset = new Map((res.positions || []).map((p) => [p.key, p.asset_code]));
    /** Asset code behind an issue key (an asset code or a position key), or null. */
    const assetOf = (key) => (!key ? null : assetCodes.has(key) ? key : posAsset.get(key) || null);
    const sheets = U.uniq(all.map((i) => i.table).filter(Boolean));
    const dn = diagnosisNotice(res); if (dn) el.appendChild(dn);
    if (state.issueSheet !== 'all' && !sheets.includes(state.issueSheet)) state.issueSheet = 'all';
    const bySheet = all.filter((i) => state.issueSheet === 'all' || i.table === state.issueSheet);
    const rows = bySheet.filter((i) => state.sev === 'all' || i.severity === state.sev);
    const cnt = (sv) => bySheet.filter((i) => i.severity === sv).length; // issues of one severity on the chosen sheet
    const sevChips = h('div', { class: 'chips' }, ['all', 'error', 'warn', 'info'].map((sv) => UI.chip(sv === 'all' ? `All (${bySheet.length})` : `${SEV[sv]} (${cnt(sv)})`, state.sev === sv, () => { state.sev = sv; Scope.app.render(true); })));
    const sheetChips = h('div', { class: 'chips' }, ['all'].concat(sheets).map((s) => UI.chip(s === 'all' ? 'All sheets' : `${s} (${all.filter((i) => i.table === s).length})`, state.issueSheet === s, () => { state.issueSheet = s; Scope.app.render(true); })));
    el.appendChild(UI.section({ title: 'Data issues', subtitle: 'errors leave a position out of AUM, warnings keep it but flag it, info is context; nothing is silently set to zero. The Key column is the position (investor code x Security ID) the issue belongs to, not what was looked up',
      actions: diagnosticsButtons(),
      body: h('div', {}, h('div', { class: 'dp-toolbar' }, sevChips, sheetChips), UI.table({ rows, compact: true, exportName: 'scope-issues.csv', pageSize: 500, columns: [
        { key: 'severity', label: 'Severity', render: (r) => UI.badge(SEV[r.severity] || r.severity, r.severity) },
        { key: 'table', label: 'Sheet' },
        { key: 'row', label: 'Row', align: 'right', format: (v) => (v === null || v === undefined ? '' : String(v)) },
        { key: 'cell', label: 'Cell', class: 'mono', format: (v, r) => (v ? (String(v).includes('!') ? String(v) : `${r.table}!${v}`) : '') },
        { key: 'key', label: 'Key', render: (r) => { const code = assetOf(r.key); return code ? h('a', { href: Scope.href('asset', code) }, r.key) : h('span', { class: 'dim' }, r.key || ''); } },
        { key: 'message', label: 'Message', class: 'wrap' }] })) }));
  }

  // ---------- corrections: by month, the decision on a new month, removing, the CSV ----------
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  /** 'YYYY-MM' as "Sep 2026". */
  const monthText = (m) => (/^\d{4}-\d{2}$/.test(String(m || '')) ? `${MON[+m.slice(5) - 1]} ${m.slice(0, 4)}` : String(m || ''));
  /** A value as text: a date as its day, nothing as ''. */
  const valText = (v, field) => (v === null || v === undefined ? '' : v instanceof Date ? (isNaN(v) ? '' : U.isoDate(v)) : String(field ? U.cellDate(String(field).replace(/_/g, ' '), typeof v === 'string' && /^\d{5}(\.\d+)?$/.test(v.trim()) ? +v : v) : v));
  /**
   * Every correction as a row: where it sits (asset code and name, investor), the file's own value now, the correction, its
   * months and its status for the month loaded: applied, waiting (made for another month, no decision yet), not for this
   * month, replaced (by a later correction of the same field) or removed.
   */
  function correctionRows(res) {
    const m = store.holdingsMonth(), pos = new Map(), names = new Map();
    for (const a of (res && res.assets) || []) { names.set(a.code, a.name); for (const p of a.positions || []) pos.set(p.key, { a, p }); }
    const applied = new Set(store.activeAdjustments().map((x) => x.id)), waiting = new Set(store.pendingAdjustments().map((x) => x.id));
    return store.state.adjustments.slice().reverse().map((x) => {
      const hit = x.table === 'positions' ? pos.get(x.key) : null, rk = { internal_grade: 'internal_rating' }[x.field] || x.field;
      const src = hit && hit.p.src && hit.p.src[rk];
      const fileNow = x.table !== 'positions' ? x.original : hit ? (src && src.table === 'manual' ? src.original : hit.p.raw && hit.p.raw[rk]) : undefined;
      const status = x.reverted ? 'removed' : x.superseded ? 'replaced' : applied.has(x.id) ? 'applied' : waiting.has(x.id) ? 'waiting' : 'other month';
      return { x, status, code: x.table === 'assets' ? x.key : hit ? hit.a.code : '', name: x.table === 'assets' ? names.get(x.key) || x.key : hit ? hit.a.name : '', investor: hit ? hit.p.investor_label : '', fileNow, month: m };
    });
  }
  /** The corrections as CSV records (Data › Corrections › Download, and corrections.csv in the shared folder). */
  function correctionsCsv(res) {
    const rows = correctionRows(res), m = store.holdingsMonth();
    const STATUS = { applied: `Applied (${monthText(m)})`, waiting: `Waiting: keep for ${monthText(m)}?`, 'other month': `Not for ${monthText(m)}`, replaced: 'Replaced by a later correction', removed: 'Removed' };
    return Scope.csv.serialize(rows.map((r) => ({
      Status: STATUS[r.status] || r.status, 'Asset code': r.code, Asset: r.name, Investor: r.investor, 'Position key': r.x.table === 'positions' ? r.x.key : '', Field: r.x.field,
      'Value when corrected': valText(r.x.original, r.x.field), 'Correction': valText(r.x.value, r.x.field), [`File value ${monthText(m) || 'now'}`]: valText(r.fileNow, r.x.field),
      'For months': (r.x.months || []).map(monthText).join('; ') || (r.x.table === 'assets' ? 'every month' : ''), 'Not for months': (r.x.skip || []).map(monthText).join('; '),
      Reason: r.x.reason || '', By: r.x.user || '', When: valText(r.x.at).replace('T', ' ').slice(0, 16), 'Removed by': r.x.removedBy || '', 'Removed when': r.x.reverted ? valText(r.x.reverted).replace('T', ' ').slice(0, 16) : '',
    })));
  }
  Scope.corrections = { rows: correctionRows, csv: correctionsCsv, monthText };

  /**
   * Corrections tab: what waits for a decision on the month loaded (keep, or not for this month), what is applied (Remove,
   * Remove all), the history (replaced, removed, other months) and the CSV of them all.
   */
  function correctionsTab(el) {
    const res = Scope.app.safeResult ? Scope.app.safeResult() : null, m = store.holdingsMonth(), mt = monthText(m) || 'this month';
    const rows = correctionRows(res);
    const csvBtn = h('button', { class: 'btn btn-sm', disabled: rows.length ? null : true, onClick: () => UI.downloadText(`scope-corrections${m ? '-' + m : ''}.csv`, correctionsCsv(res)) }, ic('download'), 'Download corrections (CSV)');
    const asset = (r) => (r.code ? h('a', { href: Scope.href('asset', r.code) }, r.name || r.code) : h('span', { class: 'mono' }, r.x.key));
    const for_ = (r) => (r.x.table === 'assets' ? 'every month' : (r.x.months || []).map(monthText).join(', '));
    const base = [
      { key: 'name', label: 'Asset', render: asset }, { key: 'investor', label: 'Investor', class: 'wrap' }, { key: 'field', label: 'Field', class: 'mono', get: (r) => r.x.field },
    ];
    const dated = (c, r) => valText(c.get(r), /^(fileNow|value|original)$/.test(c.key) ? r.x.field : null); // a date field's values as dates
    const cols = (extra) => base.concat(extra).map((c) => (c.get ? Object.assign({}, c, { format: (v, r) => dated(c, r), sortValue: (r) => dated(c, r), render: (r) => h('span', { class: c.class || '' }, dated(c, r)) }) : c));
    if (!rows.length) { el.appendChild(UI.section({ title: 'Manual corrections', body: UI.empty('No corrections yet. Use the edit icon on an asset page to correct a value with a recorded reason.') })); return; }
    // waiting: made for another month, not applied until kept
    const wait = rows.filter((r) => r.status === 'waiting');
    if (wait.length) {
      const ids = wait.map((r) => r.x.id);
      el.appendChild(UI.section({ title: `Keep these corrections for ${mt}?`, subtitle: `made for an earlier month; they are not applied to ${mt}'s Holdings until you keep them. Compare each with the file's own value for ${mt}.`,
        actions: [h('button', { class: 'btn btn-sm', onClick: () => { store.decideAdjustments(ids, false); UI.toast(`${plural(ids.length, 'correction')} left out of ${mt}`); } }, `None for ${mt}`),
          h('button', { class: 'btn btn-sm btn-primary', onClick: () => { store.decideAdjustments(ids, true); UI.toast(`${plural(ids.length, 'correction')} kept for ${mt}`); } }, `Keep all for ${mt}`)],
        body: UI.table({ rows: wait, rowKey: (r) => r.x.id, compact: true, filter: false, columns: cols([
          { key: 'fileNow', label: `File value ${mt}`, get: (r) => r.fileNow }, { key: 'value', label: 'Correction', class: 'strong', get: (r) => r.x.value },
          { key: 'for', label: 'Made for', render: (r) => h('span', {}, for_(r)) }, { key: 'reason', label: 'Reason', class: 'wrap', get: (r) => r.x.reason }, { key: 'user', label: 'By', get: (r) => r.x.user },
          { key: 'act', label: '', render: (r) => h('span', { class: 'dp-row-actions' }, h('button', { class: 'btn btn-sm btn-primary', onClick: () => store.decideAdjustments(r.x.id, true) }, 'Keep'), h('button', { class: 'btn btn-sm', onClick: () => store.decideAdjustments(r.x.id, false) }, `Not for ${mt}`)) }]) }) }));
    }
    // applied now
    const on = rows.filter((r) => r.status === 'applied');
    const removeAll = () => { if (!global.confirm(`Remove all ${on.length} corrections applied to ${mt}? Every value goes back to the file's own. They stay in the history below and in the CSV.`)) return; const n = store.removeAdjustments(on.map((r) => r.x.id)); UI.toast(`${plural(n, 'correction')} removed`); };
    el.appendChild(UI.section({ title: `Applied to ${mt}`, subtitle: 'Remove puts the file\'s own value back (an earlier correction of the same field goes too); the history keeps who removed it and when',
      actions: [csvBtn, on.length ? h('button', { class: 'btn btn-sm btn-danger', onClick: removeAll }, ic('x'), 'Remove all') : null],
      body: on.length ? UI.table({ rows: on, rowKey: (r) => r.x.id, compact: true, filter: on.length > 8, columns: cols([
        { key: 'original', label: 'File value', get: (r) => (r.x.table === 'positions' ? r.fileNow : r.x.original) }, { key: 'value', label: 'Correction', class: 'strong', get: (r) => r.x.value },
        { key: 'for', label: 'For', render: (r) => h('span', {}, for_(r)) }, { key: 'reason', label: 'Reason', class: 'wrap', get: (r) => r.x.reason }, { key: 'user', label: 'By', get: (r) => r.x.user },
        { key: 'at', label: 'When', render: (r) => h('span', { class: 'dim' }, when(r.x.at)) },
        { key: 'act', label: '', render: (r) => h('button', { class: 'btn btn-sm btn-danger', title: 'Put the file\'s own value back', onClick: () => { store.removeAdjustments(r.x.id); UI.toast('Correction removed'); } }, 'Remove') }]) })
        : UI.empty(`No correction is applied to ${mt}.`) }));
    // the rest: other months, replaced, removed
    const past = rows.filter((r) => r.status !== 'applied' && r.status !== 'waiting');
    if (past.length) el.appendChild(h('details', { class: 'section dp-history' }, h('summary', {}, `History: ${plural(past.length, 'correction')} not applied to ${mt} (other months, replaced, removed)`),
      UI.table({ rows: past, rowKey: (r) => r.x.id, compact: true, filter: past.length > 8, columns: cols([
        { key: 'status', label: 'Status', render: (r) => UI.badge(r.status === 'other month' ? `not for ${mt}` : r.status, 'muted') },
        { key: 'value', label: 'Correction', get: (r) => r.x.value }, { key: 'for', label: 'For', render: (r) => h('span', {}, for_(r)) },
        { key: 'reason', label: 'Reason', class: 'wrap', get: (r) => r.x.reason }, { key: 'user', label: 'By', get: (r) => r.x.user },
        { key: 'removed', label: 'Removed', render: (r) => h('span', { class: 'dim' }, r.x.reverted ? `${when(r.x.reverted)}${r.x.removedBy ? ' · ' + r.x.removedBy : ''}` : '') },
        { key: 'act', label: '', render: (r) => (r.status === 'other month' && r.x.table === 'positions' ? h('button', { class: 'btn btn-sm', title: `Apply it to ${mt} too`, onClick: () => store.decideAdjustments(r.x.id, true) }, `Keep for ${mt}`) : h('span')) }]) })));
  }

  // =====================================================================================================================
  // Settings
  // =====================================================================================================================
  /** A settings value as display text. */
  function fmtVal(v) {
    if (Array.isArray(v)) return v.map(fmtVal).join(', ');
    if (typeof v === 'number') return v.toLocaleString('en-GB');
    if (isObj(v)) return JSON.stringify(v);
    return String(v);
  }
  /** A CONFIG.views definition as text. */
  function viewDefText(def) {
    if (def === '*') return 'all investors';
    if (def === 'group') return 'group weights';
    if (Array.isArray(def)) return def.map((x) => (Array.isArray(x) ? `${x[0]} × ${fmtW(x[1])}` : `${x} × 1`)).join(' + ');
    return fmtVal(def);
  }

  /** Settings tab: CONFIG (§1 of the calculation file), read-only, with per-browser overrides marked. */
  function settingsTab(el) {
    const C = cfg(), ov = overrides();
    el.appendChild(h('div', { class: 'notice info dp-bar' },
      h('div', {}, h('b', {}, 'Read-only defaults. '), `These settings live in js/calc/aum.js, §1 (CONFIG). The workbook's ${settingsName()} sheet overrides them, and changes made on the `,
        h('a', { href: Scope.href('data', 'setup') }, 'Setup'), ' (the Ownership grid), ', h('a', { href: Scope.href('data', 'formulas') }, 'Formulas'), ' (parameters) and ', h('a', { href: Scope.href('data', 'views') }, 'Views & investors'), ' (FX quote) tabs and the ', h('a', { href: Scope.href('data', 'columns') }, 'Columns'), ' tab (which column each role reads) override both, in this browser.'),
      h('div', { class: 'dp-row-actions' }, h('button', { class: 'btn btn-sm', onClick: exportSettings }, ic('download'), 'Export settings'))));
    if (!Object.keys(C).length) { el.appendChild(UI.empty('The calculation file is not loaded.')); return; }
    const changed = () => UI.badge('overridden here', 'manual', 'an override saved in this browser applies instead'); // a new badge per use
    const scalars = Object.entries(C).filter(([, v]) => !isObj(v) || (Array.isArray(v) && v.every((x) => !isObj(x))));
    const sections = [UI.section({ title: 'General', subtitle: 'single values', body: UI.dl(scalars.map(([k, v]) => [h('code', {}, k),
      h('span', {}, h('b', {}, fmtVal(v)), CONFIG_INFO[k] ? h('span', { class: 'muted' }, ' ' + CONFIG_INFO[k]) : null, (k === 'fxQuote' && ov.fxQuote) || (ov.settings && ov.settings[k] !== undefined) ? [' ', changed()] : null)])) })];
    for (const [k, v] of Object.entries(C)) {
      if (!isObj(v) || scalars.some(([s]) => s === k)) continue;
      const title = CONFIG_TITLES[k] || k;
      let body;
      if (k === 'views') body = UI.table({ rows: Object.entries(v).map(([name, def]) => ({ name, def: viewDefText(def), over: !!(ov.views && ov.views[name] !== undefined) })), compact: true, filter: false, columns: [
        { key: 'name', label: 'View', class: 'strong' }, { key: 'def', label: 'Definition', class: 'wrap' }, { key: 'over', label: '', render: (r) => (r.over ? changed() : h('span')) }] });
      else if (k === 'investors') body = UI.table({ rows: Object.entries(v).map(([label, x]) => ({ label, group: x[0], weight: x[1], over: !!(ov.investors && ov.investors[label]) })), compact: true, filter: false, columns: [
        { key: 'label', label: 'Investor column', class: 'strong' }, { key: 'group', label: 'Group' }, { key: 'weight', label: 'Weight', align: 'right', format: fmtW }, { key: 'over', label: '', render: (r) => (r.over ? changed() : h('span')) }] });
      else if (k === 'regions') {
        const by = new Map();
        Object.entries(v).forEach(([country, region]) => by.set(region, (by.get(region) || []).concat(country)));
        body = UI.table({ rows: Array.from(by, ([region, cs]) => ({ region, countries: cs.join(', ') })).concat([{ region: 'Rest of world', countries: 'every other country' }]), compact: true, filter: false, columns: [
          { key: 'region', label: 'Region', class: 'strong' }, { key: 'countries', label: 'Countries', class: 'wrap' }] });
      } else if (Array.isArray(v)) {
        const keys = U.uniq(v.flatMap((x) => Object.keys(x || {})));
        body = v.length ? UI.table({ rows: v, compact: true, filter: false, columns: keys.map((kk) => ({ key: kk, label: kk, format: (x) => (x === undefined || x === null ? '' : fmtVal(x)) })) }) : UI.empty('none');
      } else body = UI.table({ rows: Object.entries(v).map(([key, val]) => ({ key, val: fmtVal(val) })), compact: true, filter: false, columns: [{ key: 'key', label: 'Key', class: 'mono' }, { key: 'val', label: 'Value', align: 'right' }] });
      sections.push(UI.section({ title, subtitle: `CONFIG.${k}`, body }));
    }
    el.appendChild(h('div', { class: 'dp-settings' }, sections));
  }

  // Tab id → renderer (defined last: the functions above are hoisted, the page renders after this file has run).
  const TAB_RENDER = { setup: setupTab, inputs: inputsTab, columns: columnsTab, mapping: mappingTab, views: viewsTab, formulas: formulasTab, checks: checksTab, tieout: tieoutTab, issues: issuesTab, corrections: correctionsTab, settings: settingsTab };
})(window);
