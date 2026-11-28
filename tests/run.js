// kwapo money tests. Pulls the real functions out of ../app.js by name and runs
// them against small fakes, so the tests can't drift from the shipped code.
// Add a case: write t('what it checks', () => { ... eq(actual, expected) ... }).
(async function () {
  const src = await (await fetch('../app.js?t=' + Date.now(), { cache: 'no-store' })).text();

  // Source of `function name(...) {...}` (or async), found by brace matching.
  function fnSrc(name) {
    const re = new RegExp('(^|\\n)(async\\s+)?function\\s+' + name.replace(/\$/g, '\\$') + '\\s*\\(');
    const m = re.exec(src);
    if (!m) throw new Error('function not found in app.js: ' + name);
    const start = m.index + m[1].length;
    let i = src.indexOf('{', src.indexOf(')', start)), depth = 0, q = null;
    for (; i < src.length; i++) {
      const c = src[i];
      if (q) { if (c === '\\') { i++; continue; } if (c === q) q = null; continue; }
      if (c === "'" || c === '"') { q = c; continue; }
      if (c === '{') depth++;
      else if (c === '}' && --depth === 0) return src.slice(start, i + 1);
    }
    throw new Error('unbalanced braces in ' + name);
  }
  // Builds the named functions inside one scope with the given globals.
  function load(names, env) {
    const keys = Object.keys(env);
    const body = names.map(fnSrc).join('\n') + '\nreturn {' + names.join(',') + '};';
    return new Function(...keys, body)(...keys.map(k => env[k]));
  }

  const results = [];
  async function t(name, fn) {
    try { await fn(); results.push({ name, ok: true }); }
    catch (e) { results.push({ name, ok: false, err: e && e.message || String(e) }); }
  }
  function eq(a, b, msg) {
    const A = JSON.stringify(a), B = JSON.stringify(b);
    if (A !== B) throw new Error((msg ? msg + ': ' : '') + 'expected ' + B + ', got ' + A);
  }
  const near = (a, b, tol, msg) => { if (!(Math.abs(a - b) <= tol)) throw new Error((msg ? msg + ': ' : '') + `expected ${b} ±${tol}, got ${a}`); };

  const toLocalISO = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  const ymd = (y, m, d) => `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;

  // ── Amount fields ───────────────────────────────────────────────────────
  const A = load(['_arith', '_evalExpr'], {});
  await t('plain numbers pass through', () => { eq(A._evalExpr('1500'), '1500'); eq(A._evalExpr(''), ''); });
  await t('commas and currency signs are ignored', () => { eq(A._evalExpr('₦1,250,000'), '1250000'); eq(A._evalExpr('$12.50'), '12.50'); });
  await t('k and m shorthands', () => { eq(A._evalExpr('5k'), '5000'); eq(A._evalExpr('2.5m'), '2500000'); eq(A._evalExpr('1.5k+500'), '2000'); });
  await t('sums follow operator precedence', () => { eq(A._evalExpr('2+3*4'), '14'); eq(A._evalExpr('(2+3)*4'), '20'); eq(A._evalExpr('10/4'), '2.5'); eq(A._evalExpr('-5+10'), '5'); });
  await t('results round to kobo', () => { eq(A._evalExpr('10/3'), '3.33'); eq(A._evalExpr('0.1+0.2'), '0.3'); });
  await t('malformed input is left as typed, never evaluated', () => {
    eq(A._evalExpr('5*'), '5*'); eq(A._evalExpr('(2'), '(2'); eq(A._evalExpr('1.2.3'), '1.2.3'); eq(A._evalExpr('alert(1)'), 'alert(1)');
  });
  await t('division by zero does not produce a number', () => { eq(A._evalExpr('5/0'), '5/0'); });

  // ── Repeating bills ─────────────────────────────────────────────────────
  let today = '2026-11-10';
  const R = load(['_parseYmd', 'nextRunDate', 'isDueThisMonth', '_recurMonthly'], {
    toLocalISO, todayStr: () => today,
  });
  await t('monthly bills keep their day, clamped to short months', () => {
    eq(R.nextRunDate('monthly', '2026-01-31', 31), '2026-02-28');
    eq(R.nextRunDate('monthly', '2026-02-28', 31), '2026-03-31');
    eq(R.nextRunDate('monthly', '2028-01-31', 31), '2028-02-29');
  });
  await t('weekly, quarterly and yearly steps, across year ends', () => {
    eq(R.nextRunDate('weekly', '2026-12-29', 29), '2027-01-05');
    eq(R.nextRunDate('quarterly', '2026-11-15', 15), '2027-02-15');
    eq(R.nextRunDate('annually', '2026-03-01', 1), '2027-03-01');
  });
  await t('due this month includes overdue, excludes next month', () => {
    eq(R.isDueThisMonth('2026-10-01'), true); eq(R.isDueThisMonth('2026-11-30'), true);
    eq(R.isDueThisMonth('2026-12-01'), false); eq(R.isDueThisMonth(''), false);
  });
  await t('monthly equivalents of repeating amounts', () => {
    eq(R._recurMonthly({ amount: 1200, frequency: 'annually' }), 100);
    eq(R._recurMonthly({ amount: 300, frequency: 'quarterly' }), 100);
    near(R._recurMonthly({ amount: 100, frequency: 'weekly' }), 433.33, 0.01);
  });

  // ── Interest ────────────────────────────────────────────────────────────
  const days = (m, y) => new Date(y, m, 0).getDate();
  const I = load(['_interestRange'], {
    _ymd: ymd,
    _dayBalances: (key, m, y) => new Array(days(m, y)).fill(1000000),   // a steady ₦1m
  });
  await t('simple daily interest on a steady balance', () => {
    near(I._interestRange('cash:X', 18.25, 'daily', '2026-01-01', '2026-01-11'), 1000000 * 0.1825 / 365 * 10, 0.001);
  });
  await t('interest spans month ends and stops before the end date', () => {
    near(I._interestRange('cash:X', 36.5, 'daily', '2026-01-30', '2026-02-02'), 1000000 * 0.365 / 365 * 3, 0.001);
  });
  await t('daily compounding earns slightly more than simple', () => {
    const s = I._interestRange('cash:X', 20, 'daily', '2026-01-01', '2026-07-01');
    const c = I._interestRange('cash:X', 20, 'daily_compound', '2026-01-01', '2026-07-01');
    if (!(c > s)) throw new Error(`compound ${c} should exceed simple ${s}`);
  });
  await t('no interest for zero rate, empty or reversed ranges', () => {
    eq(I._interestRange('cash:X', 0, 'daily', '2026-01-01', '2026-02-01'), 0);
    eq(I._interestRange('cash:X', 10, 'daily', '2026-02-01', '2026-01-01'), 0);
    eq(I._interestRange('cash:X', 10, 'daily', '', '2026-01-01'), 0);
  });

  // ── Balance corrections carry into later months ─────────────────────────
  // A fake Firestore holding month docs, with field increments.
  function fakeDb(docs) {
    const INC = Symbol('inc');
    const ref = id => ({
      id,
      async get() { return { exists: id in docs, data: () => ({ ...docs[id] }) }; },
      async set(data, opts) {
        const cur = opts && opts.merge ? { ...(docs[id] || {}) } : {};
        for (const k in data) cur[k] = data[k] && data[k][INC] != null ? (cur[k] || 0) + data[k][INC] : data[k];
        docs[id] = cur;
      },
    });
    return {
      docs, FV: { increment: n => ({ [INC]: n }) },
      db: { collection: () => ({ doc: ref, where: (f, op, v) => ({ async get() {
        const ids = Object.keys(docs).filter(id => id > v).sort();
        return { empty: !ids.length, docs: ids.map(ref).map(r => ({ id: r.id, ref: r })) };
      } }) }) },
    };
  }
  function balanceEnv(docs, cache) {
    const f = fakeDb(docs);
    const store = { ...cache };
    const S = { cashMonth: 11, cashYear: 2026, dashMonth: 11, dashYear: 2026, cash: {} };
    const env = {
      db: f.db, FV: f.FV, S, VAULT: { docIdPath: () => '__id__' },
      sid: (m, y) => `${y}-${String(m).padStart(2, '0')}`,
      CK: { cash: (m, y) => `cash_${y}_${m}` },
      cGet: k => store[k] ? JSON.parse(JSON.stringify(store[k])) : null, cSet: (k, v) => { store[k] = v; },
      _dbReady: () => true, _markCashDirty() {}, _clearCashDirty() {}, _rippleQueueAdd() {},
      renderCashPage() {}, renderDashboard() {}, runBalanceAudit() {}, toast() {}, askSheet: async () => true,
    };
    return { env, docs, store, S };
  }
  await t('audit fix carries the correction into every later month', async () => {
    const { env, docs } = balanceEnv({
      '2026-09': { GTB: 100000 }, '2026-10': { GTB: 50000, Kuda: 7000 },
      '2026-11': { GTB: 80000, Kuda: 9000 }, '2026-12': { GTB: 90000 },
    }, {});
    const B = load(['_rippleCashForward', 'auditFix'], env);
    await B.auditFix('GTB', 60000, 10, 2026);      // October was 10,000 short
    eq(docs['2026-10'].GTB, 60000, 'October');
    eq(docs['2026-11'].GTB, 90000, 'November moves by the same 10,000');
    eq(docs['2026-12'].GTB, 100000, 'December too');
    eq(docs['2026-09'].GTB, 100000, 'earlier months untouched');
    eq(docs['2026-11'].Kuda, 9000, 'other accounts untouched');
  });
  await t('audit fix measures the change against the server, not a stale cache', async () => {
    const { env, docs } = balanceEnv(
      { '2026-10': { GTB: 50000 }, '2026-11': { GTB: 80000 } },
      { cash_2026_10: { GTB: 20000, Kuda: 1 } });   // cached copy out of date
    const B = load(['_rippleCashForward', 'auditFix'], env);
    await B.auditFix('GTB', 60000, 10, 2026);
    eq(docs['2026-11'].GTB, 90000, 'carried +10,000 (not +40,000)');
    eq('Kuda' in docs['2026-10'], false, 'stale cached fields are not written back');
  });

  // ── v4.12: names inside click handlers (S3) ─────────────────────────────
  // Arrow-function helpers aren't found by fnSrc, so these copy the one-liners.
  const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  const Q = load(['jsq'], {});
  const jsAttr = s => esc(Q.jsq(s == null ? '' : s));
  await t('jsAttr: a double quote cannot end the attribute', () => {
    const div = document.createElement('div');
    div.innerHTML = `<button onclick="window.__got('${jsAttr('Q" data-pwn="1')}')">x</button>`;
    eq(div.querySelectorAll('[data-pwn]').length, 0, 'no stray attribute');
    let got = null; window.__got = v => { got = v; };
    div.querySelector('button').click();
    eq(got, 'Q" data-pwn="1', 'the handler gets the exact name back');
  });
  await t("jsAttr: quotes, backslashes and tags round-trip", () => {
    const div = document.createElement('div');
    const name = `Mama's "Spot" \\ <b>`;
    div.innerHTML = `<button onclick="window.__got('${jsAttr(name)}')">x</button>`;
    let got = null; window.__got = v => { got = v; };
    div.querySelector('button').click();
    eq(got, name);
  });

  // ── v4.12: backup files are checked before restoring (S3) ───────────────
  const BK = load(['_bkClean', '_bkRecords', '_bkMonthOk'], {});
  await t('backup: keeps plain records, drops junk and caps long text', () => {
    const r = BK._bkRecords([{ a: 1, s: 'x'.repeat(3000) }, 'str', null, [1, 2], { n: Infinity }]);
    eq(r.length, 2, 'only the two objects');
    eq(r[0].s.length, 2000, 'long text capped');
    eq(r[1].n, 0, 'non-finite number zeroed');
  });
  await t('backup: prototype-polluting keys are dropped', () => {
    const r = BK._bkRecords([JSON.parse('{"__proto__":{"x":1},"ok":2}')]);
    eq(Object.keys(r[0]), ['ok']);
    eq(({}).x, undefined);
  });
  await t('backup: month rows need a real month and year', () => {
    eq(BK._bkMonthOk({ month: 3, year: 2026 }), true);
    eq(BK._bkMonthOk({ month: 13, year: 2026 }), false);
    eq(BK._bkMonthOk({ month: '3', year: '2026' }), true);
    eq(BK._bkMonthOk({ year: 2026 }), false);
  });

  // ── v4.12: which months the AI gets in detail (S6) ──────────────────────
  const fk = (m, y) => `${y}-${String(m).padStart(2, '0')}`;
  const M = load(['_aiMonthsFor'], { appNow: () => new Date(2026, 10, 15), fxKey: fk });
  const ms = q => [...M._aiMonthsFor(q)].sort();
  await t('AI months: a question naming no month gets the last 3', () => { eq(ms('Where can I cut back?'), ['2026-09', '2026-10', '2026-11']); });
  await t('AI months: a named month, this year or last year if it is still ahead', () => {
    eq(ms('What did I spend on food in March?'), ['2026-03']);
    eq(ms('How was December?'), ['2025-12']);
    eq(ms('Compare March 2025 and March 2026'), ['2025-03', '2026-03']);
  });
  await t('AI months: last month, last N months, a trend', () => {
    eq(ms('How did last month go?'), ['2026-10']);
    eq(ms('My last 2 months'), ['2026-10', '2026-11']);
    eq(ms('Show my spending trend').length, 6);
  });

  // ── v4.12: net worth subtracts what you owe when switched on (X16) ──────
  const L = { S: { loans: [{ amount: 500000, repaid: 100000 }, { amount: 90000, repaid: 0, status: 'settled' }, { amtNGN: 200000, amount: 1, repaid: 50000 }] } };
  const NW = load(['nwLoansOutstanding'], { ...L, getNWConfig: () => ({ includeLoans: true }) });
  await t('net worth: loans outstanding counts unsettled loans only', () => {
    eq(NW.nwLoansOutstanding(), 400000 + 150000);
    eq(NW.nwLoansOutstanding({ includeLoans: false }), 0);
  });

  // ── v4.12: bill reminder dates (F5) ─────────────────────────────────────
  today = '2026-11-10';
  const RB = load(['_parseYmd', 'nextRunDate', '_billDays'], {
    toLocalISO, todayStr: () => today, appNow: () => new Date(2026, 10, 10, 12), _ymd: ymd,
    getRecurring: () => [
      { type: 'expense', frequency: 'monthly', nextRun: '2026-11-25', day: 25 },
      { type: 'income', frequency: 'monthly', nextRun: '2026-11-28', day: 28 },
      { type: 'expense', frequency: 'weekly', nextRun: '2026-11-05', day: 5 },
    ],
  });
  await t('reminder dates: bills only, next 90 days, nothing in the past', () => {
    const d = RB._billDays();
    eq(d.includes('2026-11-25') && d.includes('2026-12-25') && d.includes('2027-01-25'), true, 'monthly bill');
    eq(d.includes('2026-11-28'), false, 'income is not a bill');
    eq(d.includes('2026-11-05'), false, 'past date skipped');
    eq(d.includes('2026-11-12'), true, 'weekly bill carries forward');
    eq(d.every(x => x >= today && x <= '2027-02-08'), true, 'within 90 days');
  });

  // ── Report ──────────────────────────────────────────────────────────────
  const failed = results.filter(r => !r.ok).length;
  const sum = document.getElementById('sum');
  sum.textContent = failed ? `${failed} of ${results.length} failed` : `All ${results.length} passed`;
  sum.className = failed ? 'fail' : 'pass';
  document.getElementById('out').innerHTML = results.map(r =>
    `<li class="${r.ok ? 'pass' : 'fail'}">${r.ok ? '✓' : '✗'} ${r.name.replace(/</g, '&lt;')}</li>` +
    (r.ok ? '' : `<pre>${r.err.replace(/</g, '&lt;')}</pre>`)).join('');
  window.__testResults = { passed: results.length - failed, failed, results };
})().catch(e => {
  document.getElementById('sum').textContent = 'Test harness error: ' + e.message;
  document.getElementById('sum').className = 'fail';
  window.__testResults = { error: e.message };
});
