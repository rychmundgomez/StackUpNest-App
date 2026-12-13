// Pure-function tests for the Apps Script code. No dependencies.
// Run from the repo root:  node tests/run.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');

function load(file, names) {
  const src = fs.readFileSync(file, 'utf8');
  const out = names.map(n => {
    const a = src.indexOf('function ' + n + '(');
    if (a < 0) throw new Error(n + ' not found in ' + file);
    let d = 0, i = src.indexOf('{', a);
    for (; i < src.length; i++) { if (src[i] === '{') d++; else if (src[i] === '}' && --d === 0) break; }
    return src.slice(a, i + 1);
  }).join('\n');
  const ctx = { _MAX_TXN_AMOUNT: 10000000 };
  vm.createContext(ctx); vm.runInContext(out, ctx);
  return ctx;
}

let pass = 0, fail = 0;
function t(name, fn) {
  try { fn(); pass++; } catch (e) { fail++; console.log('FAIL ' + name + '\n   ' + e.message); }
}
const ymd = d => d.getFullYear() + '-' + (d.getMonth() + 1) + '-' + d.getDate();

const A = load('ADMIN/AdminPortal_01_Core.gs', ['_normalizePhone_', '_safeDate_', '_money_', '_ledgerDate_']);
const L = load('ADMIN/AdminPortal_05_Contributions_Loans.gs', ['_addMonths_']);
const S = load('ADMIN/AdminPortal_07_Repayments_Installments_Penalties.gs', ['_loanStatusAfter_']);
const E = load('ADMIN/AdminEmailService.gs', ['_e_', '_html_', '_infoRow_']);
const M = load('PORTAL/MomoContribution.gs', ['_toLocalPhone_', '_moolreChannel_']);
const P = load('PORTAL/MemberPortal.gs', ['_addMonths_', '_normalizePhone_']);

t('moolre: phone to local 0-prefixed format', () => {
  assert.strictEqual(M._toLocalPhone_('+233 24 412 3456'), '0244123456');
  assert.strictEqual(M._toLocalPhone_('244123456'), '0244123456');
  assert.strictEqual(M._toLocalPhone_('0244123456'), '0244123456');
});
t('moolre: network detected from prefix, override wins', () => {
  assert.strictEqual(M._moolreChannel_('0244123456'), 'MTN');
  assert.strictEqual(M._moolreChannel_('0201234567'), 'TELECEL');
  assert.strictEqual(M._moolreChannel_('0261234567'), 'AT');
  assert.strictEqual(M._moolreChannel_('0244123456', 'telecel'), 'TELECEL');
  assert.strictEqual(M._moolreChannel_('0301234567'), '');
});

t('money: plain and comma figures', () => {
  assert.strictEqual(A._money_('1,250.505', 'x'), 1250.51);
  assert.strictEqual(A._money_(200, 'x'), 200);
});
t('money: rejects bad input', () => {
  ['', null, 'abc', -5, 0, 20000000].forEach(v => assert.throws(() => A._money_(v, 'Amount')));
  assert.strictEqual(A._money_(0, 'x', { allowZero: true }), 0);
});
t('ledger date: future and ancient dates rejected', () => {
  const next = new Date(); next.setDate(next.getDate() + 2);
  assert.throws(() => A._ledgerDate_(next, 'Date'));
  assert.throws(() => A._ledgerDate_('1999-05-01', 'Date'));
  assert.strictEqual(A._ledgerDate_('2026-01-15', 'Date').getFullYear(), 2026);
});
t('phone: 233 / 0 / bare forms match', () => {
  ['+233 24 123 4567', '0241234567', '241234567'].forEach(p => assert.strictEqual(A._normalizePhone_(p), '241234567'));
  assert.strictEqual(P._normalizePhone_('0241234567'), A._normalizePhone_('233241234567'));
});
t('addMonths: month-end clamps instead of overflowing', () => {
  [L, P].forEach(m => {
    assert.strictEqual(ymd(m._addMonths_(new Date(2026, 0, 31), 1)), '2026-2-28');
    assert.strictEqual(ymd(m._addMonths_(new Date(2028, 0, 31), 1)), '2028-2-29');
    assert.strictEqual(ymd(m._addMonths_(new Date(2026, 11, 15), 1)), '2027-1-15');
    assert.strictEqual(ymd(m._addMonths_(new Date(2026, 7, 31), 6)), '2027-2-28');
  });
});
t('loan status after payment keeps Overdue until cleared', () => {
  assert.strictEqual(S._loanStatusAfter_('Overdue', 100, 50), 'Overdue');
  assert.strictEqual(S._loanStatusAfter_('Overdue', 0, 500), 'Paid');
  assert.strictEqual(S._loanStatusAfter_('Active', 100, 50), 'Partial');
  assert.strictEqual(S._loanStatusAfter_('Active', 300, 0), 'Active');
  assert.strictEqual(S._loanStatusAfter_('Partial', -0.001, 300), 'Paid');
});
t('email rows escape member text but keep trusted html', () => {
  const row = E._infoRow_('Name', '<script>x</script> & "co"');
  assert.ok(row.includes('&lt;script&gt;x&lt;/script&gt; &amp; &quot;co&quot;'));
  assert.ok(!row.includes('<script>'));
  assert.ok(E._infoRow_('Status', E._html_('<b>Paid</b>')).includes('<b>Paid</b>'));
});

const B = load('ADMIN/AdminPortal_10_Agreements_Backups.gs', ['_backupsToTrash_']);
B.KEEP_BACKUPS_COUNT = 14;
t('backup pruning keeps recent dailies, one per month for 2 years, one per year forever', () => {
  const now = new Date(2026, 11, 7), bks = [];
  for (let d = 0; d < 1200; d++) { const x = new Date(now); x.setDate(x.getDate() - d); bks.push({ date: x, id: d }); }
  const gone = new Set(B._backupsToTrash_(bks, now).map(b => b.id));
  const kept = bks.filter(b => !gone.has(b.id));
  for (let d = 0; d < 14; d++) assert.ok(!gone.has(d), 'daily ' + d);
  const months = new Set(kept.filter(b => b.date >= new Date(2025, 0, 1)).map(b => b.date.getFullYear() + '-' + b.date.getMonth()));
  assert.strictEqual(months.size, 24);
  [2023, 2024, 2025, 2026].forEach(y => assert.ok(kept.some(b => b.date.getFullYear() === y), 'year ' + y));
  assert.ok(kept.length < 50);
});

console.log(pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
