'use strict';

const assert = require('assert');
const BarStock = require('../app.js');

const results = [];
function test(name, fn) {
  try {
    fn();
    results.push({ name, ok: true });
    console.log(`PASS: ${name}`);
  } catch (err) {
    results.push({ name, ok: false, err });
    console.error(`FAIL: ${name} -> ${err && err.message ? err.message : err}`);
  }
}

// ---------------------------------------------------------------------------
// Continue opening mode + Transfer In rule
// ---------------------------------------------------------------------------
test('Continue mode carries real closing as opening while Transfer In stays Stock Lvl - B.O.P.', () => {
  const prevMonth = {
    monthId: '2026-07',
    stockItems: [
      { key: 'gin a', code: 'G100', name: 'Gin A', cost: 100, openingQty: 10, transferInQty: 2, totalQty: 12 },
    ],
    closingCounts: { 'gin a': 4.5 },
    estimatedCounts: {},
    report: {
      rows: [
        { key: 'gin a', code: 'G100', name: 'Gin A', cost: 100, closingQty: 4.5 },
      ],
    },
  };
  // New report says B.O.P.=6.0, Stock Lvl=11.0 -> report Transfer In = 5.0
  const newStock = [
    { key: 'gin a renamed', code: 'G100', name: 'Gin A Renamed', cost: 100, bopQty: 6.0, stockTotalQty: 11.0, stockTransferInQty: 5.0, openingQty: 6.0, transferInQty: 5.0 },
  ];

  const res = BarStock.applyOpeningMode(newStock, prevMonth, { mode: 'continue' });
  assert.strictEqual(res.unresolvedIssues.length, 0);
  const item = res.items[0];
  // Opening = prev closing (4.5), NOT new B.O.P. (6.0)
  assert.strictEqual(item.openingQty, 4.5);
  // Transfer In MUST stay Stock Lvl - B.O.P. (11.0 - 6.0 = 5.0), NEVER 11.0 - 4.5 = 6.5!
  assert.strictEqual(item.transferInQty, 5.0);
  assert.strictEqual(item.totalQty, 9.5);
  // Comparison: qtyDiff = newBop - prevClosing = 6.0 - 4.5 = +1.5; valueDiff = +150
  assert.strictEqual(res.comparison.rows[0].matchedBy, 'code');
  assert.strictEqual(res.comparison.rows[0].qtyDiff, 1.5);
  assert.strictEqual(res.comparison.rows[0].valueDiff, 150);
  // Input array must not be mutated
  assert.strictEqual(newStock[0].openingQty, 6.0);
});

// ---------------------------------------------------------------------------
// Start fresh opening mode
// ---------------------------------------------------------------------------
test('Start fresh mode uses new report B.O.P. as opening and still produces comparison', () => {
  const prevMonth = {
    monthId: '2026-07',
    closingCounts: { 'rum b': 8 },
    estimatedCounts: {},
    report: {
      rows: [
        { key: 'rum b', code: 'R200', name: 'Rum B', cost: 50, closingQty: 8 },
      ],
    },
  };
  const newStock = [
    { key: 'rum b', code: 'R200', name: 'Rum B', cost: 50, bopQty: 10, stockTotalQty: 14, stockTransferInQty: 4, openingQty: 10, transferInQty: 4 },
  ];

  const res = BarStock.applyOpeningMode(newStock, prevMonth, { mode: 'fresh' });
  assert.strictEqual(res.unresolvedIssues.length, 0);
  assert.strictEqual(res.items[0].openingQty, 10);
  assert.strictEqual(res.items[0].transferInQty, 4);
  assert.strictEqual(res.items[0].totalQty, 14);
  assert.strictEqual(res.comparison.mode, 'fresh');
  assert.strictEqual(res.comparison.rows[0].qtyDiff, 2);
  assert.strictEqual(res.comparison.rows[0].valueDiff, 100);
});

// ---------------------------------------------------------------------------
// Blank & Estimated closing counts do not carry over silently
// ---------------------------------------------------------------------------
test('Continue mode flags blank and Estimated prev closing counts until decided', () => {
  const prevMonth = {
    monthId: '2026-07',
    closingCounts: { 'vodka est': 3.25 },
    estimatedCounts: { 'vodka est': true },
    report: {
      rows: [
        { key: 'vodka est', code: 'V100', name: 'Vodka Est', cost: 90, closingQty: 3.25 },
        { key: 'wine blank', code: 'W100', name: 'Wine Blank', cost: 40, closingQty: null },
      ],
    },
  };
  const newStock = [
    { key: 'vodka est', code: 'V100', name: 'Vodka Est', cost: 90, bopQty: 5, stockTotalQty: 8, stockTransferInQty: 3, openingQty: 5, transferInQty: 3 },
    { key: 'wine blank', code: 'W100', name: 'Wine Blank', cost: 40, bopQty: 2, stockTotalQty: 6, stockTransferInQty: 4, openingQty: 2, transferInQty: 4 },
  ];

  const pending = BarStock.applyOpeningMode(newStock, prevMonth, { mode: 'continue' });
  assert.strictEqual(pending.unresolvedIssues.length, 2);
  assert.strictEqual(pending.unresolvedIssues[0].reason, 'estimated');
  assert.strictEqual(pending.unresolvedIssues[1].reason, 'blank');
  // Must NOT silently apply estimated 3.25 before decision
  assert.strictEqual(pending.items[0].openingQty, 5);

  const resolved = BarStock.applyOpeningMode(newStock, prevMonth, {
    mode: 'continue',
    decisions: {
      'vodka est': { action: 'custom', value: 4 },
      'wine blank': { action: 'blank' },
    },
  });
  assert.strictEqual(resolved.unresolvedIssues.length, 0);
  assert.strictEqual(resolved.items[0].openingQty, 4);
  assert.strictEqual(resolved.items[0].transferInQty, 3);
  assert.strictEqual(resolved.items[0].totalQty, 7);
  assert.strictEqual(resolved.items[1].openingQty, 0);
  assert.strictEqual(resolved.items[1].transferInQty, 4);
  assert.strictEqual(resolved.items[1].totalQty, 4);
});

// ---------------------------------------------------------------------------
// Item matching: code-first, name fallback, missing, added & duplicate codes
// ---------------------------------------------------------------------------
test('matchItemsForCarryOver matches by code first, then name, and reports missing, new and duplicate codes', () => {
  const prevRows = [
    { key: 'old gin name', code: 'C001', name: 'Old Gin Name' },
    { key: 'no code wine', code: '', name: 'House Wine  Red' },
    { key: 'discontinued rum', code: 'C999', name: 'Discontinued Rum' },
    { key: 'dup a', code: 'DUP', name: 'Dup Alpha' },
    { key: 'dup b', code: 'DUP', name: 'Dup Beta' },
  ];
  const newStock = [
    { key: 'new gin label', code: 'c001', name: 'New Gin Label' },
    { key: 'house wine red', code: '', name: 'house wine red' },
    { key: 'brand new tequila', code: 'C555', name: 'Brand New Tequila' },
    { key: 'dup a', code: 'DUP', name: 'Dup Alpha' },
    { key: 'dup c', code: 'DUP', name: 'Dup Gamma' },
  ];

  const m = BarStock.matchItemsForCarryOver(prevRows, newStock);
  // C001 matched by code even though name changed
  const ginPair = m.matched.find((x) => x.next.code.toUpperCase() === 'C001');
  assert.ok(ginPair && ginPair.matchedBy === 'code');
  // House Wine matched by normalized name
  const winePair = m.matched.find((x) => x.next.key === 'house wine red');
  assert.ok(winePair && winePair.matchedBy === 'name');
  // Dup Alpha matched by name fallback while DUP flagged as duplicate on BOTH sides
  const dupAlphaPair = m.matched.find((x) => x.next.key === 'dup a');
  assert.ok(dupAlphaPair && dupAlphaPair.matchedBy === 'name');
  // Missing includes Discontinued Rum & Dup Beta
  assert.ok(m.missing.some((x) => x.code === 'C999'));
  assert.ok(m.missing.some((x) => x.name === 'Dup Beta'));
  // Added includes Brand New Tequila & Dup Gamma
  assert.ok(m.added.some((x) => x.code === 'C555'));
  assert.ok(m.added.some((x) => x.name === 'Dup Gamma'));
  // Duplicates reported on both prev and new sides
  assert.strictEqual(m.duplicates.length, 2);
  assert.strictEqual(m.duplicates[0].code, 'DUP');
  assert.strictEqual(m.duplicates[1].code, 'DUP');
});

// ---------------------------------------------------------------------------
// Migration from localStorage["barstock_7sb_v2"] without mutating original
// ---------------------------------------------------------------------------
test('migrateLegacyState converts barstock_7sb_v2 without mutating the original object', () => {
  const legacy = {
    locked: true,
    dataPeriod: '10/29/2026 - 11/30/2026',
    recipes: { 'mock drink': { salesName: 'Mock Drink', ignored: false, ingredients: [{ stockName: 'Gin A', ml: 30 }] } },
    stockMeta: { 'gin a': { sizeMl: 750, type: 'bottle', cost: 100 } },
    closingCounts: { 'gin a': 5 },
    closingBreakdown: { 'gin a': { full: 5, openMl: 0 } },
    estimatedCounts: { 'gin a': true },
    transferOuts: { 'gin a': 1 },
    notes: { 'gin a': { justification: 'Test note', actionPlan: '' } },
    settings: { periodLabel: 'Nov 2026', incTobacco: false, currency: 'AED' },
  };
  const before = JSON.stringify(legacy);

  const mig = BarStock.migrateLegacyState(legacy);
  assert.strictEqual(mig.monthId, '2026-11');
  assert.ok(mig.monthRecord);
  assert.strictEqual(mig.monthRecord.closingCounts['gin a'], 5);
  assert.strictEqual(mig.monthRecord.estimatedCounts['gin a'], true);
  assert.strictEqual(mig.monthRecord.transferOuts['gin a'], 1);
  assert.strictEqual(mig.globalMeta.locked, true);
  // Preserves user's saved incTobacco: false
  assert.strictEqual(mig.globalMeta.settings.incTobacco, false);
  // Original object untouched
  assert.strictEqual(JSON.stringify(legacy), before);
});

// ---------------------------------------------------------------------------
// Trends calculation (shortage in AED by month + repeat shortages in 2+ months)
// ---------------------------------------------------------------------------
test('computeTrendsData calculates shortage AED by month and items short in 2+ months', () => {
  const months = {
    '2026-08': {
      monthId: '2026-08',
      periodLabel: 'Aug 2026',
      status: 'open',
      openingMode: 'continue',
      report: {
        summary: { shortageValue: -350, overageValue: 50, totalVarianceValue: -300, shortageCount: 2 },
        rows: [
          { code: 'G1', name: 'Gin 1', status: 'shortage', variationQty: -2, variationValue: -200 },
          { code: 'V1', name: 'Vodka 1', status: 'shortage', variationQty: -1, variationValue: -150 },
        ],
      },
    },
    '2026-07': {
      monthId: '2026-07',
      periodLabel: 'Jul 2026',
      status: 'closed',
      openingMode: 'fresh',
      report: {
        summary: { shortageValue: -100, overageValue: 0, totalVarianceValue: -100, shortageCount: 1 },
        rows: [
          { code: 'G1', name: 'Gin 1', status: 'shortage', variationQty: -1, variationValue: -100 },
        ],
      },
    },
  };

  const t = BarStock.computeTrendsData(months);
  assert.deepStrictEqual(t.byMonth.map((m) => m.monthId), ['2026-07', '2026-08']);
  assert.strictEqual(t.byMonth[0].shortageAed, 100);
  assert.strictEqual(t.byMonth[1].shortageAed, 350);
  assert.strictEqual(t.maxMonthlyShortageAed, 350);
  assert.strictEqual(t.repeatShortages.length, 1);
  assert.strictEqual(t.repeatShortages[0].code, 'G1');
  assert.strictEqual(t.repeatShortages[0].monthCount, 2);
  assert.strictEqual(t.repeatShortages[0].totalShortageAed, 300);
});

const failed = results.filter((r) => !r.ok);
console.log(`\nSummary: ${results.length - failed.length}/${results.length} passed`);
if (failed.length) {
  process.exit(1);
}
