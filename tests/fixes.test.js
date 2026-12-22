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
// Fix 1: computeVarianceReport flags incomplete recipes instead of dropping
// ---------------------------------------------------------------------------
test('Fix 1: cocktail with one missing stock ingredient is flagged incomplete and not counted mapped', () => {
  const stock = [
    {
      name: 'Sample Gin 750ml',
      key: BarStock.normKey('Sample Gin 750ml'),
      code: 'G001',
      stockSizeLabel: 'BTL 750ML',
      group: 'Beverage',
      typeLabel: 'Spirits',
      openingQty: 5,
      transferInQty: 2,
      totalQty: 7,
      sizeMl: 750,
      type: 'bottle',
      cost: 100,
    },
  ];
  const sales = [
    { name: 'Test Negroni', key: BarStock.normKey('Test Negroni'), qty: 10, category: 'Cocktails' },
    { name: 'Gin Single', key: BarStock.normKey('Gin Single'), qty: 4, category: 'Gin' },
  ];
  const recipes = {
    [BarStock.normKey('Test Negroni')]: {
      salesName: 'Test Negroni',
      ignored: false,
      ingredients: [
        { stockName: 'Sample Gin 750ml', ml: 30 },
        { stockName: 'Missing Vermouth 750ml', ml: 30 },
      ],
    },
    [BarStock.normKey('Gin Single')]: {
      salesName: 'Gin Single',
      ignored: false,
      ingredients: [{ stockName: 'Sample Gin 750ml', ml: 30 }],
    },
  };

  const rep = BarStock.computeVarianceReport(stock, sales, recipes, { [stock[0].key]: 6 }, {});
  assert.strictEqual(rep.summary.incompleteRecipeCount, 1);
  assert.strictEqual(rep.incompleteRecipes.length, 1);
  assert.strictEqual(rep.incompleteRecipes[0].salesName, 'Test Negroni');
  assert.deepStrictEqual(rep.incompleteRecipes[0].missingIngredients, ['Missing Vermouth 750ml']);
  assert.deepStrictEqual(rep.incompleteRecipes[0].validIngredients, ['Sample Gin 750ml']);
  // Only fully valid "Gin Single" counts as mapped
  assert.strictEqual(rep.summary.mappedSalesCount, 1);
  // Valid ingredient is still deducted (10*30 + 4*30 = 420 ml)
  const ginRow = rep.rows[0];
  assert.strictEqual(ginRow.soldRaw, 420);
  // Variance sign convention check: Total = 5 + 2 - 0 = 7; Consumption = 7 - 6 = 1; Variation = Sales - Consumption
  assert.strictEqual(ginRow.totalQty, 7);
  assert.strictEqual(ginRow.consumptionQty, 1);
  assert.ok(Math.abs(ginRow.variationQty - (420 / 750 - 1)) < 1e-9);
});

test('Fix 1: recipe where ALL ingredients are missing is both incomplete and unmapped', () => {
  const stock = [
    { name: 'Sample Vodka 750ml', key: BarStock.normKey('Sample Vodka 750ml'), code: 'V001', openingQty: 3, transferInQty: 0, totalQty: 3, sizeMl: 750, type: 'bottle', cost: 80 },
  ];
  const sales = [
    { name: 'Ghost Drink', key: BarStock.normKey('Ghost Drink'), qty: 2, category: 'Cocktails' },
  ];
  const recipes = {
    [BarStock.normKey('Ghost Drink')]: {
      salesName: 'Ghost Drink',
      ignored: false,
      ingredients: [{ stockName: 'Discontinued Rum 750ml', ml: 45 }],
    },
  };
  const rep = BarStock.computeVarianceReport(stock, sales, recipes, {}, {});
  assert.strictEqual(rep.summary.incompleteRecipeCount, 1);
  assert.strictEqual(rep.summary.unmappedSalesCount, 1);
  assert.strictEqual(rep.summary.mappedSalesCount, 0);
  assert.deepStrictEqual(rep.incompleteRecipes[0].missingIngredients, ['Discontinued Rum 750ml']);
});

// ---------------------------------------------------------------------------
// Fix 4: parseTransferReportMatrix strict 7SB source/destination filtering
// ---------------------------------------------------------------------------
test('Fix 4: transfers between two other outlets are ignored and counted', () => {
  const matrix = [
    ['Transfer Number', 'Product Code', 'Product Description', 'Status', 'Cost Centre From', 'Cost Centre To', 'Request Quantity', 'Transfer Quantity', 'Unit Cost'],
    ['TR-001', 'B100', 'Mock Lager Keg 30L', 'Transfer Approved', '1001 Main Store', '2602 7SB', 3, 3, 900],
    ['TR-002', 'B100', 'Mock Lager Keg 30L', 'Transfer Approved', '2602 7SB', '3005 Pool Bar', 1, 1, 900],
    ['TR-003', 'B100', 'Mock Lager Keg 30L', 'Transfer Approved', '1001 Main Store', '3005 Pool Bar', 5, 5, 900],
    ['TR-004', 'B100', 'Mock Lager Keg 30L', 'Transfer Approved', '2602 7SB', '2602 7SB', 2, 2, 900],
    ['TR-005', 'B100', 'Mock Lager Keg 30L', 'Request Approved', '1001 Main Store', '3005 Pool Bar', 4, 0, 900],
  ];
  const parsed = BarStock.parseTransferReportMatrix(matrix, 1, '2602');
  assert.strictEqual(parsed.byCode.B100.transferIn, 3);
  assert.strictEqual(parsed.byCode.B100.transferOut, 1);
  assert.strictEqual(parsed.approvedCount, 2);
  assert.strictEqual(parsed.approvedOutCount, 1);
  assert.strictEqual(parsed.ignoredOtherOutletCount, 3);
});

test('Fix 4: keeps current "in" fallback when from/to columns are missing', () => {
  const matrix = [
    ['Transfer Number', 'Product Code', 'Product Description', 'Status', 'Transfer Quantity'],
    ['TR-010', 'S200', 'Mock Gin 700ml', 'Transfer Approved', 6],
  ];
  const parsed = BarStock.parseTransferReportMatrix(matrix, 1, '2602');
  assert.strictEqual(parsed.byCode.S200.transferIn, 6);
  assert.strictEqual(parsed.byCode.S200.transferOut, 0);
  assert.strictEqual(parsed.ignoredOtherOutletCount, 0);
});

// ---------------------------------------------------------------------------
// Fix 5: buildVarianceExportData preserves >= 4 decimals and formats as 0.00
// ---------------------------------------------------------------------------
test('Fix 5: export keeps >= 4 decimal places in cell values with 0.00 number format and Estimated flag', () => {
  const stock = [
    {
      name: 'Sample Whisky 700ml',
      key: BarStock.normKey('Sample Whisky 700ml'),
      code: 'W001',
      stockSizeLabel: 'BTL 700ML',
      group: 'Beverage',
      typeLabel: 'Spirits',
      openingQty: 1.23456,
      transferInQty: 0.33333,
      totalQty: 1.56789,
      sizeMl: 700,
      type: 'bottle',
      cost: 123.4567,
    },
  ];
  const sales = [
    { name: 'Whisky Pour', key: BarStock.normKey('Whisky Pour'), qty: 3, category: 'Whisky' },
  ];
  const recipes = {
    [BarStock.normKey('Whisky Pour')]: {
      salesName: 'Whisky Pour',
      ignored: false,
      ingredients: [{ stockName: 'Sample Whisky 700ml', ml: 33.3333 }],
    },
  };
  const closing = { [stock[0].key]: 1.4256 };
  const rep = BarStock.computeVarianceReport(stock, sales, recipes, closing, { [stock[0].key]: 0.1234 });
  const exp = BarStock.buildVarianceExportData(rep, {}, 'Dec 2026', { [stock[0].key]: true });

  const dataRow = exp.aoa[2];
  // Column F=cost, G=opening, H=in, I=out, K=closing, M=soldRaw, S=Closing Status
  assert.strictEqual(dataRow[5], 123.4567);
  assert.strictEqual(dataRow[6], 1.23456);
  assert.strictEqual(dataRow[7], 0.33333);
  assert.strictEqual(dataRow[8], 0.1234);
  assert.strictEqual(dataRow[10], 1.4256);
  assert.strictEqual(dataRow[12], 99.9999);
  assert.strictEqual(dataRow[18], 'Estimated');

  // Verify cell display formats and live Excel formula sign conventions
  assert.strictEqual(exp.numFormats.F3, '0.00');
  assert.strictEqual(exp.numFormats.G3, '0.00');
  assert.strictEqual(exp.numFormats.H3, '0.00');
  assert.strictEqual(exp.numFormats.I3, '0.00');
  assert.strictEqual(exp.numFormats.K3, '0.00');
  assert.strictEqual(exp.numFormats.M3, '0.00');
  assert.strictEqual(exp.formulas.J3.f, 'G3+H3-I3');
  assert.strictEqual(exp.formulas.L3.f, 'IF(K3="","",J3-K3)');
  assert.strictEqual(exp.formulas.N3.f, 'M3/700');
  assert.strictEqual(exp.formulas.O3.f, 'IF(L3="","",N3-L3)');
  assert.strictEqual(exp.formulas.P3.f, 'IF(O3="","",O3*F3)');
  assert.strictEqual(exp.formulas.J3.z, '0.00');
});

// ---------------------------------------------------------------------------
// Fix 6: parseNumber accepts only valid thousands commas and rejects others
// ---------------------------------------------------------------------------
test('Fix 6: parseNumber handles valid thousands commas and rejects invalid comma forms', () => {
  assert.strictEqual(BarStock.parseNumber('1,234.50'), 1234.5);
  assert.strictEqual(BarStock.parseNumber('1,234'), 1234);
  assert.strictEqual(BarStock.parseNumber('12,345,678.90'), 12345678.9);
  assert.strictEqual(BarStock.parseNumber('-1,234.50'), -1234.5);
  assert.strictEqual(BarStock.parseNumber('(1,234.50)'), -1234.5);
  assert.strictEqual(BarStock.parseNumber('AED 2,500.25'), 2500.25);
  assert.strictEqual(BarStock.parseNumber('12.50'), 12.5);
  assert.strictEqual(BarStock.parseNumber('0'), 0);

  // Ambiguous or malformed comma formats must be rejected (null)
  assert.strictEqual(BarStock.parseNumber('12,5'), null);
  assert.strictEqual(BarStock.parseNumber('12,50'), null);
  assert.strictEqual(BarStock.parseNumber('1,23'), null);
  assert.strictEqual(BarStock.parseNumber('1234,567'), null);
  assert.strictEqual(BarStock.parseNumber('1,,234'), null);
  assert.strictEqual(BarStock.parseNumber(',234'), null);
  assert.strictEqual(BarStock.parseNumber('1,234,56.00'), null);

  // isRejectedNumber distinguishes blanks/dashes from malformed numeric strings
  assert.strictEqual(BarStock.isRejectedNumber(''), false);
  assert.strictEqual(BarStock.isRejectedNumber('-'), false);
  assert.strictEqual(BarStock.isRejectedNumber('1,234.50'), false);
  assert.strictEqual(BarStock.isRejectedNumber('12,5'), true);
  assert.strictEqual(BarStock.isRejectedNumber('abc'), true);
});

test('Fix 6: parseTransferReportMatrix collects rejected numeric rows', () => {
  const matrix = [
    ['Transfer Number', 'Product Code', 'Product Description', 'Status', 'Cost Centre From', 'Cost Centre To', 'Transfer Quantity'],
    ['TR-100', 'X001', 'Bad Qty Rum', 'Transfer Approved', '1001 Store', '2602 7SB', '12,5'],
    ['TR-101', 'X002', 'Good Qty Gin', 'Transfer Approved', '1001 Store', '2602 7SB', '1,000.50'],
  ];
  const parsed = BarStock.parseTransferReportMatrix(matrix, 1, '2602');
  assert.strictEqual(parsed.rejectedRows.length, 1);
  assert.strictEqual(parsed.rejectedRows[0].value, '12,5');
  assert.strictEqual(parsed.byCode.X002.transferIn, 1000.5);
});

// ---------------------------------------------------------------------------
// Fix 10: Transfer override mode applies report Transfer Out without double counting
// ---------------------------------------------------------------------------
test('Fix 10: override mode applies report Transfer Out and prevents double-counting manual entry', () => {
  const stock = [
    {
      name: 'Sample Tequila 750ml',
      key: BarStock.normKey('Sample Tequila 750ml'),
      code: 'T100',
      openingQty: 10,
      stockTransferInQty: 99, // intentionally differs from report
      transferInQty: 99,
      totalQty: 109,
      sizeMl: 750,
      type: 'bottle',
      cost: 120,
    },
  ];
  const trf = {
    pendingCount: 0,
    ignoredOtherOutletCount: 0,
    byCode: {
      T100: { transferIn: 5, transferOut: 2, pendingQty: 0, lines: [{ transferQty: 5 }, { transferQty: 2 }], pendingLines: [] },
    },
    byName: {},
  };

  // No manual transfer out -> report Transfer Out (2) applies: Total = 10 + 5 - 2 = 13
  const r1 = BarStock.computeVarianceReport(stock, [], {}, {}, {}, 0.05, trf, 'override');
  assert.strictEqual(r1.rows[0].transferInQty, 5);
  assert.strictEqual(r1.rows[0].transferOutQty, 2);
  assert.strictEqual(r1.rows[0].transferOutSource, 'report');
  assert.strictEqual(r1.rows[0].totalQty, 13);

  // Manual transfer out (3) entered -> manual overrides (NOT 3+2=5): Total = 10 + 5 - 3 = 12
  const r2 = BarStock.computeVarianceReport(stock, [], {}, {}, { [stock[0].key]: 3 }, 0.05, trf, 'override');
  assert.strictEqual(r2.rows[0].transferOutQty, 3);
  assert.strictEqual(r2.rows[0].transferOutSource, 'manual');
  assert.strictEqual(r2.rows[0].totalQty, 12);
});

// ---------------------------------------------------------------------------
// Fill Blank w/ Expected: leave negative blank & flag, keep full precision
// ---------------------------------------------------------------------------
test('Fill Blank w/ Expected leaves negative expected closing blank and keeps >2 decimal precision', () => {
  const rows = [
    { key: 'exact frac', status: 'pending', totalQty: 5, salesUnits: 1.333333, expectedClosingUnits: 3.666667 },
    { key: 'oversold', status: 'pending', totalQty: 2, salesUnits: 3.5, expectedClosingUnits: -1.5 },
    { key: 'already counted', status: 'exact', totalQty: 4, salesUnits: 1, expectedClosingUnits: 3 },
  ];
  const res = BarStock.applyFillExpectedClosing(rows, { 'already counted': 3 }, {});
  assert.strictEqual(res.filled, 1);
  assert.strictEqual(res.closingCounts['exact frac'], 3.666667);
  assert.strictEqual(res.estimatedCounts['exact frac'], true);
  assert.strictEqual(res.closingCounts.oversold, undefined);
  assert.strictEqual(res.estimatedCounts.oversold, undefined);
  assert.deepStrictEqual(res.salesExceedStockKeys, ['oversold']);
  assert.strictEqual(res.closingCounts['already counted'], 3);
  assert.strictEqual(res.estimatedCounts['already counted'], undefined);
});

// ---------------------------------------------------------------------------
// Confirmed bug review fixes: -0, shared transfer code, outlet boundary, TOTAL code, stockUnit ml/l
// ---------------------------------------------------------------------------
test('Bug review fixes: parseNumber(-0), shared code BEER, TOTAL code, outlet boundary, ml/l conversion', () => {
  // parseNumber("-0") -> +0 (not -0)
  assert.strictEqual(Object.is(BarStock.parseNumber('-0'), 0), true);

  // Shared/duplicate transfer code "BEER" must NOT merge Heineken and Corona
  const trfDup = BarStock.parseTransferReportMatrix([
    ['Cost Centre From', 'Cost Centre To', 'Transfer Number', 'Status', 'Product Code', 'Product Description', 'Transfer Quantity'],
    ['1000 Store', '2602 7SB', 'T1', 'Transfer Approved', 'BEER', 'IMPORT HEINEKEN BEER BTL 330ML', 10],
    ['1000 Store', '2602 7SB', 'T2', 'Transfer Approved', 'BEER', 'IMPORT CORONA EXTRA BTL 355ML', 20],
    ['1000 Store', '2602 7SB', 'T3', 'Transfer Approved', 'TOTAL', 'Grand Total', 999],
    ['1000 Store', '92602 Main Kitchen', 'T4', 'Transfer Approved', 'G1', 'Sample Gin', 7],
    ['1000 Store', '2602 7SB', 'T5', 'Transfer Approved', 'G1', 'Sample Gin', 3],
  ], 1, '2602');
  const hMatch = BarStock.matchTransferEntry({ code: 'BEER', name: 'IMPORT HEINEKEN BEER BTL 330ML', key: BarStock.normKey('IMPORT HEINEKEN BEER BTL 330ML') }, trfDup);
  const cMatch = BarStock.matchTransferEntry({ code: 'BEER', name: 'IMPORT CORONA EXTRA BTL 355ML', key: BarStock.normKey('IMPORT CORONA EXTRA BTL 355ML') }, trfDup);
  assert.strictEqual(hMatch.transferIn, 10);
  assert.strictEqual(hMatch.matchedBy, 'name');
  assert.strictEqual(cMatch.transferIn, 20);
  // TOTAL subtotal row skipped + 92602 ignored
  assert.strictEqual(trfDup.approvedCount, 3);
  assert.strictEqual(trfDup.byCode.G1.transferIn, 3);
  assert.strictEqual(trfDup.ignoredOtherOutletCount, 1);

  // stockUnit 'ml' and 'l' convert raw quantities to container units
  const repMl = BarStock.computeVarianceReport(
    [
      { name: 'Vodka', key: 'vodka', code: 'V1', type: 'bottle', sizeMl: 750, stockUnit: 'ml', openingQty: 1500, transferInQty: 750, totalQty: 2250, cost: 100 },
      { name: 'Gin', key: 'gin', code: 'G2', type: 'bottle', sizeMl: 750, stockUnit: 'l', openingQty: 1.5, transferInQty: 0.75, totalQty: 2.25, cost: 90 },
    ],
    [], {}, {}, {}, 0.05
  );
  assert.strictEqual(repMl.rows[0].openingQty, 2);
  assert.strictEqual(repMl.rows[0].transferInQty, 1);
  assert.strictEqual(repMl.rows[0].totalQty, 3);
  assert.strictEqual(repMl.rows[1].openingQty, 2);
  assert.strictEqual(repMl.rows[1].transferInQty, 1);
  assert.strictEqual(repMl.rows[1].totalQty, 3);
});

const failed = results.filter((r) => !r.ok);
console.log(`\nSummary: ${results.length - failed.length}/${results.length} passed`);
if (failed.length) {
  process.exit(1);
}
