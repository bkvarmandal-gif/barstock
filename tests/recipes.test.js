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

test('parses valid recipe matrix including single, cocktail and ignored rows', () => {
  const matrix = [
    ['Sales Item', 'Status', 'Stock Item', 'ml or Unit per Sale', 'Notes'],
    ['Absolut Sgl', 'Mapped', 'VODKA ABSOLUT BLUE 750ML', 30, 'Single pour'],
    ['Negroni', 'Cocktail', 'GIN BOMBAY 750ML', 30, 'Classic'],
    ['Negroni', 'Cocktail', 'CAMPARI 750ML', 30, 'Classic'],
    ['Ice Bucket', 'Ignored', '', '', 'Not counted'],
  ];
  const res = BarStock.parseRecipesImportMatrix(matrix, {});
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.addedCount, 3);
  assert.strictEqual(res.incoming['negroni'].ingredients.length, 2);
  assert.strictEqual(res.incoming['ice bucket'].ignored, true);
  assert.strictEqual(res.duplicateIngredients.length, 0);
  assert.strictEqual(res.rejectedRows.length, 0);
});

test('parses CSV recipe export cleanly', () => {
  const csv = 'Sales Item,Status,Stock Item,ml or Unit per Sale,Notes\n"Corona Btl",Mapped,"CORONA 355ML",1,\n"HH Corona",Mapped,"CORONA 355ML",1,Happy hour';
  const matrix = BarStock.parseCSV(csv);
  const res = BarStock.parseRecipesImportMatrix(matrix, {});
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.addedCount, 2);
  assert.strictEqual(res.incoming['hh corona'].ingredients[0].ml, 1);
});

test('rejects malformed recipe files (empty, missing headers, zero valid rows)', () => {
  const empty = BarStock.parseRecipesImportMatrix([], {});
  assert.strictEqual(empty.ok, false);

  const badCols = BarStock.parseRecipesImportMatrix([['Foo', 'Bar'], ['1', '2']], {});
  assert.strictEqual(badCols.ok, false);
  assert.ok(badCols.error.includes('Could not recognize recipe columns'));

  const badNumsOnly = BarStock.parseRecipesImportMatrix([
    ['Sales Item', 'Status', 'Stock Item', 'ml or Unit per Sale'],
    ['Bad Drink', 'Mapped', 'GIN 750ML', '12,5'],
  ], {});
  assert.strictEqual(badNumsOnly.ok, false);
  assert.strictEqual(badNumsOnly.rejectedRows.length, 1);
  assert.strictEqual(badNumsOnly.rejectedRows[0].value, '12,5');
});

test('deduplicates repeated ingredient rows inside same file without double-pouring', () => {
  const matrix = [
    ['Sales Item', 'Status', 'Stock Item', 'ml or Unit per Sale'],
    ['Vodka Tonic', 'Mapped', 'VODKA ABSOLUT 750ML', 30],
    ['Vodka Tonic', 'Mapped', 'vodka absolut 750ml', 30],
    ['Vodka Tonic', 'Mapped', 'TONIC CAN', 1],
  ];
  const res = BarStock.parseRecipesImportMatrix(matrix, {});
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.duplicateIngredients.length, 1);
  assert.strictEqual(res.incoming['vodka tonic'].ingredients.length, 2);
  assert.strictEqual(res.incoming['vodka tonic'].ingredients[0].ml, 30);
});

test('preserves valid existing mappings when overwriteExisting is false and detects conflicts', () => {
  const existing = {
    'gin single': { salesName: 'Gin Single', ignored: false, ingredients: [{ stockName: 'GIN A', ml: 30 }], notes: 'Original' },
    'keep me': { salesName: 'Keep Me', ignored: false, ingredients: [{ stockName: 'RUM B', ml: 50 }], notes: '' },
  };
  const matrix = [
    ['Sales Item', 'Status', 'Stock Item', 'ml or Unit per Sale'],
    ['Gin Single', 'Mapped', 'GIN A', 60],
    ['New Drink', 'Mapped', 'VODKA C', 45],
  ];
  const safeRes = BarStock.parseRecipesImportMatrix(matrix, existing, { overwriteExisting: false });
  assert.strictEqual(safeRes.ok, true);
  assert.strictEqual(safeRes.addedCount, 1);
  assert.strictEqual(safeRes.skippedExistingCount, 1);
  assert.strictEqual(safeRes.conflicts.length, 1);
  assert.strictEqual(safeRes.conflicts[0].salesName, 'Gin Single');

  const replaceRes = BarStock.parseRecipesImportMatrix(matrix, existing, { overwriteExisting: true });
  assert.strictEqual(replaceRes.updatedCount, 1);
  assert.strictEqual(replaceRes.addedCount, 1);
});

test('auditRecipesAgainstSales finds matched, unmapped, incomplete, unused and ambiguous items', () => {
  const stock = [
    { name: 'GIN BOMBAY 750ML', key: BarStock.normKey('GIN BOMBAY 750ML') },
  ];
  const sales = [
    { name: 'Bombay Sgl', key: BarStock.normKey('Bombay Sgl') },
    { name: 'HH Bombay Sgl', key: BarStock.normKey('HH Bombay Sgl') },
    { name: 'Negroni', key: BarStock.normKey('Negroni') },
    { name: 'Mystery Shot', key: BarStock.normKey('Mystery Shot') },
  ];
  const recipes = {
    [BarStock.normKey('Bombay Sgl')]: { salesName: 'Bombay Sgl', ignored: false, ingredients: [{ stockName: 'GIN BOMBAY 750ML', ml: 30 }] },
    [BarStock.normKey('Negroni')]: { salesName: 'Negroni', ignored: false, ingredients: [{ stockName: 'GIN BOMBAY 750ML', ml: 30 }, { stockName: 'MISSING CAMPARI', ml: 30 }] },
    [BarStock.normKey('Old Seasonal')]: { salesName: 'Old Seasonal', ignored: false, ingredients: [{ stockName: 'GIN BOMBAY 750ML', ml: 45 }] },
  };
  const audit = BarStock.auditRecipesAgainstSales(recipes, sales, stock);
  assert.deepStrictEqual(audit.matchedSales, ['Bombay Sgl']);
  assert.strictEqual(audit.unmappedSales.length, 2);
  assert.strictEqual(audit.incompleteRecipes.length, 1);
  assert.strictEqual(audit.incompleteRecipes[0].salesName, 'Negroni');
  assert.deepStrictEqual(audit.incompleteRecipes[0].missing, ['MISSING CAMPARI']);
  assert.strictEqual(audit.unusedRecipes.length, 1);
  assert.strictEqual(audit.unusedRecipes[0], 'Old Seasonal');
  assert.strictEqual(audit.ambiguousSales.length, 1);
  assert.strictEqual(audit.ambiguousSales[0].salesName, 'HH Bombay Sgl');
});

test('flags non-blocking sanity warnings for huge bottle qty, tiny keg ml, over-bottle pour and Sgl/Dbl mismatch', () => {
  const matrix = [
    ['Sales Item', 'Status', 'Stock Item', 'ml or Unit per Sale'],
    ['Heineken Btl QZ', 'Mapped', 'IMPORT HEINEKEN BEER BTL 330ML 2002260007', 20000],
    ['HH Heineken', 'Mapped', 'IMPORT HEINEKEN BEER KEG 20LTR 2001260019 DRAUGHT', 1],
    ['Dj Anejo Sgl', 'Mapped', 'TEQUILA DON JULIO ANEJO BTL 750ML 1010230291', 30],
    ['Dj Anejo Dbl', 'Mapped', 'TEQUILA PATRON ANEJO BTL 750ML 1010230044', 60],
    ['Martini Rosso Sgl', 'Mapped', 'APERITIF MARTINI RED BTL 1LTR 1015190120', 30],
    ['Martini Rosso Dbl', 'Mapped', 'APERITIF MARTINI ROSATO BTL 1LTR 10002130001', 60],
    ['Oversize Pour', 'Mapped', 'VODKA ABSOLUT BLUE BTL 750ML 1011360025', 900],
  ];
  const res = BarStock.parseRecipesImportMatrix(matrix, {});
  assert.strictEqual(res.ok, true);
  // Must NOT alter any imported recipe value
  assert.strictEqual(res.incoming['heineken btl qz'].ingredients[0].ml, 20000);
  assert.strictEqual(res.incoming['hh heineken'].ingredients[0].ml, 1);
  // Must flag all 5 suspicious rows
  assert.strictEqual(res.sanityWarnings.length, 5);
  assert.ok(res.sanityWarnings.some((w) => w.includes('Heineken Btl QZ') && w.includes('20000')));
  assert.ok(res.sanityWarnings.some((w) => w.includes('HH Heineken') && w.includes('keg')));
  assert.ok(res.sanityWarnings.some((w) => w.includes('Dj Anejo Dbl') && w.includes('Dj Anejo Sgl')));
  assert.ok(res.sanityWarnings.some((w) => w.includes('Martini Rosso Dbl') && w.includes('Martini Rosso Sgl')));
  assert.ok(res.sanityWarnings.some((w) => w.includes('Oversize Pour') && w.includes('900')));
});

const failed = results.filter((r) => !r.ok);
console.log(`\nSummary: ${results.length - failed.length}/${results.length} passed`);
if (failed.length) {
  process.exit(1);
}
