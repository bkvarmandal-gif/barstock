/* BarStock — 7'S Sport Bar Edition (NH Collection Reports + Live-Formula Excel Export) */
(function (root) {
  'use strict';

  /* =========================================================================
     Core Pure Helpers (exported for automated verification)
     ========================================================================= */

  function normKey(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/[\t\r\n]+/g, ' ')
      .trim()
      .toLowerCase()
      .replace(/\s+/g, ' ');
  }

  function cleanLabel(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/[\t\r\n]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function parseNumber(val) {
    if (val === null || val === undefined || val === '') return null;
    if (typeof val === 'number') return Number.isFinite(val) ? val : null;
    if (typeof val === 'boolean') return null;

    let s = String(val).trim();
    if (!s || s === '-') return null;

    let isNeg = false;
    if (/^\(.*\)$/.test(s)) {
      isNeg = true;
      s = s.slice(1, -1).trim();
    }

    s = s.replace(/\bAED\b|[$€£¥₹,\s]/gi, '');
    if (!/^[+-]?\d*(\.\d+)?$/.test(s) || s === '' || s === '+' || s === '-') {
      return null;
    }

    let n = Number(s);
    if (!Number.isFinite(n)) return null;
    return isNeg ? -Math.abs(n) : n;
  }

  function parseCSV(text, delimiter) {
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;

    if (!delimiter) {
      const firstLine = String(text).split(/\r?\n/, 1)[0] || '';
      const tabCount = (firstLine.match(/\t/g) || []).length;
      const commaCount = (firstLine.match(/,/g) || []).length;
      const semiCount = (firstLine.match(/;/g) || []).length;
      if (tabCount > commaCount && tabCount > semiCount) delimiter = '\t';
      else if (semiCount > commaCount) delimiter = ';';
      else delimiter = ',';
    }

    if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);

    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      const next = text[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') { field += '"'; i++; }
        else if (ch === '"') inQuotes = false;
        else field += ch;
      } else {
        if (ch === '"') inQuotes = true;
        else if (ch === delimiter) { row.push(field); field = ''; }
        else if (ch === '\r' && next === '\n') { row.push(field); rows.push(row); row = []; field = ''; i++; }
        else if (ch === '\n' || ch === '\r') { row.push(field); rows.push(row); row = []; field = ''; }
        else field += ch;
      }
    }
    if (field.length > 0 || row.length > 0) { row.push(field); rows.push(row); }
    return rows;
  }

  function matrixToTable(matrix, headerRowNum) {
    const idx = Math.max(0, (parseInt(headerRowNum, 10) || 1) - 1);
    const headerRow = matrix[idx] || [];
    const seen = new Map();
    const headers = headerRow.map((cell, i) => {
      let name = cleanLabel(cell);
      if (!name) name = `Column ${i + 1}`;
      const count = (seen.get(name) || 0) + 1;
      seen.set(name, count);
      return count > 1 ? `${name} (${count})` : name;
    });

    const rows = [];
    for (let r = idx + 1; r < matrix.length; r++) {
      const raw = matrix[r];
      if (!raw || raw.length === 0) continue;
      let hasVal = false;
      const obj = {};
      for (let c = 0; c < headers.length; c++) {
        const val = c < raw.length ? raw[c] : '';
        if (val !== null && val !== undefined && String(val).trim() !== '') hasVal = true;
        obj[headers[c]] = val === null || val === undefined ? '' : val;
      }
      if (hasVal) rows.push(obj);
    }
    return { headers, rows };
  }

  /* Fix common Stock Size typos (BLT 1LTR, BT750ML, BTL 751ML, BTL 70ML vs 700ML, etc.) */
  function parseSizeToken(text) {
    if (!text) return null;
    const s = String(text)
      .toLowerCase()
      .replace(/\bblt\b/g, 'btl')
      .replace(/\bbt(?=\d)/g, 'btl ');

    const candidates = [];
    for (const m of s.matchAll(/(\d+(?:\.\d+)?)\s*(?:ml|milliliter|millilitre)\b/g)) {
      let ml = parseFloat(m[1]);
      if (ml === 751) ml = 750; // Known typo: BTL 751ML
      if (ml > 0) candidates.push(Math.round(ml));
    }
    for (const m of s.matchAll(/(\d+(?:\.\d+)?)\s*(?:ltr|liter|litre|liters|litres|lt|l)\b/g)) {
      const liters = parseFloat(m[1]);
      if (liters > 0) candidates.push(Math.round(liters * 1000));
    }
    for (const m of s.matchAll(/(\d+(?:\.\d+)?)\s*cl\b/g)) {
      const ml = Math.round(parseFloat(m[1]) * 10);
      if (ml > 0) candidates.push(ml);
    }
    if (!candidates.length) return null;
    // Prefer the largest valid volume token (handles "BTL 70ML ... 700ML" and "BTL 700ML ... 750ML")
    return Math.max(...candidates);
  }

  function detectContainerSize(name, stockSizeCol = '', defaultBottleMl = 750) {
    const desc = String(name || '').toLowerCase();
    const sizeTxt = String(stockSizeCol || '').toLowerCase();
    const combined = `${sizeTxt} ${desc}`;

    // Cigarettes / EA units
    if (/^(cigarette|cigar)\b/.test(desc) || /\b(ea|pkt)\b/.test(sizeTxt) && /cigarette|cigar|ice cube|carving/.test(desc)) {
      return { sizeMl: 1, type: 'unit', detected: true, sizeWarning: '' };
    }

    const isKeg = /\b(keg|draught|draft|barrel|cask)\b/.test(combined);
    const isSpiritsOrWine = /\b(vodka|gin|rum|whiskey|whisky|tequila|mezcal|liqueur|liqueurs|aperitif|conarmbrdy|cognac|brandy|redwine|whitewine|rosewine|champagne|sparkling|fortified|dessertwine|sake|syrup|grappa)\b/.test(desc);
    const isCanOrSmallBtl = /\b(can|pkt)\b/.test(sizeTxt) || /btl\s*(330|355|440|250|275|200|500)(?:\s*ml|\b)|33\s*cl|35\.5\s*cl/.test(combined);

    const fromSize = parseSizeToken(sizeTxt);
    // Look for volume tokens inside description (prefer rightmost or 700/750/1000/20000/30000/50000)
    const fromDesc = parseSizeToken(desc);

    let sizeMl = fromSize || fromDesc || null;
    let sizeWarning = '';

    // Handle known hotel data typos:
    // e.g. "BTL 70ML" when description has "700ML"
    if (fromSize === 70 && fromDesc && fromDesc >= 500) {
      sizeMl = fromDesc;
      sizeWarning = `Fixed typo: "${stockSizeCol}" → ${fromDesc}ml from description`;
    }
    // e.g. Whispering Angel: Stock Size says "BTL 700ML" while desc ends in "750ML"
    else if (fromSize && fromDesc && fromSize !== fromDesc && Math.abs(fromSize - fromDesc) <= 100 && /wine|rose|champagne|prosecco|sparkling/i.test(desc) && fromDesc === 750) {
      sizeMl = 750;
      sizeWarning = `Desc says 750ml vs Stock Size "${stockSizeCol}"`;
    }

    let type = 'bottle';
    if (isKeg || (sizeMl && sizeMl >= 10000)) {
      type = 'keg';
      if (!sizeMl) sizeMl = 30000;
    } else if (isCanOrSmallBtl && !isSpiritsOrWine) {
      // Sold individually by the can/bottle (1 unit = 1 bottle/can)
      type = 'each';
      if (!sizeMl) sizeMl = 330;
    } else if (/\bwater\b/.test(desc) && /\b(btl|bottle)\b/.test(sizeTxt)) {
      type = 'each';
      if (!sizeMl) sizeMl = 500;
    } else if (!sizeMl) {
      sizeMl = defaultBottleMl || 750;
    }

    return {
      sizeMl,
      type,
      detected: !!(fromSize || fromDesc),
      sizeWarning,
    };
  }

  function classifyStockItem(desc) {
    const d = String(desc || '').toUpperCase();
    if (d.startsWith('CIGARETTE') || d.startsWith('CIGAR')) return { group: 'Cigarettes | Cigarette', typeLabel: 'Cigarettes | Cigarette' };
    if (d.startsWith('IMPORT') || d.includes('BEER')) {
      if (d.includes('HEINEKEN 0%') || d.includes('GUINESS ZERO') || d.includes('0.0%')) {
        return { group: 'Non-Alc | Soft Drink', typeLabel: 'NA Beer' };
      }
      return { group: 'Beer | Beer', typeLabel: 'Import Beer | Import' };
    }
    if (d.includes('VODKA')) return { group: 'Spirits | Spirits', typeLabel: 'Vodka | Vodka' };
    if (d.includes('WHISKEY') || d.includes('WHISKY')) return { group: 'Spirits | Spirits', typeLabel: 'Whiskey | Whiskey' };
    if (d.includes('GIN ') || d.startsWith('GIN')) return { group: 'Spirits | Spirits', typeLabel: 'Gin | Gin' };
    if (d.includes('RUM ') || d.startsWith('RUM')) return { group: 'Spirits | Spirits', typeLabel: 'Rum | Rum' };
    if (d.includes('TEQUILA') || d.includes('MEZCAL')) return { group: 'Spirits | Spirits', typeLabel: 'Tequila | Tequila' };
    if (d.includes('CONARMBRDY') || d.includes('COGNAC') || d.includes('BRANDY')) return { group: 'Spirits | Spirits', typeLabel: 'Cognac / Brandy' };
    if (d.includes('LIQUEUR') || d.includes('SAMBUCA') || d.includes('KAHLUA') || d.includes('BAILEYS') || d.includes('JAGERMEISTER')) return { group: 'Spirits | Spirits', typeLabel: 'Liqueurs | Liqueurs' };
    if (d.includes('APERITIF') || d.includes('APEROL') || d.includes('CAMPARI') || d.includes('MARTINI')) return { group: 'Spirits | Spirits', typeLabel: 'Aperitif | Aperitif' };
    if (d.includes('REDWINE')) return { group: 'Wines | Wine', typeLabel: 'Red Wine | Redwine' };
    if (d.includes('WHITEWINE')) return { group: 'Wines | Wine', typeLabel: 'White Wine | Whitewine' };
    if (d.includes('ROSEWINE')) return { group: 'Wines | Wine', typeLabel: 'Rose Wine | Rosewine' };
    if (d.includes('CHAMPAGNE') || d.includes('SPARKLING')) return { group: 'Wines | Wine', typeLabel: 'Sparkling / Champagne' };
    if (d.includes('FORTIFIED') || d.includes('PORT') || d.includes('DESSERTWINE')) return { group: 'Wines | Wine', typeLabel: 'Fortified / Dessert' };
    if (d.includes('SAKE')) return { group: 'Spirits | Spirits', typeLabel: 'Sake' };
    if (d.includes('WATER')) return { group: 'Non-Alc | Water', typeLabel: 'Water' };
    if (d.includes('SOFTDRINK')) return { group: 'Non-Alc | Soft Drink', typeLabel: 'Soft Drinks' };
    if (d.includes('SYRUP')) return { group: 'Non-Alc | Syrup', typeLabel: 'Syrup / Mixer' };
    return { group: 'Other', typeLabel: 'Other' };
  }

  /* Detect Micros / Simphony POS Summary Report (header row "Name" + "Quantity Sold") */
  function detectPOSSalesFormat(matrix) {
    let headerIdx = -1;
    let period = '';

    for (let i = 0; i < Math.min(matrix.length, 100); i++) {
      const row = matrix[i] || [];
      const col0 = cleanLabel(row[0]).toLowerCase();
      if (col0 === 'business dates' && row[1]) {
        period = cleanLabel(row[1]);
      }
      if (col0 === 'name' && row.some((c) => cleanLabel(c).toLowerCase() === 'quantity sold')) {
        headerIdx = i;
        break;
      }
    }
    return { isPOS: headerIdx >= 0, headerRow: headerIdx >= 0 ? headerIdx + 1 : 1, period };
  }

  function parsePOSSalesMatrix(matrix, headerRowNum, opts = {}) {
    const idx = Math.max(0, (parseInt(headerRowNum, 10) || 1) - 1);
    const headerRow = (matrix[idx] || []).map((c) => cleanLabel(c).toLowerCase());
    const nameCol = 0;
    const qtyCol = headerRow.findIndex((h) => h.includes('quantity sold') || h === 'qty');
    const pctMajorCol = headerRow.findIndex((h) => h.includes('major group'));
    const pctFamilyCol = headerRow.findIndex((h) => h.includes('family group'));
    const salesCol = headerRow.findIndex((h) => h.includes('sales less') || h.includes('gross sales'));

    if (qtyCol < 0) return { items: [], skippedSubtotals: 0 };

    const incAlcohol = opts.includeAlcohol !== false;
    const incZeroAlc = opts.includeZeroAlc !== false;
    const incNonAlc = !!opts.includeNonAlc;
    const incTobacco = opts.includeTobacco !== false;
    const incMixers = !!opts.includeMixers;

    const MAJOR_NAMES = new Set([
      'total', 'bev - alcohol', 'food', 'food (1)', 'bev - non alcohol (2)', 'bev non alcohol',
      'tobacco (7)', 'miscellaneous', 'miscellanous', 'condiment',
    ]);

    let currentMajor = '';
    let currentFamily = '';
    let skippedSubtotals = 0;
    const items = [];

    for (let r = idx + 1; r < matrix.length; r++) {
      const row = matrix[r];
      if (!row || !row[nameCol]) continue;
      const name = cleanLabel(row[nameCol]);
      if (!name || /^\*+$/.test(name)) continue;

      const lower = name.toLowerCase();
      const qty = parseNumber(row[qtyCol]) || 0;
      const pctMajor = pctMajorCol >= 0 ? cleanLabel(row[pctMajorCol]) : '';
      const pctFamily = pctFamilyCol >= 0 ? cleanLabel(row[pctFamilyCol]) : '';
      const netSales = salesCol >= 0 ? (parseNumber(row[salesCol]) || 0) : 0;

      // Skip Grand Total
      if (lower === 'total') { skippedSubtotals++; continue; }

      // Major Group header row
      if (MAJOR_NAMES.has(lower) && (pctMajor === '-' || pctMajor === '') && (pctFamily === '-' || pctFamily === '')) {
        currentMajor = name;
        currentFamily = '';
        skippedSubtotals++;
        continue;
      }

      // Family Group subtotal row
      if (pctFamily === '-' || pctFamily === '') {
        currentFamily = name;
        skippedSubtotals++;
        continue;
      }

      if (qty === 0) continue; // skip 0-qty POS lines

      const majLow = currentMajor.toLowerCase();
      const famLow = currentFamily.toLowerCase();

      const isZeroAlc = famLow.includes('zero alc') || famLow.includes('zero wine');
      const isAlcohol = majLow.includes('bev - alcohol') && !isZeroAlc;
      const isNonAlc = majLow.includes('non alcohol');
      const isTobacco = majLow.includes('tobacco') || famLow.includes('cigarette');
      const isMixer = famLow.includes('bev condiment') && /^mix\b/i.test(name);

      let keep = false;
      if (isAlcohol && incAlcohol) keep = true;
      else if (isZeroAlc && incZeroAlc) keep = true;
      else if (isNonAlc && incNonAlc) keep = true;
      else if (isTobacco && incTobacco) keep = true;
      else if (isMixer && incMixers) keep = true;

      if (!keep) continue;

      items.push({
        name,
        key: normKey(name),
        qty,
        netSales,
        category: currentFamily || currentMajor,
        majorGroup: currentMajor,
        familyGroup: currentFamily,
        isZero: isZeroAlc || /\(z\)\s*$/i.test(name),
        isHH: /^hh\b/i.test(name),
        isMixer,
        isCocktail: famLow.includes('cocktail') || /^(cosmo|margarita|mojito|pina colada)\s*\(z\)/i.test(name),
      });
    }

    return { items, skippedSubtotals };
  }

  function detectPourSize(salesName, stockItem, std = {}) {
    const s = String(salesName || '').toLowerCase();
    const sgl = Number(std.sgl) || 30;
    const dbl = Number(std.dbl) || 60;
    const wine = Number(std.wine) || 150;
    const pint = Number(std.pint) || 568;
    const hp = Number(std.hp) || 284;

    if (stockItem && (stockItem.type === 'each' || stockItem.type === 'unit')) {
      return 1; // 1 bottle/can/pack per POS unit
    }

    const mlMatch = s.match(/(\d+(?:\.\d+)?)\s*(?:ml|milliliter|millilitre)\b/);
    if (mlMatch) return Math.round(parseFloat(mlMatch[1]));

    if (/\b(btl|bottle|full)\b/.test(s)) {
      return stockItem ? stockItem.sizeMl : 750;
    }
    if (/\b(half\s*p|hp|half\s*pint)\b/.test(s)) return hp;
    if (/\b(pint)\b/.test(s)) return pint;
    if (/\b(gls|glass)\b/.test(s)) return wine;
    if (/\b(dbl|double|large)\b/.test(s)) return dbl;
    if (/\b(sgl|single|sht|shot|peg|small)\b/.test(s)) return sgl;
    if (stockItem && stockItem.type === 'keg') return pint;
    return sgl;
  }

  /* =========================================================================
     7'S Sport Bar Built-in Starter Mapping Dictionary
     (Matches by Product Code first, then fuzzy name; user can edit anytime!)
     ========================================================================= */

  function findStockByCodeOrText(stockItems, code, textHints) {
    if (code) {
      const byCode = stockItems.find((s) => String(s.code || '').trim().toUpperCase() === String(code).toUpperCase());
      if (byCode) return byCode;
    }
    for (const hint of textHints || []) {
      const h = hint.toLowerCase();
      const found = stockItems.find((s) => s.name.toLowerCase().includes(h));
      if (found) return found;
    }
    return null;
  }

  function buildSevenSBPresetRecipes(salesItems, stockItems, std = {}) {
    const sgl = Number(std.sgl) || 30;
    const dbl = Number(std.dbl) || 60;
    const wine = Number(std.wine) || 150;
    const pint = Number(std.pint) || 568;
    const hp = Number(std.hp) || 284;

    const get = (code, hints) => findStockByCodeOrText(stockItems, code, hints);

    // Direct 1-to-1 rules: [regex on POS name, productCode, textHints, mode]
    const DIRECT_RULES = [
      // Draught Beers (UK pint 568ml / half pint 284ml)
      [/^heineken pint$/i, '1001000185', ['heineken beer keg 20'], 'pint'],
      [/^heineken half p$/i, '1001000185', ['heineken beer keg 20'], 'hp'],
      [/^peroni pint$/i, '1001000184', ['peroni nastro azzurro keg'], 'pint'],
      [/^peroni half p$/i, '1001000184', ['peroni nastro azzurro keg'], 'hp'],
      [/^guinness pint$/i, '1001000190', ['guinness beer keg 30'], 'pint'],
      [/^guinness half p$/i, '1001000190', ['guinness beer keg 30'], 'hp'],
      [/^stella pint$/i, '1001000186', ['stella artois beer keg'], 'pint'],
      [/^stella half p$/i, '1001000186', ['stella artois beer keg'], 'hp'],
      [/^birra moretti pint$/i, '1001000327', ['birra moretti keg 20'], 'pint'],
      [/^birra moretti hp$/i, '1001000327', ['birra moretti keg 20'], 'hp'],
      [/^hoegaarden pint$/i, '1001000246', ['hoegaarden hoeg white keg'], 'pint'],
      [/^hoegaarden half p$/i, '1001000246', ['hoegaarden hoeg white keg'], 'hp'],

      // Beer Bottles (1 unit = 1 bottle)
      [/^(corona btl|hh corona|corona btl \(z\))$/i, '1001000188', ['corona extra bottles'], 'each'],
      [/^(heineken btl|hh heineken|heineken btl \(z\))$/i, 'BEER', ['heineken beer btl 330ml'], 'each'],
      [/^strongbow btl$/i, '1001000198', ['strongbow beer btl 330'], 'each'],
      [/^amstel btl$/i, '1001000189', ['amstel beer btl 355'], 'each'],
      [/^brooklyn btl$/i, '1001000196', ['brooklyn brewery'], 'each'],
      [/^brewd punk ipa btl$/i, '1001000207', ['brewdog punk ipa btl'], 'each'],
      [/^estrella\s*\(z\)$/i, '1001000193', ['estrella damm'], 'each'],
      [/^kingfisher\s*\(z\)$/i, '1001000679', ['kingfisher beer btl'], 'each'],
      [/^mythos beer btl\s*\(z\)$/i, '1001000657', ['mythos beer btl'], 'each'],
      [/^the classic bucket$/i, 'BEER', ['heineken beer btl 330ml'], 5],

      // Vodka
      [/^(absolute blue sgl|absolut sgl \(z\))$/i, '1004001227', ['absolut blue'], 'sgl'],
      [/^absolute blue dbl$/i, '1004001227', ['absolut blue'], 'dbl'],
      [/^absolute blue btl$/i, '1004001227', ['absolut blue'], 'full'],
      [/^grey g sgl$/i, '1004001224', ['grey goose'], 'sgl'],
      [/^grey g dbl$/i, '1004001224', ['grey goose'], 'dbl'],
      [/^ketel one dbl$/i, '1004000234', ['ketel one'], 'dbl'],
      [/^absolute cit sgl$/i, '1004001249', ['absolut citron'], 'sgl'],
      [/^beluga sgl$/i, '1004001247', ['beluga noble'], 'sgl'],
      [/^belvedere sgl$/i, '1004001240', ['belvedere btl 750'], 'sgl'],

      // Whiskey
      [/^jack daniels sgl$/i, '1004001226', ['jack daniels btl 750'], 'sgl'],
      [/^jack daniels dbl$/i, '1004001226', ['jack daniels btl 750'], 'dbl'],
      [/^jameson sgl$/i, '1004001222', ['jameson john'], 'sgl'],
      [/^jameson dbl$/i, '1004001222', ['jameson john'], 'dbl'],
      [/^jw black sgl$/i, '1004001277', ['johnnie walker black label btl 700'], 'sgl'],
      [/^jw black dbl$/i, '1004001277', ['johnnie walker black label btl 700'], 'dbl'],
      [/^jw double b dbl$/i, '1004001275', ['johnnie walker double black'], 'dbl'],
      [/^jw red sgl$/i, '1004001276', ['johnnie walker red label'], 'sgl'],
      [/^jw red dbl$/i, '1004001276', ['johnnie walker red label'], 'dbl'],
      [/^chivas 12 sgl$/i, '1004001198', ['chivas regal btl 750'], 'sgl'],
      [/^chivas 12 dbl$/i, '1004001198', ['chivas regal btl 750'], 'dbl'],
      [/^chivas 18 dbl$/i, '1004001233', ['chivas regal 90 btl 750'], 'dbl'],
      [/^glenfiddich 15 dbl$/i, '1004001519', ['glenfiddich btl 700ml 100001216291'], 'dbl'],
      [/^glenlivet 12 sgl$/i, '1004001708', ['glenlivet the btl 750 ml'], 'sgl'],
      [/^monkey should sgl$/i, '1004000320', ['monkey shoulder btl 700'], 'sgl'],
      [/^j&b dbl$/i, '1004001231', ['j&b rare'], 'dbl'],
      [/^jim beam dbl$/i, '1004001209', ['jim beam'], 'dbl'],
      [/^gent jack sgl$/i, '1004001203', ['gentleman jack'], 'sgl'],

      // Gin
      [/^(bombay sgl|hh bombay saphire|bombay sgl \(z\))$/i, '1004000002', ['bombay sapphire dry'], 'sgl'],
      [/^bombay dbl$/i, '1004000002', ['bombay sapphire dry'], 'dbl'],
      [/^hendricks sgl$/i, '1004000327', ['hendrick\'s hendricks'], 'sgl'],
      [/^hendricks dbl$/i, '1004000327', ['hendrick\'s hendricks'], 'dbl'],
      [/^beefeater pink sgl$/i, '1004001284', ['beefeater pink'], 'sgl'],
      [/^tanqueray sgl$/i, '1004001278', ['tanqueray london dry'], 'sgl'],
      [/^tanqueray dbl$/i, '1004001278', ['tanqueray london dry'], 'dbl'],
      [/^gin mare sgl$/i, '1004001285', ['gin mare'], 'sgl'],
      [/^gin mare dbl$/i, '1004001285', ['gin mare'], 'dbl'],
      [/^monkey 47 sgl$/i, '1004001286', ['monkey 47'], 'sgl'],
      [/^monkey 47 dbl$/i, '1004001286', ['monkey 47'], 'dbl'],

      // Tequila
      [/^jose c silv sgl$/i, '1004001281', ['jose cuervo classico'], 'sgl'],
      [/^jose c gold sgl$/i, '1004000063', ['jose cuervo gold'], 'sgl'],
      [/^jose c gold dbl$/i, '1004000063', ['jose cuervo gold'], 'dbl'],
      [/^patron silver sgl$/i, '1004001289', ['patron silver'], 'sgl'],
      [/^patron silver dbl$/i, '1004001289', ['patron silver'], 'dbl'],
      [/^patron repos sgl$/i, '1004001883', ['patron reposado'], 'sgl'],
      [/^patron repos dbl$/i, '1004001883', ['patron reposado'], 'dbl'],
      [/^patron anejo dbl$/i, '1004000217', ['patron anejo'], 'dbl'],
      [/^don julio 1942 sgl$/i, '1004000216', ['don julio 1942'], 'sgl'],
      [/^dj anejo sgl$/i, '1004000060', ['don julio anejo'], 'sgl'],

      // Rum
      [/^cm spice sgl$/i, '1004000071', ['captain morgan spiced'], 'sgl'],
      [/^cm spice dbl$/i, '1004000071', ['captain morgan spiced'], 'dbl'],
      [/^bacardi sup sgl$/i, '1004001193', ['bacardi superior'], 'sgl'],
      [/^bumbu rum sgl$/i, '1004001710', ['bumbu btl 700'], 'sgl'],
      [/^havana 7 sgl$/i, '1004001376', ['havana club añejo btl 750'], 'sgl'],

      // Liqueurs / Aperitif / Cognac
      [/^jagermeister sgl$/i, '1004001213', ['jagermeister'], 'sgl'],
      [/^martini exdry sgl$/i, '1004001195', ['martini extra dry'], 'sgl'],
      [/^martini rosso sgl$/i, '1004001236', ['martini red'], 'sgl'],
      [/^amaretto sgl$/i, '1004001220', ['disaronno'], 'sgl'],
      [/^baileys sgl$/i, '1004001229', ['baileys original'], 'sgl'],
      [/^baileys dbl$/i, '1004001229', ['baileys original'], 'dbl'],
      [/^pimms sgl$/i, '1004000100', ['pimm\'s pimms'], 'sgl'],
      [/^malibu sgl$/i, '1004001238', ['malibu btl 700'], 'sgl'],
      [/^malibu dbl$/i, '1004001238', ['malibu btl 700'], 'dbl'],
      [/^sambuca sgl$/i, '1004001206', ['sambuca bianca'], 'sgl'],
      [/^fernet sgl$/i, '1004001200', ['fernet branca'], 'sgl'],
      [/^hennessy vs sgl$/i, '1004001204', ['hennessy bdy - v.s'], 'sgl'],
      [/^hennessy vs dbl$/i, '1004001204', ['hennessy bdy - v.s'], 'dbl'],
      [/^torres 10 sgl$/i, '1004001244', ['torres bdy - 10'], 'sgl'],
      [/^remy m xo sgl$/i, '1004001194', ['remy xo'], 'sgl'],
      [/^remy m vsop sgl$/i, '1004001210', ['remy vsop'], 'sgl'],

      // Wines & Sparkling (150ml glass, full bottle)
      [/^amore di amanti prosecco gls$/i, '1005003569', ['amore di amanti'], 'wine'],
      [/^amore di amanti prosecco btl$/i, '1005003569', ['amore di amanti'], 'full'],
      [/^babydoll sauv blc gls$/i, '1005000571', ['yealands sauvignon blanc babydoll'], 'wine'],
      [/^babydoll sauv blc btl$/i, '1005000571', ['yealands sauvignon blanc babydoll'], 'full'],
      [/^cld bay svg bl btl$/i, '1005002220', ['cloudy bay ww'], 'full'],
      [/^(vinapalom temp gls|vina palom temp gls \(z\))$/i, '1005002239', ['viña palomeras tempranillo'], 'wine'],
      [/^vinapalom temp btl$/i, '1005002239', ['viña palomeras tempranillo'], 'full'],
      [/^vina p w gls \(z\)$/i, '1005002236', ['viña palomeras blanco'], 'wine'],
      [/^woodbridge cab sav gls$/i, '1005001560', ['woodbridge robert mondavi cabernet'], 'wine'],
      [/^(hard the riddle cha gls|hardys rid char gls \(z\))$/i, '1005002683', ['the riddle, hardys'], 'wine'],
      [/^hard the riddle btl$/i, '1005002683', ['the riddle, hardys'], 'full'],
      [/^(db rose gls|hh db bortoli rose gls|db rose gls \(z\))$/i, '1005002409', ['db family selection rosé'], 'wine'],
      [/^db rose btl$/i, '1005002409', ['db family selection rosé'], 'full'],
      [/^db cab merlot \(z\)$/i, '1005002529', ['db family selection cabernet-merlot'], 'wine'],
      [/^gabbiano pg gls$/i, '1005002218', ['gabbiano cavaliere'], 'wine'],
      [/^gabbiano pg btl$/i, '1005002218', ['gabbiano cavaliere'], 'full'],
      [/^argent malb rw btl$/i, '1005002224', ['malbec, argento'], 'full'],
      [/^whispangel ros[eé] btl$/i, '1005002263', ['whispering angel'], 'full'],
      [/^barone ricasol btl$/i, '1005002234', ['barone ricasoli brolio'], 'full'],
      [/^oyster pn gls$/i, '1005002233', ['oyster bay pinot noir'], 'wine'],

      // Cigarettes
      [/^marlboro gold$/i, '9002000016', ['marlboro light'], 'each'],
      [/^marlboro red$/i, '9002000031', ['marlboro red'], 'each'],
      [/^marlboro dbl ice$/i, '9002000014', ['marlboro double ice'], 'each'],

      // Non-Alc & Water (if enabled)
      [/^heineken 0$/i, '1001000069', ['heineken 0%'], 'each'],
      [/^guiness zero$/i, '1001000707', ['guiness zero'], 'each'],
      [/^red bull$/i, '1003000517', ['red bull can 250'], 'each'],
      [/^red bull sfree$/i, '1003000518', ['red bull sugar free'], 'each'],
      [/^red bull waterm$/i, '1003000743', ['water melon'], 'each'],
      [/^aqua p still 500$/i, '1003000167', ['acqua panna btl 500ml glass'], 'each'],
      [/^aqua p still 750$/i, '1003000667', ['acqua panna still water btl 750'], 'each'],
      [/^san pell spark 500$/i, '1003000342', ['san pellegrino btl 500ml'], 'each'],
      [/^san pell spark 750$/i, '1003000336', ['san pellegrino btl 750ml'], 'each'],
      [/^(pepsi|mix pepsi|pepsi \(z\))$/i, '1003000674', ['pepsi can 300ml 24x300'], 'each'],
      [/^(d pepsi|mix d pepsi|d pepsi \(z\))$/i, '1003001470', ['pepsi can 300ml zero'], 'each'],
      [/^(7up|mix 7up|7 up\s*\(z\))$/i, '1003000678', ['7up can 300ml'], 'each'],
      [/^(d 7up|mix d 7up|d 7 up \(z\))$/i, '1003000681', ['7up diet can 300ml'], 'each'],
      [/^(mirinda|mix mirinda|mirinda \(z\))$/i, '1003000683', ['mirinda can 300ml'], 'each'],
      [/^(ginger ale|mix ginger ale|ginger ale \(z\))$/i, '1003000670', ['britvic ginger ale'], 'each'],
      [/^(tonic water|mix tonic water|tonic \(z\))$/i, '1003000672', ['britvic tonic water'], 'each'],
      [/^(soda water|mix soda water|soda \(z\))$/i, '1003000680', ['britvic soda water'], 'each'],
    ];

    // Starter Cocktail Recipes (flagged as starter=true so bar team verifies exact house specs!)
    const COCKTAIL_RULES = [
      { re: /^sports dont lie$/i, note: 'Per July report: includes 1 Corona 355ml bottle — verify spirits if any', ings: [['1001000188', ['corona extra bottles'], 'each']] },
      { re: /^negroni$/i, note: 'Starter classic 30/30/30 — verify house spec', ings: [['1004000002', ['bombay sapphire dry'], 30], ['1004001290', ['campari bitter'], 30], ['1004001236', ['martini red'], 30]] },
      { re: /^long island it$/i, note: 'Starter LIT 15ml x5 — verify house spec', ings: [['1004001227', ['absolut blue'], 15], ['1004000002', ['bombay sapphire dry'], 15], ['1004001193', ['bacardi superior'], 15], ['1004001281', ['jose cuervo classico'], 15], ['1004001217', ['bols triple sec'], 15]] },
      { re: /^bullfrog$/i, note: 'Starter Bullfrog (incl. Bols Blue Curacao per July report) — verify ml', ings: [['1004001227', ['absolut blue'], 15], ['1004000002', ['bombay sapphire dry'], 15], ['1004001193', ['bacardi superior'], 15], ['1004001281', ['jose cuervo classico'], 15], ['1004001205', ['bols blue curacao'], 15]] },
      { re: /^sex on the beach$/i, note: 'Starter recipe (incl. Archers Peach Schnapps per July report) — verify ml', ings: [['1004001227', ['absolut blue'], 45], ['1004001232', ['archers peach schnapps'], 25]] },
      { re: /^(margarita|margarita \(z\)|goal garita|hh margarita sht)$/i, note: 'Starter Margarita 45/20 — verify house spec', ings: [['1004001281', ['jose cuervo classico'], 45], ['1004001217', ['bols triple sec'], 20]] },
      { re: /^(mojito\(z\)|daiquiri|hh daiquiri sht)$/i, note: 'Starter Rum cocktail 50ml — verify house spec', ings: [['1004001193', ['bacardi superior'], 50]] },
      { re: /^old fashioned$/i, note: 'Starter 60ml whisky — verify house spec', ings: [['1004001209', ['jim beam'], 60]] },
      { re: /^whisky sour$/i, note: 'Starter 50ml whisky — verify house spec', ings: [['1004001209', ['jim beam'], 50]] },
      { re: /^moscow mule$/i, note: 'Starter 50ml vodka — verify house spec', ings: [['1004001227', ['absolut blue'], 50]] },
      { re: /^(pina colada|pina colada\(z\))$/i, note: 'Starter 50ml rum — verify house spec', ings: [['1004001193', ['bacardi superior'], 50]] },
      { re: /^amaretto sour$/i, note: 'Starter 50ml amaretto — verify house spec', ings: [['1004001220', ['disaronno'], 50]] },
      { re: /^bloody mary$/i, note: 'Starter 50ml vodka — verify house spec', ings: [['1004001227', ['absolut blue'], 50]] },
      { re: /^cosmo\(z\)$/i, note: 'Starter Cosmo 40/15 — verify house spec', ings: [['1004001227', ['absolut blue'], 40], ['1004001217', ['bols triple sec'], 15]] },
      { re: /^pornstar martini$/i, note: 'Starter 45ml vodka + prosecco side — verify', ings: [['1004001227', ['absolut blue'], 45], ['1005003209', ['gran ventino'], 50]] },
      { re: /^extra time espresso$/i, note: 'Starter Espresso Martini 40/25 — verify house spec', ings: [['1004001227', ['absolut blue'], 40], ['1004000689', ['kahlua btl 700'], 25]] },
      { re: /^passionfruit martini$/i, note: 'Starter 45ml vodka — verify house spec', ings: [['1004001227', ['absolut blue'], 45]] },
      { re: /^paloma$/i, note: 'Starter 50ml tequila — verify house spec', ings: [['1004001281', ['jose cuervo classico'], 50]] },
      { re: /^hugo$/i, note: 'Starter 120ml prosecco + 25ml elderflower — verify', ings: [['1005003569', ['amore di amanti'], 120], ['1004001453', ['st germain elderflower'], 25]] },
      { re: /^mai tai$/i, note: 'Starter rum cocktail — verify house spec', ings: [['1004001193', ['bacardi superior'], 30], ['1004001280', ['captain morgan black'], 30], ['1004001217', ['bols triple sec'], 15]] },
      { re: /^caipirinha$/i, note: 'Starter 50ml cachaca — verify house spec', ings: [['1004001665', ['cachaca 51'], 50]] },
      { re: /^gin basil$/i, note: 'Starter 50ml gin — verify house spec', ings: [['1004000002', ['bombay sapphire dry'], 50]] },
    ];

    const matched = {};
    for (const sale of salesItems) {
      let hit = false;
      for (const [re, code, hints, mode] of DIRECT_RULES) {
        if (re.test(sale.name)) {
          const stk = get(code, hints);
          if (stk) {
            let ml = 1;
            if (mode === 'each') ml = 1;
            else if (typeof mode === 'number') ml = mode;
            else if (mode === 'pint') ml = pint;
            else if (mode === 'hp') ml = hp;
            else if (mode === 'sgl') ml = sgl;
            else if (mode === 'dbl') ml = dbl;
            else if (mode === 'wine') ml = wine;
            else if (mode === 'full') ml = stk.sizeMl;
            matched[sale.key] = {
              salesName: sale.name,
              ignored: false,
              starter: false,
              ingredients: [{ stockName: stk.name, ml }],
              notes: '',
            };
            hit = true;
          }
          break;
        }
      }
      if (hit) continue;

      for (const cr of COCKTAIL_RULES) {
        if (cr.re.test(sale.name)) {
          const ings = [];
          for (const [code, hints, amt] of cr.ings) {
            const stk = get(code, hints);
            if (stk) ings.push({ stockName: stk.name, ml: amt === 'each' ? 1 : amt });
          }
          if (ings.length) {
            matched[sale.key] = {
              salesName: sale.name,
              ignored: false,
              starter: true,
              ingredients: ings,
              notes: cr.note,
            };
          }
          break;
        }
      }
    }
    return matched;
  }

  /* =========================================================================
     Fuzzy Matcher (fallback for new/custom items)
     ========================================================================= */

  const NOISE_WORDS = new Set([
    'ml', 'cl', 'l', 'ltr', 'liter', 'litre', 'btl', 'bottle', 'full', 'keg', 'pint', 'half',
    'glass', 'gls', 'shot', 'sht', 'peg', 'sgl', 'single', 'dbl', 'double', 'hh', 'import',
    'vodka', 'whiskey', 'whisky', 'gin', 'rum', 'tequila', 'liqueurs', 'aperitif', 'redwine',
    'whitewine', 'rosewine', 'champagne', 'sparkling', 'beer', 'softdrinks', 'water', 'the',
    'draught', 'draft', 'can', 'pkt',
  ]);

  function tokenizeName(str) {
    return String(str || '')
      .toLowerCase()
      .replace(/\(z\)/g, ' ')
      .replace(/\d+(?:\.\d+)?\s*(?:ml|cl|ltr|liter|litre|l)\b/g, ' ')
      .replace(/[^a-z0-9]+/g, ' ')
      .split(/\s+/)
      .filter((t) => t.length >= 2 && !NOISE_WORDS.has(t) && !/^\d+$/.test(t));
  }

  function suggestStockMatch(salesName, stockItems, std = {}) {
    const sTokens = tokenizeName(salesName);
    if (!sTokens.length || !stockItems.length) return null;

    let best = null;
    let bestScore = 0;

    for (const item of stockItems) {
      const iTokens = tokenizeName(item.name);
      if (!iTokens.length) continue;
      let matches = 0;
      for (const st of sTokens) {
        if (iTokens.includes(st)) matches += 1;
        else if (iTokens.some((it) => (st.length >= 3 && it.startsWith(st)) || (it.length >= 3 && st.startsWith(it)))) matches += 0.65;
      }
      if (!matches) continue;
      // Slightly prefer stocked items over 0-stock legacy duplicates
      const stockBonus = item.totalQty > 0 ? 0.08 : 0;
      const score = (matches / sTokens.length) * 0.72 + (matches / iTokens.length) * 0.28 + stockBonus;
      if (score > bestScore) { bestScore = score; best = item; }
    }

    if (!best || bestScore < 0.48) return null;
    return { stockName: best.name, score: Math.min(1, bestScore), pourMl: detectPourSize(salesName, best, std) };
  }

  /* =========================================================================
     Optional NH Collection Stock Transfer Report Parser & Cross-Check
     ========================================================================= */

  function formatSheetDate(val) {
    if (val === null || val === undefined || val === '') return '';
    if (typeof val === 'number' && Number.isFinite(val) && val > 20000 && val < 100000) {
      // Excel serial date (1900 epoch with Lotus leap-year offset)
      const ms = Math.round((val - 25569) * 86400 * 1000);
      const d = new Date(ms);
      if (!Number.isNaN(d.getTime())) return d.toISOString().slice(0, 10);
    }
    return cleanLabel(val);
  }

  function detectTransferReportFormat(matrix) {
    if (!Array.isArray(matrix)) return { isTransfer: false, headerRow: 1 };
    const limit = Math.min(matrix.length, 15);
    for (let i = 0; i < limit; i++) {
      const cells = (matrix[i] || []).map((c) => normKey(c));
      if (!cells.length) continue;
      const hasTransferCol = cells.some((c) => c.includes('transfer number') || c.includes('transfer quantity') || c.includes('transfer qty') || c.includes('cost centre to'));
      const hasProductCol = cells.some((c) => c.includes('product code') || c.includes('product no') || c.includes('product description'));
      const hasQtyCol = cells.some((c) => c.includes('transfer quantity') || c.includes('transfer qty') || c.includes('request quantity'));
      if (hasTransferCol && hasProductCol && hasQtyCol) {
        return { isTransfer: true, headerRow: i + 1 };
      }
    }
    return { isTransfer: false, headerRow: 1 };
  }

  function parseTransferReportMatrix(matrix, headerRowNum = 1, targetOutletHint = '2602') {
    const tbl = matrixToTable(matrix, headerRowNum);
    const h = tbl.headers;
    const findCol = (keywords, exactFallbacks = []) => {
      const low = h.map((x) => normKey(x));
      for (const kw of keywords) {
        const idx = low.findIndex((c) => c.includes(kw));
        if (idx >= 0) return h[idx];
      }
      for (const ex of exactFallbacks) {
        const idx = low.findIndex((c) => c === ex);
        if (idx >= 0) return h[idx];
      }
      return '';
    };

    const codeCol = findCol(['product code', 'product no', 'sku'], ['code']);
    const descCol = findCol(['product description', 'item description'], ['description', 'item', 'product']);
    const transNoCol = findCol(['transfer number', 'transfer no'], ['ref', 'number']);
    const reqDateCol = findCol(['request date']);
    const transDateCol = findCol(['transfer date', 'receipt date'], ['date']);
    const statusCol = findCol(['status']);
    const fromCol = findCol(['cost centre from', 'from centre', 'transfer from'], ['from']);
    const toCol = findCol(['cost centre to', 'to centre', 'transfer to'], ['to']);
    const reqQtyCol = findCol(['request quantity', 'request qty']);
    const transQtyCol = findCol(['transfer quantity', 'transfer qty']);
    const unitCostCol = findCol(['unit cost'], ['cost']);

    if (!transQtyCol) {
      return {
        headerRow: headerRowNum,
        approvedCount: 0,
        approvedOutCount: 0,
        pendingCount: 0,
        uniqueCodes: 0,
        totalApprovedQty: 0,
        byCode: Object.create(null),
        byName: Object.create(null),
        allApprovedLines: [],
        allPendingLines: [],
      };
    }

    const hintEsc = String(targetOutletHint || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const outletRe = hintEsc ? new RegExp(`${hintEsc}|7'?s\\s*sport\\s*bar|\\b7sb\\b`, 'i') : /7'?s\s*sport\s*bar|\b7sb\b/i;

    const byCode = Object.create(null);
    const byName = Object.create(null);
    const allApprovedLines = [];
    const allPendingLines = [];

    const ensureBucket = (map, key) => {
      if (!map[key]) {
        map[key] = { transferIn: 0, transferOut: 0, pendingQty: 0, lines: [], pendingLines: [] };
      }
      return map[key];
    };

    let approvedCount = 0;
    let approvedOutCount = 0;
    let pendingCount = 0;
    let totalApprovedQty = 0;

    for (const row of tbl.rows) {
      const code = codeCol ? cleanLabel(row[codeCol]).toUpperCase() : '';
      const desc = descCol ? cleanLabel(row[descCol]) : '';
      if (!code && !desc) continue;
      if (!code && /^(grand\s*)?total$/i.test(desc)) continue;

      const status = statusCol ? cleanLabel(row[statusCol]) : '';
      const statusLow = status.toLowerCase();
      const reqQty = reqQtyCol ? (parseNumber(row[reqQtyCol]) || 0) : 0;
      const transferQty = transQtyCol ? (parseNumber(row[transQtyCol]) || 0) : 0;
      const from = fromCol ? cleanLabel(row[fromCol]) : '';
      const to = toCol ? cleanLabel(row[toCol]) : '';

      let isApproved = false;
      let isPending = false;
      if (statusCol) {
        if (/transfer\s*approved/.test(statusLow)) {
          isApproved = true;
        } else if (/request/.test(statusLow)) {
          isPending = true;
        } else if (!/cancel|reject|void|draft/.test(statusLow) && transferQty !== 0) {
          isApproved = true;
        }
      } else {
        isApproved = transferQty !== 0;
      }

      if (!isApproved && !isPending) continue;

      const fromMatches = from ? outletRe.test(from) : false;
      const toMatches = to ? outletRe.test(to) : false;
      const direction = (fromMatches && !toMatches) ? 'out' : 'in';

      const line = {
        transferNo: transNoCol ? cleanLabel(row[transNoCol]) : '',
        requestDate: reqDateCol ? formatSheetDate(row[reqDateCol]) : '',
        transferDate: transDateCol ? formatSheetDate(row[transDateCol]) : '',
        status: status || (isApproved ? 'Transfer Approved' : 'Pending'),
        from,
        to,
        direction,
        requestQty: reqQty,
        transferQty,
        unitCost: unitCostCol ? (parseNumber(row[unitCostCol]) || 0) : 0,
        code,
        desc,
      };

      const nameKey = desc ? normKey(desc) : '';
      if (isApproved) {
        approvedCount++;
        if (direction === 'out') approvedOutCount++;
        else totalApprovedQty += transferQty;
        allApprovedLines.push(line);

        if (code) {
          const b = ensureBucket(byCode, code);
          if (direction === 'out') b.transferOut += transferQty;
          else b.transferIn += transferQty;
          b.lines.push(line);
        }
        if (nameKey) {
          const b = ensureBucket(byName, nameKey);
          if (direction === 'out') b.transferOut += transferQty;
          else b.transferIn += transferQty;
          b.lines.push(line);
        }
      } else if (isPending) {
        pendingCount++;
        allPendingLines.push(line);

        if (code) {
          const b = ensureBucket(byCode, code);
          b.pendingQty += reqQty;
          b.pendingLines.push(line);
        }
        if (nameKey) {
          const b = ensureBucket(byName, nameKey);
          b.pendingQty += reqQty;
          b.pendingLines.push(line);
        }
      }
    }

    return {
      headerRow: headerRowNum,
      approvedCount,
      approvedOutCount,
      pendingCount,
      uniqueCodes: Object.keys(byCode).length,
      totalApprovedQty,
      byCode,
      byName,
      allApprovedLines,
      allPendingLines,
    };
  }

  function matchTransferEntry(stockItem, transferData) {
    if (!transferData || !stockItem) return null;
    const code = stockItem.code ? cleanLabel(stockItem.code).toUpperCase() : '';
    if (code && transferData.byCode && transferData.byCode[code]) {
      return { ...transferData.byCode[code], matchedBy: 'code' };
    }
    const key = stockItem.key || normKey(stockItem.name);
    if (key && transferData.byName && transferData.byName[key]) {
      return { ...transferData.byName[key], matchedBy: 'name' };
    }
    return null;
  }

  /* =========================================================================
     7SB Variance Engine (exact sign convention matching 7SB-July 2026!)
       Total         = Opening + Transfer In - Transfer Out
       Consumption   = Total - Closing (Physical Count)
       Sales (units) = Total Sold (ml or units) / Container Size (ml or 1)
       Variation Qty = Sales - Consumption   (negative = SHORTAGE, positive = OVERAGE)
       Variation Val = Variation Qty * Ave. Price
     ========================================================================= */

  function computeVarianceReport(stockItems, salesItems, recipes, closingCounts, transferOuts = {}, toleranceUnits = 0.05, transferData = null) {
    const stockByKey = new Map();
    const soldRawByKey = new Map(); // ml for bottle/keg, units for each/unit
    const breakdownByKey = new Map();

    for (const s of stockItems) {
      stockByKey.set(s.key, s);
      soldRawByKey.set(s.key, 0);
      breakdownByKey.set(s.key, []);
    }

    const unmappedSales = [];
    let mappedSalesCount = 0;
    let ignoredSalesCount = 0;
    let cocktailCount = 0;

    for (const sale of salesItems) {
      const rec = recipes[sale.key];
      if (rec && rec.ignored) { ignoredSalesCount++; continue; }

      const validIngs = rec && Array.isArray(rec.ingredients)
        ? rec.ingredients.filter((ing) => ing.stockName && stockByKey.has(normKey(ing.stockName)) && (Number(ing.ml) || 0) > 0)
        : [];

      if (!validIngs.length) { unmappedSales.push(sale); continue; }

      mappedSalesCount++;
      const isCocktail = validIngs.length > 1;
      if (isCocktail) cocktailCount++;

      for (const ing of validIngs) {
        const stkKey = normKey(ing.stockName);
        const perUnit = Number(ing.ml) || 0;
        const totalDed = sale.qty * perUnit;
        soldRawByKey.set(stkKey, (soldRawByKey.get(stkKey) || 0) + totalDed);
        breakdownByKey.get(stkKey).push({
          salesName: sale.name,
          qtySold: sale.qty,
          perUnit,
          totalDed,
          isCocktail,
          isZero: !!sale.isZero,
          isHH: !!sale.isHH,
        });
      }
    }

    let totalVarianceValue = 0;
    let shortageValue = 0;
    let overageValue = 0;
    let shortageCount = 0;
    let overageCount = 0;
    let exactCount = 0;
    let pendingCount = 0;
    let zeroStockSoldCount = 0;
    let transferMatchedCount = 0;
    let transferMismatchCount = 0;
    let transferPendingItemCount = 0;

    const rows = stockItems.map((item) => {
      const isUnitBased = item.type === 'each' || item.type === 'unit';
      const divisor = isUnitBased ? 1 : item.sizeMl;

      const openingQty = item.openingQty;
      const transferInQty = item.transferInQty;
      const transferOutQty = parseNumber(transferOuts[item.key]) || 0;
      const totalQty = openingQty + transferInQty - transferOutQty;

      let transferCheck = null;
      if (transferData) {
        const entry = matchTransferEntry(item, transferData);
        const stockCalcIn = item.stockTransferInQty !== undefined ? item.stockTransferInQty : item.transferInQty;
        const reportIn = entry ? entry.transferIn : 0;
        const reportOut = entry ? entry.transferOut : 0;
        const netReportIn = reportIn - reportOut;
        const pendingQty = entry ? entry.pendingQty : 0;
        const lines = entry ? entry.lines : [];
        const pendingLines = entry ? entry.pendingLines : [];
        const diff = stockCalcIn - netReportIn;

        let tStatus = 'none';
        if (Math.abs(diff) > 0.01) {
          tStatus = 'mismatch';
          transferMismatchCount++;
        } else if (lines.length > 0) {
          tStatus = 'match';
          transferMatchedCount++;
        } else if (pendingLines.length > 0) {
          tStatus = 'pendingOnly';
        }
        if (pendingLines.length > 0) transferPendingItemCount++;

        transferCheck = {
          stockCalcIn,
          reportIn,
          reportOut,
          netReportIn,
          pendingQty,
          diff,
          status: tStatus,
          matchedBy: entry ? entry.matchedBy : null,
          lines,
          pendingLines,
        };
      }

      const soldRaw = soldRawByKey.get(item.key) || 0;
      const salesUnits = soldRaw / divisor;
      const expectedClosingUnits = totalQty - salesUnits;

      const hasClosing = closingCounts[item.key] !== undefined && closingCounts[item.key] !== null && closingCounts[item.key] !== '';
      const closingQty = hasClosing ? parseNumber(closingCounts[item.key]) : null;
      const consumptionQty = closingQty !== null ? totalQty - closingQty : null;
      const variationQty = consumptionQty !== null ? salesUnits - consumptionQty : null;
      const variationValue = variationQty !== null && item.cost > 0 ? variationQty * item.cost : (variationQty !== null ? 0 : null);

      const soldWithZeroStock = totalQty <= 0 && salesUnits > 0;
      if (soldWithZeroStock) zeroStockSoldCount++;

      let status = 'pending';
      if (closingQty !== null) {
        if (variationQty < -toleranceUnits) {
          status = 'shortage';
          shortageCount++;
          if (variationValue !== null) shortageValue += variationValue;
        } else if (variationQty > toleranceUnits) {
          status = 'overage';
          overageCount++;
          if (variationValue !== null) overageValue += variationValue;
        } else {
          status = 'exact';
          exactCount++;
        }
        if (variationValue !== null) totalVarianceValue += variationValue;
      } else {
        pendingCount++;
      }

      return {
        ...item,
        isUnitBased,
        divisor,
        openingQty,
        transferInQty,
        transferOutQty,
        totalQty,
        soldRaw,
        salesUnits,
        expectedClosingUnits,
        closingQty,
        consumptionQty,
        variationQty,
        variationValue,
        soldWithZeroStock,
        status,
        transferCheck,
        breakdown: (breakdownByKey.get(item.key) || []).sort((a, b) => b.totalDed - a.totalDed),
      };
    });

    return {
      rows,
      unmappedSales,
      summary: {
        stockCount: rows.length,
        activeCount: rows.filter((r) => r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0).length,
        mappedSalesCount,
        ignoredSalesCount,
        unmappedSalesCount: unmappedSales.length,
        cocktailCount,
        totalVarianceValue,
        shortageValue,
        overageValue,
        shortageCount,
        overageCount,
        exactCount,
        pendingCount,
        zeroStockSoldCount,
        transferLoaded: !!transferData,
        transferMatchedCount,
        transferMismatchCount,
        transferPendingItemCount,
        transferPendingLineCount: transferData ? transferData.pendingCount : 0,
      },
    };
  }

  function filterStockItems(stockItems, query, includeZero = false, alwaysIncludeName = '') {
    const q = normKey(query);
    const tokens = q ? q.split(/\s+/).filter(Boolean) : [];
    const alwaysKey = normKey(alwaysIncludeName);

    const active = [];
    const inactive = [];

    for (const s of stockItems) {
      const isSelected = alwaysKey && s.key === alwaysKey;
      const isZero = (s.totalQty || 0) <= 0;
      if (isZero && !includeZero && !isSelected && !tokens.length) continue;

      if (tokens.length) {
        const hay = normKey(`${s.name} ${s.code || ''} ${s.stockSizeLabel || ''} ${s.typeLabel || ''}`);
        if (!tokens.every((t) => hay.includes(t))) continue;
      }

      if (!isZero) active.push(s);
      else if (includeZero || isSelected) inactive.push(s);
    }

    return { active, inactive };
  }

  function applyVarianceColFiltersAndSort(rows, colFilters = {}, sortState = null, notesMap = {}) {
    const filtered = rows.filter((r) => {
      for (const [col, f] of Object.entries(colFilters || {})) {
        if (!f) continue;
        if (col === 'name') {
          if (f.selectedKeys && f.selectedKeys.size > 0 && !f.selectedKeys.has(r.key)) return false;
          continue;
        }
        if (col === 'notes') {
          const n = notesMap[r.key] || { justification: '', actionPlan: '' };
          const combined = `${n.justification || ''} ${n.actionPlan || ''}`.trim().toLowerCase();
          if (f.mode === 'has' && !combined) return false;
          if (f.mode === 'empty' && combined) return false;
          if (f.text && !combined.includes(String(f.text).trim().toLowerCase())) return false;
          continue;
        }
        // Numeric column filter
        const val = r[col];
        const isBlank = val === null || val === undefined || val === '' || !Number.isFinite(Number(val));
        const num = isBlank ? null : Number(val);
        if (f.mode === 'blank' && !isBlank) return false;
        if (f.mode === 'nonblank' && isBlank) return false;
        if (f.mode === 'gt0' && (isBlank || num <= 0)) return false;
        if (f.mode === 'lt0' && (isBlank || num >= 0)) return false;
        if (f.mode === 'eq0' && (isBlank || Math.abs(num) > 1e-6)) return false;
        if (f.min !== '' && f.min !== null && f.min !== undefined) {
          const mn = Number(f.min);
          if (Number.isFinite(mn) && (isBlank || num < mn)) return false;
        }
        if (f.max !== '' && f.max !== null && f.max !== undefined) {
          const mx = Number(f.max);
          if (Number.isFinite(mx) && (isBlank || num > mx)) return false;
        }
      }
      return true;
    });

    if (!sortState || !sortState.col) return filtered;
    const { col, dir } = sortState;
    const mult = dir === 'desc' ? -1 : 1;

    return [...filtered].sort((a, b) => {
      if (col === 'name') {
        return String(a.name || '').localeCompare(String(b.name || ''), undefined, { numeric: true }) * mult;
      }
      if (col === 'notes') {
        const na = notesMap[a.key] ? `${notesMap[a.key].justification || ''} ${notesMap[a.key].actionPlan || ''}`.trim() : '';
        const nb = notesMap[b.key] ? `${notesMap[b.key].justification || ''} ${notesMap[b.key].actionPlan || ''}`.trim() : '';
        if (!na && !nb) return 0;
        if (!na) return 1;
        if (!nb) return -1;
        return na.localeCompare(nb) * mult;
      }
      const va = a[col];
      const vb = b[col];
      const aEmpty = va === null || va === undefined || va === '' || !Number.isFinite(Number(va));
      const bEmpty = vb === null || vb === undefined || vb === '' || !Number.isFinite(Number(vb));
      if (aEmpty && bEmpty) return 0;
      if (aEmpty) return 1; // keep blank/pending rows at the bottom
      if (bEmpty) return -1;
      return (Number(va) - Number(vb)) * mult;
    });
  }

  function getKegTareKg(sizeMl) {
    const ml = Number(sizeMl) || 0;
    if (ml >= 45000) return 13; // 50L keg empty tare
    if (ml >= 25000) return 9;  // 30L keg empty weight = 9 kg
    if (ml >= 15000) return 6;  // 20L keg empty weight = 6 kg
    return 0;
  }

  function computeSplitClosingUnits(item, split) {
    if (!item || !split) return null;
    const rawFull = split.full;
    const hasFull = rawFull !== '' && rawFull !== null && rawFull !== undefined && Number.isFinite(Number(rawFull));
    const full = hasFull ? Math.max(0, Number(rawFull)) : 0;

    if (item.type === 'bottle') {
      const rawMl = split.openMl;
      const hasMl = rawMl !== '' && rawMl !== null && rawMl !== undefined && Number.isFinite(Number(rawMl));
      if (!hasFull && !hasMl) return null;
      const openMl = hasMl ? Math.max(0, Number(rawMl)) : 0;
      const sizeMl = Number(item.sizeMl) > 0 ? Number(item.sizeMl) : 750;
      return { units: full + (openMl / sizeMl), full, openMl, liquidKg: null, tareKg: 0, belowTare: false };
    }

    if (item.type === 'keg') {
      const rawKg = split.grossKg;
      const hasKg = rawKg !== '' && rawKg !== null && rawKg !== undefined && Number.isFinite(Number(rawKg));
      if (!hasFull && !hasKg) return null;
      const sizeMl = Number(item.sizeMl) > 0 ? Number(item.sizeMl) : 30000;
      const tareKg = getKegTareKg(sizeMl);
      const grossKg = hasKg ? Math.max(0, Number(rawKg)) : 0;
      const belowTare = hasKg && grossKg > 0 && grossKg < tareKg;
      const liquidKg = hasKg ? Math.max(0, grossKg - tareKg) : 0;
      const kegLiters = sizeMl / 1000;
      return { units: full + (liquidKg / kegLiters), full, grossKg: hasKg ? grossKg : '', liquidKg, tareKg, belowTare };
    }

    return null;
  }

  function deriveSplitFromUnits(item, totalUnits) {
    if (totalUnits === null || totalUnits === undefined || !Number.isFinite(Number(totalUnits))) {
      return item && item.type === 'keg' ? { full: '', grossKg: '' } : { full: '', openMl: '' };
    }
    const total = Math.max(0, Number(totalUnits));
    const full = Math.floor(total + 1e-9);
    const frac = Math.max(0, total - full);
    if (item.type === 'bottle') {
      const sizeMl = Number(item.sizeMl) > 0 ? Number(item.sizeMl) : 750;
      return { full, openMl: frac > 0.001 ? Math.round(frac * sizeMl) : '' };
    }
    if (item.type === 'keg') {
      const sizeMl = Number(item.sizeMl) > 0 ? Number(item.sizeMl) : 30000;
      const tareKg = getKegTareKg(sizeMl);
      const liquidKg = frac * (sizeMl / 1000);
      return { full, grossKg: frac > 0.001 ? Number((liquidKg + tareKg).toFixed(2)) : '' };
    }
    return { full: total };
  }

  const Core = {
    normKey,
    cleanLabel,
    parseNumber,
    parseCSV,
    matrixToTable,
    parseSizeToken,
    detectContainerSize,
    classifyStockItem,
    detectPOSSalesFormat,
    parsePOSSalesMatrix,
    detectTransferReportFormat,
    parseTransferReportMatrix,
    matchTransferEntry,
    detectPourSize,
    buildSevenSBPresetRecipes,
    suggestStockMatch,
    filterStockItems,
    computeVarianceReport,
    applyVarianceColFiltersAndSort,
    getKegTareKg,
    computeSplitClosingUnits,
    deriveSplitFromUnits,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = Core;
    return;
  }

  root.BarStockCore = Core;

  /* =========================================================================
     Browser App State & Persistence
     ========================================================================= */

  const STORAGE_KEY = 'barstock_7sb_v2';

  const state = {
    activeTab: 'import',
    uploads: { stock: null, sales: null, transfers: null },
    stockItems: [],
    salesItems: [],
    transfers: null,    // Optional parsed Stock Transfer Report
    locked: false,      // Frozen / read-only protection for recipes, sizes, costs & standards
    // Persisted across months:
    recipes: {},        // { [salesKey]: { salesName, ignored, starter, ingredients: [{ stockName, ml }], notes } }
    stockMeta: {},      // { [stockKey]: { sizeMl, type, cost } }
    closingCounts: {},     // { [stockKey]: decimal units }
    closingBreakdown: {},  // { [stockKey]: { full, openMl } | { full, grossKg } }
    transferOuts: {},      // { [stockKey]: decimal units }
    notes: {},          // { [stockKey]: { justification, actionPlan } }
    settings: {
      periodLabel: '',
      currency: 'AED',
      defaultBottleMl: 750,
      toleranceUnits: 0.05,
      sgl: 30,
      dbl: 60,
      wine: 150,
      pint: 568,
      hp: 284,
      incAlcohol: true,
      incZeroAlc: true,
      incNonAlc: false,
      incTobacco: false,
      incMixers: false,
      transferMode: 'check', // 'check' (cross-check only) | 'override' (use Transfer Report qty directly)
    },
    ui: {
      stockSearch: '',
      showZeroStock: false,
      mapFilter: 'all',
      mapSearch: '',
      mapShowZero: false,
      varFilter: 'all',
      varSearch: '',
      showInactiveVar: false,
      varSort: { col: 'variationValue', dir: 'asc' },
      varColFilters: {},
    },
    lastReport: null,
  };

  const $ = (s) => document.querySelector(s);
  const $$ = (s) => Array.from(document.querySelectorAll(s));
  const esc = (v) => String(v === null || v === undefined ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  const hasSheetJS = () => typeof root.XLSX !== 'undefined' && root.XLSX && typeof root.XLSX.read === 'function';

  let toastTimer = null;
  function showToast(msg, isError = false) {
    const el = $('#toast');
    el.textContent = msg;
    el.style.background = isError ? '#b91c1c' : '#0f172a';
    el.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.add('hidden'), 3800);
  }

  let storageWarnShown = false;
  const UNSAFE_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

  function sanitizePlainMap(val) {
    const clean = {};
    if (!val || typeof val !== 'object' || Array.isArray(val)) return clean;
    for (const k of Object.keys(val)) {
      if (UNSAFE_KEYS.has(k)) continue;
      clean[k] = val[k];
    }
    return clean;
  }

  function debounce(fn, waitMs = 100) {
    let t = null;
    const debounced = function (...args) {
      clearTimeout(t);
      t = setTimeout(() => { t = null; fn.apply(this, args); }, waitMs);
    };
    debounced.cancel = () => { clearTimeout(t); t = null; };
    return debounced;
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify({
        locked: state.locked,
        recipes: state.recipes,
        stockMeta: state.stockMeta,
        closingCounts: state.closingCounts,
        closingBreakdown: state.closingBreakdown,
        transferOuts: state.transferOuts,
        notes: state.notes,
        settings: state.settings,
      }));
      storageWarnShown = false;
      renderSavedSummary();
    } catch (err) {
      if (!storageWarnShown) {
        storageWarnShown = true;
        showToast('Browser storage is full or blocked! Please export a recipe backup (.xlsx).', true);
      }
      renderSavedSummary();
    }
  }

  function loadSavedState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const p = JSON.parse(raw);
      if (!p || typeof p !== 'object' || Array.isArray(p)) return;
      if (p.recipes && typeof p.recipes === 'object') state.recipes = sanitizePlainMap(p.recipes);
      if (p.stockMeta && typeof p.stockMeta === 'object') state.stockMeta = sanitizePlainMap(p.stockMeta);
      if (p.closingCounts && typeof p.closingCounts === 'object') state.closingCounts = sanitizePlainMap(p.closingCounts);
      if (p.closingBreakdown && typeof p.closingBreakdown === 'object') state.closingBreakdown = sanitizePlainMap(p.closingBreakdown);
      if (p.transferOuts && typeof p.transferOuts === 'object') state.transferOuts = sanitizePlainMap(p.transferOuts);
      if (p.notes && typeof p.notes === 'object') state.notes = sanitizePlainMap(p.notes);
      if (p.settings && typeof p.settings === 'object') state.settings = { ...state.settings, ...sanitizePlainMap(p.settings) };
      // Automatically freeze existing saved recipes on first reload after upgrade
      if (typeof p.locked === 'boolean') state.locked = p.locked;
      else if (Object.keys(state.recipes).length > 0) state.locked = true;
    } catch {
      showToast('Could not read saved browser data. Existing recipes were not overwritten.', true);
    }
  }

  function guardUnlocked(actionLabel = 'make changes') {
    if (state.locked) {
      showToast(`Locked! Click "Unlock" first to ${actionLabel}.`, true);
      return false;
    }
    return true;
  }

  function applyLockUI() {
    const locked = !!state.locked;
    document.body.classList.toggle('is-locked', locked);

    const lockBtn = $('#btn-toggle-lock');
    if (lockBtn) {
      lockBtn.classList.toggle('is-locked', locked);
      lockBtn.textContent = locked ? '🔒 Locked' : 'Freeze Recipes';
      lockBtn.title = locked ? 'Recipes & settings are frozen. Click to unlock.' : 'Freeze all mapped recipes, sizes & settings against changes';
    }

    $('#lock-banner').classList.toggle('hidden', !locked);

    // Disable config / destructive controls while locked
    ['#std-sgl', '#std-dbl', '#std-wine', '#std-pint', '#std-hp', '#currency-symbol',
      '#default-bottle-size', '#btn-redetect-sizes', '#btn-clear-mappings', '#btn-autosuggest',
      '#btn-process-imports', '#btn-demo', '#btn-reset-all',
    ].forEach((sel) => {
      const el = $(sel);
      if (el) el.disabled = locked;
    });

    // Disable recipe import file labels while locked
    ['#input-import-recipes', '#input-import-recipes-2'].forEach((sel) => {
      const inp = $(sel);
      if (!inp) return;
      inp.disabled = locked;
      const lbl = inp.closest('label');
      if (lbl) lbl.style.opacity = locked ? '0.45' : '';
      if (lbl) lbl.style.pointerEvents = locked ? 'none' : '';
    });

    // Hide preset button label noise when locked
    const manualBtn = $('#btn-process-manual');
    if (manualBtn) {
      manualBtn.textContent = locked ? 'Open Monthly Report →' : 'Import & Map Manually →';
    }
  }

  function syncSettingsUI() {
    $('#period-label').value = state.settings.periodLabel || '';
    $('#currency-symbol').value = state.settings.currency || 'AED';
    $('#default-bottle-size').value = String(state.settings.defaultBottleMl || 750);
    $('#variance-tolerance').value = String(state.settings.toleranceUnits ?? 0.05);
    $('#std-sgl').value = state.settings.sgl;
    $('#std-dbl').value = state.settings.dbl;
    $('#std-wine').value = state.settings.wine;
    $('#std-pint').value = state.settings.pint;
    $('#std-hp').value = state.settings.hp;
    $('#opt-inc-alcohol').checked = !!state.settings.incAlcohol;
    $('#opt-inc-zero-alc').checked = !!state.settings.incZeroAlc;
    $('#opt-inc-nonalc').checked = !!state.settings.incNonAlc;
    $('#opt-inc-tobacco').checked = !!state.settings.incTobacco;
    $('#opt-inc-mixers').checked = !!state.settings.incMixers;
    const trfModeSel = $('#opt-transfer-mode');
    if (trfModeSel) trfModeSel.value = state.settings.transferMode === 'override' ? 'override' : 'check';
  }

  function renderSavedSummary() {
    const rCount = Object.keys(state.recipes).length;
    const cCount = Object.values(state.recipes).filter((r) => !r.ignored && (r.ingredients || []).length > 1).length;
    const iCount = Object.values(state.recipes).filter((r) => r.ignored).length;
    const mCount = Object.keys(state.stockMeta).length;
    $('#saved-summary').innerHTML = rCount === 0 && mCount === 0
      ? 'Nothing saved yet. Map drinks or apply <strong>7SB Starter Mappings</strong> and everything saves automatically.'
      : `${state.locked ? '<strong style="color:#065f46;">🔒 Frozen</strong> · ' : ''}Saved in browser: <strong>${rCount}</strong> drink mappings (<strong>${cCount}</strong> cocktails, <strong>${iCount}</strong> ignored) · <strong>${mCount}</strong> stock size/cost overrides.`;
  }

  function switchTab(tabId) {
    closeColFilterPopover();
    closeAllCombos();
    state.activeTab = tabId;
    $$('.tab-btn').forEach((b) => b.classList.toggle('active', b.dataset.tab === tabId));
    $$('.tab-panel').forEach((p) => p.classList.toggle('active', p.id === `tab-${tabId}`));
    if (tabId === 'stock') renderStockTable();
    if (tabId === 'mapping') renderMappingList();
    if (tabId === 'variance') renderVarianceReport();
  }

  function updateTabBadges() {
    const stockBadge = $('#badge-stock-count');
    const activeStock = state.stockItems.filter((s) => s.totalQty > 0).length;
    if (state.stockItems.length > 0) {
      stockBadge.textContent = `${activeStock} active`;
      stockBadge.classList.remove('hidden');
    } else stockBadge.classList.add('hidden');

    const rep = computeVarianceReport(state.stockItems, state.salesItems, state.recipes, state.closingCounts, state.transferOuts, state.settings.toleranceUnits, state.transfers);
    state.lastReport = rep;

    const uBadge = $('#badge-unmapped-count');
    if (state.salesItems.length > 0 && rep.summary.unmappedSalesCount > 0) {
      uBadge.textContent = `${rep.summary.unmappedSalesCount} unmapped`;
      uBadge.classList.remove('hidden');
    } else uBadge.classList.add('hidden');
  }

  /* =========================================================================
     File Upload & Smart Auto-Detection (Tab 1)
     ========================================================================= */

  function readSpreadsheetFile(file, cb) {
    const ext = file.name.split('.').pop().toLowerCase();
    const isExcel = ext === 'xlsx' || ext === 'xls' || ext === 'xlsm';
    const isCSV = ext === 'csv' || ext === 'tsv' || ext === 'txt';
    if (!isExcel && !isCSV) { showToast('Please upload .xlsx, .xls, .csv, or .tsv.', true); return; }
    if (isExcel && !hasSheetJS()) {
      $('#offline-banner').classList.remove('hidden');
      showToast('Offline mode: Please use .csv/.tsv or connect to internet for .xlsx files.', true);
      return;
    }

    const reader = new FileReader();
    reader.onerror = () => showToast(`Could not read ${file.name}.`, true);
    if (isExcel) {
      reader.onload = (e) => {
        try {
          const wb = root.XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: false });
          const sheetNames = wb.SheetNames || [];
          const activeSheet = sheetNames[0];
          const matrix = root.XLSX.utils.sheet_to_json(wb.Sheets[activeSheet], { header: 1, defval: '' });
          cb({ fileName: file.name, workbook: wb, sheetNames, activeSheet, matrix, headerRow: 1 });
        } catch (err) { showToast(`Failed to read ${file.name}: ${err.message}`, true); }
      };
      reader.readAsArrayBuffer(file);
    } else {
      reader.onload = (e) => {
        try {
          const matrix = parseCSV(String(e.target.result || ''), ext === 'tsv' ? '\t' : null);
          cb({ fileName: file.name, workbook: null, sheetNames: [], activeSheet: null, matrix, headerRow: 1 });
        } catch (err) { showToast(`Failed to read ${file.name}: ${err.message}`, true); }
      };
      reader.readAsText(file);
    }
  }

  function guessCol(headers, keywords, fallback = '') {
    const low = headers.map((h) => String(h || '').trim().toLowerCase().replace(/\.+$/, ''));
    // Prefer exact header match first (so "Unit Cost" wins over "B.O.P. Unit Cost"!)
    for (const kw of keywords) {
      const k = String(kw || '').trim().toLowerCase().replace(/\.+$/, '');
      const exact = low.findIndex((h) => h === k);
      if (exact >= 0) return headers[exact];
    }
    for (const kw of keywords) {
      const k = String(kw || '').trim().toLowerCase();
      const partial = low.findIndex((h) => h.includes(k));
      if (partial >= 0) return headers[partial];
    }
    return fallback;
  }

  function populateSelect(sel, headers, selected, includeNone = false) {
    let html = includeNone ? '<option value="">— None —</option>' : '';
    html += headers.map((h) => `<option value="${esc(h)}" ${h === selected ? 'selected' : ''}>${esc(h)}</option>`).join('');
    sel.innerHTML = html;
  }

  function reapplyTransferReport() {
    const useOverride = !!(state.transfers && state.settings.transferMode === 'override');
    for (const item of state.stockItems) {
      if (item.stockTransferInQty === undefined) item.stockTransferInQty = item.transferInQty;
      if (useOverride) {
        const entry = matchTransferEntry(item, state.transfers);
        item.transferInQty = entry ? entry.transferIn : 0;
        item.totalQty = item.openingQty + item.transferInQty;
      } else {
        item.transferInQty = item.stockTransferInQty;
        item.totalQty = item.stockTotalQty !== undefined ? item.stockTotalQty : (item.openingQty + item.stockTransferInQty);
      }
    }
    updateTabBadges();
  }

  function renderUploadPanel(kind) {
    const info = state.uploads[kind];
    const dz = $(`#dropzone-${kind}`);
    const meta = $(`#meta-${kind}`);
    if (!info) {
      dz.classList.remove('hidden'); meta.classList.add('hidden');
      $(`#detected-${kind}-badge`).classList.add('hidden');
      if (kind === 'transfers') {
        state.transfers = null;
        const modeWrap = $('#transfer-mode-wrap');
        if (modeWrap) modeWrap.classList.add('hidden');
        if (state.ui.varFilter === 'transMismatch') state.ui.varFilter = 'all';
        reapplyTransferReport();
      }
      updateImportButton();
      return;
    }

    if (kind === 'sales' && !info._posChecked) {
      const det = detectPOSSalesFormat(info.matrix);
      info.isPOS = det.isPOS;
      if (det.isPOS) {
        info.headerRow = det.headerRow;
        if (det.period && !state.settings.periodLabel) {
          state.settings.periodLabel = det.period;
          $('#period-label').value = det.period;
        }
      }
      info._posChecked = true;
    }

    if (kind === 'transfers' && !info._trfChecked) {
      const det = detectTransferReportFormat(info.matrix);
      info.isTransfer = det.isTransfer;
      if (det.isTransfer) info.headerRow = det.headerRow;
      info._trfChecked = true;
    }

    info.table = matrixToTable(info.matrix, info.headerRow);
    dz.classList.add('hidden');
    meta.classList.remove('hidden');
    $(`#filename-${kind}`).textContent = info.fileName;

    const wrap = $(`#sheet-wrap-${kind}`);
    const tabSel = $(`#sheet-select-${kind}`);
    if (info.sheetNames.length > 1) {
      wrap.classList.remove('hidden');
      tabSel.innerHTML = info.sheetNames.map((n) => `<option value="${esc(n)}" ${n === info.activeSheet ? 'selected' : ''}>${esc(n)}</option>`).join('');
    } else wrap.classList.add('hidden');

    $(`#header-row-${kind}`).value = info.headerRow;

    const h = info.table.headers;
    if (kind === 'transfers') {
      const parsedTrf = parseTransferReportMatrix(info.matrix, info.headerRow);
      state.transfers = parsedTrf;
      $(`#detected-transfers-badge`).classList.toggle('hidden', !info.isTransfer);
      const modeWrap = $('#transfer-mode-wrap');
      if (modeWrap) modeWrap.classList.remove('hidden');
      $(`#stats-transfers`).textContent = `${parsedTrf.approvedCount} Transfer Approved rows (${parsedTrf.uniqueCodes} items)${parsedTrf.pendingCount ? ` · ${parsedTrf.pendingCount} pending requests ignored` : ''}`;
      reapplyTransferReport();
      if (state.settings.transferMode === 'override' && state.stockItems.length) {
        showToast('Override mode is active — Transfer In updated from Transfer Report.');
      }
      updateImportButton();
      return;
    }

    $(`#stats-${kind}`).textContent = `${info.table.rows.length.toLocaleString()} rows · ${info.table.headers.length} columns`;
    if (kind === 'stock') {
      const isNH = h.some((x) => x.toLowerCase().includes('product description')) && h.some((x) => x.toLowerCase().includes('stock lvl'));
      info.isNH = isNH;
      $(`#detected-stock-badge`).classList.toggle('hidden', !isNH);

      populateSelect($('#map-stock-name'), h, guessCol(h, ['product description', 'item', 'product', 'beverage', 'description', 'name'], h[0] || ''));
      populateSelect($('#map-stock-qty'), h, guessCol(h, ['stock lvl', 'total', 'available', 'on hand', 'soh', 'qty'], h[1] || h[0] || ''));
      populateSelect($('#map-stock-bop'), h, guessCol(h, ['b.o.p. lvl', 'bop lvl', 'opening'], ''), true);
      populateSelect($('#map-stock-code'), h, guessCol(h, ['product no', 'product code', 'sku', 'code'], ''), true);
      populateSelect($('#map-stock-size'), h, guessCol(h, ['stock size', 'size', 'volume', 'pack'], ''), true);
      populateSelect($('#map-stock-cost'), h, guessCol(h, ['unit cost', 'ave. price', 'avg price', 'cost', 'price'], ''), true);
      populateSelect($('#map-stock-physical'), h, guessCol(h, ['closing', 'physical', 'actual', 'counted'], ''), true);
    } else {
      $(`#detected-sales-badge`).classList.toggle('hidden', !info.isPOS);
      populateSelect($('#map-sales-name'), h, guessCol(h, ['name', 'menu item', 'item', 'product', 'drink', 'description'], h[0] || ''));
      populateSelect($('#map-sales-qty'), h, guessCol(h, ['quantity sold', 'qty', 'quantity', 'sold'], h[1] || h[0] || ''));
      populateSelect($('#map-sales-cat'), h, guessCol(h, ['category', 'group', 'family'], ''), true);
    }

    updateImportButton();
  }

  function updateImportButton() {
    const ready = !!(state.uploads.stock && state.uploads.sales);
    $('#btn-process-imports').disabled = !ready || state.locked;
    $('#btn-process-manual').disabled = !ready;
    $('#import-status-msg').textContent = !ready
      ? 'Upload your Stock On Hand & POS Sales Excel files. Food & soft beverages are excluded automatically.'
      : state.locked
        ? 'Reports ready! Your frozen recipes will be applied automatically when you click "Open Monthly Report →".'
        : 'Ready! Choose "Import & Map Manually" to link every drink yourself with search, or "Import w/ 7SB Presets" for a quick head start.';
  }

  function processImports(goToTab = 'variance', applyPresets = false) {
    const stockUp = state.uploads.stock;
    const salesUp = state.uploads.sales;
    if (!stockUp || !salesUp) return;

    const sNameCol = $('#map-stock-name').value;
    const sQtyCol = $('#map-stock-qty').value;
    const sBopCol = $('#map-stock-bop').value;
    const sCodeCol = $('#map-stock-code').value;
    const sSizeCol = $('#map-stock-size').value;
    const sCostCol = $('#map-stock-cost').value;
    const sUnit = $('#map-stock-unit').value;
    const sPhysCol = $('#map-stock-physical').value;

    const stockMap = new Map();
    for (const row of stockUp.table.rows) {
      const name = cleanLabel(row[sNameCol]);
      if (!name) continue;
      const key = normKey(name);
      const totalStockLvl = parseNumber(row[sQtyCol]) || 0;
      const bop = sBopCol ? (parseNumber(row[sBopCol]) || 0) : totalStockLvl;
      const transferIn = sBopCol ? (totalStockLvl - bop) : 0;
      const code = sCodeCol ? cleanLabel(row[sCodeCol]) : '';
      const rawSizeStr = sSizeCol ? cleanLabel(row[sSizeCol]) : '';
      const fileCost = sCostCol ? (parseNumber(row[sCostCol]) || 0) : 0;

      const sizeInfo = detectContainerSize(name, rawSizeStr, state.settings.defaultBottleMl);
      const cat = classifyStockItem(name);
      const saved = state.stockMeta[key];

      const sizeMl = (saved && saved.sizeMl) ? saved.sizeMl : sizeInfo.sizeMl;
      const type = (saved && saved.type) ? saved.type : sizeInfo.type;
      const cost = (saved && saved.cost > 0) ? saved.cost : fileCost;

      if (!stockMap.has(key)) {
        stockMap.set(key, {
          name,
          key,
          code,
          stockSizeLabel: rawSizeStr || (type === 'keg' ? `${sizeMl / 1000}L KEG` : type === 'each' ? `BTL/CAN ${sizeMl}ML` : `${sizeMl}ML`),
          group: cat.group,
          typeLabel: cat.typeLabel,
          openingQty: bop,
          stockTransferInQty: transferIn,
          stockTotalQty: totalStockLvl,
          transferInQty: transferIn,
          totalQty: totalStockLvl,
          stockUnit: sUnit,
          sizeMl,
          type,
          cost,
          sizeWarning: sizeInfo.sizeWarning || '',
        });
      } else {
        const ex = stockMap.get(key);
        ex.openingQty += bop;
        ex.stockTransferInQty += transferIn;
        ex.stockTotalQty += totalStockLvl;
        ex.transferInQty += transferIn;
        ex.totalQty += totalStockLvl;
      }

      if (sPhysCol && row[sPhysCol] !== '' && row[sPhysCol] !== null && row[sPhysCol] !== undefined) {
        const ph = parseNumber(row[sPhysCol]);
        if (ph !== null) { state.closingCounts[key] = ph; delete state.closingBreakdown[key]; }
      }
    }
    state.stockItems = Array.from(stockMap.values());
    if (state.transfers) reapplyTransferReport();

    // Parse Sales report (use smart Micros POS parser if detected!)
    if (salesUp.isPOS) {
      const parsed = parsePOSSalesMatrix(salesUp.matrix, salesUp.headerRow, {
        includeAlcohol: state.settings.incAlcohol,
        includeZeroAlc: state.settings.incZeroAlc,
        includeNonAlc: state.settings.incNonAlc,
        includeTobacco: state.settings.incTobacco,
        includeMixers: state.settings.incMixers,
      });
      const salesMap = new Map();
      for (const it of parsed.items) {
        if (!salesMap.has(it.key)) salesMap.set(it.key, { ...it });
        else salesMap.get(it.key).qty += it.qty;
      }
      state.salesItems = Array.from(salesMap.values()).sort((a, b) => b.qty - a.qty);
    } else {
      const slNameCol = $('#map-sales-name').value;
      const slQtyCol = $('#map-sales-qty').value;
      const slCatCol = $('#map-sales-cat').value;
      const salesMap = new Map();
      for (const row of salesUp.table.rows) {
        const name = cleanLabel(row[slNameCol]);
        if (!name) continue;
        const key = normKey(name);
        const qty = parseNumber(row[slQtyCol]) || 0;
        if (qty === 0) continue;
        const category = slCatCol ? cleanLabel(row[slCatCol]) : '';
        const catLow = category.toLowerCase();
        // Exclude food & soft beverages automatically even for non-POS uploads
        if (!state.settings.incNonAlc && /\b(soft\s*drink|soft\s*bev|non\s*alc|water|coffee|tea|mocktail|juice|energy\s*drink)\b/.test(catLow)) continue;
        if (/\b(food|appetizer|main\s*course|sandwich|salad|side\s*dish|pizza|dessert|kids\s*menu|open\s*food|zero\s*food|condiment|misc|miscellanous|shisha)\b/.test(catLow)) continue;
        if (!salesMap.has(key)) salesMap.set(key, { name, key, qty, category, isZero: /\(z\)/i.test(name), isHH: /^hh\b/i.test(name) });
        else salesMap.get(key).qty += qty;
      }
      state.salesItems = Array.from(salesMap.values()).sort((a, b) => b.qty - a.qty);
    }

    // Apply 7SB starter presets only when unlocked & requested
    if (applyPresets && !state.locked) {
      const presets = buildSevenSBPresetRecipes(state.salesItems, state.stockItems, state.settings);
      let added = 0;
      for (const [k, rec] of Object.entries(presets)) {
        if (!state.recipes[k] || (!state.recipes[k].ignored && !(state.recipes[k].ingredients || []).length)) {
          state.recipes[k] = rec;
          added++;
        }
      }
      if (added > 0) showToast(`Applied ${added} 7'S Sport Bar mappings (including (Z) drinks, HH & starter cocktails).`);
    }

    saveState();
    if (goToTab === 'variance') {
      switchTab(goToTab);
      // updateTabBadges without recomputing variance report a second time
      const stockBadge = $('#badge-stock-count');
      const activeStock = state.stockItems.filter((s) => s.totalQty > 0).length;
      if (state.stockItems.length > 0) { stockBadge.textContent = `${activeStock} active`; stockBadge.classList.remove('hidden'); }
      else stockBadge.classList.add('hidden');
      const uBadge = $('#badge-unmapped-count');
      const unm = state.lastReport ? state.lastReport.summary.unmappedSalesCount : 0;
      if (state.salesItems.length > 0 && unm > 0) { uBadge.textContent = `${unm} unmapped`; uBadge.classList.remove('hidden'); }
      else uBadge.classList.add('hidden');
    } else {
      updateTabBadges();
      if (goToTab) switchTab(goToTab);
    }
  }

  /* =========================================================================
     Tab 2: Stock & Sizes
     ========================================================================= */

  function renderStockTable() {
    const tbl = $('#stock-table');
    if (!state.stockItems.length) {
      tbl.innerHTML = `<tbody><tr><td style="text-align:center;padding:30px;" class="muted">No stock items loaded yet. Go to <strong>1. Import Reports</strong>.</td></tr></tbody>`;
      return;
    }

    const q = state.ui.stockSearch.trim().toLowerCase();
    const showZero = $('#opt-show-zero-stock').checked;
    const filtered = state.stockItems.filter((it) => {
      if (!showZero && !q && it.totalQty <= 0) return false;
      if (q && !it.name.toLowerCase().includes(q) && !String(it.code || '').toLowerCase().includes(q)) return false;
      return true;
    });

    const cur = state.settings.currency || 'AED';
    const lockedAttr = state.locked ? 'disabled' : '';
    tbl.classList.add('mobile-cards');
    const rowsHtml = filtered.length === 0
      ? `<tr><td colspan="8" data-span="2" style="text-align:center;padding:24px;" class="muted">No matching stock items. Toggle "Show 0-stock inactive items" to see all ${state.stockItems.length} rows.</td></tr>`
      : filtered.map((it) => {
        const badgeCls = it.type === 'keg' ? 'badge-keg' : it.type === 'each' || it.type === 'unit' ? 'badge-pending' : 'badge-bottle';
        return `
          <tr data-stock-key="${esc(it.key)}">
            <td class="nowrap" data-label="Code"><code>${esc(it.code || '—')}</code></td>
            <td data-span="2">
              <strong>${esc(it.name)}</strong>
              <div class="size-hint">${esc(it.typeLabel)}${it.sizeWarning ? ` · <span style="color:var(--amber);font-weight:600;">${esc(it.sizeWarning)}</span>` : ''}</div>
            </td>
            <td data-label="Tracking">
              <select class="inline-select" data-stock-field="type" ${lockedAttr}>
                <option value="bottle" ${it.type === 'bottle' ? 'selected' : ''}>Bottle (ml)</option>
                <option value="keg" ${it.type === 'keg' ? 'selected' : ''}>Beer Keg (ml)</option>
                <option value="each" ${it.type === 'each' ? 'selected' : ''}>Btl/Can (ea)</option>
                <option value="unit" ${it.type === 'unit' ? 'selected' : ''}>Pack/Unit (ea)</option>
              </select>
            </td>
            <td class="nowrap" data-label="Size (ml)">
              ${it.type === 'unit' || it.type === 'each'
                ? `<span class="badge ${badgeCls}">1 = 1 unit</span>`
                : `<input type="number" inputmode="decimal" class="inline-num" min="1" step="10" data-stock-field="sizeMl" value="${it.sizeMl}" ${lockedAttr} /> <span class="phys-unit">ml</span>
                   ${state.locked ? '' : `<span class="preset-row" style="display:inline-flex;margin-left:3px;">
                     ${it.type === 'keg'
                       ? `<button type="button" class="preset-btn" data-set-size="20000">20L</button><button type="button" class="preset-btn" data-set-size="30000">30L</button><button type="button" class="preset-btn" data-set-size="50000">50L</button>`
                       : `<button type="button" class="preset-btn" data-set-size="500">500</button><button type="button" class="preset-btn" data-set-size="700">700</button><button type="button" class="preset-btn" data-set-size="750">750</button><button type="button" class="preset-btn" data-set-size="1000">1L</button>`}
                   </span>`}`}
            </td>
            <td class="num" data-label="Opening (BOP)">${it.openingQty.toFixed(2)}</td>
            <td class="num" data-label="Transfer In">${(() => {
              const qtyTxt = it.transferInQty.toFixed(2);
              if (!state.transfers) return qtyTxt;
              const entry = matchTransferEntry(it, state.transfers);
              const stockCalc = it.stockTransferInQty !== undefined ? it.stockTransferInQty : it.transferInQty;
              const netRepIn = entry ? (entry.transferIn - entry.transferOut) : 0;
              const diff = stockCalc - netRepIn;
              if (Math.abs(diff) > 0.01) {
                const label = state.settings.transferMode === 'override' ? `Stock: ${stockCalc.toFixed(2)}` : `Trf: ${netRepIn.toFixed(2)}`;
                return `<span class="nowrap">${qtyTxt}</span><div class="trans-warn" title="Stock Lvl − B.O.P. differs from Transfer Report">⚠ ${label}</div>`;
              }
              if (entry && entry.lines.length) return `<span class="nowrap">${qtyTxt} <span class="trans-ok" title="Matches Stock Transfer Report">✓</span></span>`;
              return qtyTxt;
            })()}</td>
            <td class="num" data-label="Total Avail"><strong>${it.totalQty.toFixed(2)}</strong></td>
            <td class="num" data-label="Unit Cost (${esc(cur)})">
              <span class="phys-unit">${esc(cur)}</span>
              <input type="number" inputmode="decimal" class="inline-num" min="0" step="0.5" data-stock-field="cost" value="${it.cost > 0 ? it.cost.toFixed(2) : ''}" placeholder="0.00" ${lockedAttr} />
            </td>
          </tr>`;
      }).join('');

    tbl.innerHTML = `
      <thead>
        <tr>
          <th>Code</th>
          <th>Product Description (${filtered.length} / ${state.stockItems.length})</th>
          <th>Tracking Mode</th>
          <th>Size (ml)</th>
          <th class="num">Opening (BOP)</th>
          <th class="num">Transfer In</th>
          <th class="num">Total Avail</th>
          <th class="num">Unit Cost (${esc(cur)})</th>
        </tr>
      </thead>
      <tbody>${rowsHtml}</tbody>
    `;
  }

  /* =========================================================================
     Tab 3: Map Sales & Cocktails
     ========================================================================= */

  /* Searchable Stock Item Combobox Renderer */
  function buildComboMenuHtml(query, selectedName) {
    const { active, inactive } = filterStockItems(state.stockItems, query, state.ui.mapShowZero, selectedName);
    const selKey = normKey(selectedName);

    if (!active.length && !inactive.length) {
      const hint = !state.ui.mapShowZero && query
        ? 'No in-stock matches. Enable "Show 0-stock in picker" to search inactive items too.'
        : 'No matching stock items.';
      return `<div class="stock-combo-empty">${hint}</div>`;
    }

    const optHtml = (s) => {
      const unitTxt = s.type === 'keg' ? `${s.sizeMl / 1000}L keg` : s.type === 'each' || s.type === 'unit' ? 'ea' : `${s.sizeMl}ml`;
      const stockTxt = (s.totalQty || 0) > 0 ? `${s.totalQty.toFixed(1)} in stock` : '0 stock';
      const isSel = s.key === selKey;
      return `
        <div class="stock-combo-opt ${isSel ? 'is-selected' : ''}" data-pick-stock="${esc(s.name)}" role="option" aria-selected="${isSel}">
          <span class="stock-combo-opt-main" title="${esc(s.name)}">${esc(s.name)}</span>
          <span class="stock-combo-opt-meta">${esc(s.code || '')} · ${unitTxt} · ${stockTxt}</span>
        </div>`;
    };

    let html = '';
    if (active.length) {
      html += `<div class="stock-combo-group">In-Stock (${active.length})</div>`;
      html += active.slice(0, 60).map(optHtml).join('');
      if (active.length > 60) html += `<div class="stock-combo-empty">Showing first 60 — keep typing to narrow down.</div>`;
    }
    if (inactive.length) {
      html += `<div class="stock-combo-group">0-Stock / Inactive (${inactive.length})</div>`;
      html += inactive.slice(0, 40).map(optHtml).join('');
      if (inactive.length > 40) html += `<div class="stock-combo-empty">Showing first 40 — keep typing to narrow down.</div>`;
    }
    return html;
  }

  let openCombo = null; // { el, activeIdx }
  let comboEscapeUntil = 0;
  function closeAllCombos(revertValues = true) {
    $$('.stock-combo').forEach((c) => {
      const m = c.querySelector('.stock-combo-menu');
      if (m) {
        m.classList.add('hidden');
        m.innerHTML = '';
      }
      if (revertValues) {
        const inp = c.querySelector('.stock-combo-input');
        if (inp && document.activeElement !== inp) {
          inp.value = c.dataset.selected || '';
        }
      }
    });
    openCombo = null;
  }

  function renderMappingList() {
    const listEl = $('#mapping-list');
    if (!state.salesItems.length) {
      listEl.innerHTML = `<div class="muted" style="text-align:center;padding:30px;">No sales items loaded yet. Go to <strong>1. Import Reports</strong>.</div>`;
      return;
    }

    const stockByKey = new Map(state.stockItems.map((s) => [s.key, s]));
    let cAll = 0, cUnm = 0, cMap = 0, cCock = 0, cIgn = 0;

    const classified = state.salesItems.map((sale) => {
      const rec = state.recipes[sale.key] || { salesName: sale.name, ignored: false, ingredients: [], notes: '' };
      const validIngs = (rec.ingredients || []).filter((i) => i.stockName && stockByKey.has(normKey(i.stockName)) && Number(i.ml) > 0);
      let status = 'unmapped';
      if (rec.ignored) status = 'ignored';
      else if (validIngs.length > 1) status = 'cocktail';
      else if (validIngs.length === 1) status = 'mapped';

      cAll++;
      if (status === 'unmapped') cUnm++;
      if (status === 'mapped' || status === 'cocktail') cMap++;
      if (status === 'cocktail') cCock++;
      if (status === 'ignored') cIgn++;
      return { sale, rec, status };
    });

    const pillLabels = {
      all: `All (${cAll})`,
      unmapped: `Unmapped (${cUnm})`,
      mapped: `Mapped (${cMap})`,
      cocktail: `Cocktails (${cCock})`,
      ignored: `Ignored (${cIgn})`,
    };
    $$('#mapping-filters .pill').forEach((p) => {
      p.textContent = pillLabels[p.dataset.mapFilter];
      p.classList.toggle('active', p.dataset.mapFilter === state.ui.mapFilter);
    });

    const q = state.ui.mapSearch.trim().toLowerCase();
    const visible = classified.filter(({ sale, status }) => {
      if (state.ui.mapFilter === 'unmapped' && status !== 'unmapped') return false;
      if (state.ui.mapFilter === 'mapped' && status !== 'mapped' && status !== 'cocktail') return false;
      if (state.ui.mapFilter === 'cocktail' && status !== 'cocktail') return false;
      if (state.ui.mapFilter === 'ignored' && status !== 'ignored') return false;
      if (q && !sale.name.toLowerCase().includes(q) && !(sale.category || '').toLowerCase().includes(q)) return false;
      return true;
    });

    if (!visible.length) {
      listEl.innerHTML = `<div class="muted" style="text-align:center;padding:24px;">No sales items match this filter.</div>`;
      return;
    }

    listEl.innerHTML = visible.map(({ sale, rec, status }) => {
      const tags = [
        sale.isHH ? '<span class="badge badge-hh">HH</span>' : '',
        sale.isZero ? '<span class="badge badge-z">(Z) Package</span>' : '',
        rec.starter && status !== 'unmapped' ? '<span class="badge badge-starter">Starter — Verify ml</span>' : '',
        status === 'cocktail' ? `<span class="badge badge-cocktail">Cocktail (${(rec.ingredients || []).length})</span>`
          : status === 'mapped' ? '<span class="badge badge-exact">Mapped</span>'
            : status === 'ignored' ? '<span class="badge badge-ignored">Ignored</span>'
              : '<span class="badge badge-unmapped">Unmapped</span>',
      ].join(' ');

      let sugHtml = '';
      if (status === 'unmapped' && !state.locked) {
        const sug = suggestStockMatch(sale.name, state.stockItems, state.settings);
        if (sug) {
          sugHtml = `
            <div class="suggestion-bar">
              <span>Suggested: <strong>${esc(sug.stockName)}</strong> · <code>${sug.pourMl}</code> ${/each|unit/.test((stockByKey.get(normKey(sug.stockName)) || {}).type || '') ? 'unit' : 'ml'} / sale</span>
              <button type="button" class="btn btn-xs btn-soft" data-accept-sug="${esc(sale.key)}" data-sug-stock="${esc(sug.stockName)}" data-sug-ml="${sug.pourMl}">Accept Suggestion</button>
            </div>`;
        }
      }

      const ings = rec.ingredients || [];
      // Show a ready-to-type searchable mapping row for unmapped items ONLY when unlocked
      const displayIngs = !rec.ignored && ings.length === 0 ? (state.locked ? [] : [{ stockName: '', ml: '', _draft: true }]) : ings;
      const ingHtml = rec.ignored ? '' : `
        ${rec.notes ? `<div class="size-hint" style="margin-top:-2px;">Note: ${esc(rec.notes)}</div>` : ''}
        <div class="ing-list">
          ${displayIngs.length === 0 && state.locked ? `<div class="muted" style="font-size:12.5px;">Not mapped (unlock to map).</div>` : ''}
          ${displayIngs.map((ing, idx) => {
            const stk = stockByKey.get(normKey(ing.stockName));
            const isEa = stk && (stk.type === 'each' || stk.type === 'unit');
            const fullMl = stk ? stk.sizeMl : 750;
            const totalDed = (Number(ing.ml) || 0) * sale.qty;
            if (state.locked) {
              return `
                <div class="ing-row" data-sales-key="${esc(sale.key)}" data-ing-idx="${idx}">
                  <div class="readonly-ing-name">🔒 ${esc(ing.stockName || '—')}</div>
                  <div class="ing-ml-wrap"><strong>${ing.ml || 0}</strong><span>${isEa ? 'unit' : 'ml'}</span></div>
                  <div class="muted" style="font-size:11.5px;">Frozen recipe</div>
                  <div class="ing-deducted">${ing.stockName && ing.ml ? `−${isEa ? `${totalDed.toFixed(0)} ea` : `${Math.round(totalDed).toLocaleString()} ml`}` : '—'}</div>
                  <span></span>
                </div>`;
            }
            return `
              <div class="ing-row" data-sales-key="${esc(sale.key)}" data-ing-idx="${ing._draft ? -1 : idx}">
                <div class="stock-combo" data-selected="${esc(ing.stockName || '')}">
                  <div class="stock-combo-input-wrap">
                    <span class="stock-combo-icon" aria-hidden="true">⌕</span>
                    <input type="text" class="stock-combo-input" data-combo-search autocomplete="off" value="${esc(ing.stockName || '')}" placeholder="Search stock by name, code, or size (e.g. 700, keg)..." />
                    ${ing.stockName ? `<button type="button" class="stock-combo-clear" data-combo-clear title="Clear selection">×</button>` : ''}
                  </div>
                  <div class="stock-combo-menu hidden" role="listbox"></div>
                </div>
                <div class="ing-ml-wrap">
                  <input type="number" inputmode="decimal" min="0" step="1" data-ing-field="ml" value="${ing.ml || ''}" placeholder="${isEa ? '1' : 'ml'}" />
                  <span>${isEa ? 'unit' : 'ml'}</span>
                </div>
                <div class="preset-row">
                  ${isEa
                    ? `<button type="button" class="preset-btn" data-pour="1">1</button><button type="button" class="preset-btn" data-pour="5">5 (bucket)</button>`
                    : `<button type="button" class="preset-btn" data-pour="${state.settings.sgl}">${state.settings.sgl}</button>
                       <button type="button" class="preset-btn" data-pour="${state.settings.dbl}">${state.settings.dbl}</button>
                       <button type="button" class="preset-btn" data-pour="${state.settings.wine}">${state.settings.wine}</button>
                       <button type="button" class="preset-btn" data-pour="${state.settings.hp}">${state.settings.hp}</button>
                       <button type="button" class="preset-btn" data-pour="${state.settings.pint}">${state.settings.pint}</button>
                       <button type="button" class="preset-btn" data-pour="${fullMl}" title="Full container">Full</button>`}
                </div>
                <div class="ing-deducted">${ing.stockName && ing.ml ? `−${isEa ? `${totalDed.toFixed(0)} ea` : `${Math.round(totalDed).toLocaleString()} ml`}` : '—'}</div>
                ${ing._draft ? '<span></span>' : `<button type="button" class="btn-remove" data-remove-ing="${esc(sale.key)}" data-ing-idx="${idx}" title="Remove ingredient">×</button>`}
              </div>`;
          }).join('')}
        </div>`;

      return `
        <div class="map-card is-${status}" data-map-card="${esc(sale.key)}">
          <div class="map-card-top">
            <div class="map-title-group">
              <span class="map-sales-name">${esc(sale.name)}</span>
              ${sale.category ? `<span class="badge badge-pending">${esc(sale.category)}</span>` : ''}
              <span class="map-qty">Sold: ${sale.qty.toLocaleString()}</span>
              ${tags}
            </div>
            ${state.locked ? '' : `<div class="btn-row">
              ${!rec.ignored ? `<button type="button" class="btn btn-xs btn-secondary" data-add-ing="${esc(sale.key)}">+ Add Ingredient</button>` : ''}
              <button type="button" class="btn btn-xs btn-ghost" data-toggle-ignore="${esc(sale.key)}">${rec.ignored ? 'Un-ignore' : 'Ignore'}</button>
            </div>`}
          </div>
          ${sugHtml}
          ${ingHtml}
        </div>`;
    }).join('');
  }

  function ensureRecipe(salesKey) {
    if (!state.recipes[salesKey]) {
      const s = state.salesItems.find((x) => x.key === salesKey);
      state.recipes[salesKey] = { salesName: s ? s.name : salesKey, ignored: false, starter: false, ingredients: [], notes: '' };
    }
    return state.recipes[salesKey];
  }

  function autoMatchAndPresets() {
    const presets = buildSevenSBPresetRecipes(state.salesItems, state.stockItems, state.settings);
    let count = 0;
    const stockKeySet = new Set(state.stockItems.map((s) => s.key));

    for (const sale of state.salesItems) {
      const cur = state.recipes[sale.key];
      if (cur && cur.ignored) continue;
      const hasValid = cur && (cur.ingredients || []).some((i) => i.stockName && stockKeySet.has(normKey(i.stockName)) && Number(i.ml) > 0);
      if (hasValid) continue;

      if (presets[sale.key]) {
        state.recipes[sale.key] = presets[sale.key];
        count++;
        continue;
      }
      const sug = suggestStockMatch(sale.name, state.stockItems, state.settings);
      if (sug && sug.score >= 0.62) {
        state.recipes[sale.key] = { salesName: sale.name, ignored: false, starter: true, ingredients: [{ stockName: sug.stockName, ml: sug.pourMl }], notes: 'Auto-matched — please verify' };
        count++;
      }
    }
    saveState(); updateTabBadges(); renderMappingList();
    showToast(count > 0 ? `Mapped ${count} items! Review any "Starter — Verify ml" cocktails.` : 'All confident matches are already mapped.');
  }

  /* =========================================================================
     Tab 4: Variance Report (Exact 7SB Format)
     ========================================================================= */

  function getSafeClosingSplit(item) {
    const raw = state.closingBreakdown[item.key];
    if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
      return raw;
    }
    return deriveSplitFromUnits(item, state.closingCounts[item.key]);
  }

  function resyncClosingForItem(item, typeChanged = false) {
    if (!item) return;
    if (typeChanged) {
      delete state.closingBreakdown[item.key];
      return;
    }
    const raw = state.closingBreakdown[item.key];
    if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
      const computed = computeSplitClosingUnits(item, raw);
      if (computed) state.closingCounts[item.key] = Number(computed.units.toFixed(4));
      else {
        delete state.closingBreakdown[item.key];
        delete state.closingCounts[item.key];
      }
    }
  }

  function renderVarianceReport() {
    const rep = computeVarianceReport(state.stockItems, state.salesItems, state.recipes, state.closingCounts, state.transferOuts, state.settings.toleranceUnits, state.transfers);
    state.lastReport = rep;
    const sum = rep.summary;
    const cur = state.settings.currency || 'AED';

    const period = state.settings.periodLabel ? `${state.settings.periodLabel} · ` : '';
    $('#variance-subtitle').innerHTML = `${esc(period)}<code>Consumption = Total − Closing</code> · <code>Variation = Sales − Consumption</code> (negative = loss, positive = overage) · Exact ml math (<code>${state.settings.sgl}/${state.settings.dbl}ml</code> shots, <code>${state.settings.wine}ml</code> wine, <code>${state.settings.pint}/${state.settings.hp}ml</code> pints).`;

    const alertEl = $('#unmapped-alert');
    if (sum.unmappedSalesCount > 0) {
      alertEl.classList.remove('hidden');
      const names = rep.unmappedSales.slice(0, 5).map((u) => u.name).join(', ');
      const extra = sum.unmappedSalesCount > 5 ? ` +${sum.unmappedSalesCount - 5} more` : '';
      $('#unmapped-alert-text').innerHTML = `<strong>${sum.unmappedSalesCount} unmapped POS item${sum.unmappedSalesCount === 1 ? '' : 's'}</strong> not deducted yet: ${esc(names)}${extra}.`;
    } else alertEl.classList.add('hidden');

    const counted = sum.shortageCount + sum.overageCount + sum.exactCount;
    const netCls = sum.totalVarianceValue < -1 ? 'kpi-red' : sum.totalVarianceValue > 1 ? 'kpi-green' : 'kpi-teal';

    const curEsc = esc(cur);
    const exactToleranceDelta = counted ? (sum.totalVarianceValue - sum.shortageValue - sum.overageValue) : 0;
    const exactDeltaTxt = sum.exactCount > 0 && Math.abs(exactToleranceDelta) >= 0.01
      ? ` · incl. ${exactToleranceDelta >= 0 ? '+' : '−'}${curEsc} ${Math.abs(exactToleranceDelta).toFixed(2)} within tol.`
      : '';
    $('#variance-kpis').innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Active Items</div>
        <div class="kpi-value">${sum.activeCount}</div>
        <div class="kpi-sub">${sum.mappedSalesCount} POS items (${sum.cocktailCount} cocktails)</div>
      </div>
      <div class="kpi-card ${counted ? netCls : ''}">
        <div class="kpi-label">Net Variation Value</div>
        <div class="kpi-value">${counted ? `${sum.totalVarianceValue >= 0 ? '+' : '−'}${curEsc} ${Math.abs(sum.totalVarianceValue).toFixed(2)}` : '—'}</div>
        <div class="kpi-sub">${counted ? `${counted} items counted${exactDeltaTxt}` : 'Enter Closing Lvl. Qty'}</div>
      </div>
      <div class="kpi-card kpi-red">
        <div class="kpi-label">Total Shortages</div>
        <div class="kpi-value">${sum.shortageCount ? `−${curEsc} ${Math.abs(sum.shortageValue).toFixed(2)}` : `${curEsc} 0.00`}</div>
        <div class="kpi-sub">${sum.shortageCount} items short</div>
      </div>
      <div class="kpi-card kpi-green">
        <div class="kpi-label">Total Overages</div>
        <div class="kpi-value">${sum.overageCount ? `+${curEsc} ${sum.overageValue.toFixed(2)}` : `${curEsc} 0.00`}</div>
        <div class="kpi-sub">${sum.overageCount} items over</div>
      </div>
      <div class="kpi-card kpi-teal">
        <div class="kpi-label">Sold w/ 0 Stock</div>
        <div class="kpi-value">${sum.zeroStockSoldCount}</div>
        <div class="kpi-sub">Check transfers / PLUs</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Pending Count</div>
        <div class="kpi-value">${sum.pendingCount}</div>
        <div class="kpi-sub">${sum.exactCount} exact matches</div>
      </div>
      ${sum.transferLoaded ? `
      <div class="kpi-card ${sum.transferMismatchCount > 0 ? 'kpi-red' : 'kpi-green'}">
        <div class="kpi-label">Transfer Check</div>
        <div class="kpi-value">${sum.transferMismatchCount > 0 ? `${sum.transferMismatchCount} mismatch` : 'All match ✓'}</div>
        <div class="kpi-sub">${sum.transferMatchedCount} matched · ${sum.transferPendingLineCount} pending req ignored</div>
      </div>` : ''}
    `;

    const mismatchPill = $('#pill-trans-mismatch');
    if (mismatchPill) mismatchPill.classList.toggle('hidden', !sum.transferLoaded);

    const fCounts = {
      all: rep.rows.filter((r) => state.ui.showInactiveVar || r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0).length,
      shortage: sum.shortageCount,
      overage: sum.overageCount,
      exact: sum.exactCount,
      zeroStockSold: sum.zeroStockSoldCount,
      transMismatch: sum.transferMismatchCount,
      pending: sum.pendingCount,
    };
    const fLabels = { all: 'All', shortage: 'Shortage', overage: 'Overage', exact: 'Exact', zeroStockSold: 'Sold w/ 0 Stock', transMismatch: 'Trans Mismatch', pending: 'Pending' };
    $$('#variance-filters .pill').forEach((p) => {
      p.textContent = `${fLabels[p.dataset.varFilter]} (${fCounts[p.dataset.varFilter] ?? 0})`;
      p.classList.toggle('active', p.dataset.varFilter === state.ui.varFilter);
    });

    const tbl = $('#variance-table');
    if (!rep.rows.length) {
      tbl.innerHTML = `<tbody><tr><td style="text-align:center;padding:30px;" class="muted">No data loaded yet. Go to <strong>1. Import Reports</strong>.</td></tr></tbody>`;
      return;
    }

    const VAR_COLS = [
      { id: 'name', label: 'Product Description', short: 'Product Description (click for breakdown)', kind: 'multi', align: '' },
      { id: 'cost', label: 'Ave. Price', short: 'Ave. Price', kind: 'number', align: 'num' },
      { id: 'openingQty', label: 'Open', short: 'Open', kind: 'number', align: 'num' },
      { id: 'transferInQty', label: 'Trans In', short: 'Trans In', kind: 'number', align: 'num' },
      { id: 'transferOutQty', label: 'Trans Out', short: 'Trans Out', kind: 'number', align: 'num' },
      { id: 'totalQty', label: 'Total', short: 'Total', kind: 'number', align: 'num' },
      { id: 'closingQty', label: 'Closing Lvl.', short: 'Closing Lvl.', kind: 'number', align: 'num' },
      { id: 'consumptionQty', label: 'Consump.', short: 'Consump.', kind: 'number', align: 'num' },
      { id: 'salesUnits', label: 'Sales (Units)', short: 'Sales (Units)', kind: 'number', align: 'num' },
      { id: 'variationQty', label: 'Var Qty', short: 'Var Qty', kind: 'number', align: 'num' },
      { id: 'variationValue', label: `Var Value (${cur})`, short: `Var Value (${cur})`, kind: 'number', align: 'num' },
      { id: 'notes', label: 'Justification / Action Plan', short: 'Justification / Action Plan', kind: 'notes', align: '' },
    ];

    const isColFiltered = (colId) => {
      const f = state.ui.varColFilters[colId];
      if (!f) return false;
      if (colId === 'name') return !!(f.selectedKeys && f.selectedKeys.size > 0);
      if (colId === 'notes') return (f.mode && f.mode !== 'all') || !!String(f.text || '').trim();
      return (f.mode && f.mode !== 'all') || (f.min !== '' && f.min !== undefined) || (f.max !== '' && f.max !== undefined);
    };

    const activeFilterCount = VAR_COLS.filter((c) => isColFiltered(c.id)).length;
    const clearBtn = $('#btn-clear-var-filters');
    if (clearBtn) {
      const hasAny = activeFilterCount > 0 || state.ui.varFilter !== 'all' || !!state.ui.varSearch.trim();
      clearBtn.classList.toggle('hidden', !hasAny);
      clearBtn.textContent = activeFilterCount > 0 ? `Clear Filters (${activeFilterCount})` : 'Clear Filters';
    }
    const pickBtn = $('#btn-pick-items');
    if (pickBtn) {
      const selCount = state.ui.varColFilters.name && state.ui.varColFilters.name.selectedKeys ? state.ui.varColFilters.name.selectedKeys.size : 0;
      pickBtn.textContent = selCount > 0 ? `Items (${selCount}) ▾` : 'Pick Items ▾';
      pickBtn.classList.toggle('btn-soft', selCount > 0);
      pickBtn.classList.toggle('btn-secondary', selCount === 0);
    }
    const mobSort = $('#mobile-var-sort');
    if (mobSort && state.ui.varSort) {
      const val = `${state.ui.varSort.col}:${state.ui.varSort.dir}`;
      if (Array.from(mobSort.options).some((o) => o.value === val)) mobSort.value = val;
    }

    const q = state.ui.varSearch.trim().toLowerCase();
    const baseVisible = rep.rows.filter((r) => {
      const isActive = r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0;
      if (!state.ui.showInactiveVar && !q && !isColFiltered('name') && state.ui.varFilter === 'all' && !isActive) return false;
      if (state.ui.varFilter === 'zeroStockSold' && !r.soldWithZeroStock) return false;
      if (state.ui.varFilter === 'transMismatch' && !(r.transferCheck && r.transferCheck.status === 'mismatch')) return false;
      if (['shortage', 'overage', 'exact', 'pending'].includes(state.ui.varFilter) && r.status !== state.ui.varFilter) return false;
      if (q && !r.name.toLowerCase().includes(q) && !String(r.code || '').toLowerCase().includes(q)) return false;
      return true;
    });
    const visible = applyVarianceColFiltersAndSort(baseVisible, state.ui.varColFilters, state.ui.varSort, state.notes);

    tbl.classList.add('mobile-cards');
    const bodyHtml = !visible.length
      ? `<tr><td colspan="12" data-span="2" style="text-align:center;padding:24px;" class="muted">No rows match the current filter. <button type="button" class="cfp-link-btn" data-clear-all-var-filters="1">Clear filters</button></td></tr>`
      : visible.map((r) => {
        const note = state.notes[r.key] || { justification: '', actionPlan: '' };
        const vCls = r.status === 'shortage' ? 'val-shortage' : r.status === 'overage' ? 'val-overage' : r.status === 'exact' ? 'val-exact' : 'muted';
        const rowBadge = r.soldWithZeroStock ? '<span class="badge badge-warn">0 Stock!</span>' : '';
        return `
          <tr data-var-key="${esc(r.key)}">
            <td data-span="2">
              <button type="button" class="item-link" data-open-breakdown="${esc(r.key)}">${esc(r.name)}</button>
              <div class="size-hint">
                <code>${esc(r.code || '—')}</code> · ${esc(r.stockSizeLabel)}
                ${r.breakdown.length ? ` · ${r.breakdown.length} POS line${r.breakdown.length === 1 ? '' : 's'}` : ''}
                ${rowBadge}
              </div>
            </td>
            <td class="num" data-label="Ave. Price (${esc(cur)})">${r.cost.toFixed(2)}</td>
            <td class="num" data-label="Opening">${r.openingQty.toFixed(2)}</td>
            <td class="num" data-label="Transfer In">${(() => {
              const qtyTxt = r.transferInQty.toFixed(2);
              const tc = r.transferCheck;
              if (!tc) return qtyTxt;
              if (tc.status === 'match') return `<span class="nowrap">${qtyTxt} <span class="trans-ok" title="Matches Stock Transfer Report (${tc.lines.length} approved)">✓</span></span>`;
              if (tc.status === 'mismatch') {
                const sign = tc.diff > 0 ? '+' : '';
                const modeNote = state.settings.transferMode === 'override' ? `Stock: ${tc.stockCalcIn.toFixed(2)}` : `Trf: ${tc.netReportIn.toFixed(2)}`;
                return `<span class="nowrap">${qtyTxt}</span><div class="trans-warn" title="Click item name to inspect transfers. Stock − B.O.P. = ${tc.stockCalcIn.toFixed(2)}, Transfer Approved Net = ${tc.netReportIn.toFixed(2)}">⚠ ${modeNote} (${sign}${tc.diff.toFixed(2)})</div>`;
              }
              if (tc.status === 'pendingOnly') return `<span class="nowrap">${qtyTxt}</span><div class="size-hint" title="Pending request not yet Transfer Approved">⏳ Req: ${tc.pendingQty.toFixed(2)}</div>`;
              return qtyTxt;
            })()}</td>
            <td class="num" data-label="Transfer Out"><input type="number" inputmode="decimal" class="inline-num-sm" step="0.01" data-tout-field="1" value="${r.transferOutQty ? r.transferOutQty : ''}" placeholder="0" />${r.transferCheck && r.transferCheck.reportOut > 0 ? `<div class="size-hint" title="Approved transfers OUT found in Stock Transfer Report">Trf Out: ${r.transferCheck.reportOut.toFixed(2)}</div>` : ''}</td>
            <td class="num" data-label="Total Avail"><strong>${r.totalQty.toFixed(2)}</strong></td>
            ${(() => {
              if (r.type === 'bottle') {
                const split = getSafeClosingSplit(r);
                const fullVal = split.full !== undefined && split.full !== null ? split.full : '';
                const mlVal = split.openMl !== undefined && split.openMl !== null ? split.openMl : '';
                const exp = deriveSplitFromUnits(r, Math.max(0, r.expectedClosingUnits));
                const calcTxt = r.closingQty !== null
                  ? `= <strong>${r.closingQty.toFixed(2)}</strong> btl${mlVal !== '' && Number(mlVal) > 0 ? ` (${Number(mlVal)}/${r.sizeMl} ml)` : ''}`
                  : `Exp: ${exp.full} + ${exp.openMl || 0} ml`;
                return `<td class="num closing-cell" data-span="2" data-label="Closing Lvl. (Full + Open ml)">
                  <div class="closing-split">
                    <label class="closing-mini">
                      <span>Full</span>
                      <input type="number" inputmode="numeric" class="inline-num-xs" min="0" step="1" data-closing-part="full" value="${esc(fullVal)}" placeholder="${exp.full}" />
                    </label>
                    <label class="closing-mini">
                      <span>Open ml</span>
                      <input type="number" inputmode="decimal" class="inline-num-xs" min="0" step="5" data-closing-part="openMl" value="${esc(mlVal)}" placeholder="${exp.openMl || '0'}" />
                    </label>
                  </div>
                  <div class="closing-total">${calcTxt}</div>
                </td>`;
              }
              if (r.type === 'keg') {
                const tareKg = getKegTareKg(r.sizeMl);
                const kegL = (r.sizeMl / 1000).toFixed(0);
                const split = getSafeClosingSplit(r);
                const fullVal = split.full !== undefined && split.full !== null ? split.full : '';
                const kgVal = split.grossKg !== undefined && split.grossKg !== null ? split.grossKg : '';
                const calc = (fullVal !== '' || kgVal !== '') ? computeSplitClosingUnits(r, { full: fullVal, grossKg: kgVal }) : null;
                let calcTxt = '';
                if (calc) {
                  if (calc.belowTare) {
                    calcTxt = `<span class="closing-warn">&lt; ${tareKg} kg empty → 0 L</span> · = <strong>${calc.units.toFixed(2)}</strong> keg`;
                  } else if (kgVal !== '' && Number(kgVal) === 0) {
                    calcTxt = `0 kg (empty) · = <strong>${calc.units.toFixed(2)}</strong> keg`;
                  } else if (kgVal !== '') {
                    calcTxt = `${Number(kgVal)}−${tareKg}=${calc.liquidKg.toFixed(1)}L/${kegL}L · = <strong>${calc.units.toFixed(2)}</strong> keg`;
                  } else {
                    calcTxt = `= <strong>${calc.units.toFixed(2)}</strong> keg`;
                  }
                } else {
                  calcTxt = `Tare −${tareKg} kg (${kegL}L keg)`;
                }
                const exp = deriveSplitFromUnits(r, Math.max(0, r.expectedClosingUnits));
                return `<td class="num closing-cell" data-span="2" data-label="Closing Lvl. (Full + Open Keg kg)">
                  <div class="closing-split">
                    <label class="closing-mini">
                      <span>Full</span>
                      <input type="number" inputmode="numeric" class="inline-num-xs" min="0" step="1" data-closing-part="full" value="${esc(fullVal)}" placeholder="${exp.full}" />
                    </label>
                    <label class="closing-mini">
                      <span>Open kg</span>
                      <input type="number" inputmode="decimal" class="inline-num-xs" min="0" step="0.1" data-closing-part="grossKg" value="${esc(kgVal)}" placeholder="−${tareKg}kg" />
                    </label>
                  </div>
                  <div class="closing-total">${calcTxt}</div>
                </td>`;
              }
              return `<td class="num" data-label="Closing Lvl."><input type="number" inputmode="decimal" class="inline-num" step="1" min="0" data-closing-field="1" value="${r.closingQty !== null ? r.closingQty : ''}" placeholder="${Math.max(0, r.expectedClosingUnits).toFixed(0)}" /></td>`;
            })()}
            <td class="num" data-label="Consumption">${r.consumptionQty !== null ? r.consumptionQty.toFixed(2) : '<span class="muted">—</span>'}</td>
            <td class="num" data-label="Sales (Units)"><strong>${r.salesUnits.toFixed(2)}</strong><div class="size-hint">${r.isUnitBased ? `${Math.round(r.soldRaw)} ea` : `${Math.round(r.soldRaw).toLocaleString()} ml`}</div></td>
            <td class="num ${vCls}" data-label="Var Qty">${r.variationQty !== null ? `${r.variationQty > 0 ? '+' : ''}${r.variationQty.toFixed(2)}` : '<span class="muted">—</span>'}</td>
            <td class="num ${vCls}" data-label="Var Value (${esc(cur)})">${r.variationValue !== null ? `${r.variationValue > 0 ? '+' : ''}${r.variationValue.toFixed(2)}` : '<span class="muted">—</span>'}</td>
            <td class="nowrap" data-span="2" data-label="Justification / Action Plan">
              <input type="text" class="note-input" data-note-field="justification" value="${esc(note.justification)}" placeholder="Justification..." />
              <div style="margin-top:4px;"><input type="text" class="note-input" data-note-field="actionPlan" value="${esc(note.actionPlan)}" placeholder="Action plan..." /></div>
            </td>
          </tr>`;
      }).join('');

    const headHtml = VAR_COLS.map((c) => {
      const isSorted = state.ui.varSort && state.ui.varSort.col === c.id;
      const arrow = isSorted ? (state.ui.varSort.dir === 'asc' ? '<span class="sort-arrow">▲</span>' : '<span class="sort-arrow">▼</span>') : '';
      const filtered = isColFiltered(c.id);
      return `<th class="${c.align}">
        <div class="th-inner">
          <button type="button" class="th-sort-btn" data-var-sort="${esc(c.id)}" title="Click to sort by ${esc(c.label)}">${esc(c.short)}${arrow}</button>
          <button type="button" class="col-filter-btn ${filtered ? 'is-filtered' : ''}" data-var-col-filter="${esc(c.id)}" title="Filter ${esc(c.label)}" aria-label="Filter ${esc(c.label)}">▾</button>
        </div>
      </th>`;
    }).join('');

    tbl.innerHTML = `<thead><tr>${headHtml}</tr></thead><tbody>${bodyHtml}</tbody>`;
  }

  /* =========================================================================
     Excel-style Column Filter Popover (Multi-select Items + Numeric Ranges)
     ========================================================================= */

  let activeFilterCol = null;

  function closeColFilterPopover() {
    const pop = $('#col-filter-popover');
    if (pop) pop.classList.add('hidden');
    activeFilterCol = null;
  }

  function openColFilterPopover(colId, anchorEl) {
    const rep = state.lastReport;
    if (!rep || !rep.rows.length) return;
    const pop = $('#col-filter-popover');
    activeFilterCol = colId;
    const cur = state.settings.currency || 'AED';

    const colTitles = {
      name: 'Filter Items (Product Description)',
      cost: `Ave. Price (${cur})`,
      openingQty: 'Open (Opening Qty)',
      transferInQty: 'Trans In',
      transferOutQty: 'Trans Out',
      totalQty: 'Total Available',
      closingQty: 'Closing Lvl. Qty',
      consumptionQty: 'Consumption',
      salesUnits: 'Sales (Units)',
      variationQty: 'Var Qty',
      variationValue: `Var Value (${cur})`,
      notes: 'Justification / Action Plan',
    };

    const existing = state.ui.varColFilters[colId] || {};
    const curSortDir = state.ui.varSort && state.ui.varSort.col === colId ? state.ui.varSort.dir : '';
    let bodyHtml = '';

    if (colId === 'name') {
      const candidates = rep.rows
        .filter((r) => state.ui.showInactiveVar || r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0 || (existing.selectedKeys && existing.selectedKeys.has(r.key)))
        .sort((a, b) => a.name.localeCompare(b.name));
      const selSet = existing.selectedKeys instanceof Set ? new Set(existing.selectedKeys) : null;
      bodyHtml = `
        <div class="cfp-sort-row">
          <button type="button" class="btn btn-xs btn-secondary ${curSortDir === 'asc' ? 'is-active-sort' : ''}" data-cfp-sort="asc">Sort A → Z</button>
          <button type="button" class="btn btn-xs btn-secondary ${curSortDir === 'desc' ? 'is-active-sort' : ''}" data-cfp-sort="desc">Sort Z → A</button>
        </div>
        <input type="search" id="cfp-item-search" placeholder="Search items or product code..." autocomplete="off" />
        <div class="cfp-check-actions">
          <div>
            <button type="button" class="cfp-link-btn" data-cfp-select-all="1">Select shown</button>
            <button type="button" class="cfp-link-btn" data-cfp-select-none="1">Clear all</button>
          </div>
          <span class="muted" id="cfp-selected-count">${selSet ? `${selSet.size} of ${candidates.length}` : `All (${candidates.length})`}</span>
        </div>
        <div class="cfp-checklist" id="cfp-checklist">
          ${candidates.map((r) => {
            const checked = !selSet || selSet.has(r.key);
            return `<label class="cfp-check-item" data-hay="${esc(normKey(`${r.name} ${r.code || ''}`))}">
              <input type="checkbox" value="${esc(r.key)}" ${checked ? 'checked' : ''} />
              <span class="cfp-check-text" title="${esc(r.name)}">${esc(r.name)}</span>
            </label>`;
          }).join('')}
        </div>`;
    } else if (colId === 'notes') {
      const mode = existing.mode || 'all';
      bodyHtml = `
        <div class="cfp-sort-row">
          <button type="button" class="btn btn-xs btn-secondary ${curSortDir === 'asc' ? 'is-active-sort' : ''}" data-cfp-sort="asc">Sort A → Z</button>
          <button type="button" class="btn btn-xs btn-secondary ${curSortDir === 'desc' ? 'is-active-sort' : ''}" data-cfp-sort="desc">Sort Z → A</button>
        </div>
        <div class="cfp-quick-list">
          <button type="button" class="pill ${mode === 'all' ? 'active' : ''}" data-cfp-mode="all">All</button>
          <button type="button" class="pill ${mode === 'has' ? 'active' : ''}" data-cfp-mode="has">Has Notes</button>
          <button type="button" class="pill ${mode === 'empty' ? 'active' : ''}" data-cfp-mode="empty">No Notes</button>
        </div>
        <label class="field-stack">
          <span>Contains text</span>
          <input type="text" id="cfp-text" value="${esc(existing.text || '')}" placeholder="e.g. cocktail, recount, Negroni..." />
        </label>`;
    } else {
      const mode = existing.mode || 'all';
      bodyHtml = `
        <div class="cfp-sort-row">
          <button type="button" class="btn btn-xs btn-secondary ${curSortDir === 'asc' ? 'is-active-sort' : ''}" data-cfp-sort="asc">Sort Small → Large</button>
          <button type="button" class="btn btn-xs btn-secondary ${curSortDir === 'desc' ? 'is-active-sort' : ''}" data-cfp-sort="desc">Sort Large → Small</button>
        </div>
        <div class="cfp-quick-list">
          ${[
            ['all', 'All'], ['gt0', '> 0'], ['lt0', '< 0'], ['eq0', '= 0'], ['nonblank', 'Filled'], ['blank', 'Blank'],
          ].map(([m, lbl]) => `<button type="button" class="pill ${mode === m ? 'active' : ''}" data-cfp-mode="${m}">${lbl}</button>`).join('')}
        </div>
        <div class="cfp-range-row">
          <label class="field-stack">
            <span>Min</span>
            <input type="number" inputmode="decimal" id="cfp-min" step="any" value="${esc(existing.min ?? '')}" placeholder="Any" />
          </label>
          <label class="field-stack">
            <span>Max</span>
            <input type="number" inputmode="decimal" id="cfp-max" step="any" value="${esc(existing.max ?? '')}" placeholder="Any" />
          </label>
        </div>`;
    }

    pop.innerHTML = `
      <div class="cfp-header">
        <span class="cfp-title">${esc(colTitles[colId] || colId)}</span>
        <button type="button" class="btn btn-xs btn-ghost" data-cfp-close aria-label="Close filter">✕</button>
      </div>
      <div class="cfp-body">${bodyHtml}</div>
      <div class="cfp-footer">
        <button type="button" class="btn btn-xs btn-ghost" data-cfp-clear>Clear Filter</button>
        <div class="btn-row">
          <button type="button" class="btn btn-xs btn-secondary" data-cfp-close>Cancel</button>
          <button type="button" class="btn btn-xs btn-primary" data-cfp-apply>Apply</button>
        </div>
      </div>`;

    pop.classList.remove('hidden');

    // Position near header on desktop; CSS makes it a bottom sheet on <= 768px
    if (window.innerWidth > 768 && anchorEl) {
      const rect = anchorEl.getBoundingClientRect();
      const popW = Math.min(320, window.innerWidth - 24);
      const popH = Math.min(pop.offsetHeight || 340, window.innerHeight - 24);
      const left = Math.max(12, Math.min(rect.right - popW, window.innerWidth - popW - 12));
      const spaceBelow = window.innerHeight - rect.bottom - 12;
      let top = spaceBelow >= Math.min(260, popH) ? rect.bottom + 6 : rect.top - popH - 6;
      top = Math.max(12, Math.min(top, window.innerHeight - popH - 12));
      pop.style.left = `${left}px`;
      pop.style.top = `${top}px`;
    } else {
      pop.style.left = '';
      pop.style.top = '';
    }

    const searchInp = $('#cfp-item-search');
    if (searchInp && window.innerWidth > 768) searchInp.focus();
  }

  function openBreakdownModal(stockKey) {
    const r = state.lastReport && state.lastReport.rows.find((x) => x.key === stockKey);
    if (!r) return;

    $('#modal-title').textContent = r.name;
    $('#modal-subtitle').textContent = `Code: ${r.code || '—'} · ${r.stockSizeLabel} (${r.isUnitBased ? '1 ea' : `${r.sizeMl} ml`}) · Total: ${r.totalQty.toFixed(2)} · Sales: ${r.salesUnits.toFixed(2)} units (${r.isUnitBased ? `${r.soldRaw} ea` : `${Math.round(r.soldRaw).toLocaleString()} ml`}) · Expected Closing: ${r.expectedClosingUnits.toFixed(2)}`;

    let html = !r.breakdown.length
      ? `<div class="muted" style="padding:14px 0;">No POS sales items or cocktails are mapped to this stock item.</div>`
      : `<div class="table-scroll">
          <table class="data-table">
            <thead>
              <tr>
                <th>POS Sales Item</th>
                <th class="num">Qty Sold</th>
                <th class="num">Deduct / Sale</th>
                <th class="num">Total Deducted</th>
                <th class="num">Unit Equiv.</th>
              </tr>
            </thead>
            <tbody>
              ${r.breakdown.map((b) => `
                <tr>
                  <td><strong>${esc(b.salesName)}</strong> ${b.isCocktail ? '<span class="badge badge-cocktail">Cocktail</span>' : ''} ${b.isHH ? '<span class="badge badge-hh">HH</span>' : ''} ${b.isZero ? '<span class="badge badge-z">(Z)</span>' : ''}</td>
                  <td class="num">${b.qtySold.toLocaleString()}</td>
                  <td class="num">${b.perUnit} ${r.isUnitBased ? 'ea' : 'ml'}</td>
                  <td class="num"><strong>${r.isUnitBased ? `${b.totalDed} ea` : `${Math.round(b.totalDed).toLocaleString()} ml`}</strong></td>
                  <td class="num">${(b.totalDed / r.divisor).toFixed(2)}</td>
                </tr>`).join('')}
            </tbody>
          </table>
        </div>`;

    if (r.transferCheck) {
      const tc = r.transferCheck;
      const badge = tc.status === 'match'
        ? `<span class="trans-ok">✓ Exact match</span>`
        : tc.status === 'mismatch'
          ? `<span class="trans-warn">⚠ Diff ${tc.diff > 0 ? '+' : ''}${tc.diff.toFixed(2)}</span>`
          : tc.status === 'pendingOnly'
            ? `<span class="badge badge-pending">Pending requests only</span>`
            : `<span class="muted">No transfer rows</span>`;
      html += `<div style="margin-top:18px;padding-top:14px;border-top:1px solid var(--border);">
        <h3 style="margin:0 0 6px;font-size:15px;">Stock Transfers Cross-Check ${badge}</h3>
        <div class="muted" style="font-size:12.5px;margin-bottom:10px;">
          Stock On Hand (<code>Stock Lvl − B.O.P.</code>): <strong>${tc.stockCalcIn.toFixed(2)}</strong> ·
          Transfer Approved In: <strong>${tc.reportIn.toFixed(2)}</strong>
          ${tc.reportOut > 0 ? ` · Out: <strong>${tc.reportOut.toFixed(2)}</strong> · Net: <strong>${tc.netReportIn.toFixed(2)}</strong>` : ''}
          ${tc.matchedBy ? ` · matched by <code>${tc.matchedBy}</code>` : ''}
          ${state.settings.transferMode === 'override' ? ` · <em>Override mode active</em>` : ''}
        </div>
        ${tc.lines.length ? `
          <div class="table-scroll">
            <table class="data-table">
              <thead>
                <tr>
                  <th>Transfer No.</th>
                  <th>Date</th>
                  <th>From → To</th>
                  <th>Status</th>
                  <th class="num">Req Qty</th>
                  <th class="num">Transfer Qty</th>
                </tr>
              </thead>
              <tbody>
                ${tc.lines.map((ln) => `
                  <tr>
                    <td><code>${esc(ln.transferNo || '—')}</code></td>
                    <td class="nowrap">${esc(ln.transferDate || ln.requestDate || '—')}</td>
                    <td>${esc(ln.from || '—')} → ${esc(ln.to || '—')}</td>
                    <td><span class="badge badge-exact">${esc(ln.status)}</span></td>
                    <td class="num">${ln.requestQty.toFixed(2)}</td>
                    <td class="num"><strong>${ln.transferQty.toFixed(2)}</strong></td>
                  </tr>`).join('')}
              </tbody>
            </table>
          </div>` : `<div class="muted" style="font-size:12.5px;">No <code>Transfer Approved</code> rows found for this item.</div>`}
        ${tc.pendingLines.length ? `
          <div style="margin-top:12px;">
            <div style="font-size:12.5px;font-weight:600;margin-bottom:6px;">Pending Requests (${tc.pendingLines.length} — ignored from Transfer In)</div>
            <div class="table-scroll">
              <table class="data-table">
                <thead>
                  <tr>
                    <th>Transfer No.</th>
                    <th>Req Date</th>
                    <th>Status</th>
                    <th class="num">Request Qty</th>
                    <th class="num">Transfer Qty</th>
                  </tr>
                </thead>
                <tbody>
                  ${tc.pendingLines.map((ln) => `
                    <tr>
                      <td><code>${esc(ln.transferNo || '—')}</code></td>
                      <td class="nowrap">${esc(ln.requestDate || '—')}</td>
                      <td><span class="badge badge-pending">${esc(ln.status)}</span></td>
                      <td class="num">${ln.requestQty.toFixed(2)}</td>
                      <td class="num">${ln.transferQty.toFixed(2)}</td>
                    </tr>`).join('')}
                </tbody>
              </table>
            </div>
          </div>` : ''}
      </div>`;
    }

    $('#modal-body').innerHTML = html;
    $('#breakdown-modal').classList.remove('hidden');
  }

  /* =========================================================================
     Physical Closing Upload + Exact 7SB Live-Formula Excel Export
     ========================================================================= */

  function handleClosingUpload(file) {
    readSpreadsheetFile(file, (parsed) => {
      // Auto-detect header row 2 if it's a previous 7SB Variance Report!
      let headerRow = 1;
      for (let i = 0; i < Math.min(parsed.matrix.length, 5); i++) {
        const line = (parsed.matrix[i] || []).map((c) => cleanLabel(c).toLowerCase());
        if (line.some((c) => c.includes('closing lvl') || c.includes('product description'))) { headerRow = i + 1; break; }
      }
      const tbl = matrixToTable(parsed.matrix, headerRow);
      const h = tbl.headers;
      const codeCol = guessCol(h, ['product no', 'product code', 'product'], '');
      const nameCol = guessCol(h, ['product description', 'item', 'beverage', 'name', 'description'], h[0]);
      const closeCol = guessCol(h, ['closing lvl', 'closing', 'physical', 'counted', 'actual'], h[1]);

      let updated = 0;
      for (const row of tbl.rows) {
        const rawCode = codeCol ? cleanLabel(row[codeCol]) : '';
        const rawName = cleanLabel(row[nameCol]);
        const val = parseNumber(row[closeCol]);
        if (val === null) continue;

        let target = rawCode ? state.stockItems.find((s) => String(s.code).toUpperCase() === rawCode.toUpperCase()) : null;
        if (!target && rawName) target = state.stockItems.find((s) => s.key === normKey(rawName));
        if (!target && rawName) {
          const sug = suggestStockMatch(rawName, state.stockItems, state.settings);
          if (sug && sug.score >= 0.72) target = state.stockItems.find((s) => s.name === sug.stockName);
        }
        if (target) { state.closingCounts[target.key] = val; delete state.closingBreakdown[target.key]; updated++; }
      }
      saveState(); renderVarianceReport();
      showToast(`Imported closing counts for ${updated} items.`);
    });
  }

  function buildRecipeRows() {
    const out = [];
    for (const [k, rec] of Object.entries(state.recipes)) {
      const salesName = rec.salesName || k;
      if (rec.ignored) out.push({ 'Sales Item': salesName, Status: 'Ignored', 'Stock Item': '', 'ml or Unit per Sale': '', Notes: rec.notes || '' });
      else {
        for (const ing of rec.ingredients || []) {
          if (!ing.stockName || !ing.ml) continue;
          out.push({ 'Sales Item': salesName, Status: (rec.ingredients || []).length > 1 ? 'Cocktail' : 'Mapped', 'Stock Item': ing.stockName, 'ml or Unit per Sale': Number(ing.ml), Notes: rec.notes || '' });
        }
      }
    }
    return out;
  }

  function downloadCSV(rows, filename) {
    if (!rows.length) { showToast('Nothing to export yet.', true); return false; }
    const headers = Object.keys(rows[0]);
    const cell = (v) => {
      let s = v === null || v === undefined ? '' : String(v);
      // Mitigate CSV formula injection (Excel/Sheets) for string values without altering numeric negatives
      if (typeof v === 'string' && /^[=+\-@\t\r]/.test(s)) s = `'${s}`;
      return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };
    const lines = [headers.map(cell).join(','), ...rows.map((r) => headers.map((h) => cell(r[h])).join(','))];
    const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return true;
  }

  function exportRecipesExcel() {
    const rows = buildRecipeRows();
    if (!rows.length) { showToast('No recipes mapped yet.', true); return; }
    if (!hasSheetJS()) { downloadCSV(rows, '7SB_Recipes.csv'); return; }
    const wb = root.XLSX.utils.book_new();
    root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(rows), 'Recipes');
    root.XLSX.writeFile(wb, `7SB_Recipes_${new Date().toISOString().slice(0, 10)}.xlsx`);
    showToast('Recipes exported to Excel.');
  }

  function importRecipesFile(file) {
    if (!guardUnlocked('import recipes')) return;
    readSpreadsheetFile(file, (parsed) => {
      const tbl = matrixToTable(parsed.matrix, 1);
      const h = tbl.headers;
      const salesCol = guessCol(h, ['sales', 'menu', 'drink', 'cocktail'], h[0]);
      const statusCol = guessCol(h, ['status', 'ignore'], '');
      const stockCol = guessCol(h, ['stock', 'ingredient', 'product', 'bottle', 'keg'], h[2] || h[1]);
      const mlCol = guessCol(h, ['ml', 'unit', 'pour', 'qty'], h[3] || h[2]);
      const notesCol = guessCol(h, ['note'], '');

      const inc = new Map();
      for (const row of tbl.rows) {
        const salesName = cleanLabel(row[salesCol]);
        if (!salesName) continue;
        const k = normKey(salesName);
        if (UNSAFE_KEYS.has(k)) continue;
        if (!inc.has(k)) inc.set(k, { salesName, ignored: false, starter: false, ingredients: [], notes: '' });
        const rec = inc.get(k);
        if (statusCol && cleanLabel(row[statusCol]).toLowerCase().includes('ignore')) { rec.ignored = true; continue; }
        const stockName = stockCol ? cleanLabel(row[stockCol]) : '';
        const ml = mlCol ? parseNumber(row[mlCol]) : null;
        if (stockName && ml && ml > 0) rec.ingredients.push({ stockName, ml });
        if (notesCol && row[notesCol]) rec.notes = cleanLabel(row[notesCol]);
      }
      for (const [k, rec] of inc.entries()) state.recipes[k] = rec;
      saveState(); updateTabBadges(); renderMappingList();
      if (state.activeTab === 'variance') renderVarianceReport();
      showToast(`Imported ${inc.size} drink/cocktail recipes.`);
    });
  }

  /* Export exact 7SB-July 2026 format with LIVE Excel formulas! */
  function exportVarianceExcel() {
    const rep = state.lastReport;
    if (!rep || !rep.rows.length) { showToast('No data to export.', true); return; }

    const activeRows = rep.rows.filter((r) => r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0);
    if (!hasSheetJS()) {
      downloadCSV(activeRows.map((r) => ({
        Group: r.group, Type: r.typeLabel, Product: r.code, 'Product Description': r.name, 'Stock Size': r.stockSizeLabel,
        'Ave. Price': r.cost, 'Opening Lvl. Qty': r.openingQty, 'Transfer In Qty': r.transferInQty, 'Transfer Out Qty': r.transferOutQty,
        Total: r.totalQty, 'Closing Lvl. Qty': r.closingQty ?? '', 'Consumption Qty': r.consumptionQty ?? '',
        'Sales (Units)': Number(r.salesUnits.toFixed(4)), 'Variation Qty': r.variationQty ?? '', 'Variation Value': r.variationValue ?? '',
      })), '7SB_Variance_Report.csv');
      return;
    }

    const period = state.settings.periodLabel || new Date().toISOString().slice(0, 7);
    const wb = root.XLSX.utils.book_new();
    const wsData = [
      [`Inventory Variance Report - 7SB ${period}`],
      ['Group', 'Type', 'Product', 'Product Description', 'Stock Size', 'Ave. Price', 'Opening Lvl. Qty', 'Transfer In Qty', 'Transfer Out Qty', 'Total', 'Closing Lvl. Qty', 'Consumption Qty', 'Sales Qty (ml/ea)', 'Sales', 'Variation Qty', 'Variation Value', 'Justification', 'Action Plan'],
    ];

    for (const r of activeRows) {
      const note = state.notes[r.key] || { justification: '', actionPlan: '' };
      wsData.push([
        r.group, r.typeLabel, r.code, r.name, r.stockSizeLabel,
        Number(r.cost.toFixed(2)),
        Number(r.openingQty.toFixed(2)),
        Number(r.transferInQty.toFixed(2)),
        Number(r.transferOutQty.toFixed(2)),
        null, // J formula
        r.closingQty !== null ? Number(r.closingQty.toFixed(2)) : '',
        null, // L formula
        Number(r.soldRaw.toFixed(2)),
        null, // N formula (exact ml/sizeMl, ZERO rounding bug!)
        null, // O formula
        null, // P formula
        note.justification || '',
        note.actionPlan || '',
      ]);
    }
    const lastRow = 2 + activeRows.length;
    wsData.push(['', '', '', '', '', '', '', '', '', '', '', '', '', '', 'TOTAL', null, '', '']);

    const ws = root.XLSX.utils.aoa_to_sheet(wsData);
    ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 17 } }];
    ws['!autofilter'] = { ref: `A2:P${lastRow}` };

    for (let i = 0; i < activeRows.length; i++) {
      const r = activeRows[i];
      const excelRow = 3 + i;
      const safeDiv = r.divisor > 0 ? r.divisor : 1;
      ws[`J${excelRow}`] = { t: 'n', f: `G${excelRow}+H${excelRow}-I${excelRow}`, z: '0.00' };
      ws[`L${excelRow}`] = { t: 'n', f: `IF(K${excelRow}="","",J${excelRow}-K${excelRow})`, z: '0.00' };
      ws[`N${excelRow}`] = { t: 'n', f: `M${excelRow}/${safeDiv}`, z: '0.00' };
      ws[`O${excelRow}`] = { t: 'n', f: `IF(L${excelRow}="","",N${excelRow}-L${excelRow})`, z: '0.00' };
      ws[`P${excelRow}`] = { t: 'n', f: `IF(O${excelRow}="","",O${excelRow}*F${excelRow})`, z: '0.00' };
    }
    if (activeRows.length > 0) {
      ws[`P${lastRow + 1}`] = { t: 'n', f: `SUM(P3:P${lastRow})`, z: '0.00' };
    } else {
      ws[`P${lastRow + 1}`] = { t: 'n', v: 0, z: '0.00' };
    }

    const safePeriodName = period.replace(/[^A-Za-z0-9 -]/g, '').trim().slice(0, 25) || 'Report';
    root.XLSX.utils.book_append_sheet(wb, ws, `7SB-${safePeriodName}`);

    const bd = [];
    for (const r of activeRows) {
      for (const b of r.breakdown) {
        bd.push({
          'Product Code': r.code, 'Stock Item': r.name, 'POS Item': b.salesName,
          'Qty Sold': b.qtySold, 'Deduct / Sale': b.perUnit, Unit: r.isUnitBased ? 'ea' : 'ml',
          'Total Deducted': Number(b.totalDed.toFixed(2)), 'Unit Equivalent': Number((b.totalDed / r.divisor).toFixed(4)),
        });
      }
    }
    if (bd.length) root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(bd), 'Consumption Breakdown');

    const rr = buildRecipeRows();
    if (rr.length) root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(rr), 'Recipes');

    if (rep.unmappedSales.length) {
      root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(rep.unmappedSales.map((u) => ({ 'Unmapped POS Item': u.name, 'Qty Sold': u.qty, Category: u.category }))), 'Unmapped Sales');
    }

    if (state.transfers) {
      const tcRows = rep.rows
        .filter((r) => r.transferCheck && (r.totalQty > 0 || r.transferCheck.reportIn > 0 || r.transferCheck.reportOut > 0 || r.transferCheck.pendingQty > 0 || Math.abs(r.transferCheck.diff) > 0.01))
        .map((r) => ({
          'Product Code': r.code,
          'Product Description': r.name,
          'Stock Lvl - B.O.P.': Number(r.transferCheck.stockCalcIn.toFixed(2)),
          'Transfer Approved In': Number(r.transferCheck.reportIn.toFixed(2)),
          'Transfer Approved Out': Number(r.transferCheck.reportOut.toFixed(2)),
          'Net Transfer Qty': Number(r.transferCheck.netReportIn.toFixed(2)),
          'Diff (Stock - Net Trf)': Number(r.transferCheck.diff.toFixed(2)),
          Status: r.transferCheck.status === 'match' ? 'Match' : r.transferCheck.status === 'mismatch' ? 'Mismatch' : r.transferCheck.status === 'pendingOnly' ? 'Pending Only' : 'No Transfer',
          'Approved Lines': r.transferCheck.lines.length,
          'Pending Req Qty': Number(r.transferCheck.pendingQty.toFixed(2)),
          'Pending Lines': r.transferCheck.pendingLines.length,
        }));
      if (tcRows.length) root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(tcRows), 'Transfer Check');
    }

    root.XLSX.writeFile(wb, `7SB_Variance_Report_${period.replace(/[^A-Za-z0-9_-]/g, '_')}.xlsx`);
    showToast('Exported 7SB Variance Excel report with live formulas!');
  }

  /* =========================================================================
     Demo Data (real 7SB sample subset!)
     ========================================================================= */

  function loadDemoData() {
    if (!guardUnlocked('load demo data')) return;
    const stockMatrix = [
      ['Site', 'Cost Centre', 'Value', 'Product No.', 'Product Description', 'Stock Size', 'B.O.P. Lvl.', 'B.O.P. Unit Cost', 'BOP Value', 'Stock Lvl.', 'Unit Cost'],
      ['NH Collection', '7SB', 20286.05, '1001000185', 'IMPORT HEINEKEN BEER KEG 20LTR 2001260019 DRAUGHT', 'KEG 20LTR', 4.80, 617.51, 2964.05, 29.80, 680.74],
      ['NH Collection', '7SB', 19139.03, '1001000184', 'IMPORT PERONI NASTRO AZZURRO KEG 30LTR', 'KEG 30LTR', 4.37, 1245.09, 5441.04, 15.37, 1245.22],
      ['NH Collection', '7SB', 14046.16, '1001000190', 'IMPORT GUINNESS BEER KEG 30LTR DRAUGHT', 'KEG 30LTR', 3.55, 1330.77, 4724.23, 10.55, 1331.39],
      ['NH Collection', '7SB', 10675.79, '1001000186', 'IMPORT STELLA ARTOIS BEER KEG 30LTR', 'KEG 30LTR', 4.44, 1130.88, 5021.11, 9.44, 1130.91],
      ['NH Collection', '7SB', 5044.75, '1001000188', 'IMPORT CORONA EXTRA BOTTLES BTL 355ML', 'BTL 355ML', 161.00, 10.05, 1618.05, 425.00, 11.87],
      ['NH Collection', '7SB', 3613.76, 'BEER', 'IMPORT HEINEKEN BEER BTL 330ML 2002260007', 'BTL 330ML', 179.00, 7.36, 1317.44, 491.00, 7.36],
      ['NH Collection', '7SB', 2692.28, '1004001227', 'VODKA ABSOLUT BLUE BTL 750ML 1011360025', 'BTL 750ML', 8.38, 82.45, 690.93, 27.38, 98.33],
      ['NH Collection', '7SB', 1370.59, '1004000002', 'GIN BOMBAY SAPPHIRE DRY BTL 750ML', 'BTL 750ML', 6.52, 143.97, 938.68, 9.52, 143.97],
      ['NH Collection', '7SB', 1914.09, '1004001193', 'RUM BACARDI SUPERIOR BTL 750ML', 'BTL 750ML', 15.42, 67.35, 1038.54, 28.42, 67.35],
      ['NH Collection', '7SB', 2362.22, '1004001281', 'TEQUILA JOSE CUERVO CLASSICO BTL 750ML', 'BTL 750ML', 12.68, 141.62, 1795.74, 16.68, 141.62],
      ['NH Collection', '7SB', 868.52, '1004001217', 'LIQUEURS BOLS TRIPLE SEC BTL 700ML', 'BTL 700ML', 6.12, 106.96, 654.60, 8.12, 106.96],
      ['NH Collection', '7SB', 900.48, '1005002263', 'ROSEWINE ROSE WHISPERING ANGEL BTL 700ML 3003132615AA 750ML', 'BTL 700ML', 4.00, 149.23, 596.92, 6.00, 150.08],
      ['NH Collection', '7SB', 1719.12, '1005002683', 'WHITEWINE CHARDONNAY, THE RIDDLE, HARDYS BTL 750ML', 'BTL 750ML', 28.00, 33.06, 925.68, 52.00, 33.06],
      ['NH Collection', '7SB', 0.00, '1001000198', 'IMPORT STRONGBOW BEER BTL 330ML', 'BTL 330ML', 0.00, 11.70, 0.00, 0.00, 11.70],
    ];

    const salesMatrix = [
      ['Business Dates', '10/29/2026 - 11/30/2026'],
      ['Locations', 'NH Collection Dubai The Palm'],
      ['Name', 'Gross Sales Total', 'Item Discount Total', 'Sales Less Item Discounts', 'Percent of Total Sales', 'Quantity Sold', 'Percent of Total Quantity Sold', 'Percent of Major Group Sales', 'Percent of Family Group Sales', 'Average Price'],
      ['Total', 0, 0, 0, 1, 0, 1, '-', '-', 0],
      ['BEV - Alcohol', 0, 0, 0, 0.5, 0, 0.5, '-', '-', 0],
      ['Draught Beer', 0, 0, 0, 0.3, 0, 0.3, 0.5, '-', 0],
      ['Heineken Pint', 54040, -4194, 49845.6, 0.08, 965, 0.05, 0.14, 0.28, 51.65],
      ['Heineken Half P', 3312, -336, 2975.4, 0.01, 92, 0.01, 0.01, 0.02, 32.34],
      ['Peroni Pint', 44428, -2140, 42287.8, 0.07, 766, 0.04, 0.12, 0.24, 55.21],
      ['Guinness Pint', 31320, -3183, 28137, 0.05, 522, 0.03, 0.08, 0.16, 53.9],
      ['Stella Pint', 27720, -2181, 25538.8, 0.04, 495, 0.02, 0.07, 0.15, 51.59],
      ['Beer Bottle/Can', 0, 0, 0, 0.1, 0, 0.1, 0.1, '-', 0],
      ['Corona Btl', 11424, -1012, 10411.2, 0.02, 238, 0.01, 0.03, 0.24, 43.74],
      ['HH Corona', 1558, 0, 1558, 0.01, 41, 0.01, 0.01, 0.04, 38],
      ['Heineken Btl', 6464, -1113, 5350.8, 0.01, 144, 0.01, 0.02, 0.12, 37.16],
      ['HH Heineken', 24040, -48, 23992, 0.04, 601, 0.03, 0.07, 0.55, 39.92],
      ['Strongbow Btl', 2162, -128, 2033.2, 0.01, 47, 0.01, 0.01, 0.05, 43.26],
      ['Vodka Glass', 0, 0, 0, 0.02, 0, 0.02, 0.04, '-', 0],
      ['Absolute Blue Sgl', 5925, -192, 5732.3, 0.01, 134, 0.01, 0.02, 0.4, 42.78],
      ['Absolute Blue Dbl', 3220, -13, 3206.2, 0.01, 35, 0.01, 0.01, 0.22, 91.61],
      ['Cocktails', 0, 0, 0, 0.05, 0, 0.05, 0.09, '-', 0],
      ['Long Island It', 900, -37.5, 862.5, 0.01, 12, 0.01, 0.01, 0.03, 71.88],
      ['Sports Dont Lie', 120, 0, 120, 0.01, 1, 0.01, 0.01, 0.01, 120],
      ['Zero Alc Beverage', 0, 0, 0, 0, 0, 0, 0, '-', 0],
      [' Absolut Sgl (Z)', 0, 0, 0, 0, 64, 0, 0, 0, 0],
      [' Corona Btl (Z)', 0, 0, 0, 0, 54, 0, 0, 0, 0],
      [' Heineken Btl (Z)', 0, 0, 0, 0, 182, 0, 0, 0, 0],
      [' Hardys Rid Char Gls (Z)', 0, 0, 0, 0, 131, 0, 0, 0, 0],
      ['WW Australia', 0, 0, 0, 0.01, 0, 0.01, 0.02, '-', 0],
      ['Hard the Riddle cha Gls', 6020, -275, 5744.25, 0.01, 139, 0.01, 0.02, 0.92, 41.33],
      ['Hard the Riddle Btl', 480, 0, 480, 0.01, 2, 0.01, 0.01, 0.08, 240],
      ['Ww- Germany', 0, 0, 0, 0.01, 0, 0.01, 0.01, '-', 0],
      ['WhispAngel Rosé Btl', 460, 0, 460, 0.01, 1, 0.01, 0.01, 1, 460],
    ];

    state.uploads.stock = { fileName: 'Stock_On_Hand_7SB_Demo.xlsx', workbook: null, sheetNames: [], activeSheet: null, matrix: stockMatrix, headerRow: 1 };
    state.uploads.sales = { fileName: 'POS_Sales_7SB_Demo.xlsx', workbook: null, sheetNames: [], activeSheet: null, matrix: salesMatrix, headerRow: 3 };
    state.uploads.transfers = null;
    state.transfers = null;
    if ($('#file-transfers')) $('#file-transfers').value = '';
    state.settings.periodLabel = 'Nov 2026 (Demo)';
    syncSettingsUI();
    renderUploadPanel('stock');
    renderUploadPanel('sales');
    renderUploadPanel('transfers');
    processImports('variance', true);
  }

  /* =========================================================================
     Event Binding
     ========================================================================= */

  function init() {
    loadSavedState();
    syncSettingsUI();
    renderSavedSummary();
    applyLockUI();
    const checkOffline = () => {
      $('#offline-banner').classList.toggle('hidden', hasSheetJS());
    };
    window.addEventListener('load', () => setTimeout(checkOffline, 400));
    setTimeout(checkOffline, 2500);

    const toggleLock = () => {
      if (state.locked) {
        if (!confirm('Unlock recipes, bottle/keg sizes, costs, and pour standards for editing?\n\nTip: Export a recipe backup (.xlsx) first if you want a permanent copy.')) return;
        state.locked = false;
        showToast('Unlocked — edits are now enabled.');
      } else {
        state.locked = true;
        closeAllCombos();
        showToast('🔒 Frozen! Recipes, sizes & settings are now read-only.');
      }
      saveState();
      applyLockUI();
      if (state.activeTab === 'stock') renderStockTable();
      if (state.activeTab === 'mapping') renderMappingList();
      updateImportButton();
    };
    $('#btn-toggle-lock').addEventListener('click', toggleLock);
    $('#btn-unlock-from-banner').addEventListener('click', toggleLock);
    $('#btn-backup-from-banner').addEventListener('click', exportRecipesExcel);

    $$('.tab-btn').forEach((b) => b.addEventListener('click', () => switchTab(b.dataset.tab)));
    $('#btn-goto-mapping').addEventListener('click', () => switchTab('mapping'));
    $('#btn-goto-variance').addEventListener('click', () => switchTab('variance'));
    $('#btn-fix-unmapped').addEventListener('click', () => { state.ui.mapFilter = 'unmapped'; switchTab('mapping'); });

    const debouncedStockRender = debounce(renderStockTable, 90);
    const debouncedMappingRender = debounce(renderMappingList, 90);
    const debouncedVarRender = debounce(renderVarianceReport, 90);
    const cancelAllSearchTimers = () => {
      debouncedStockRender.cancel();
      debouncedMappingRender.cancel();
      debouncedVarRender.cancel();
    };
    const resetUIFilters = () => {
      cancelAllSearchTimers();
      closeColFilterPopover();
      closeAllCombos();
      state.ui.stockSearch = '';
      state.ui.mapSearch = '';
      state.ui.mapFilter = 'all';
      state.ui.varSearch = '';
      state.ui.varFilter = 'all';
      state.ui.varColFilters = {};
      if ($('#stock-search')) $('#stock-search').value = '';
      if ($('#mapping-search')) $('#mapping-search').value = '';
      if ($('#variance-search')) $('#variance-search').value = '';
    };

    $('#btn-demo').addEventListener('click', loadDemoData);
    $('#btn-clear-month').addEventListener('click', () => {
      if ((state.stockItems.length || Object.keys(state.closingCounts).length) && !confirm('Start a new month? This clears uploaded sheets and closing counts.\n\nYour frozen recipes, sizes, and costs are safely kept!')) return;
      resetUIFilters();
      state.uploads = { stock: null, sales: null, transfers: null };
      state.stockItems = []; state.salesItems = []; state.transfers = null;
      state.closingCounts = {}; state.closingBreakdown = {}; state.transferOuts = {}; state.notes = {};
      state.settings.periodLabel = '';
      $('#file-stock').value = ''; $('#file-sales').value = '';
      if ($('#file-transfers')) $('#file-transfers').value = '';
      syncSettingsUI(); saveState(); renderUploadPanel('stock'); renderUploadPanel('sales'); renderUploadPanel('transfers'); updateTabBadges(); switchTab('import');
      showToast('Ready for new month! Saved recipes & bottle sizes kept.');
    });
    $('#btn-reset-all').addEventListener('click', () => {
      if (!guardUnlocked('reset all data')) return;
      if (!confirm('Clear everything including saved recipes and sizes?')) return;
      resetUIFilters();
      localStorage.removeItem(STORAGE_KEY);
      state.locked = false;
      state.recipes = {}; state.stockMeta = {}; state.closingCounts = {}; state.closingBreakdown = {}; state.transferOuts = {}; state.notes = {};
      state.uploads = { stock: null, sales: null, transfers: null }; state.stockItems = []; state.salesItems = []; state.transfers = null;
      state.settings = { periodLabel: '', currency: 'AED', defaultBottleMl: 750, toleranceUnits: 0.05, sgl: 30, dbl: 60, wine: 150, pint: 568, hp: 284, incAlcohol: true, incZeroAlc: true, incNonAlc: false, incTobacco: false, incMixers: false, transferMode: 'check' };
      $('#file-stock').value = ''; $('#file-sales').value = '';
      if ($('#file-transfers')) $('#file-transfers').value = '';
      syncSettingsUI(); applyLockUI(); renderSavedSummary(); renderUploadPanel('stock'); renderUploadPanel('sales'); renderUploadPanel('transfers'); updateTabBadges(); switchTab('import');
    });

    // Settings inputs
    const LOCKED_SETTING_KEYS = new Set(['currency', 'defaultBottleMl', 'sgl', 'dbl', 'wine', 'pint', 'hp']);
    const bindSetting = (id, key, parseFn) => {
      $(id).addEventListener('change', (e) => {
        if (LOCKED_SETTING_KEYS.has(key) && !guardUnlocked('change pour/cost settings')) {
          syncSettingsUI();
          return;
        }
        state.settings[key] = parseFn(e.target);
        saveState();
        if (state.uploads.sales && key.startsWith('inc')) processImports(false, false);
        if (state.activeTab === 'variance') renderVarianceReport();
      });
    };
    bindSetting('#period-label', 'periodLabel', (t) => t.value);
    bindSetting('#currency-symbol', 'currency', (t) => t.value || 'AED');
    bindSetting('#default-bottle-size', 'defaultBottleMl', (t) => parseInt(t.value, 10) || 750);
    bindSetting('#variance-tolerance', 'toleranceUnits', (t) => { const v = parseFloat(t.value); return Number.isFinite(v) && v >= 0 ? v : 0.05; });
    bindSetting('#std-sgl', 'sgl', (t) => Math.max(1, parseInt(t.value, 10) || 30));
    bindSetting('#std-dbl', 'dbl', (t) => Math.max(1, parseInt(t.value, 10) || 60));
    bindSetting('#std-wine', 'wine', (t) => Math.max(1, parseInt(t.value, 10) || 150));
    bindSetting('#std-pint', 'pint', (t) => Math.max(1, parseInt(t.value, 10) || 568));
    bindSetting('#std-hp', 'hp', (t) => Math.max(1, parseInt(t.value, 10) || 284));
    bindSetting('#opt-inc-alcohol', 'incAlcohol', (t) => t.checked);
    bindSetting('#opt-inc-zero-alc', 'incZeroAlc', (t) => t.checked);
    bindSetting('#opt-inc-nonalc', 'incNonAlc', (t) => t.checked);
    bindSetting('#opt-inc-tobacco', 'incTobacco', (t) => t.checked);
    bindSetting('#opt-inc-mixers', 'incMixers', (t) => t.checked);
    const trfModeEl = $('#opt-transfer-mode');
    if (trfModeEl) {
      trfModeEl.addEventListener('change', (e) => {
        state.settings.transferMode = e.target.value === 'override' ? 'override' : 'check';
        saveState();
        reapplyTransferReport();
        if (state.activeTab === 'stock') renderStockTable();
        if (state.activeTab === 'variance') renderVarianceReport();
        showToast(state.settings.transferMode === 'override'
          ? 'Transfer In now uses Transfer Approved quantities directly.'
          : 'Transfer In switched back to cross-check mode (Stock Lvl − B.O.P.).');
      });
    }

    // Upload panels
    ['stock', 'sales', 'transfers'].forEach((kind) => {
      const dz = $(`#dropzone-${kind}`);
      const inp = $(`#file-${kind}`);
      if (!dz || !inp) return;
      inp.addEventListener('change', (e) => {
        if (e.target.files && e.target.files[0]) readSpreadsheetFile(e.target.files[0], (p) => { state.uploads[kind] = p; renderUploadPanel(kind); if (kind === 'transfers') { if (state.activeTab === 'stock') renderStockTable(); if (state.activeTab === 'variance') renderVarianceReport(); } });
      });
      ['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('dragover'); }));
      ['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('dragover'); }));
      dz.addEventListener('drop', (e) => {
        const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
        if (f) readSpreadsheetFile(f, (p) => { state.uploads[kind] = p; renderUploadPanel(kind); if (kind === 'transfers') { if (state.activeTab === 'stock') renderStockTable(); if (state.activeTab === 'variance') renderVarianceReport(); } });
      });
      $(`#sheet-select-${kind}`).addEventListener('change', (e) => {
        const info = state.uploads[kind]; if (!info || !info.workbook) return;
        info.activeSheet = e.target.value; info._posChecked = false; info._trfChecked = false;
        info.matrix = root.XLSX.utils.sheet_to_json(info.workbook.Sheets[info.activeSheet], { header: 1, defval: '' });
        renderUploadPanel(kind);
        if (kind === 'transfers') { if (state.activeTab === 'stock') renderStockTable(); if (state.activeTab === 'variance') renderVarianceReport(); }
      });
      $(`#header-row-${kind}`).addEventListener('change', (e) => {
        const info = state.uploads[kind]; if (!info) return;
        info.headerRow = Math.max(1, parseInt(e.target.value, 10) || 1); info._posChecked = true; info._trfChecked = true;
        renderUploadPanel(kind);
        if (kind === 'transfers') { if (state.activeTab === 'stock') renderStockTable(); if (state.activeTab === 'variance') renderVarianceReport(); }
      });
    });

    document.addEventListener('click', (e) => {
      const clr = e.target.closest('[data-clear-file]');
      if (clr) {
        const k = clr.dataset.clearFile;
        state.uploads[k] = null;
        if ($(`#file-${k}`)) $(`#file-${k}`).value = '';
        renderUploadPanel(k);
        if (k === 'transfers') {
          if (state.activeTab === 'stock') renderStockTable();
          if (state.activeTab === 'variance') renderVarianceReport();
        }
      }
    });

    $('#btn-process-manual').addEventListener('click', () => {
      if (state.locked) {
        processImports('variance', false);
        showToast('Opened monthly variance report using your frozen recipes!');
      } else {
        processImports('mapping', false);
        showToast(`Imported ${state.salesItems.length} alcohol items (Food & Soft Bev excluded). Search & map each drink below!`);
      }
    });
    $('#btn-process-imports').addEventListener('click', () => {
      if (!guardUnlocked('apply presets')) return;
      processImports('variance', true);
    });

    // Stock tab
    $('#stock-search').addEventListener('input', (e) => { state.ui.stockSearch = e.target.value; debouncedStockRender(); });
    $('#stock-search').addEventListener('search', (e) => { debouncedStockRender.cancel(); state.ui.stockSearch = e.target.value; renderStockTable(); });
    $('#opt-show-zero-stock').addEventListener('change', renderStockTable);
    $('#btn-redetect-sizes').addEventListener('click', () => {
      if (!guardUnlocked('re-detect container sizes')) return;
      for (const it of state.stockItems) {
        const oldType = it.type;
        const info = detectContainerSize(it.name, it.stockSizeLabel, state.settings.defaultBottleMl);
        it.sizeMl = info.sizeMl; it.type = info.type; it.sizeWarning = info.sizeWarning;
        state.stockMeta[it.key] = { sizeMl: it.sizeMl, type: it.type, cost: it.cost };
        resyncClosingForItem(it, oldType !== it.type);
      }
      saveState(); renderStockTable(); showToast('Re-detected sizes & fixed typos.');
    });

    $('#stock-table').addEventListener('change', (e) => {
      if (!guardUnlocked('edit stock sizes or costs')) { renderStockTable(); return; }
      const tr = e.target.closest('tr[data-stock-key]'); if (!tr) return;
      const item = state.stockItems.find((x) => x.key === tr.dataset.stockKey); if (!item) return;
      const f = e.target.dataset.stockField;
      let typeChanged = false;
      if (f === 'type') {
        typeChanged = item.type !== e.target.value;
        item.type = e.target.value;
        if (item.type === 'keg' && item.sizeMl < 10000) item.sizeMl = 30000;
        if (item.type === 'bottle' && (item.sizeMl >= 10000 || item.sizeMl < 100)) item.sizeMl = state.settings.defaultBottleMl;
      } else if (f === 'sizeMl') {
        const v = parseFloat(e.target.value); if (v > 0) item.sizeMl = Math.round(v);
      } else if (f === 'cost') item.cost = Math.max(0, parseFloat(e.target.value) || 0);
      state.stockMeta[item.key] = { sizeMl: item.sizeMl, type: item.type, cost: item.cost };
      if (f === 'type' || f === 'sizeMl') resyncClosingForItem(item, typeChanged);
      saveState(); renderStockTable();
    });

    $('#stock-table').addEventListener('click', (e) => {
      const p = e.target.closest('[data-set-size]'); if (!p) return;
      if (!guardUnlocked('change container sizes')) return;
      const tr = p.closest('tr[data-stock-key]');
      const item = state.stockItems.find((x) => x.key === tr.dataset.stockKey); if (!item) return;
      const oldType = item.type;
      item.sizeMl = parseInt(p.dataset.setSize, 10);
      item.type = item.sizeMl >= 10000 ? 'keg' : 'bottle';
      state.stockMeta[item.key] = { sizeMl: item.sizeMl, type: item.type, cost: item.cost };
      resyncClosingForItem(item, oldType !== item.type);
      saveState(); renderStockTable();
    });

    // Mapping tab
    $('#btn-autosuggest').addEventListener('click', () => {
      if (!guardUnlocked('auto-match recipes')) return;
      autoMatchAndPresets();
    });
    $('#btn-clear-mappings').addEventListener('click', () => {
      if (!guardUnlocked('clear mappings')) return;
      if (!confirm('Clear all saved drink mappings so you can map everything manually from scratch?')) return;
      state.recipes = {};
      saveState(); updateTabBadges(); renderMappingList();
      showToast('All mappings cleared. Ready for fresh manual mapping.');
    });
    $('#mapping-search').addEventListener('input', (e) => { state.ui.mapSearch = e.target.value; debouncedMappingRender(); });
    $('#mapping-search').addEventListener('search', (e) => { debouncedMappingRender.cancel(); state.ui.mapSearch = e.target.value; renderMappingList(); });
    $('#opt-map-show-zero').addEventListener('change', (e) => { state.ui.mapShowZero = e.target.checked; closeAllCombos(); });
    $('#mapping-filters').addEventListener('click', (e) => {
      const pill = e.target.closest('[data-map-filter]'); if (!pill) return;
      state.ui.mapFilter = pill.dataset.mapFilter; renderMappingList();
    });

    const commitStockPick = (row, stockName) => {
      if (!guardUnlocked('edit recipes')) return;
      const rec = ensureRecipe(row.dataset.salesKey);
      let idx = parseInt(row.dataset.ingIdx, 10);
      const stk = state.stockItems.find((s) => s.name === stockName);
      const detectedMl = stk ? detectPourSize(rec.salesName, stk, state.settings) : state.settings.sgl;
      if (idx < 0) {
        rec.ignored = false;
        rec.ingredients.push({ stockName, ml: detectedMl });
      } else if (rec.ingredients[idx]) {
        rec.ingredients[idx].stockName = stockName;
        if (!rec.ingredients[idx].ml && stk) rec.ingredients[idx].ml = detectedMl;
      }
      rec.starter = false;
      closeAllCombos();
      saveState(); updateTabBadges(); renderMappingList();
    };

    const mlEl = $('#mapping-list');

    // Searchable combobox: open & filter on focus / typing
    mlEl.addEventListener('focusin', (e) => {
      if (!e.target.matches('[data-combo-search]') || state.locked) return;
      if (Date.now() < comboEscapeUntil) return;
      closeAllCombos();
      const combo = e.target.closest('.stock-combo');
      const menu = combo.querySelector('.stock-combo-menu');
      const selected = combo.dataset.selected || '';
      const q = e.target.value === selected ? '' : e.target.value;
      menu.innerHTML = buildComboMenuHtml(q, selected);
      menu.classList.remove('hidden');
      openCombo = { el: combo, activeIdx: -1 };
      if (window.innerWidth > 768) e.target.select();
    });

    mlEl.addEventListener('input', (e) => {
      if (!e.target.matches('[data-combo-search]')) return;
      if (Date.now() < comboEscapeUntil) return;
      const combo = e.target.closest('.stock-combo');
      const menu = combo.querySelector('.stock-combo-menu');
      menu.innerHTML = buildComboMenuHtml(e.target.value, combo.dataset.selected || '');
      menu.classList.remove('hidden');
      openCombo = { el: combo, activeIdx: -1 };
    });

    mlEl.addEventListener('keydown', (e) => {
      if (!e.target.matches('[data-combo-search]')) return;
      const combo = e.target.closest('.stock-combo');
      const menu = combo.querySelector('.stock-combo-menu');
      const opts = Array.from(menu.querySelectorAll('.stock-combo-opt'));
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        comboEscapeUntil = Date.now() + 250;
        e.target.value = combo.dataset.selected || '';
        e.target.blur();
        closeAllCombos(true);
        return;
      }
      if (!opts.length) return;
      if (!openCombo || openCombo.el !== combo) openCombo = { el: combo, activeIdx: -1 };
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        openCombo.activeIdx = (openCombo.activeIdx + 1) % opts.length;
        opts.forEach((o, i) => o.classList.toggle('is-active', i === openCombo.activeIdx));
        opts[openCombo.activeIdx].scrollIntoView({ block: 'nearest' });
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        openCombo.activeIdx = (openCombo.activeIdx - 1 + opts.length) % opts.length;
        opts.forEach((o, i) => o.classList.toggle('is-active', i === openCombo.activeIdx));
        opts[openCombo.activeIdx].scrollIntoView({ block: 'nearest' });
      } else if (e.key === 'Enter') {
        e.preventDefault();
        const pick = opts[openCombo.activeIdx >= 0 ? openCombo.activeIdx : 0];
        if (pick) commitStockPick(combo.closest('.ing-row'), pick.dataset.pickStock);
      }
    });

    // Use click + pointerdown-safe picking so iPhone touch scrolling never selects by mistake
    let didPickFromPointer = false;
    mlEl.addEventListener('mousedown', (e) => {
      const opt = e.target.closest('[data-pick-stock]');
      if (opt && window.innerWidth > 768) {
        e.preventDefault();
        didPickFromPointer = true;
        commitStockPick(opt.closest('.ing-row'), opt.dataset.pickStock);
      }
    });

    document.addEventListener('click', (e) => {
      if (!e.target.closest('.stock-combo')) closeAllCombos();
    });

    mlEl.addEventListener('click', (e) => {
      if (e.target.matches('[data-combo-search]') && !state.locked) {
        const combo = e.target.closest('.stock-combo');
        const menu = combo && combo.querySelector('.stock-combo-menu');
        if (menu && menu.classList.contains('hidden')) {
          closeAllCombos();
          const selected = combo.dataset.selected || '';
          const q = e.target.value === selected ? '' : e.target.value;
          menu.innerHTML = buildComboMenuHtml(q, selected);
          menu.classList.remove('hidden');
          openCombo = { el: combo, activeIdx: -1 };
        }
        return;
      }
      const opt = e.target.closest('[data-pick-stock]');
      if (opt) {
        if (didPickFromPointer) { didPickFromPointer = false; return; }
        commitStockPick(opt.closest('.ing-row'), opt.dataset.pickStock);
        return;
      }
      const clr = e.target.closest('[data-combo-clear]');
      if (clr) {
        if (!guardUnlocked('edit recipes')) return;
        const row = clr.closest('.ing-row');
        const rec = ensureRecipe(row.dataset.salesKey);
        const idx = parseInt(row.dataset.ingIdx, 10);
        if (idx >= 0 && rec.ingredients[idx]) {
          rec.ingredients[idx].stockName = '';
          saveState(); updateTabBadges(); renderMappingList();
        }
        return;
      }
      const acc = e.target.closest('[data-accept-sug]');
      if (acc) {
        if (!guardUnlocked('edit recipes')) return;
        const rec = ensureRecipe(acc.dataset.acceptSug);
        rec.ignored = false; rec.starter = false;
        rec.ingredients = [{ stockName: acc.dataset.sugStock, ml: Number(acc.dataset.sugMl) || 30 }];
        saveState(); updateTabBadges(); renderMappingList(); return;
      }
      const add = e.target.closest('[data-add-ing]');
      if (add) {
        if (!guardUnlocked('add cocktail ingredients')) return;
        const rec = ensureRecipe(add.dataset.addIng);
        rec.ignored = false; rec.ingredients.push({ stockName: '', ml: state.settings.sgl });
        saveState(); updateTabBadges(); renderMappingList(); return;
      }
      const rem = e.target.closest('[data-remove-ing]');
      if (rem) {
        if (!guardUnlocked('remove ingredients')) return;
        const rec = ensureRecipe(rem.dataset.removeIng);
        rec.ingredients.splice(parseInt(rem.dataset.ingIdx, 10), 1);
        saveState(); updateTabBadges(); renderMappingList(); return;
      }
      const ign = e.target.closest('[data-toggle-ignore]');
      if (ign) {
        if (!guardUnlocked('ignore/un-ignore items')) return;
        const rec = ensureRecipe(ign.dataset.toggleIgnore);
        rec.ignored = !rec.ignored;
        saveState(); updateTabBadges(); renderMappingList(); return;
      }
      const pour = e.target.closest('[data-pour]');
      if (pour) {
        if (!guardUnlocked('change pour sizes')) return;
        const row = pour.closest('.ing-row');
        const rec = ensureRecipe(row.dataset.salesKey);
        let idx = parseInt(row.dataset.ingIdx, 10);
        if (idx < 0) {
          rec.ignored = false;
          rec.ingredients.push({ stockName: '', ml: Number(pour.dataset.pour) });
        } else if (rec.ingredients[idx]) {
          rec.ingredients[idx].ml = Number(pour.dataset.pour);
        }
        rec.starter = false;
        saveState(); updateTabBadges(); renderMappingList();
      }
    });

    mlEl.addEventListener('change', (e) => {
      const row = e.target.closest('.ing-row'); if (!row) return;
      if (e.target.dataset.ingField !== 'ml') return;
      if (!guardUnlocked('change pour sizes')) { renderMappingList(); return; }
      const rec = ensureRecipe(row.dataset.salesKey);
      let idx = parseInt(row.dataset.ingIdx, 10);
      const val = Math.max(0, parseFloat(e.target.value) || 0);
      if (idx < 0) {
        rec.ignored = false;
        rec.ingredients.push({ stockName: '', ml: val });
      } else if (rec.ingredients[idx]) {
        rec.ingredients[idx].ml = val;
      }
      rec.starter = false;
      saveState(); updateTabBadges(); renderMappingList();
    });

    // Variance tab
    $('#variance-search').addEventListener('input', (e) => { state.ui.varSearch = e.target.value; debouncedVarRender(); });
    $('#variance-search').addEventListener('search', (e) => { debouncedVarRender.cancel(); state.ui.varSearch = e.target.value; renderVarianceReport(); });
    $('#opt-show-inactive-var').addEventListener('change', (e) => { state.ui.showInactiveVar = e.target.checked; renderVarianceReport(); });
    $('#variance-filters').addEventListener('click', (e) => {
      const pill = e.target.closest('[data-var-filter]'); if (!pill) return;
      state.ui.varFilter = pill.dataset.varFilter; renderVarianceReport();
    });

    $('#btn-fill-expected').addEventListener('click', () => {
      if (!state.lastReport) return;
      let filled = 0;
      for (const r of state.lastReport.rows) {
        if (r.status !== 'pending' || (r.totalQty <= 0 && r.salesUnits <= 0)) continue;
        state.closingCounts[r.key] = Number(Math.max(0, r.expectedClosingUnits).toFixed(2));
        delete state.closingBreakdown[r.key];
        filled++;
      }
      saveState(); renderVarianceReport();
      showToast(filled ? `Filled ${filled} blank items with expected closing.` : 'No blank active items left.');
    });

    const describeVarInput = (el) => {
      if (!el || !el.closest) return null;
      const rowEl = el.closest('tr[data-var-key]');
      if (!rowEl) return null;
      if (el.dataset.closingPart) return { key: rowEl.dataset.varKey, sel: `[data-closing-part="${el.dataset.closingPart}"]` };
      if (el.dataset.closingField) return { key: rowEl.dataset.varKey, sel: '[data-closing-field="1"]' };
      if (el.dataset.toutField) return { key: rowEl.dataset.varKey, sel: '[data-tout-field="1"]' };
      if (el.dataset.noteField) return { key: rowEl.dataset.varKey, sel: `[data-note-field="${el.dataset.noteField}"]` };
      return null;
    };

    let pendingVarFocus = null;
    $('#variance-table').addEventListener('keydown', (e) => {
      if (e.key !== 'Tab') return;
      const varTbl = $('#variance-table');
      const inputs = Array.from(varTbl.querySelectorAll('input[data-closing-part], input[data-closing-field], input[data-tout-field], input[data-note-field]'));
      const idx = inputs.indexOf(e.target);
      if (idx < 0) return;
      const nextIdx = e.shiftKey ? idx - 1 : idx + 1;
      pendingVarFocus = nextIdx >= 0 && nextIdx < inputs.length ? describeVarInput(inputs[nextIdx]) : null;
      // Clear if no change event fires (e.g. tabbing without editing)
      setTimeout(() => { pendingVarFocus = null; }, 120);
    });
    $('#variance-table').addEventListener('pointerdown', (e) => {
      const inp = e.target.closest('input[data-closing-part], input[data-closing-field], input[data-tout-field], input[data-note-field]');
      pendingVarFocus = inp ? describeVarInput(inp) : null;
      if (pendingVarFocus) setTimeout(() => { pendingVarFocus = null; }, 300);
    });

    const rerenderKeepingVarFocus = () => {
      const varTbl = $('#variance-table');
      const restore = pendingVarFocus || (varTbl && varTbl.contains(document.activeElement) ? describeVarInput(document.activeElement) : null);
      pendingVarFocus = null;
      renderVarianceReport();
      if (restore) {
        const rows = varTbl.querySelectorAll('tr[data-var-key]');
        for (const rEl of rows) {
          if (rEl.dataset.varKey === restore.key) {
            const target = rEl.querySelector(restore.sel);
            if (target && typeof target.focus === 'function') {
              target.focus();
            }
            break;
          }
        }
      }
    };

    $('#variance-table').addEventListener('change', (e) => {
      const tr = e.target.closest('tr[data-var-key]'); if (!tr) return;
      const key = tr.dataset.varKey;
      if (e.target.dataset.closingPart) {
        const item = state.stockItems.find((x) => x.key === key);
        if (!item) return;
        const part = e.target.dataset.closingPart;
        const prev = getSafeClosingSplit(item);
        const next = { ...prev };
        const raw = e.target.value.trim();
        if (raw === '') {
          next[part] = '';
        } else {
          const v = parseFloat(raw);
          if (!Number.isFinite(v) || v < 0) {
            showToast('Closing count cannot be negative.', true);
            next[part] = '';
          } else {
            next[part] = v;
          }
        }
        const computed = computeSplitClosingUnits(item, next);
        if (!computed) {
          delete state.closingBreakdown[key];
          delete state.closingCounts[key];
        } else {
          state.closingBreakdown[key] = next;
          state.closingCounts[key] = Number(computed.units.toFixed(4));
        }
        saveState(); rerenderKeepingVarFocus();
      } else if (e.target.dataset.closingField) {
        delete state.closingBreakdown[key];
        if (e.target.value.trim() === '') {
          delete state.closingCounts[key];
        } else {
          const v = parseFloat(e.target.value);
          if (Number.isFinite(v) && v >= 0) state.closingCounts[key] = v;
          else showToast('Closing count cannot be negative.', true);
        }
        saveState(); rerenderKeepingVarFocus();
      } else if (e.target.dataset.toutField) {
        const raw = e.target.value.trim();
        if (raw === '') {
          state.transferOuts[key] = 0;
        } else {
          const v = parseFloat(raw);
          if (Number.isFinite(v) && v >= 0) state.transferOuts[key] = v;
          else {
            state.transferOuts[key] = 0;
            showToast('Transfer Out cannot be negative.', true);
          }
        }
        saveState(); rerenderKeepingVarFocus();
      } else if (e.target.dataset.noteField) {
        if (!state.notes[key]) state.notes[key] = { justification: '', actionPlan: '' };
        state.notes[key][e.target.dataset.noteField] = e.target.value;
        saveState();
      }
    });

    $('#variance-table').addEventListener('click', (e) => {
      const sortBtn = e.target.closest('[data-var-sort]');
      if (sortBtn) {
        const col = sortBtn.dataset.varSort;
        if (state.ui.varSort && state.ui.varSort.col === col) {
          state.ui.varSort.dir = state.ui.varSort.dir === 'asc' ? 'desc' : 'asc';
        } else {
          state.ui.varSort = { col, dir: col === 'name' || col === 'variationValue' || col === 'variationQty' ? 'asc' : 'desc' };
        }
        closeColFilterPopover();
        renderVarianceReport();
        return;
      }
      const filtBtn = e.target.closest('[data-var-col-filter]');
      if (filtBtn) {
        e.stopPropagation();
        const col = filtBtn.dataset.varColFilter;
        if (activeFilterCol === col && !$('#col-filter-popover').classList.contains('hidden')) {
          closeColFilterPopover();
        } else {
          openColFilterPopover(col, filtBtn);
        }
        return;
      }
      if (e.target.closest('[data-clear-all-var-filters]')) {
        debouncedVarRender.cancel();
        state.ui.varColFilters = {};
        state.ui.varFilter = 'all';
        state.ui.varSearch = '';
        $('#variance-search').value = '';
        closeColFilterPopover();
        renderVarianceReport();
        return;
      }
      const btn = e.target.closest('[data-open-breakdown]');
      if (btn) openBreakdownModal(btn.dataset.openBreakdown);
    });

    // Close floating desktop filter popover when scrolling table
    const varScrollEl = $('#variance-scroll');
    if (varScrollEl) {
      varScrollEl.addEventListener('scroll', () => {
        if (activeFilterCol && window.innerWidth > 768) closeColFilterPopover();
      }, { passive: true });
    }

    // Toolbar Pick Items, Mobile Sort, Clear Filters
    $('#btn-pick-items').addEventListener('click', (e) => {
      e.stopPropagation();
      openColFilterPopover('name', e.currentTarget);
    });
    $('#mobile-var-sort').addEventListener('change', (e) => {
      const [col, dir] = e.target.value.split(':');
      state.ui.varSort = { col, dir: dir || 'asc' };
      renderVarianceReport();
    });
    $('#btn-clear-var-filters').addEventListener('click', () => {
      debouncedVarRender.cancel();
      state.ui.varColFilters = {};
      state.ui.varFilter = 'all';
      state.ui.varSearch = '';
      $('#variance-search').value = '';
      closeColFilterPopover();
      renderVarianceReport();
    });

    // Popover interactions
    const popEl = $('#col-filter-popover');
    const updatePopCount = () => {
      const cnt = $('#cfp-selected-count');
      if (!cnt) return;
      const all = popEl.querySelectorAll('#cfp-checklist input[type="checkbox"]');
      const visible = popEl.querySelectorAll('#cfp-checklist .cfp-check-item:not(.hidden)');
      const checked = popEl.querySelectorAll('#cfp-checklist input[type="checkbox"]:checked');
      if (visible.length !== all.length) {
        const visChecked = popEl.querySelectorAll('#cfp-checklist .cfp-check-item:not(.hidden) input[type="checkbox"]:checked');
        cnt.textContent = checked.length > visChecked.length
          ? `${checked.length} selected (${visChecked.length} shown)`
          : `${visChecked.length} of ${visible.length} shown`;
      } else {
        cnt.textContent = checked.length === all.length ? `All (${all.length})` : `${checked.length} of ${all.length}`;
      }
    };

    const applyColFilter = () => {
      if (!activeFilterCol) return;
      if (activeFilterCol === 'name') {
        const searchInp = $('#cfp-item-search');
        const hasSearch = !!(searchInp && searchInp.value.trim());
        const allItems = Array.from(popEl.querySelectorAll('#cfp-checklist .cfp-check-item'));
        const hiddenItems = allItems.filter((lbl) => lbl.classList.contains('hidden'));
        const allHiddenStillChecked = hiddenItems.length > 0 && hiddenItems.every((lbl) => {
          const cb = lbl.querySelector('input[type="checkbox"]');
          return cb && cb.checked;
        });
        // If user just typed a search & hit Apply/Enter with all hidden items still checked, filter to visible matches.
        // If user unchecked items (e.g. Clear all -> check Heineken -> search Corona -> check Corona), keep ALL checked items!
        const pool = (hasSearch && allHiddenStillChecked) ? allItems.filter((lbl) => !lbl.classList.contains('hidden')) : allItems;
        const checked = pool
          .map((lbl) => lbl.querySelector('input[type="checkbox"]'))
          .filter((cb) => cb && cb.checked)
          .map((cb) => cb.value);

        if (checked.length === 0) {
          showToast('Select at least 1 item, or click "Clear Filter" to show all.', true);
          return;
        }
        if (checked.length === allItems.length) {
          delete state.ui.varColFilters.name;
        } else {
          state.ui.varColFilters.name = { selectedKeys: new Set(checked) };
        }
      } else if (activeFilterCol === 'notes') {
        const modeEl = popEl.querySelector('[data-cfp-mode].active');
        const mode = modeEl ? modeEl.dataset.cfpMode : 'all';
        const text = ($('#cfp-text') ? $('#cfp-text').value : '').trim();
        if (mode === 'all' && !text) delete state.ui.varColFilters.notes;
        else state.ui.varColFilters.notes = { mode, text };
      } else {
        const modeEl = popEl.querySelector('[data-cfp-mode].active');
        const mode = modeEl ? modeEl.dataset.cfpMode : 'all';
        const min = $('#cfp-min') ? $('#cfp-min').value.trim() : '';
        const max = $('#cfp-max') ? $('#cfp-max').value.trim() : '';
        if (min !== '' && max !== '' && Number(min) > Number(max)) {
          showToast('Min cannot be greater than Max.', true);
          return;
        }
        if (mode === 'all' && min === '' && max === '') delete state.ui.varColFilters[activeFilterCol];
        else state.ui.varColFilters[activeFilterCol] = { mode, min, max };
      }
      closeColFilterPopover();
      renderVarianceReport();
    };

    popEl.addEventListener('input', (e) => {
      if (e.target.id === 'cfp-item-search') {
        const q = normKey(e.target.value);
        popEl.querySelectorAll('#cfp-checklist .cfp-check-item').forEach((lbl) => {
          lbl.classList.toggle('hidden', !!q && !lbl.dataset.hay.includes(q));
        });
        updatePopCount();
      } else if (e.target.id === 'cfp-min' || e.target.id === 'cfp-max') {
        // Avoid conflicting quick filter modes like "Blank" or "= 0" when user types a range
        const activeMode = popEl.querySelector('[data-cfp-mode].active');
        if (activeMode && ['blank', 'eq0', 'gt0', 'lt0'].includes(activeMode.dataset.cfpMode)) {
          popEl.querySelectorAll('[data-cfp-mode]').forEach((b) => b.classList.toggle('active', b.dataset.cfpMode === 'all'));
        }
      } else if (e.target.id === 'cfp-text' && e.target.value.trim()) {
        const activeMode = popEl.querySelector('[data-cfp-mode].active');
        if (activeMode && activeMode.dataset.cfpMode === 'empty') {
          popEl.querySelectorAll('[data-cfp-mode]').forEach((b) => b.classList.toggle('active', b.dataset.cfpMode === 'all'));
        }
      }
    });

    popEl.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && ['cfp-item-search', 'cfp-min', 'cfp-max', 'cfp-text'].includes(e.target.id)) {
        e.preventDefault();
        applyColFilter();
      }
    });

    popEl.addEventListener('change', (e) => {
      if (e.target.closest('#cfp-checklist')) updatePopCount();
    });

    popEl.addEventListener('click', (e) => {
      if (e.target.closest('[data-cfp-close]')) { closeColFilterPopover(); return; }
      const sortBtn = e.target.closest('[data-cfp-sort]');
      if (sortBtn && activeFilterCol) {
        state.ui.varSort = { col: activeFilterCol, dir: sortBtn.dataset.cfpSort };
        closeColFilterPopover();
        renderVarianceReport();
        return;
      }
      const modeBtn = e.target.closest('[data-cfp-mode]');
      if (modeBtn) {
        popEl.querySelectorAll('[data-cfp-mode]').forEach((b) => b.classList.toggle('active', b === modeBtn));
        // Clear conflicting min/max when picking Blank or = 0
        if (['blank', 'eq0'].includes(modeBtn.dataset.cfpMode)) {
          if ($('#cfp-min')) $('#cfp-min').value = '';
          if ($('#cfp-max')) $('#cfp-max').value = '';
        }
        if (modeBtn.dataset.cfpMode === 'empty' && $('#cfp-text')) $('#cfp-text').value = '';
        return;
      }
      if (e.target.closest('[data-cfp-select-all]')) {
        // Check ONLY currently visible (matching) items and uncheck hidden items!
        popEl.querySelectorAll('#cfp-checklist .cfp-check-item').forEach((lbl) => {
          const cb = lbl.querySelector('input[type="checkbox"]');
          if (cb) cb.checked = !lbl.classList.contains('hidden');
        });
        updatePopCount();
        return;
      }
      if (e.target.closest('[data-cfp-select-none]')) {
        // Always uncheck ALL items (visible + hidden) so picking 1-3 items is effortless!
        popEl.querySelectorAll('#cfp-checklist input[type="checkbox"]').forEach((cb) => { cb.checked = false; });
        updatePopCount();
        return;
      }
      if (e.target.closest('[data-cfp-clear]')) {
        if (activeFilterCol) delete state.ui.varColFilters[activeFilterCol];
        closeColFilterPopover();
        renderVarianceReport();
        return;
      }
      if (e.target.closest('[data-cfp-apply]')) {
        applyColFilter();
      }
    });

    document.addEventListener('click', (e) => {
      if (!activeFilterCol) return;
      if (e.target.closest('#col-filter-popover') || e.target.closest('[data-var-col-filter]') || e.target.closest('#btn-pick-items')) return;
      closeColFilterPopover();
    });

    // Recipe export/import + Closing upload + Report exports
    ['#btn-export-recipes-xlsx', '#btn-export-recipes-xlsx-2'].forEach((s) => $(s).addEventListener('click', exportRecipesExcel));
    $('#btn-export-recipes-csv').addEventListener('click', () => {
      if (downloadCSV(buildRecipeRows(), `7SB_Recipes_${new Date().toISOString().slice(0, 10)}.csv`)) {
        showToast('Exported CSV recipes.');
      }
    });
    ['#input-import-recipes', '#input-import-recipes-2'].forEach((s) => $(s).addEventListener('change', (e) => {
      if (!guardUnlocked('import recipes')) { e.target.value = ''; return; }
      if (e.target.files[0]) { importRecipesFile(e.target.files[0]); e.target.value = ''; }
    }));
    $('#input-physical-file').addEventListener('change', (e) => { if (e.target.files[0]) { handleClosingUpload(e.target.files[0]); e.target.value = ''; } });
    $('#btn-export-variance-xlsx').addEventListener('click', exportVarianceExcel);
    $('#btn-print-variance').addEventListener('click', () => window.print());
    $('#btn-export-variance-csv').addEventListener('click', () => {
      const rep = state.lastReport; if (!rep) { showToast('No data to export yet.', true); return; }
      const rows = rep.rows.filter((r) => r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0).map((r) => {
        const base = {
          Group: r.group, Type: r.typeLabel, Code: r.code, Description: r.name, Size: r.stockSizeLabel,
          'Ave. Price': r.cost, Opening: r.openingQty, 'Transfer In': r.transferInQty, 'Transfer Out': r.transferOutQty,
          Total: r.totalQty, Closing: r.closingQty ?? '', Consumption: r.consumptionQty ?? '',
          'Sales (Units)': Number(r.salesUnits.toFixed(2)), 'Var Qty': r.variationQty ?? '', 'Var Value': r.variationValue ?? '',
        };
        if (r.transferCheck) base['Trans Check Diff'] = Number(r.transferCheck.diff.toFixed(2));
        return base;
      });
      if (downloadCSV(rows, `7SB_Variance_${new Date().toISOString().slice(0, 10)}.csv`)) {
        showToast('CSV variance report exported.');
      }
    });

    $('#breakdown-modal').addEventListener('click', (e) => { if (e.target.hasAttribute('data-close-modal')) $('#breakdown-modal').classList.add('hidden'); });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        $('#breakdown-modal').classList.add('hidden');
        closeColFilterPopover();
        closeAllCombos(true);
      }
    });
    // Register offline PWA Service Worker only on https:// or localhost (never on file://)
    if (typeof navigator !== 'undefined' && 'serviceWorker' in navigator && typeof location !== 'undefined') {
      const isLocal = location.hostname === 'localhost' || location.hostname === '127.0.0.1';
      if (location.protocol === 'https:' || isLocal) {
        const regSW = () => navigator.serviceWorker.register('./sw.js').catch(() => { /* ignore registration error */ });
        if (document.readyState === 'complete') regSW();
        else window.addEventListener('load', regSW);
      }
    }
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})(typeof window !== 'undefined' ? window : globalThis);
