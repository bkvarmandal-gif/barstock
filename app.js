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

    s = s.replace(/\bAED\b|[$€£¥₹\s]/gi, '');
    if (s.includes(',')) {
      // Accept commas ONLY as strict thousands separators (e.g. 1,234 or 1,234.50).
      // Reject ambiguous decimal commas like "12,5" or malformed groups like "1234,56".
      if (!/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) {
        return null;
      }
      s = s.replace(/,/g, '');
    }
    if (!/^[+-]?\d*(\.\d+)?$/.test(s) || s === '' || s === '+' || s === '-') {
      return null;
    }

    let n = Number(s);
    if (!Number.isFinite(n)) return null;
    const out = isNeg ? -Math.abs(n) : n;
    return out === 0 ? 0 : out;
  }

  function isRejectedNumber(val) {
    if (val === null || val === undefined) return false;
    if (typeof val === 'number') return !Number.isFinite(val);
    if (typeof val === 'boolean') return true;
    const s = String(val).trim();
    if (!s || s === '-') return false;
    return parseNumber(val) === null;
  }

  function roundExport(val) {
    const n = Number(val);
    return Number.isFinite(n) ? Number(n.toFixed(6)) : 0;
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

    if (qtyCol < 0) return { items: [], skippedSubtotals: 0, rejectedRows: [] };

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
    const rejectedRows = [];

    for (let r = idx + 1; r < matrix.length; r++) {
      const row = matrix[r];
      if (!row || !row[nameCol]) continue;
      const name = cleanLabel(row[nameCol]);
      if (!name || /^\*+$/.test(name)) continue;

      const lower = name.toLowerCase();
      const rawQty = row[qtyCol];
      const qtyParsed = parseNumber(rawQty);
      const qty = qtyParsed || 0;
      const pctMajor = pctMajorCol >= 0 ? cleanLabel(row[pctMajorCol]) : '';
      const pctFamily = pctFamilyCol >= 0 ? cleanLabel(row[pctFamilyCol]) : '';
      const rawSales = salesCol >= 0 ? row[salesCol] : '';
      const netSales = salesCol >= 0 ? (parseNumber(rawSales) || 0) : 0;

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

      if (isRejectedNumber(rawQty)) {
        rejectedRows.push({ rowLabel: name, field: 'Quantity Sold', value: cleanLabel(rawQty) });
        continue;
      }
      if (salesCol >= 0 && isRejectedNumber(rawSales)) {
        rejectedRows.push({ rowLabel: name, field: 'Net Sales', value: cleanLabel(rawSales) });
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

    return { items, skippedSubtotals, rejectedRows };
  }

  function detectPourSize(salesName, stockItem, std = {}) {
    const s = String(salesName || '').toLowerCase();
    const sgl = Number(std.sgl) || 30;
    const dbl = Number(std.dbl) || 60;
    const wine = Number(std.wine) || 150;
    const pint = Number(std.pint) || 540;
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
    const pint = Number(std.pint) || 540;
    const hp = Number(std.hp) || 284;

    const get = (code, hints) => findStockByCodeOrText(stockItems, code, hints);

    // Direct 1-to-1 rules: [regex on POS name, productCode, textHints, mode]
    const DIRECT_RULES = [
      // Draught Beers (540ml pint / half pint)
      [/^(heineken pint|hh heineken)$/i, '1001000185', ['heineken beer keg 20'], 'pint'],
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
      [/^(heineken btl|heineken btl \(z\))$/i, 'BEER', ['heineken beer btl 330ml'], 'each'],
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
        ignoredOtherOutletCount: 0,
        uniqueCodes: 0,
        totalApprovedQty: 0,
        byCode: Object.create(null),
        byName: Object.create(null),
        allApprovedLines: [],
        allPendingLines: [],
        rejectedRows: [],
      };
    }

    const hintEsc = String(targetOutletHint || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const outletRe = hintEsc ? new RegExp(`\\b${hintEsc}\\b|7'?s\\s*sport\\s*bar|\\b7sb\\b`, 'i') : /7'?s\s*sport\s*bar|\b7sb\b/i;

    const byCode = Object.create(null);
    const byName = Object.create(null);
    const allApprovedLines = [];
    const allPendingLines = [];
    const rejectedRows = [];

    const ensureBucket = (map, key) => {
      if (!map[key]) {
        map[key] = { transferIn: 0, transferOut: 0, pendingQty: 0, lines: [], pendingLines: [], _names: new Set(), distinctNameCount: 0 };
      }
      return map[key];
    };

    let approvedCount = 0;
    let approvedOutCount = 0;
    let pendingCount = 0;
    let ignoredOtherOutletCount = 0;
    let totalApprovedQty = 0;

    for (const row of tbl.rows) {
      const code = codeCol ? cleanLabel(row[codeCol]).toUpperCase() : '';
      const desc = descCol ? cleanLabel(row[descCol]) : '';
      if (!code && !desc) continue;
      if (/^(grand\s*)?total$/i.test(code) || /^(grand\s*)?total$/i.test(desc)) continue;

      const rowLabel = code ? `${code} ${desc}`.trim() : desc;
      const status = statusCol ? cleanLabel(row[statusCol]) : '';
      const statusLow = status.toLowerCase();
      const rawReqQty = reqQtyCol ? row[reqQtyCol] : '';
      const rawTransQty = transQtyCol ? row[transQtyCol] : '';
      const rawUnitCost = unitCostCol ? row[unitCostCol] : '';
      if (reqQtyCol && isRejectedNumber(rawReqQty)) {
        rejectedRows.push({ rowLabel, field: 'Request Qty', value: cleanLabel(rawReqQty) });
      }
      if (transQtyCol && isRejectedNumber(rawTransQty)) {
        rejectedRows.push({ rowLabel, field: 'Transfer Qty', value: cleanLabel(rawTransQty) });
        continue;
      }
      if (unitCostCol && isRejectedNumber(rawUnitCost)) {
        rejectedRows.push({ rowLabel, field: 'Unit Cost', value: cleanLabel(rawUnitCost) });
      }
      const reqQty = reqQtyCol ? (parseNumber(rawReqQty) || 0) : 0;
      const transferQty = transQtyCol ? (parseNumber(rawTransQty) || 0) : 0;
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
      let direction = 'in';
      if (fromCol && toCol) {
        if (toMatches && !fromMatches) direction = 'in';
        else if (fromMatches && !toMatches) direction = 'out';
        else {
          // Neither outlet is 7SB (or internal same-outlet transfer)
          ignoredOtherOutletCount++;
          continue;
        }
      } else if (toCol && !fromCol) {
        if (toMatches) direction = 'in';
        else {
          ignoredOtherOutletCount++;
          continue;
        }
      } else if (fromCol && !toCol) {
        if (fromMatches) direction = 'out';
        else {
          ignoredOtherOutletCount++;
          continue;
        }
      }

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
        unitCost: unitCostCol ? (parseNumber(rawUnitCost) || 0) : 0,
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
          if (nameKey) {
            b._names.add(nameKey);
            b.distinctNameCount = b._names.size;
          }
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

    const allDates = [...allApprovedLines, ...allPendingLines]
      .map((l) => parseDateRangeText(l.transferDate || l.requestDate || '').start)
      .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d))
      .sort();
    const minDate = allDates.length ? allDates[0] : '';
    const maxDate = allDates.length ? allDates[allDates.length - 1] : '';
    const dateRange = minDate && maxDate ? `${minDate} to ${maxDate}` : '';

    return {
      headerRow: headerRowNum,
      approvedCount,
      approvedOutCount,
      pendingCount,
      ignoredOtherOutletCount,
      uniqueCodes: Object.keys(byCode).length,
      totalApprovedQty,
      minDate,
      maxDate,
      dateRange,
      byCode,
      byName,
      allApprovedLines,
      allPendingLines,
      rejectedRows,
    };
  }

  function matchTransferEntry(stockItem, transferData) {
    if (!transferData || !stockItem) return null;
    const code = stockItem.code ? cleanLabel(stockItem.code).toUpperCase() : '';
    const key = stockItem.key || normKey(stockItem.name);
    const codeBucket = (code && transferData.byCode) ? transferData.byCode[code] : null;
    const isSharedCode = !!(codeBucket && codeBucket.distinctNameCount > 1);
    // Avoid merging transfers across different products that share a generic code (e.g. "BEER")
    if (isSharedCode) {
      if (key && transferData.byName && transferData.byName[key]) {
        return { ...transferData.byName[key], matchedBy: 'name' };
      }
      return null;
    }
    if (codeBucket) {
      return { ...codeBucket, matchedBy: 'code' };
    }
    if (key && transferData.byName && transferData.byName[key]) {
      return { ...transferData.byName[key], matchedBy: 'name' };
    }
    return null;
  }

  function convertStockQtyToContainers(qty, stockUnit, item) {
    const val = Number(qty) || 0;
    if (!item || item.type === 'each' || item.type === 'unit') return val;
    const sizeMl = Number(item.sizeMl) > 0 ? Number(item.sizeMl) : 0;
    if (!sizeMl) return val;
    if (stockUnit === 'ml') return val / sizeMl;
    if (stockUnit === 'l') return (val * 1000) / sizeMl;
    return val;
  }

  /* =========================================================================
     7SB Variance Engine (exact sign convention matching 7SB-July 2026!)
       Total         = Opening + Transfer In - Transfer Out
       Consumption   = Total - Closing (Physical Count)
       Sales (units) = Total Sold (ml or units) / Container Size (ml or 1)
       Variation Qty = Sales - Consumption   (negative = SHORTAGE, positive = OVERAGE)
       Variation Val = Variation Qty * Ave. Price
     ========================================================================= */

  function computeVarianceReport(stockItems, salesItems, recipes, closingCounts, transferOuts = {}, toleranceUnits = 0.05, transferData = null, transferMode = 'check') {
    const stockByKey = new Map();
    const soldRawByKey = new Map(); // ml for bottle/keg, units for each/unit
    const breakdownByKey = new Map();

    for (const s of stockItems) {
      stockByKey.set(s.key, s);
      soldRawByKey.set(s.key, 0);
      breakdownByKey.set(s.key, []);
    }

    const unmappedSales = [];
    const incompleteRecipes = [];
    let mappedSalesCount = 0;
    let ignoredSalesCount = 0;
    let cocktailCount = 0;

    for (const sale of salesItems) {
      const rec = recipes[sale.key];
      if (rec && rec.ignored) { ignoredSalesCount++; continue; }

      const activeIngs = rec && Array.isArray(rec.ingredients)
        ? rec.ingredients.filter((ing) => ing.stockName && (Number(ing.ml) || 0) > 0)
        : [];
      const validIngs = activeIngs.filter((ing) => stockByKey.has(normKey(ing.stockName)));
      const missingIngs = activeIngs.filter((ing) => !stockByKey.has(normKey(ing.stockName)));

      if (missingIngs.length > 0) {
        incompleteRecipes.push({
          salesName: sale.name,
          salesKey: sale.key,
          qty: sale.qty,
          category: sale.category || '',
          missingIngredients: missingIngs.map((i) => i.stockName),
          validIngredients: validIngs.map((i) => i.stockName),
        });
      }

      if (!validIngs.length) {
        unmappedSales.push(sale);
        continue;
      }

      // Only count as fully mapped when no recipe ingredient is missing from current stock
      if (missingIngs.length === 0) {
        mappedSalesCount++;
      }
      const isCocktail = activeIngs.length > 1;
      if (isCocktail && missingIngs.length === 0) cocktailCount++;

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
          isIncomplete: missingIngs.length > 0,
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

    const useOverride = !!(transferData && transferMode === 'override');

    const rows = stockItems.map((item) => {
      const isUnitBased = item.type === 'each' || item.type === 'unit';
      const divisor = isUnitBased ? 1 : item.sizeMl;

      const openingQty = convertStockQtyToContainers(item.openingQty, item.stockUnit, item);
      const entry = transferData ? matchTransferEntry(item, transferData) : null;
      const reportInQty = entry ? entry.transferIn : 0;
      const reportOutQty = entry ? entry.transferOut : 0;

      const rawManualOut = transferOuts[item.key];
      const hasManualOut = rawManualOut !== undefined && rawManualOut !== null && rawManualOut !== '' && parseNumber(rawManualOut) !== null;
      const manualOutQty = hasManualOut ? parseNumber(rawManualOut) : 0;

      const baseTransferInQty = convertStockQtyToContainers(item.transferInQty, item.stockUnit, item);
      const transferInQty = useOverride ? reportInQty : baseTransferInQty;
      // In override mode, apply report Transfer Out unless the user manually entered an override (avoid double-counting)
      const transferOutSource = useOverride ? (hasManualOut ? 'manual' : (reportOutQty > 0 ? 'report' : 'none')) : (hasManualOut ? 'manual' : 'none');
      const transferOutQty = useOverride ? (hasManualOut ? manualOutQty : reportOutQty) : manualOutQty;
      const totalQty = openingQty + transferInQty - transferOutQty;

      let transferCheck = null;
      if (transferData) {
        const stockCalcIn = item.stockTransferInQty !== undefined ? item.stockTransferInQty : item.transferInQty;
        const reportIn = reportInQty;
        const reportOut = reportOutQty;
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

      const isActive = totalQty > 0 || salesUnits > 0 || (closingQty || 0) > 0;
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
      } else if (isActive) {
        pendingCount++;
      }

      return {
        ...item,
        isActive,
        isUnitBased,
        divisor,
        openingQty,
        transferInQty,
        transferOutQty,
        transferOutSource,
        manualOutQty: hasManualOut ? manualOutQty : null,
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

    const soldOverAvailCount = rows.filter((r) => r.salesUnits > r.totalQty + 0.0001).length;
    return {
      rows,
      unmappedSales,
      incompleteRecipes,
      summary: {
        stockCount: rows.length,
        activeCount: rows.filter((r) => r.isActive).length,
        mappedSalesCount,
        ignoredSalesCount,
        unmappedSalesCount: unmappedSales.length,
        incompleteRecipeCount: incompleteRecipes.length,
        cocktailCount,
        totalVarianceValue,
        shortageValue,
        overageValue,
        shortageCount,
        overageCount,
        exactCount,
        pendingCount,
        zeroStockSoldCount,
        soldOverAvailCount,
        transferLoaded: !!transferData,
        transferMatchedCount,
        transferMismatchCount,
        transferPendingItemCount,
        transferPendingLineCount: transferData ? transferData.pendingCount : 0,
        transferIgnoredOutletCount: transferData ? (transferData.ignoredOtherOutletCount || 0) : 0,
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

  function parseDateRangeText(text) {
    const s = String(text || '').trim();
    if (!s) return { start: '', end: '', label: '' };
    const toIso = (y, m, d) => {
      const yy = Number(y), mm = Number(m), dd = Number(d);
      if (!(yy >= 2000 && yy <= 2100 && mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31)) return '';
      return `${String(yy).padStart(4, '0')}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
    };
    const found = [];
    // YYYY/MM/DD or YYYY-MM-DD
    for (const m of s.matchAll(/\b(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})\b/g)) {
      const iso = toIso(m[1], m[2], m[3]);
      if (iso) found.push(iso);
    }
    // MM/DD/YYYY (Micros Sales Mix default format: "11/28/2026 - 12/31/2026")
    if (!found.length) {
      for (const m of s.matchAll(/\b(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})\b/g)) {
        const iso = toIso(m[3], m[1], m[2]);
        if (iso) found.push(iso);
      }
    }
    if (!found.length) return { start: '', end: '', label: s };
    found.sort();
    return { start: found[0], end: found[found.length - 1], label: s };
  }

  function extractKegBrand(name) {
    let b = cleanLabel(name).toUpperCase();
    b = b.replace(/^IMPORT\s+/, '').replace(/^BEER\s+/, '');
    b = b.replace(/\b(BEER|KEGS?|DRAUGHT|DRAFT|BARREL|CASK|1X\d+\s*(?:LTR|L))\b/g, ' ');
    b = b.replace(/\b\d+(?:\.\d+)?\s*(?:LTR|LT|L|ML|CL)\b/g, ' ');
    b = b.replace(/\([^)]*\)/g, ' ').replace(/\b\d{5,}\b/g, ' ');
    b = b.replace(/\s+/g, ' ').trim();
    return b.split(' ').map((w) => w.charAt(0) + w.slice(1).toLowerCase()).join(' ') || 'Keg';
  }

  function computeKegBrandTotals(rows = []) {
    const groups = new Map();
    for (const r of rows || []) {
      if (!r || r.type !== 'keg') continue;
      if (!r.isActive && !(r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0)) continue;
      const brand = extractKegBrand(r.name);
      const bKey = normKey(brand);
      if (!groups.has(bKey)) groups.set(bKey, { brand, items: [] });
      groups.get(bKey).items.push(r);
    }
    const out = [];
    for (const g of groups.values()) {
      const distinctSizes = new Set(g.items.map((x) => Number(x.sizeMl) || 0));
      if (g.items.length < 2 || distinctSizes.size < 2) continue;
      let openingL = 0, transferInL = 0, transferOutL = 0, totalL = 0, salesL = 0;
      let closingL = 0, consumptionL = 0, varL = 0, varValue = 0;
      let countedAll = true;
      for (const r of g.items) {
        const litersPerKeg = (Number(r.sizeMl) || 20000) / 1000;
        openingL += (r.openingQty || 0) * litersPerKeg;
        transferInL += (r.transferInQty || 0) * litersPerKeg;
        transferOutL += (r.transferOutQty || 0) * litersPerKeg;
        totalL += (r.totalQty || 0) * litersPerKeg;
        salesL += (r.salesUnits || 0) * litersPerKeg;
        if (r.closingQty !== null && r.closingQty !== undefined) {
          closingL += r.closingQty * litersPerKeg;
          consumptionL += (r.consumptionQty || 0) * litersPerKeg;
          varL += (r.variationQty || 0) * litersPerKeg;
          varValue += (r.variationValue || 0);
        } else {
          countedAll = false;
        }
      }
      out.push({
        brand: g.brand,
        kegSizes: Array.from(distinctSizes).sort((a, b) => a - b).map((ml) => `${ml / 1000}L`),
        itemCount: g.items.length,
        openingL, transferInL, transferOutL, totalL, salesL,
        closingL: countedAll ? closingL : null,
        consumptionL: countedAll ? consumptionL : null,
        varL: countedAll ? varL : null,
        varValue: countedAll ? varValue : null,
        countedAll,
        pendingItems: g.items.filter((x) => x.closingQty === null || x.closingQty === undefined).length,
      });
    }
    return out.sort((a, b) => a.brand.localeCompare(b.brand));
  }

  function computeTrustChecks(rep, opts = {}) {
    const sum = (rep && rep.summary) || {};
    const rows = (rep && rep.rows) || [];
    const recipes = opts.recipes || {};
    const activeSales = Array.isArray(opts.salesItems) ? opts.salesItems : [];
    const activeSalesKeys = new Set(activeSales.map((s) => s.key || normKey(s.name)));
    const todayIso = opts.todayIso || (() => {
      const d = new Date();
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    })();

    const soldOverRows = rows.filter((r) => r.salesUnits > r.totalQty + 0.0001);
    const unverifiedKeys = Object.entries(recipes)
      .filter(([k, r]) => r && !r.ignored && r.starter && (!activeSalesKeys.size || activeSalesKeys.has(k)))
      .map(([, r]) => r.salesName || '');
    const incompleteCount = sum.incompleteRecipeCount || 0;
    const unmappedCount = sum.unmappedSalesCount || 0;
    const pendingCount = sum.pendingCount || 0;
    const trfMismatchCount = sum.transferMismatchCount || 0;
    const trfPendingLines = sum.transferPendingLineCount || 0;

    // Period comparison & unfinished-period detection
    const salesRange = parseDateRangeText(opts.salesPeriodLabel || opts.periodLabel || '');
    const trfMin = (opts.transfers && opts.transfers.minDate) || '';
    const trfMax = (opts.transfers && opts.transfers.maxDate) || '';
    const periodIssues = [];
    if (salesRange.end && salesRange.end > todayIso) {
      periodIssues.push(`Sales report period ends ${salesRange.end} (after today ${todayIso} — month not finished)`);
    }
    if (salesRange.start && salesRange.end && salesRange.start.slice(0, 7) !== salesRange.end.slice(0, 7)) {
      periodIssues.push(`Sales report spans multiple months (${salesRange.start} to ${salesRange.end})`);
    }
    if (opts.transfers && trfMin && trfMax) {
      if (salesRange.start && trfMin < salesRange.start) periodIssues.push(`Transfer date ${trfMin} starts before Sales start (${salesRange.start})`);
      if (salesRange.end && trfMax > salesRange.end) periodIssues.push(`Transfer date ${trfMax} ends after Sales end (${salesRange.end})`);
      if (salesRange.end && trfMax < salesRange.end) {
        periodIssues.push(`Transfer report ends ${trfMax} vs Sales period end ${salesRange.end} (dates differ)`);
      }
      if (trfMax > todayIso) {
        periodIssues.push(`Transfer report ends ${trfMax} (after today ${todayIso})`);
      }
    }
    const items = [
      {
        id: 'soldOverAvail',
        label: 'Sold more than available',
        ok: soldOverRows.length === 0,
        count: soldOverRows.length,
        detail: soldOverRows.length
          ? `${soldOverRows.length} item${soldOverRows.length === 1 ? '' : 's'} (e.g. ${soldOverRows.slice(0, 3).map((r) => r.name.slice(0, 28)).join(', ')})`
          : 'All sales fit within available stock',
        action: soldOverRows.length ? 'zeroStock' : '',
      },
      {
        id: 'unmappedSales',
        label: 'Unmapped POS sales',
        ok: unmappedCount === 0,
        count: unmappedCount,
        detail: unmappedCount ? `${unmappedCount} POS item${unmappedCount === 1 ? '' : 's'} not linked to stock yet` : 'All active POS items mapped or ignored',
        action: unmappedCount ? 'tab-map-unmapped' : '',
      },
      {
        id: 'blankClosing',
        label: 'Blank closing counts (active)',
        ok: pendingCount === 0,
        count: pendingCount,
        detail: pendingCount ? `${pendingCount} active product${pendingCount === 1 ? '' : 's'} still missing a closing count` : 'All active products counted',
        action: pendingCount ? 'filter-pending' : '',
      },
      {
        id: 'unverifiedRecipes',
        label: 'Unverified / incomplete recipes',
        ok: unverifiedKeys.length === 0 && incompleteCount === 0,
        count: unverifiedKeys.length + incompleteCount,
        detail: (unverifiedKeys.length || incompleteCount)
          ? `${unverifiedKeys.length} marked "Verify ml"${incompleteCount ? ` · ${incompleteCount} incomplete` : ''}`
          : 'All active recipes verified & complete',
        action: (unverifiedKeys.length || incompleteCount) ? 'tab-map-all' : '',
      },
      {
        id: 'transferMismatch',
        label: 'Transfer mismatches',
        ok: trfMismatchCount === 0,
        count: trfMismatchCount,
        detail: !sum.transferLoaded
          ? 'No transfer report uploaded (optional)'
          : trfMismatchCount
            ? `${trfMismatchCount} mismatch${trfMismatchCount === 1 ? '' : 'es'}${trfPendingLines ? ` · ${trfPendingLines} pending req ignored` : ''}`
            : `All transfers match${trfPendingLines ? ` (${trfPendingLines} pending req ignored)` : ''}`,
        action: trfMismatchCount ? 'filter-transMismatch' : '',
      },
      {
        id: 'periodCheck',
        label: 'Report periods match & finished',
        ok: periodIssues.length === 0,
        count: periodIssues.length,
        detail: periodIssues.length ? periodIssues.join(' · ') : (salesRange.label || opts.periodLabel || 'No period mismatch detected'),
        action: '',
      },
    ];
    const failing = items.filter((x) => !x.ok);
    return {
      isProvisional: failing.length > 0,
      failingCount: failing.length,
      items,
      salesRange,
      transferRange: trfMin && trfMax ? { start: trfMin, end: trfMax } : null,
    };
  }

  function buildVarianceExportData(rep, notesMap = {}, period = '', estimatedCounts = {}, opts = {}) {
    const safePeriod = period || new Date().toISOString().slice(0, 7);
    const activeRows = (rep && Array.isArray(rep.rows) ? rep.rows : [])
      .filter((r) => r.totalQty > 0 || r.salesUnits > 0 || (r.closingQty || 0) > 0);
    const estMap = estimatedCounts && typeof estimatedCounts === 'object' ? estimatedCounts : {};
    const titleSuffix = opts && opts.isProvisional ? ' [PROVISIONAL]' : '';

    const aoa = [
      [`Inventory Variance Report - 7SB ${safePeriod}${titleSuffix}`],
      ['Group', 'Type', 'Product', 'Product Description', 'Stock Size', 'Ave. Price', 'Opening Lvl. Qty', 'Transfer In Qty', 'Transfer Out Qty', 'Total', 'Closing Lvl. Qty', 'Consumption Qty', 'Sales Qty (ml/ea)', 'Sales', 'Variation Qty', 'Variation Value', 'Justification', 'Action Plan', 'Closing Status'],
    ];

    for (const r of activeRows) {
      const note = (notesMap && notesMap[r.key]) || { justification: '', actionPlan: '' };
      const isEst = r.closingQty !== null && !!estMap[r.key];
      aoa.push([
        r.group, r.typeLabel, r.code, r.name, r.stockSizeLabel,
        roundExport(r.cost),
        roundExport(r.openingQty),
        roundExport(r.transferInQty),
        roundExport(r.transferOutQty),
        null, // J formula
        r.closingQty !== null ? roundExport(r.closingQty) : '',
        null, // L formula
        roundExport(r.soldRaw),
        null, // N formula (exact ml/sizeMl, ZERO rounding bug!)
        null, // O formula
        null, // P formula
        note.justification || '',
        note.actionPlan || '',
        isEst ? 'Estimated' : '',
      ]);
    }
    const lastRow = 2 + activeRows.length;
    aoa.push(['', '', '', '', '', '', '', '', '', '', '', '', '', '', 'TOTAL', null, '', '', '']);

    const formulas = {};
    const numFormats = {};
    for (let i = 0; i < activeRows.length; i++) {
      const r = activeRows[i];
      const excelRow = 3 + i;
      const safeDiv = r.divisor > 0 ? r.divisor : 1;
      numFormats[`F${excelRow}`] = '0.00';
      numFormats[`G${excelRow}`] = '0.00';
      numFormats[`H${excelRow}`] = '0.00';
      numFormats[`I${excelRow}`] = '0.00';
      if (r.closingQty !== null) numFormats[`K${excelRow}`] = '0.00';
      numFormats[`M${excelRow}`] = '0.00';

      formulas[`J${excelRow}`] = { t: 'n', f: `G${excelRow}+H${excelRow}-I${excelRow}`, z: '0.00' };
      formulas[`L${excelRow}`] = { t: 'n', f: `IF(K${excelRow}="","",J${excelRow}-K${excelRow})`, z: '0.00' };
      formulas[`N${excelRow}`] = { t: 'n', f: `M${excelRow}/${safeDiv}`, z: '0.00' };
      formulas[`O${excelRow}`] = { t: 'n', f: `IF(L${excelRow}="","",N${excelRow}-L${excelRow})`, z: '0.00' };
      formulas[`P${excelRow}`] = { t: 'n', f: `IF(O${excelRow}="","",O${excelRow}*F${excelRow})`, z: '0.00' };
    }
    formulas[`P${lastRow + 1}`] = activeRows.length > 0
      ? { t: 'n', f: `SUM(P3:P${lastRow})`, z: '0.00' }
      : { t: 'n', v: 0, z: '0.00' };

    const incompleteRows = (rep && Array.isArray(rep.incompleteRecipes) ? rep.incompleteRecipes : []).map((inc) => ({
      'POS Sales Item': inc.salesName,
      'Qty Sold': inc.qty,
      Category: inc.category || '',
      Status: 'Incomplete recipe',
      'Missing Ingredient(s)': inc.missingIngredients.join(', '),
      'Matched Ingredient(s)': inc.validIngredients.join(', '),
    }));

    const safePeriodName = safePeriod.replace(/[^A-Za-z0-9 -]/g, '').trim().slice(0, 25) || 'Report';
    return {
      activeRows,
      aoa,
      lastRow,
      merges: [{ s: { r: 0, c: 0 }, e: { r: 0, c: 18 } }],
      autofilter: { ref: `A2:S${lastRow}` },
      formulas,
      numFormats,
      incompleteRows,
      sheetName: `7SB-${safePeriodName}`,
      period: safePeriod,
    };
  }

  /* =========================================================================
     Monthly History, Carry-Over Matching, Migration & Trends (Pure Core)
     ========================================================================= */

  function deepClone(obj) {
    if (obj === null || obj === undefined || typeof obj !== 'object') return obj;
    return JSON.parse(JSON.stringify(obj));
  }

  function isValidMonthId(id) {
    return /^\d{4}-(0[1-9]|1[0-2])$/.test(String(id || '').trim());
  }

  function nextMonthId(id) {
    const m = /^(\d{4})-(0[1-9]|1[0-2])$/.exec(String(id || '').trim());
    if (!m) {
      const now = new Date();
      return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
    }
    let yr = parseInt(m[1], 10);
    let mo = parseInt(m[2], 10) + 1;
    if (mo > 12) { mo = 1; yr++; }
    return `${yr}-${String(mo).padStart(2, '0')}`;
  }

  function detectMonthIdFromPeriod(periodStr) {
    const s = cleanLabel(periodStr || '');
    if (!s) return '';
    // Direct YYYY-MM
    const iso = s.match(/(\d{4})-(0[1-9]|1[0-2])/);
    if (iso) return `${iso[1]}-${iso[2]}`;
    // Date range like "10/29/2026 - 11/30/2026" -> use end date
    const slashMatches = Array.from(s.matchAll(/\b(0?[1-9]|1[0-2])\/(0?[1-9]|[12]\d|3[01])\/(\d{4})\b/g));
    if (slashMatches.length) {
      const last = slashMatches[slashMatches.length - 1];
      return `${last[3]}-${String(parseInt(last[1], 10)).padStart(2, '0')}`;
    }
    // Month name + year like "July 2026" or "Nov 2026"
    const MONTHS = {
      jan: '01', january: '01', feb: '02', february: '02', mar: '03', march: '03',
      apr: '04', april: '04', may: '05', jun: '06', june: '06', jul: '07', july: '07',
      aug: '08', august: '08', sep: '09', sept: '09', september: '09',
      oct: '10', october: '10', nov: '11', november: '11', dec: '12', december: '12',
    };
    const named = s.toLowerCase().match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b[^0-9]*(\d{4})/);
    if (named && MONTHS[named[1]]) {
      return `${named[2]}-${MONTHS[named[1]]}`;
    }
    return '';
  }

  function createEmptyMonthRecord(monthId, opts = {}) {
    const now = new Date().toISOString();
    const openingMode = opts.openingMode === 'continue' ? 'continue' : 'fresh';
    return {
      monthId,
      periodLabel: opts.periodLabel || monthId,
      status: opts.status === 'closed' ? 'closed' : 'open',
      openingMode,
      sourceMonthId: opts.sourceMonthId || '',
      carryResolved: openingMode !== 'continue',
      carryIssues: [],
      carryDecisions: {},
      carryComparison: null,
      uploadsMeta: { stock: null, sales: null, transfers: null },
      stockItems: [],
      salesItems: [],
      transfers: null,
      transferMode: opts.transferMode === 'override' ? 'override' : 'check',
      closingCounts: {},
      closingBreakdown: {},
      estimatedCounts: {},
      transferOuts: {},
      notes: {},
      stockMeta: opts.stockMeta ? deepClone(opts.stockMeta) : {},
      recipesUsed: opts.recipesUsed ? deepClone(opts.recipesUsed) : {},
      settingsSnapshot: opts.settingsSnapshot ? deepClone(opts.settingsSnapshot) : {},
      report: null,
      laterOutOfDateWarn: false,
      createdAt: now,
      updatedAt: now,
      closedAt: '',
    };
  }

  function migrateLegacyState(legacyPayload, fallbackMonthId = '') {
    if (!legacyPayload || typeof legacyPayload !== 'object' || Array.isArray(legacyPayload)) {
      return { monthId: '', monthRecord: null, globalMeta: null };
    }
    // Clone first so the original legacy payload is never mutated
    const p = deepClone(legacyPayload);
    const unsafe = new Set(['__proto__', 'constructor', 'prototype']);
    const cleanObj = (o) => {
      const out = {};
      if (!o || typeof o !== 'object' || Array.isArray(o)) return out;
      for (const k of Object.keys(o)) {
        if (!unsafe.has(k)) out[k] = o[k];
      }
      return out;
    };

    const recipes = cleanObj(p.recipes);
    const stockMeta = cleanObj(p.stockMeta);
    const closingCounts = cleanObj(p.closingCounts);
    const closingBreakdown = cleanObj(p.closingBreakdown);
    const estimatedCounts = cleanObj(p.estimatedCounts);
    const transferOuts = cleanObj(p.transferOuts);
    const notes = cleanObj(p.notes);
    const defaultSettings = {
      periodLabel: '',
      currency: 'AED',
      defaultBottleMl: 750,
      toleranceUnits: 0.05,
      sgl: 30,
      dbl: 60,
      wine: 150,
      pint: 540,
      hp: 284,
      incAlcohol: true,
      incZeroAlc: true,
      incNonAlc: false,
      incTobacco: true,
      incMixers: false,
      transferMode: 'check',
    };
    const settings = { ...defaultSettings, ...cleanObj(p.settings) };
    const locked = typeof p.locked === 'boolean' ? p.locked : Object.keys(recipes).length > 0;

    const hasMonthly = Object.keys(closingCounts).length > 0
      || Object.keys(closingBreakdown).length > 0
      || Object.keys(transferOuts).length > 0
      || Object.keys(notes).length > 0
      || !!cleanLabel(p.dataPeriod || '')
      || !!cleanLabel(settings.periodLabel || '');

    let monthId = '';
    let monthRecord = null;
    if (hasMonthly) {
      monthId = detectMonthIdFromPeriod(p.dataPeriod || '')
        || detectMonthIdFromPeriod(settings.periodLabel || '')
        || (isValidMonthId(fallbackMonthId) ? fallbackMonthId : '');
      if (!isValidMonthId(monthId)) {
        const now = new Date();
        monthId = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
      }
      monthRecord = createEmptyMonthRecord(monthId, {
        periodLabel: settings.periodLabel || p.dataPeriod || monthId,
        openingMode: 'fresh',
        transferMode: settings.transferMode,
        stockMeta,
        recipesUsed: recipes,
        settingsSnapshot: settings,
      });
      monthRecord.closingCounts = closingCounts;
      monthRecord.closingBreakdown = closingBreakdown;
      monthRecord.estimatedCounts = estimatedCounts;
      monthRecord.transferOuts = transferOuts;
      monthRecord.notes = notes;
      monthRecord.migratedFromLegacy = true;
    }

    return {
      monthId,
      monthRecord,
      globalMeta: {
        locked,
        recipes,
        stockMeta,
        settings,
        migratedFromLegacy: true,
      },
    };
  }

  function matchItemsForCarryOver(prevRows = [], newStockItems = []) {
    const normCode = (c) => cleanLabel(c || '').toUpperCase();
    const prevList = Array.isArray(prevRows) ? prevRows : [];
    const nextList = Array.isArray(newStockItems) ? newStockItems : [];

    const prevCodeGroups = new Map();
    const nextCodeGroups = new Map();
    for (const p of prevList) {
      const c = normCode(p.code);
      if (!c) continue;
      if (!prevCodeGroups.has(c)) prevCodeGroups.set(c, []);
      prevCodeGroups.get(c).push(p);
    }
    for (const n of nextList) {
      const c = normCode(n.code);
      if (!c) continue;
      if (!nextCodeGroups.has(c)) nextCodeGroups.set(c, []);
      nextCodeGroups.get(c).push(n);
    }

    const duplicates = [];
    for (const [code, list] of prevCodeGroups.entries()) {
      if (list.length > 1) duplicates.push({ side: 'prev', code, names: list.map((x) => x.name) });
    }
    for (const [code, list] of nextCodeGroups.entries()) {
      if (list.length > 1) duplicates.push({ side: 'new', code, names: list.map((x) => x.name) });
    }

    const usedPrev = new Set();
    const usedNext = new Set();
    const matched = [];

    // 1. Match by unique product code on both sides first
    for (let j = 0; j < nextList.length; j++) {
      const n = nextList[j];
      const c = normCode(n.code);
      if (!c) continue;
      const pGrp = prevCodeGroups.get(c);
      const nGrp = nextCodeGroups.get(c);
      if (pGrp && pGrp.length === 1 && nGrp && nGrp.length === 1) {
        const i = prevList.indexOf(pGrp[0]);
        if (i >= 0 && !usedPrev.has(i)) {
          usedPrev.add(i);
          usedNext.add(j);
          matched.push({ prev: prevList[i], next: n, matchedBy: 'code' });
        }
      }
    }

    // 2. Fallback: match remaining items by exact normalized name
    const prevByName = new Map();
    for (let i = 0; i < prevList.length; i++) {
      if (usedPrev.has(i)) continue;
      const nk = normKey(prevList[i].name);
      if (!nk) continue;
      if (!prevByName.has(nk)) prevByName.set(nk, i);
    }
    for (let j = 0; j < nextList.length; j++) {
      if (usedNext.has(j)) continue;
      const nk = normKey(nextList[j].name);
      if (!nk || !prevByName.has(nk)) continue;
      const i = prevByName.get(nk);
      if (usedPrev.has(i)) continue;
      usedPrev.add(i);
      usedNext.add(j);
      matched.push({ prev: prevList[i], next: nextList[j], matchedBy: 'name' });
    }

    const missing = prevList.filter((_, i) => !usedPrev.has(i));
    const added = nextList.filter((_, j) => !usedNext.has(j));
    return { matched, missing, added, duplicates };
  }

  function applyOpeningMode(newStockItems = [], prevMonth = null, options = {}) {
    const mode = options.mode === 'continue' ? 'continue' : 'fresh';
    const decisions = options.decisions && typeof options.decisions === 'object' ? options.decisions : {};
    const clonedNew = deepClone(Array.isArray(newStockItems) ? newStockItems : []);

    // Normalize report B.O.P. and Transfer In on every cloned item.
    // Rule: Transfer In ALWAYS comes from the new report (Stock Lvl - B.O.P.), never from carried opening.
    for (const item of clonedNew) {
      const reportBop = item.bopQty !== undefined ? Number(item.bopQty) : Number(item.openingQty || 0);
      const stockTotal = item.stockTotalQty !== undefined ? Number(item.stockTotalQty) : (reportBop + Number(item.stockTransferInQty !== undefined ? item.stockTransferInQty : (item.transferInQty || 0)));
      const stockIn = item.stockTransferInQty !== undefined ? Number(item.stockTransferInQty) : (stockTotal - reportBop);
      item.bopQty = reportBop;
      item.reportBopQty = reportBop;
      item.stockTotalQty = stockTotal;
      item.stockTransferInQty = stockIn;
      item.openingQty = reportBop;
      item.transferInQty = stockIn;
      item.totalQty = reportBop + stockIn;
    }

    if (!prevMonth || typeof prevMonth !== 'object') {
      return {
        items: clonedNew,
        comparison: null,
        unresolvedIssues: [],
      };
    }

    // Build prevRows from prevMonth's report rows or stockItems + closingCounts
    const prevBaseRows = (prevMonth.report && Array.isArray(prevMonth.report.rows) && prevMonth.report.rows.length)
      ? prevMonth.report.rows
      : (Array.isArray(prevMonth.stockItems) ? prevMonth.stockItems : []);
    const prevClosingMap = prevMonth.closingCounts || {};
    const prevEstMap = prevMonth.estimatedCounts || {};
    const prevRows = prevBaseRows.map((r) => {
      const hasExplicit = prevClosingMap[r.key] !== undefined && prevClosingMap[r.key] !== null && prevClosingMap[r.key] !== '';
      const closingVal = hasExplicit ? parseNumber(prevClosingMap[r.key]) : (r.closingQty !== undefined && r.closingQty !== null ? parseNumber(r.closingQty) : null);
      return {
        key: r.key,
        code: r.code || '',
        name: r.name || '',
        cost: Number(r.cost) || 0,
        closingQty: closingVal,
        isEstimated: closingVal !== null && !!prevEstMap[r.key],
      };
    });

    const matchRes = matchItemsForCarryOver(prevRows, clonedNew);
    const unresolvedIssues = [];
    const compRows = [];

    for (const pair of matchRes.matched) {
      const { prev, next, matchedBy } = pair;
      const isBlank = prev.closingQty === null || prev.closingQty === undefined || Number.isNaN(prev.closingQty);
      const isEstimated = !isBlank && !!prev.isEstimated;
      const cost = (Number(next.cost) > 0 ? Number(next.cost) : Number(prev.cost)) || 0;
      const dec = decisions[next.key] || null;
      let appliedOpening = next.reportBopQty;
      let decisionAction = mode === 'fresh' ? 'fresh-bop' : 'carried';

      if (mode === 'continue') {
        if (isBlank || isEstimated) {
          if (!dec || !dec.action) {
            unresolvedIssues.push({
              key: next.key,
              code: next.code || prev.code || '',
              name: next.name,
              prevName: prev.name,
              prevClosing: isBlank ? null : Number(prev.closingQty),
              newBop: next.reportBopQty,
              cost,
              reason: isBlank ? 'blank' : 'estimated',
              matchedBy,
            });
            appliedOpening = next.reportBopQty;
            decisionAction = 'unresolved';
          } else if (dec.action === 'bop') {
            appliedOpening = next.reportBopQty;
            decisionAction = 'bop';
          } else if (dec.action === 'estimated') {
            appliedOpening = isBlank ? next.reportBopQty : Number(prev.closingQty);
            decisionAction = 'estimated';
          } else if (dec.action === 'custom') {
            const cv = parseNumber(dec.value);
            appliedOpening = (cv !== null && cv >= 0) ? cv : next.reportBopQty;
            decisionAction = 'custom';
          } else if (dec.action === 'blank') {
            appliedOpening = 0;
            decisionAction = 'blank';
          }
        } else {
          appliedOpening = Number(prev.closingQty);
          decisionAction = 'carried';
        }
        next.openingQty = appliedOpening;
        // CRITICAL: Transfer In NEVER recalculated from carried opening!
        next.transferInQty = next.stockTransferInQty;
        next.totalQty = next.openingQty + next.transferInQty;
      }

      const qtyDiff = isBlank ? null : (next.reportBopQty - Number(prev.closingQty));
      const valueDiff = qtyDiff !== null ? qtyDiff * cost : null;
      next.prevClosingQty = isBlank ? null : Number(prev.closingQty);
      next.prevClosingEstimated = isEstimated;

      compRows.push({
        key: next.key,
        code: next.code || prev.code || '',
        name: next.name,
        prevName: prev.name,
        matchedBy,
        prevClosing: isBlank ? null : Number(prev.closingQty),
        prevEstimated: isEstimated,
        newBop: next.reportBopQty,
        appliedOpening,
        transferInQty: next.transferInQty,
        qtyDiff,
        valueDiff,
        cost,
        decisionAction,
      });
    }

    return {
      items: clonedNew,
      comparison: {
        prevMonthId: prevMonth.monthId || '',
        mode,
        rows: compRows,
        missing: matchRes.missing.map((m) => ({
          key: m.key, code: m.code, name: m.name, prevClosing: m.closingQty, isEstimated: m.isEstimated, cost: m.cost,
        })),
        added: matchRes.added.map((a) => ({
          key: a.key, code: a.code, name: a.name, newBop: a.reportBopQty, transferInQty: a.stockTransferInQty, cost: a.cost,
        })),
        duplicates: matchRes.duplicates,
      },
      unresolvedIssues,
    };
  }

  function applyFillExpectedClosing(rows = [], closingCounts = {}, estimatedCounts = {}) {
    const nextClosing = { ...(closingCounts || {}) };
    const nextEstimated = { ...(estimatedCounts || {}) };
    const salesExceedStockKeys = [];
    const filledKeys = [];

    for (const r of (Array.isArray(rows) ? rows : [])) {
      if (r.status !== 'pending' || (r.totalQty <= 0 && r.salesUnits <= 0)) continue;
      if (r.expectedClosingUnits < 0) {
        // Never fill a negative expected closing; leave blank and flag
        salesExceedStockKeys.push(r.key);
        continue;
      }
      // Keep full precision (do not round to 2 decimals)
      nextClosing[r.key] = r.expectedClosingUnits;
      nextEstimated[r.key] = true;
      filledKeys.push(r.key);
    }

    return {
      filled: filledKeys.length,
      filledKeys,
      closingCounts: nextClosing,
      estimatedCounts: nextEstimated,
      salesExceedStockKeys,
    };
  }

  function computeTrendsData(monthsMap = {}) {
    const ids = Object.keys(monthsMap || {}).filter(isValidMonthId).sort();
    const byMonth = [];
    const itemMap = new Map();
    let maxMonthlyShortageAed = 0;

    for (const id of ids) {
      const m = monthsMap[id];
      if (!m || typeof m !== 'object') continue;
      const rep = m.report;
      const rows = (rep && Array.isArray(rep.rows)) ? rep.rows : [];
      let shortageAed = 0;
      let overageAed = 0;
      let netAed = 0;
      let shortageCount = 0;

      if (rep && rep.summary) {
        shortageAed = Math.abs(Number(rep.summary.shortageValue) || 0);
        overageAed = Number(rep.summary.overageValue) || 0;
        netAed = Number(rep.summary.totalVarianceValue) || 0;
        shortageCount = Number(rep.summary.shortageCount) || 0;
      } else {
        for (const r of rows) {
          if (r.status === 'shortage') {
            shortageCount++;
            shortageAed += Math.abs(Number(r.variationValue) || 0);
          } else if (r.status === 'overage') {
            overageAed += Number(r.variationValue) || 0;
          }
          if (r.variationValue !== null && r.variationValue !== undefined) netAed += Number(r.variationValue) || 0;
        }
      }

      if (shortageAed > maxMonthlyShortageAed) maxMonthlyShortageAed = shortageAed;
      byMonth.push({
        monthId: id,
        periodLabel: m.periodLabel || id,
        status: m.status || 'open',
        openingMode: m.openingMode || 'fresh',
        hasReport: rows.length > 0,
        shortageAed,
        overageAed,
        netAed,
        shortageCount,
      });

      for (const r of rows) {
        if (r.status !== 'shortage') continue;
        const code = cleanLabel(r.code || '').toUpperCase();
        const itemId = code || normKey(r.name);
        if (!itemId) continue;
        if (!itemMap.has(itemId)) {
          itemMap.set(itemId, { id: itemId, code: code || '—', name: r.name, months: [], totalShortageAed: 0 });
        }
        const entry = itemMap.get(itemId);
        const lossAed = Math.abs(Number(r.variationValue) || 0);
        entry.months.push({ monthId: id, variationQty: Number(r.variationQty) || 0, lossAed });
        entry.totalShortageAed += lossAed;
      }
    }

    const repeatShortages = Array.from(itemMap.values())
      .filter((x) => x.months.length >= 2)
      .map((x) => ({ ...x, monthCount: x.months.length }))
      .sort((a, b) => (b.monthCount - a.monthCount) || (b.totalShortageAed - a.totalShortageAed));

    return { byMonth, repeatShortages, maxMonthlyShortageAed };
  }

  function pickRecipeCol(headers, keywords, fallback = '') {
    const low = headers.map((h) => normKey(h));
    for (const kw of keywords) {
      const idx = low.findIndex((c) => c === kw);
      if (idx >= 0) return headers[idx];
    }
    for (const kw of keywords) {
      const idx = low.findIndex((c) => c.includes(kw));
      if (idx >= 0) return headers[idx];
    }
    return fallback;
  }

  function parseRecipesImportMatrix(matrix, existingRecipes = {}, opts = {}) {
    if (!Array.isArray(matrix) || !matrix.length) {
      return { ok: false, error: 'The file is empty or contains no readable rows.', incoming: {}, addedCount: 0, skippedExistingCount: 0, updatedCount: 0, duplicateIngredients: [], rejectedRows: [], emptyRowsSkipped: 0, conflicts: [] };
    }
    const tbl = matrixToTable(matrix, 1);
    const h = tbl.headers || [];
    if (!h.length) {
      return { ok: false, error: 'No header row found in the recipe sheet.', incoming: {}, addedCount: 0, skippedExistingCount: 0, updatedCount: 0, duplicateIngredients: [], rejectedRows: [], emptyRowsSkipped: 0, conflicts: [] };
    }

    const salesCol = pickRecipeCol(h, ['sales item', 'sales', 'menu item', 'menu', 'drink', 'cocktail'], '');
    const statusCol = pickRecipeCol(h, ['status', 'ignore'], '');
    const stockCol = pickRecipeCol(h, ['stock item', 'stock', 'ingredient', 'product', 'bottle', 'keg'], '');
    const mlCol = pickRecipeCol(h, ['ml or unit per sale', 'ml', 'unit', 'pour', 'qty'], '');
    const notesCol = pickRecipeCol(h, ['notes', 'note'], '');

    if (!salesCol || (!stockCol && !statusCol)) {
      return {
        ok: false,
        error: `Could not recognize recipe columns. Expected "Sales Item" plus "Stock Item" / "Status" (found: ${h.slice(0, 6).join(', ') || 'none'}).`,
        incoming: {},
        addedCount: 0,
        skippedExistingCount: 0,
        updatedCount: 0,
        duplicateIngredients: [],
        rejectedRows: [],
        emptyRowsSkipped: 0,
        conflicts: [],
      };
    }

    const unsafe = new Set(['__proto__', 'constructor', 'prototype']);
    const inc = new Map();
    const seenPairs = new Map(); // salesKey -> Set(stockKey)
    const duplicateIngredients = [];
    const rejectedRows = [];
    let emptyRowsSkipped = 0;

    for (const row of tbl.rows) {
      const salesName = cleanLabel(row[salesCol]);
      if (!salesName) { emptyRowsSkipped++; continue; }
      const k = normKey(salesName);
      if (!k || unsafe.has(k)) continue;
      if (!inc.has(k)) {
        inc.set(k, { salesName, ignored: false, starter: false, ingredients: [], notes: '' });
        seenPairs.set(k, new Set());
      }
      const rec = inc.get(k);
      if (statusCol && cleanLabel(row[statusCol]).toLowerCase().includes('ignore')) {
        rec.ignored = true;
        if (notesCol && row[notesCol]) rec.notes = cleanLabel(row[notesCol]);
        continue;
      }
      const stockName = stockCol ? cleanLabel(row[stockCol]) : '';
      const rawMl = mlCol ? row[mlCol] : '';
      if (mlCol && isRejectedNumber(rawMl)) {
        rejectedRows.push({ rowLabel: `${salesName} → ${stockName || '?'}`, field: 'ml/Unit', value: cleanLabel(rawMl) });
        continue;
      }
      const ml = mlCol ? parseNumber(rawMl) : null;
      if (stockName && ml && ml > 0) {
        const sk = normKey(stockName);
        const pairSet = seenPairs.get(k);
        if (pairSet.has(sk)) {
          duplicateIngredients.push({ salesName, stockName, ml });
        } else {
          pairSet.add(sk);
          rec.ingredients.push({ stockName, ml });
        }
      } else {
        emptyRowsSkipped++;
      }
      if (notesCol && row[notesCol]) rec.notes = cleanLabel(row[notesCol]);
    }

    const incoming = {};
    const conflicts = [];
    let addedCount = 0;
    let skippedExistingCount = 0;
    let updatedCount = 0;
    const overwriteExisting = !!opts.overwriteExisting;
    const existing = existingRecipes && typeof existingRecipes === 'object' ? existingRecipes : {};

    for (const [k, rec] of inc.entries()) {
      if (!rec.ignored && !rec.ingredients.length) {
        emptyRowsSkipped++;
        continue;
      }
      incoming[k] = rec;
      const cur = existing[k];
      const curHasData = !!(cur && (cur.ignored || (Array.isArray(cur.ingredients) && cur.ingredients.some((i) => i.stockName && (Number(i.ml) || 0) > 0))));
      if (curHasData) {
        const curSig = JSON.stringify({ ignored: !!cur.ignored, ings: (cur.ingredients || []).map((i) => [normKey(i.stockName), Number(i.ml)]) });
        const newSig = JSON.stringify({ ignored: !!rec.ignored, ings: (rec.ingredients || []).map((i) => [normKey(i.stockName), Number(i.ml)]) });
        if (curSig !== newSig) {
          conflicts.push({ key: k, salesName: rec.salesName, existing: cur, incoming: rec });
        }
        if (overwriteExisting) updatedCount++;
        else skippedExistingCount++;
      } else {
        addedCount++;
      }
    }

    const totalValid = Object.keys(incoming).length;
    if (totalValid === 0) {
      return {
        ok: false,
        error: rejectedRows.length
          ? `No valid recipes could be imported (${rejectedRows.length} invalid numeric row(s) rejected). Existing mappings were kept unchanged.`
          : 'No valid recipe rows found (missing Stock Item or positive ml/Unit). Existing mappings were kept unchanged.',
        incoming: {},
        addedCount: 0,
        skippedExistingCount: 0,
        updatedCount: 0,
        duplicateIngredients,
        rejectedRows,
        emptyRowsSkipped,
        conflicts,
        sanityWarnings: [],
      };
    }

    // Non-blocking sanity checks (catch typos without ever changing user recipes)
    const sanityWarnings = [];
    const allForPairCheck = { ...existing, ...incoming };
    for (const [k, rec] of Object.entries(incoming)) {
      if (rec.ignored) continue;
      for (const ing of (rec.ingredients || [])) {
        const amt = Number(ing.ml) || 0;
        const det = detectContainerSize(ing.stockName, '', 750);
        if ((det.type === 'each' || det.type === 'unit') && amt > 50) {
          sanityWarnings.push(`"${rec.salesName}" deducts ${amt} units/sale from bottle/can/unit SKU "${ing.stockName}" — check for typo.`);
        } else if (det.type === 'keg' && amt > 0 && amt <= 5) {
          sanityWarnings.push(`"${rec.salesName}" deducts only ${amt} ml/sale from beer keg "${ing.stockName}" — did you mean a pint (e.g. 540/568 ml) or a bottle SKU?`);
        } else if (det.type === 'bottle' && det.sizeMl > 0 && amt > det.sizeMl) {
          sanityWarnings.push(`"${rec.salesName}" deducts ${amt} ml/sale, more than 1 full ${det.sizeMl} ml bottle ("${ing.stockName}").`);
        }
      }
      // Single vs Double brand consistency check
      if (/\bdbl\b$/i.test(rec.salesName) && rec.ingredients.length === 1) {
        const sglKey = normKey(rec.salesName.replace(/\bdbl\b$/i, 'Sgl'));
        const sglRec = allForPairCheck[sglKey];
        if (sglRec && !sglRec.ignored && Array.isArray(sglRec.ingredients) && sglRec.ingredients.length === 1) {
          const dblStk = rec.ingredients[0].stockName;
          const sglStk = sglRec.ingredients[0].stockName;
          if (normKey(dblStk) !== normKey(sglStk)) {
            sanityWarnings.push(`"${rec.salesName}" uses "${dblStk}", while "${sglRec.salesName}" uses "${sglStk}" — check brand match.`);
          }
        }
      }
    }

    return {
      ok: true,
      error: '',
      incoming,
      totalValid,
      addedCount,
      skippedExistingCount,
      updatedCount,
      duplicateIngredients,
      rejectedRows,
      emptyRowsSkipped,
      conflicts,
      sanityWarnings,
    };
  }

  function auditRecipesAgainstSales(recipes = {}, salesItems = [], stockItems = []) {
    const stockByKey = new Map((stockItems || []).map((s) => [s.key || normKey(s.name), s]));
    const salesList = Array.isArray(salesItems) ? salesItems : [];
    const salesByKey = new Map(salesList.map((s) => [s.key || normKey(s.name), s]));
    const stripTags = (s) => normKey(s).replace(/\(z\)/g, '').replace(/^hh\s+/i, '').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();

    const matchedSales = [];
    const unmappedSales = [];
    const incompleteRecipes = [];
    const ambiguousSales = [];
    const recipeEntries = Object.entries(recipes || {});
    const recipeStrippedMap = new Map();

    for (const [k, rec] of recipeEntries) {
      const sk = stripTags(rec.salesName || k);
      if (!sk) continue;
      if (!recipeStrippedMap.has(sk)) recipeStrippedMap.set(sk, []);
      recipeStrippedMap.get(sk).push(rec.salesName || k);
    }

    for (const sale of salesList) {
      const k = sale.key || normKey(sale.name);
      const rec = recipes[k];
      if (rec && rec.ignored) continue;
      if (!rec) {
        unmappedSales.push(sale.name);
        const sStrip = stripTags(sale.name);
        const closeMatches = sStrip ? (recipeStrippedMap.get(sStrip) || []) : [];
        if (closeMatches.length > 0) {
          ambiguousSales.push({ salesName: sale.name, possibleRecipes: closeMatches });
        }
        continue;
      }
      const activeIngs = (rec.ingredients || []).filter((i) => i.stockName && (Number(i.ml) || 0) > 0);
      if (!activeIngs.length) {
        unmappedSales.push(sale.name);
        continue;
      }
      if (stockByKey.size > 0) {
        const missing = activeIngs.filter((i) => !stockByKey.has(normKey(i.stockName))).map((i) => i.stockName);
        if (missing.length > 0) {
          incompleteRecipes.push({ salesName: sale.name, missing });
          continue;
        }
      }
      matchedSales.push(sale.name);
    }

    const unusedRecipes = [];
    if (salesList.length > 0) {
      for (const [k, rec] of recipeEntries) {
        if (!rec || rec.ignored) continue;
        if (!salesByKey.has(k)) unusedRecipes.push(rec.salesName || k);
      }
    }

    return { matchedSales, unmappedSales, incompleteRecipes, ambiguousSales, unusedRecipes };
  }

  const Core = {
    normKey,
    cleanLabel,
    parseNumber,
    isRejectedNumber,
    roundExport,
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
    convertStockQtyToContainers,
    computeVarianceReport,
    parseDateRangeText,
    computeKegBrandTotals,
    computeTrustChecks,
    buildVarianceExportData,
    applyVarianceColFiltersAndSort,
    getKegTareKg,
    computeSplitClosingUnits,
    deriveSplitFromUnits,
    deepClone,
    isValidMonthId,
    nextMonthId,
    detectMonthIdFromPeriod,
    createEmptyMonthRecord,
    migrateLegacyState,
    matchItemsForCarryOver,
    applyOpeningMode,
    applyFillExpectedClosing,
    parseRecipesImportMatrix,
    auditRecipesAgainstSales,
    computeTrendsData,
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
  const IDB_NAME = 'barstock_7sb_history_v1';
  const IDB_VERSION = 2;

  const BarStockDB = (() => {
    let dbPromise = null;
    let memFallback = { meta: null, months: {}, uploads: {} };
    let usingFallback = false;

    function open() {
      if (dbPromise) return dbPromise;
      if (typeof root.indexedDB === 'undefined' || !root.indexedDB) {
        usingFallback = true;
        return Promise.resolve(null);
      }
      dbPromise = new Promise((resolve) => {
        try {
          const req = root.indexedDB.open(IDB_NAME, IDB_VERSION);
          req.onupgradeneeded = (e) => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains('meta')) db.createObjectStore('meta', { keyPath: 'id' });
            if (!db.objectStoreNames.contains('months')) db.createObjectStore('months', { keyPath: 'monthId' });
            if (!db.objectStoreNames.contains('uploads')) db.createObjectStore('uploads', { keyPath: 'monthId' });
          };
          req.onsuccess = () => resolve(req.result);
          req.onerror = () => { usingFallback = true; resolve(null); };
          req.onblocked = () => { usingFallback = true; resolve(null); };
        } catch {
          usingFallback = true;
          resolve(null);
        }
      });
      return dbPromise;
    }

    async function getMeta() {
      const db = await open();
      if (!db) return memFallback.meta ? deepClone(memFallback.meta) : null;
      return new Promise((resolve) => {
        try {
          const tx = db.transaction('meta', 'readonly');
          const req = tx.objectStore('meta').get('app');
          req.onsuccess = () => resolve(req.result || null);
          req.onerror = () => resolve(null);
        } catch { resolve(null); }
      });
    }

    async function putMeta(meta) {
      memFallback.meta = deepClone(meta);
      const db = await open();
      if (!db) return false;
      return new Promise((resolve) => {
        try {
          const tx = db.transaction('meta', 'readwrite');
          tx.objectStore('meta').put({ ...deepClone(meta), id: 'app' });
          tx.oncomplete = () => resolve(true);
          tx.onerror = () => resolve(false);
        } catch { resolve(false); }
      });
    }

    async function getAllMonths() {
      const db = await open();
      if (!db) return deepClone(memFallback.months);
      return new Promise((resolve) => {
        try {
          const tx = db.transaction('months', 'readonly');
          const req = tx.objectStore('months').getAll();
          req.onsuccess = () => {
            const map = {};
            for (const rec of (req.result || [])) {
              if (rec && rec.monthId && !UNSAFE_KEYS.has(rec.monthId)) map[rec.monthId] = rec;
            }
            resolve(map);
          };
          req.onerror = () => resolve({});
        } catch { resolve({}); }
      });
    }

    async function putMonth(rec) {
      if (!rec || !rec.monthId) return false;
      memFallback.months[rec.monthId] = deepClone(rec);
      const db = await open();
      if (!db) return false;
      return new Promise((resolve) => {
        try {
          const tx = db.transaction('months', 'readwrite');
          tx.objectStore('months').put(deepClone(rec));
          tx.oncomplete = () => resolve(true);
          tx.onerror = () => resolve(false);
        } catch { resolve(false); }
      });
    }

    async function clearAllMonths() {
      memFallback.months = {};
      const db = await open();
      if (!db) return false;
      return new Promise((resolve) => {
        try {
          const tx = db.transaction('months', 'readwrite');
          tx.objectStore('months').clear();
          tx.oncomplete = () => resolve(true);
          tx.onerror = () => resolve(false);
        } catch { resolve(false); }
      });
    }

    async function getUploads(monthId) {
      if (!monthId) return null;
      const db = await open();
      if (!db) return memFallback.uploads[monthId] ? deepClone(memFallback.uploads[monthId]) : null;
      return new Promise((resolve) => {
        try {
          if (!db.objectStoreNames.contains('uploads')) { resolve(null); return; }
          const tx = db.transaction('uploads', 'readonly');
          const req = tx.objectStore('uploads').get(monthId);
          req.onsuccess = () => resolve(req.result || null);
          req.onerror = () => resolve(null);
        } catch { resolve(null); }
      });
    }

    async function putUploads(monthId, uploads) {
      if (!monthId) return false;
      const rec = { monthId, ...(deepClone(uploads) || {}) };
      memFallback.uploads[monthId] = deepClone(rec);
      const db = await open();
      if (!db) return false;
      return new Promise((resolve) => {
        try {
          if (!db.objectStoreNames.contains('uploads')) { resolve(false); return; }
          const tx = db.transaction('uploads', 'readwrite');
          tx.objectStore('uploads').put(rec);
          tx.oncomplete = () => resolve(true);
          tx.onerror = () => resolve(false);
        } catch { resolve(false); }
      });
    }

    async function clearAllUploads() {
      memFallback.uploads = {};
      const db = await open();
      if (!db) return false;
      return new Promise((resolve) => {
        try {
          if (!db.objectStoreNames.contains('uploads')) { resolve(false); return; }
          const tx = db.transaction('uploads', 'readwrite');
          tx.objectStore('uploads').clear();
          tx.oncomplete = () => resolve(true);
          tx.onerror = () => resolve(false);
        } catch { resolve(false); }
      });
    }

    return { open, getMeta, putMeta, getAllMonths, putMonth, clearAllMonths, getUploads, putUploads, clearAllUploads, isFallback: () => usingFallback };
  })();

  const state = {
    activeTab: 'import',
    uploads: { stock: null, sales: null, transfers: null },
    stockItems: [],
    salesItems: [],
    transfers: null,    // Optional parsed Stock Transfer Report
    locked: false,      // Frozen / read-only protection for recipes, sizes, costs & standards
    lockPrompted: false, // Track whether user was asked to lock after first mapping
    // Monthly history (persisted in IndexedDB):
    months: {},         // { [YYYY-MM]: monthRecord }
    activeMonthId: '',  // currently selected YYYY-MM
    migratedFromLegacy: false,
    // Persisted live defaults / current month working copy:
    dataPeriod: '',     // Period string associated with saved closingCounts/transferOuts/notes
    recipes: {},        // { [salesKey]: { salesName, ignored, starter, ingredients: [{ stockName, ml }], notes } }
    stockMeta: {},      // { [stockKey]: { sizeMl, type, cost } }
    closingCounts: {},     // { [stockKey]: decimal units }
    closingBreakdown: {},  // { [stockKey]: { full, openMl } | { full, grossKg } }
    estimatedCounts: {},   // { [stockKey]: true } for values filled via "Fill Blank w/ Expected"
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
      pint: 540,
      hp: 284,
      incAlcohol: true,
      incZeroAlc: true,
      incNonAlc: false,
      incTobacco: true,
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
    el.style.background = isError === 'warn' ? '#92400e' : (isError ? '#991b1b' : '#1e293b');
    el.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.add('hidden'), 3800);
  }

  function fmtSigned(n, d = 2) {
    const v = Number(n);
    if (!Number.isFinite(v)) return '—';
    const clean = Math.abs(v) < Math.pow(10, -d) / 2 ? 0 : v;
    return `${clean > 0 ? '+' : ''}${clean.toFixed(d)}`;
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

  function hasMonthlyData() {
    if (Object.keys(state.closingCounts).length > 0) return true;
    if (Object.keys(state.closingBreakdown).length > 0) return true;
    if (Object.keys(state.transferOuts).some((k) => {
      const v = state.transferOuts[k];
      return v !== '' && v !== null && v !== undefined && parseNumber(v) !== null;
    })) return true;
    if (Object.values(state.notes).some((n) => n && (String(n.justification || '').trim() || String(n.actionPlan || '').trim()))) return true;
    return false;
  }

  function formatRejectedSummary(rejectedRows, maxShown = 6) {
    if (!rejectedRows || !rejectedRows.length) return '';
    const sample = rejectedRows.slice(0, maxShown).map((r) => `${r.rowLabel} (${r.field}: "${r.value}")`).join('; ');
    const extra = rejectedRows.length > maxShown ? ` +${rejectedRows.length - maxShown} more` : '';
    return `${sample}${extra}`;
  }

  function showImportWarnings(messages) {
    const el = $('#import-warnings');
    const txt = $('#import-warnings-text');
    if (!el || !txt) return;
    const list = (messages || []).filter(Boolean);
    if (!list.length) {
      el.classList.add('hidden');
      txt.innerHTML = '';
      return;
    }
    txt.innerHTML = list.map((m) => `<div>${esc(m)}</div>`).join('');
    el.classList.remove('hidden');
  }

  function getActiveMonth() {
    if (!state.activeMonthId || !state.months[state.activeMonthId]) return null;
    return state.months[state.activeMonthId];
  }

  function isActiveMonthClosed() {
    const m = getActiveMonth();
    return !!(m && m.status === 'closed');
  }

  function guardMonthOpen(actionLabel = 'edit this month') {
    if (isActiveMonthClosed()) {
      showToast(`Month ${state.activeMonthId} is closed (read-only). Click "Reopen Month" first to ${actionLabel}.`, true);
      return false;
    }
    return true;
  }

  function getSortedMonthIds() {
    return Object.keys(state.months).filter(isValidMonthId).sort();
  }

  function getLaterMonths(monthId) {
    if (!monthId) return [];
    return getSortedMonthIds().filter((id) => id > monthId);
  }

  function getEffectiveRecipes() {
    const m = getActiveMonth();
    if (m && m.recipesUsed && typeof m.recipesUsed === 'object') {
      return m.recipesUsed;
    }
    return state.recipes;
  }

  function getEffectiveSettings() {
    const m = getActiveMonth();
    if (m && m.status === 'closed' && m.settingsSnapshot && typeof m.settingsSnapshot === 'object' && Object.keys(m.settingsSnapshot).length) {
      return { ...state.settings, ...m.settingsSnapshot };
    }
    return state.settings;
  }

  function syncRecipeKeyToActiveMonth(salesKey) {
    const m = getActiveMonth();
    if (!m || m.status === 'closed') return;
    if (!m.recipesUsed) m.recipesUsed = {};
    if (state.recipes[salesKey]) m.recipesUsed[salesKey] = deepClone(state.recipes[salesKey]);
    else delete m.recipesUsed[salesKey];
  }

  function ensureActiveMonthForData(preferredMonthId = '') {
    let m = getActiveMonth();
    if (m) return m;
    let id = isValidMonthId(preferredMonthId) ? preferredMonthId : '';
    if (!id) id = detectMonthIdFromPeriod(state.settings.periodLabel || '');
    if (!id) {
      const now = new Date();
      id = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
    }
    m = createEmptyMonthRecord(id, {
      periodLabel: state.settings.periodLabel || id,
      openingMode: 'fresh',
      transferMode: state.settings.transferMode,
      stockMeta: state.stockMeta,
      recipesUsed: state.recipes,
      settingsSnapshot: state.settings,
    });
    state.months[id] = m;
    state.activeMonthId = id;
    return m;
  }

  function markActiveMonthEdited() {
    const m = getActiveMonth();
    if (!m || m.status === 'closed') return;
    m.updatedAt = new Date().toISOString();
    const later = getLaterMonths(m.monthId);
    if (later.length > 0 && !m.laterOutOfDateWarn) {
      m.laterOutOfDateWarn = true;
      renderMonthBanners();
      showToast(`Edited earlier month ${m.monthId}. Later month(s) (${later.join(', ')}) may have out-of-date openings.`, true);
    }
  }

  function snapshotActiveMonth() {
    const m = getActiveMonth();
    if (!m || m.status === 'closed') return null;
    m.periodLabel = state.settings.periodLabel || m.periodLabel || m.monthId;
    m.transferMode = state.settings.transferMode === 'override' ? 'override' : 'check';
    m.stockItems = deepClone(state.stockItems);
    m.salesItems = deepClone(state.salesItems);
    m.transfers = state.transfers ? deepClone(state.transfers) : null;
    m.closingCounts = deepClone(state.closingCounts);
    m.closingBreakdown = deepClone(state.closingBreakdown);
    m.estimatedCounts = deepClone(state.estimatedCounts);
    m.transferOuts = deepClone(state.transferOuts);
    m.notes = deepClone(state.notes);
    m.stockMeta = deepClone(state.stockMeta);
    if (!m.recipesUsed || typeof m.recipesUsed !== 'object') m.recipesUsed = deepClone(state.recipes);
    m.settingsSnapshot = deepClone(state.settings);
    if (state.stockItems.length > 0 || state.salesItems.length > 0) {
      const rep = computeVarianceReport(m.stockItems, m.salesItems, m.recipesUsed, m.closingCounts, m.transferOuts, state.settings.toleranceUnits, m.transfers, m.transferMode);
      m.report = deepClone(rep);
      state.lastReport = rep;
    } else {
      m.report = null;
    }
    m.updatedAt = new Date().toISOString();
    return m;
  }

  function serializeSingleUpload(info) {
    if (!info || typeof info !== 'object') return null;
    return {
      fileName: info.fileName || '',
      sheetNames: Array.isArray(info.sheetNames) ? info.sheetNames.slice() : [],
      activeSheet: info.activeSheet || null,
      matrix: Array.isArray(info.matrix) ? deepClone(info.matrix) : [],
      headerRow: info.headerRow || 1,
      isNH: !!info.isNH,
      isPOS: !!info.isPOS,
      detectedPeriod: info.detectedPeriod || '',
      isTransfer: !!info.isTransfer,
      _posChecked: !!info._posChecked,
      _trfChecked: !!info._trfChecked,
      workbook: null,
    };
  }

  const DRAFT_UPLOADS_KEY = '__draft__';
  const SYNC_PING_KEY = 'barstock_sync_ping';
  const TAB_ID = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;

  function notifyOtherTabs() {
    try {
      localStorage.setItem(SYNC_PING_KEY, JSON.stringify({ tabId: TAB_ID, at: Date.now() }));
    } catch { /* ignore storage quota/privacy errors */ }
  }

  function persistActiveUploads() {
    if (state.activeMonthId && isActiveMonthClosed()) return;
    const targetKey = state.activeMonthId || DRAFT_UPLOADS_KEY;
    const payload = {
      stock: serializeSingleUpload(state.uploads.stock),
      sales: serializeSingleUpload(state.uploads.sales),
      transfers: serializeSingleUpload(state.uploads.transfers),
      updatedAt: new Date().toISOString(),
    };
    BarStockDB.putUploads(targetKey, payload).then(() => {
      notifyOtherTabs();
      renderPersistenceStatus();
    }).catch(() => {});
  }

  function renderPersistenceStatus() {
    const grid = $('#persistence-status-grid');
    if (!grid) return;
    const rCount = Object.keys(state.recipes || {}).length;
    const cCount = Object.values(state.recipes || {}).filter((r) => r && !r.ignored && (r.ingredients || []).length > 1).length;
    const mCount = Object.keys(state.stockMeta || {}).length;
    const monthCount = getSortedMonthIds().length;
    const hasStock = !!state.uploads.stock;
    const hasSales = !!state.uploads.sales;
    const hasTrf = !!state.uploads.transfers;
    const scopeLbl = state.activeMonthId ? `Month ${esc(state.activeMonthId)}` : 'Draft (not imported yet)';

    grid.innerHTML = `
      <div class="persistence-tile">
        <div class="persistence-tile-head">
          <span>Recipes &amp; Settings</span>
          <span class="badge ${state.locked ? 'badge-exact' : 'badge-pending'}">${state.locked ? '🔒 Locked' : 'Editable'}</span>
        </div>
        <div class="persistence-tile-body"><strong>Saved across tabs &amp; reloads.</strong> ${rCount} drink${rCount === 1 ? '' : 's'} (${cCount} cocktail${cCount === 1 ? '' : 's'}) · ${mCount} size/cost override${mCount === 1 ? '' : 's'}.</div>
      </div>
      <div class="persistence-tile">
        <div class="persistence-tile-head">
          <span>Uploaded Reports</span>
          <span class="badge ${(hasStock && hasSales) ? 'badge-exact' : 'badge-pending'}">${(hasStock && hasSales) ? 'Saved' : 'Partial'}</span>
        </div>
        <div class="persistence-tile-body">${scopeLbl}: Stock ${hasStock ? '✓' : '—'} · POS ${hasSales ? '✓' : '—'} · Transfers ${hasTrf ? '✓' : '—'} (saved in IndexedDB).</div>
      </div>
      <div class="persistence-tile">
        <div class="persistence-tile-head">
          <span>Monthly History</span>
          <span class="badge badge-ignored">${monthCount} month${monthCount === 1 ? '' : 's'}</span>
        </div>
        <div class="persistence-tile-body">Stored on <strong>this browser/device</strong>. Use <strong>Backup / Restore</strong> (.json) to move to another device.</div>
      </div>`;
  }

  function showRecipeImportFeedback(text, kind = 'info', showReviewBtn = false) {
    const el = $('#recipe-import-feedback');
    const txt = $('#recipe-import-feedback-text');
    const revBtn = $('#btn-review-imported-recipes');
    if (!el || !txt) return;
    if (!text) {
      el.classList.add('hidden');
      txt.innerHTML = '';
      return;
    }
    el.classList.remove('hidden', 'banner-info', 'banner-success', 'banner-warning', 'banner-error');
    el.classList.add(kind === 'success' ? 'banner-success' : kind === 'warn' ? 'banner-warning' : kind === 'error' ? 'banner-error' : 'banner-info');
    txt.innerHTML = esc(text).replace(/\n/g, '<br/>');
    if (revBtn) revBtn.classList.toggle('hidden', !showReviewBtn);
  }

  function countValidRecipes() {
    return Object.values(state.recipes || {}).filter(
      (r) => r && !r.ignored && Array.isArray(r.ingredients) && r.ingredients.some((i) => i.stockName && (Number(i.ml) || 0) > 0)
    ).length;
  }

  function countUnverifiedRecipes() {
    return Object.values(state.recipes || {}).filter(
      (r) => r && !r.ignored && r.starter
    ).length;
  }

  function maybePromptLockRecipes() {
    if (state.locked || state.lockPrompted) return;
    const n = countValidRecipes();
    if (n <= 0) return;
    const unverified = countUnverifiedRecipes();
    if (unverified > 0) return; // Never offer to lock while any recipe is marked "verify"
    state.lockPrompted = true;
    if (confirm(`You now have ${n} drink recipe${n === 1 ? '' : 's'} mapped!\n\nWould you like to Freeze (lock) them as read-only now to protect recipes, bottle/keg sizes, costs, and pour standards against accidental changes?\n\n(You can unlock anytime.)`)) {
      state.locked = true;
      closeAllCombos();
      applyLockUI();
      showToast('🔒 Frozen! Recipes, sizes & settings are now read-only.');
    }
    saveState();
    updateImportButton();
  }

  function hydrateMonth(monthId) {
    const m = state.months[monthId];
    if (!m) return;
    state.activeMonthId = monthId;
    state.uploads = { stock: null, sales: null, transfers: null };
    if ($('#file-stock')) $('#file-stock').value = '';
    if ($('#file-sales')) $('#file-sales').value = '';
    if ($('#file-transfers')) $('#file-transfers').value = '';
    state.stockItems = deepClone(m.stockItems || []);
    state.salesItems = deepClone(m.salesItems || []);
    state.transfers = m.transfers ? deepClone(m.transfers) : null;
    state.closingCounts = deepClone(m.closingCounts || {});
    state.closingBreakdown = deepClone(m.closingBreakdown || {});
    state.estimatedCounts = deepClone(m.estimatedCounts || {});
    state.transferOuts = deepClone(m.transferOuts || {});
    state.notes = deepClone(m.notes || {});
    state.dataPeriod = m.periodLabel || m.monthId;
    state.settings.periodLabel = m.periodLabel || m.monthId;
    state.settings.transferMode = m.transferMode === 'override' ? 'override' : 'check';
    state.lastReport = m.report ? deepClone(m.report) : (
      state.stockItems.length || state.salesItems.length
        ? computeVarianceReport(state.stockItems, state.salesItems, getEffectiveRecipes(), state.closingCounts, state.transferOuts, getEffectiveSettings().toleranceUnits, state.transfers, state.settings.transferMode)
        : null
    );
    syncSettingsUI();
    renderUploadPanel('stock');
    renderUploadPanel('sales');
    renderUploadPanel('transfers');
    // Restore uploaded raw report matrices from IndexedDB so reports survive page reload
    BarStockDB.getUploads(monthId).then((savedUp) => {
      if (!savedUp || state.activeMonthId !== monthId) return;
      if (savedUp.stock || savedUp.sales || savedUp.transfers) {
        state.uploads.stock = savedUp.stock ? { ...savedUp.stock, workbook: null } : null;
        state.uploads.sales = savedUp.sales ? { ...savedUp.sales, workbook: null } : null;
        state.uploads.transfers = savedUp.transfers ? { ...savedUp.transfers, workbook: null } : null;
        renderUploadPanel('stock');
        renderUploadPanel('sales');
        renderUploadPanel('transfers');
      }
    }).catch(() => {});
    renderMonthBar();
    renderMonthBanners();
    renderCarryComparison();
    applyLockUI();
    updateTabBadges();
    if (state.activeTab === 'stock') renderStockTable();
    else if (state.activeTab === 'mapping') renderMappingList();
    else if (state.activeTab === 'variance') renderVarianceReport();
    else if (state.activeTab === 'trends') renderTrendsTab();
  }

  function saveState() {
    const active = snapshotActiveMonth();
    const meta = {
      activeMonthId: state.activeMonthId || '',
      locked: state.locked,
      lockPrompted: !!state.lockPrompted,
      recipes: deepClone(state.recipes),
      stockMeta: deepClone(state.stockMeta),
      settings: deepClone(state.settings),
      migratedFromLegacy: !!state.migratedFromLegacy,
      updatedAt: new Date().toISOString(),
    };
    BarStockDB.putMeta(meta).then(() => notifyOtherTabs()).catch(() => {
      if (!storageWarnShown) {
        storageWarnShown = true;
        showToast('Browser storage is full or blocked! Please export a JSON backup.', true);
      }
    });
    if (active) {
      BarStockDB.putMonth(active).catch(() => {});
    }
    storageWarnShown = false;
    renderSavedSummary();
    renderMonthBar();
    renderPersistenceStatus();
  }

  async function loadSavedState() {
    try {
      const [meta, months] = await Promise.all([BarStockDB.getMeta(), BarStockDB.getAllMonths()]);
      let loadedMeta = meta;
      let loadedMonths = months || {};

      // Non-destructive one-time migration from localStorage["barstock_7sb_v2"]
      const hasAnyIDB = (loadedMeta && loadedMeta.migratedFromLegacy) || Object.keys(loadedMonths).length > 0;
      if (!hasAnyIDB) {
        const raw = localStorage.getItem(STORAGE_KEY);
        if (raw) {
          try {
            const legacy = JSON.parse(raw);
            const mig = migrateLegacyState(legacy);
            if (mig.globalMeta) {
              loadedMeta = mig.globalMeta;
              if (mig.monthRecord && mig.monthId) {
                loadedMonths[mig.monthId] = mig.monthRecord;
                loadedMeta.activeMonthId = mig.monthId;
                await BarStockDB.putMonth(mig.monthRecord);
              }
              await BarStockDB.putMeta(loadedMeta);
              // IMPORTANT: Keep localStorage["barstock_7sb_v2"] untouched as original backup!
              showToast('Migrated existing saved data to monthly history (original backup kept untouched).');
            }
          } catch {
            showToast('Could not read saved browser data. Existing recipes were not overwritten.', true);
          }
        }
      }

      if (loadedMeta && typeof loadedMeta === 'object') {
        if (loadedMeta.recipes && typeof loadedMeta.recipes === 'object') state.recipes = sanitizePlainMap(loadedMeta.recipes);
        if (loadedMeta.stockMeta && typeof loadedMeta.stockMeta === 'object') state.stockMeta = sanitizePlainMap(loadedMeta.stockMeta);
        if (loadedMeta.settings && typeof loadedMeta.settings === 'object') state.settings = { ...state.settings, ...sanitizePlainMap(loadedMeta.settings) };
        state.migratedFromLegacy = !!loadedMeta.migratedFromLegacy;
        state.lockPrompted = !!loadedMeta.lockPrompted;
        if (typeof loadedMeta.locked === 'boolean') state.locked = loadedMeta.locked;
        else if (Object.keys(state.recipes).length > 0) state.locked = true;
      }

      state.months = sanitizePlainMap(loadedMonths);
      const ids = getSortedMonthIds();
      if (loadedMeta && loadedMeta.activeMonthId && state.months[loadedMeta.activeMonthId]) {
        state.activeMonthId = loadedMeta.activeMonthId;
      } else if (ids.length) {
        state.activeMonthId = ids[ids.length - 1];
      }

      if (state.activeMonthId && state.months[state.activeMonthId]) {
        hydrateMonth(state.activeMonthId);
      } else {
        // Restore any draft uploads saved on Tab 1 before a month was created
        const draftUp = await BarStockDB.getUploads(DRAFT_UPLOADS_KEY);
        if (draftUp && (draftUp.stock || draftUp.sales || draftUp.transfers)) {
          state.uploads.stock = draftUp.stock ? { ...draftUp.stock, workbook: null } : null;
          state.uploads.sales = draftUp.sales ? { ...draftUp.sales, workbook: null } : null;
          state.uploads.transfers = draftUp.transfers ? { ...draftUp.transfers, workbook: null } : null;
          renderUploadPanel('stock');
          renderUploadPanel('sales');
          renderUploadPanel('transfers');
        }
        renderMonthBar();
        renderMonthBanners();
        renderPersistenceStatus();
      }
      if (BarStockDB.isFallback()) {
        showToast('IndexedDB unavailable — using temporary in-memory history. Please export JSON backups.', true);
      }
    } catch {
      showToast('Could not initialize monthly history database.', true);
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
    const monthClosed = isActiveMonthClosed();
    document.body.classList.toggle('is-locked', locked);
    document.body.classList.toggle('is-month-closed', monthClosed);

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
      if (el) el.disabled = locked || (monthClosed && sel !== '#btn-reset-all' && sel !== '#btn-demo');
    });

    // Disable month-level actions when closed
    ['#btn-fill-expected', '#file-stock', '#file-sales', '#file-transfers', '#input-physical-file', '#opt-transfer-mode', '#variance-tolerance'].forEach((sel) => {
      const el = $(sel);
      if (el) el.disabled = monthClosed;
    });
    const physLbl = $('#input-physical-file') && $('#input-physical-file').closest('label');
    if (physLbl) {
      physLbl.style.opacity = monthClosed ? '0.45' : '';
      physLbl.style.pointerEvents = monthClosed ? 'none' : '';
    }

    // Keep recipe import labels clickable so locked/closed state shows an informative toast instead of doing nothing
    ['#input-import-recipes', '#input-import-recipes-2'].forEach((sel) => {
      const inp = $(sel);
      if (!inp) return;
      const blocked = locked || monthClosed;
      inp.disabled = false;
      const lbl = inp.closest('label');
      if (lbl) {
        lbl.classList.toggle('is-disabled-hint', blocked);
        lbl.setAttribute('aria-disabled', blocked ? 'true' : 'false');
        lbl.title = locked
          ? 'Recipes are locked — click to see how to unlock before importing'
          : monthClosed
            ? 'This month is closed — reopen it first to import recipes'
            : 'Import saved recipes from .xlsx or .csv';
      }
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
    const monthCount = getSortedMonthIds().length;
    $('#saved-summary').innerHTML = rCount === 0 && mCount === 0 && monthCount === 0
      ? 'Nothing saved yet. Map drinks or apply <strong>7SB Starter Mappings</strong> and everything saves automatically in IndexedDB.'
      : `${state.locked ? '<strong style="color:#34d399;">🔒 Frozen</strong> · ' : ''}Saved in IndexedDB: <strong>${monthCount}</strong> month${monthCount === 1 ? '' : 's'} · <strong>${rCount}</strong> drink mapping${rCount === 1 ? '' : 's'} (<strong>${cCount}</strong> cocktail${cCount === 1 ? '' : 's'}, <strong>${iCount}</strong> ignored) · <strong>${mCount}</strong> stock size/cost override${mCount === 1 ? '' : 's'}.`;
  }

  function renderMonthBar() {
    const tabsEl = $('#month-tabs');
    const closeBtn = $('#btn-month-close-toggle');
    if (!tabsEl) return;
    const ids = getSortedMonthIds();
    if (!ids.length) {
      tabsEl.innerHTML = `<span class="muted" style="font-size:12.5px;padding:4px 2px;">No saved months yet — import reports or click <strong>+ New Month</strong>.</span>`;
    } else {
      tabsEl.innerHTML = ids.map((id) => {
        const m = state.months[id];
        const isActive = id === state.activeMonthId;
        const isClosed = m && m.status === 'closed';
        const modeTag = m && m.openingMode === 'continue' ? ' ↳' : '';
        return `<button type="button" class="month-tab ${isActive ? 'active' : ''} ${isClosed ? 'is-closed' : ''}" data-select-month="${esc(id)}" title="${esc(m.periodLabel || id)}${isClosed ? ' (Closed / Read-Only)' : ' (Open)'}${m.openingMode === 'continue' ? ' — Continued from ' + m.sourceMonthId : ''}">${isClosed ? '🔒 ' : ''}${esc(id)}${modeTag}</button>`;
      }).join('');
    }
    if (closeBtn) {
      const m = getActiveMonth();
      closeBtn.disabled = !m;
      closeBtn.textContent = m && m.status === 'closed' ? 'Reopen Month' : 'Close Month';
    }
  }

  function renderMonthBanners() {
    const m = getActiveMonth();
    const closedEl = $('#month-closed-banner');
    if (closedEl) {
      if (m && m.status === 'closed') {
        closedEl.classList.remove('hidden');
        const txt = $('#month-closed-banner-text');
        if (txt) {
          const dt = m.closedAt ? ` on ${m.closedAt.slice(0, 10)}` : '';
          txt.innerHTML = `<strong>Month ${esc(m.monthId)} Closed (Read-Only)${esc(dt)}:</strong> This month's stock, sales, counts, notes, recipes snapshot, and variance results are locked.`;
        }
      } else closedEl.classList.add('hidden');
    }

    const outEl = $('#later-outdated-banner');
    if (outEl) {
      const later = m ? getLaterMonths(m.monthId) : [];
      if (m && m.laterOutOfDateWarn && later.length) {
        outEl.classList.remove('hidden');
        $('#later-outdated-banner-text').innerHTML = `<strong>Earlier month (${esc(m.monthId)}) was edited:</strong> Opening stock in later month(s) (<strong>${esc(later.join(', '))}</strong>) may be out of date. They were <strong>not</strong> updated automatically.`;
      } else outEl.classList.add('hidden');
    }

    const carryEl = $('#carry-issues-banner');
    if (carryEl) {
      const issues = (m && Array.isArray(m.carryIssues)) ? m.carryIssues : [];
      if (m && m.openingMode === 'continue' && issues.length > 0 && m.status !== 'closed') {
        carryEl.classList.remove('hidden');
        $('#carry-issues-banner-text').innerHTML = `<strong>${issues.length} blank or Estimated closing count${issues.length === 1 ? '' : 's'}</strong> from <code>${esc(m.sourceMonthId || 'previous month')}</code> need your review before carrying over.`;
      } else carryEl.classList.add('hidden');
    }
  }

  function renderCarryComparison() {
    const card = $('#carry-comparison-card');
    const body = $('#carry-comparison-body');
    if (!card || !body) return;
    const m = getActiveMonth();
    const cmp = m && m.carryComparison;
    if (!cmp) {
      card.classList.add('hidden');
      body.innerHTML = '';
      return;
    }
    card.classList.remove('hidden');
    const cur = esc(getEffectiveSettings().currency || 'AED');
    const titleEl = $('#carry-comparison-title');
    if (titleEl) {
      titleEl.textContent = `Previous Closing (${cmp.prevMonthId}) vs New B.O.P. (${m.monthId})`;
    }
    const reviewBtn = $('#btn-review-carry-from-card');
    if (reviewBtn) {
      reviewBtn.classList.toggle('hidden', !((m.carryIssues || []).length > 0 && m.status !== 'closed'));
    }

    const diffRows = (cmp.rows || []).filter((r) => (r.qtyDiff !== null && Math.abs(r.qtyDiff) > 0.009) || r.prevEstimated || r.decisionAction === 'unresolved');
    const showRows = diffRows.length ? diffRows : (cmp.rows || []).slice(0, 25);

    let html = `
      <div class="cmp-summary-row">
        <span class="badge badge-exact">Matched: ${(cmp.rows || []).length}</span>
        <span class="badge ${(cmp.missing || []).length ? 'badge-warn' : 'badge-ignored'}">Missing: ${(cmp.missing || []).length}</span>
        <span class="badge ${(cmp.added || []).length ? 'badge-hh' : 'badge-ignored'}">New: ${(cmp.added || []).length}</span>
        <span class="badge ${(cmp.duplicates || []).length ? 'badge-unmapped' : 'badge-ignored'}">Duplicate codes: ${(cmp.duplicates || []).length}</span>
        <span class="muted" style="font-size:12px;">Mode: <strong>${cmp.mode === 'continue' ? 'Continue (Transfer In from new report)' : 'Start fresh (B.O.P. opening)'}</strong></span>
      </div>`;

    if (cmp.duplicates && cmp.duplicates.length) {
      html += `<div class="banner banner-warning" style="margin:10px 0;"><strong>Duplicate product code(s) for review:</strong> ${cmp.duplicates.map((d) => `<code>${esc(d.code)}</code> (${esc(d.side)}: ${esc(d.names.join(' / '))})`).join(' · ')}</div>`;
    }

    html += `<div class="table-scroll" style="margin-top:10px;max-height:320px;">
      <table class="data-table">
        <thead>
          <tr>
            <th>Item</th>
            <th>Match</th>
            <th class="num">Prev Closing</th>
            <th class="num">New B.O.P.</th>
            <th class="num">Opening Used</th>
            <th class="num">Transfer In</th>
            <th class="num">Diff Qty</th>
            <th class="num">Diff (${cur})</th>
          </tr>
        </thead>
        <tbody>
          ${showRows.map((r) => {
            const cls = r.qtyDiff === null ? 'muted' : (r.qtyDiff < -0.01 ? 'val-shortage' : r.qtyDiff > 0.01 ? 'val-overage' : 'val-exact');
            const prevTxt = r.prevClosing === null ? '<span class="muted">Blank</span>' : `${r.prevClosing.toFixed(2)}${r.prevEstimated ? ' <span class="badge badge-estimated">Est.</span>' : ''}`;
            return `<tr>
              <td><strong>${esc(r.name)}</strong><div class="size-hint"><code>${esc(r.code || '—')}</code>${r.prevName && r.prevName !== r.name ? ` · prev: ${esc(r.prevName)}` : ''}</div></td>
              <td><span class="badge badge-pending">${esc(r.matchedBy)}</span></td>
              <td class="num">${prevTxt}</td>
              <td class="num">${r.newBop.toFixed(2)}</td>
              <td class="num"><strong>${r.appliedOpening.toFixed(2)}</strong>${r.decisionAction === 'unresolved' ? ' <span class="badge badge-warn">Review</span>' : ''}</td>
              <td class="num">${r.transferInQty.toFixed(2)}</td>
              <td class="num ${cls}">${r.qtyDiff === null ? '—' : fmtSigned(r.qtyDiff, 2)}</td>
              <td class="num ${cls}">${r.valueDiff === null ? '—' : fmtSigned(r.valueDiff, 2)}</td>
            </tr>`;
          }).join('')}
        </tbody>
      </table>
    </div>`;

    if ((cmp.missing || []).length) {
      html += `<div style="margin-top:12px;"><strong>Missing from new stock report (${cmp.missing.length}):</strong><div class="size-hint">${cmp.missing.slice(0, 20).map((x) => `${esc(x.name)} (<code>${esc(x.code || '—')}</code>, prev closing: ${x.prevClosing === null ? 'blank' : x.prevClosing.toFixed(2)})`).join(' · ')}${cmp.missing.length > 20 ? ` +${cmp.missing.length - 20} more` : ''}</div></div>`;
    }
    if ((cmp.added || []).length) {
      html += `<div style="margin-top:8px;"><strong>New items not in previous month (${cmp.added.length}):</strong><div class="size-hint">${cmp.added.slice(0, 20).map((x) => `${esc(x.name)} (<code>${esc(x.code || '—')}</code>, B.O.P.: ${x.newBop.toFixed(2)})`).join(' · ')}${cmp.added.length > 20 ? ` +${cmp.added.length - 20} more` : ''}</div></div>`;
    }
    body.innerHTML = html;
  }

  function openCarryReviewModal() {
    const m = getActiveMonth();
    const modal = $('#carry-review-modal');
    const body = $('#carry-review-body');
    if (!m || !modal || !body) return;
    const issues = m.carryIssues || [];
    if (!issues.length) {
      showToast('No blank or Estimated closing counts left to review.');
      return;
    }
    body.innerHTML = `
      <div class="table-scroll" style="max-height:52vh;">
        <table class="data-table">
          <thead>
            <tr>
              <th>Item</th>
              <th>Reason</th>
              <th class="num">Prev Closing</th>
              <th class="num">New B.O.P.</th>
              <th>Use for Opening</th>
            </tr>
          </thead>
          <tbody>
            ${issues.map((it) => `
              <tr data-carry-key="${esc(it.key)}">
                <td><strong>${esc(it.name)}</strong><div class="size-hint"><code>${esc(it.code || '—')}</code></div></td>
                <td>${it.reason === 'estimated' ? '<span class="badge badge-estimated">Estimated</span>' : '<span class="badge badge-warn">Blank</span>'}</td>
                <td class="num">${it.prevClosing === null ? '—' : it.prevClosing.toFixed(2)}</td>
                <td class="num">${it.newBop.toFixed(2)}</td>
                <td>
                  <div class="carry-choice-row">
                    <select class="inline-select" data-carry-action>
                      <option value="bop" selected>Use new B.O.P. (${it.newBop.toFixed(2)})</option>
                      ${it.reason === 'estimated' ? `<option value="estimated">Use Estimated (${it.prevClosing.toFixed(2)})</option>` : ''}
                      <option value="custom">Enter custom qty</option>
                      <option value="blank">Use 0 (blank)</option>
                    </select>
                    <input type="number" inputmode="decimal" min="0" step="0.01" class="inline-num-xs hidden" data-carry-custom value="${it.prevClosing !== null ? it.prevClosing : it.newBop}" placeholder="Qty" />
                  </div>
                </td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>
      <div class="btn-row" style="justify-content:flex-end;margin-top:14px;">
        <button type="button" class="btn btn-secondary" data-close-carry-review>Decide Later</button>
        <button type="button" class="btn btn-primary" id="btn-apply-carry-decisions">Apply Opening Choices</button>
      </div>`;
    modal.classList.remove('hidden');
  }

  function renderTrendsTab() {
    const el = $('#trends-content');
    if (!el) return;
    const cur = esc(state.settings.currency || 'AED');
    const trends = computeTrendsData(state.months);
    if (!trends.byMonth.length) {
      el.innerHTML = `<div class="muted" style="text-align:center;padding:30px;">No monthly reports saved yet. Import a month's reports to start tracking shortage trends.</div>`;
      return;
    }

    const maxLoss = Math.max(trends.maxMonthlyShortageAed, 1);
    let html = `<h3 style="margin:0 0 10px;">Shortage in ${cur} by Month</h3>
      <div class="trends-chart">
        ${trends.byMonth.map((m) => {
          const pct = Math.max(m.shortageAed > 0 ? 4 : 0, Math.round((m.shortageAed / maxLoss) * 100));
          return `<div class="trend-bar-row">
            <div class="trend-bar-label">${m.status === 'closed' ? '🔒 ' : ''}${esc(m.monthId)}</div>
            <div class="trend-bar-track"><div class="trend-bar-fill" style="width:${pct}%;"></div></div>
            <div class="trend-bar-val">${cur} ${m.shortageAed.toFixed(2)}</div>
          </div>`;
        }).join('')}
      </div>
      <div class="table-scroll" style="margin-top:14px;">
        <table class="data-table">
          <thead>
            <tr>
              <th>Month</th>
              <th>Status</th>
              <th>Opening Mode</th>
              <th class="num">Shortage Items</th>
              <th class="num">Shortage (${cur})</th>
              <th class="num">Overage (${cur})</th>
              <th class="num">Net Variance (${cur})</th>
            </tr>
          </thead>
          <tbody>
            ${trends.byMonth.map((m) => `
              <tr>
                <td class="nowrap"><strong>${esc(m.monthId)}</strong><div class="size-hint">${esc(m.periodLabel)}</div></td>
                <td>${m.status === 'closed' ? '<span class="badge badge-exact">Closed</span>' : '<span class="badge badge-pending">Open</span>'}</td>
                <td>${m.openingMode === 'continue' ? 'Continue' : 'Start fresh'}</td>
                <td class="num">${m.shortageCount}</td>
                <td class="num ${m.shortageAed > 0 ? 'val-shortage' : 'muted'}">${m.shortageAed > 0 ? `−${m.shortageAed.toFixed(2)}` : '0.00'}</td>
                <td class="num ${m.overageAed > 0 ? 'val-overage' : 'muted'}">${m.overageAed > 0 ? `+${m.overageAed.toFixed(2)}` : '0.00'}</td>
                <td class="num ${m.netAed < -1 ? 'val-shortage' : m.netAed > 1 ? 'val-overage' : 'muted'}">${m.hasReport ? `${m.netAed >= 0 ? '+' : '−'}${Math.abs(m.netAed).toFixed(2)}` : '—'}</td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>
      <h3 style="margin:22px 0 8px;">Items Short in 2+ Months</h3>`;

    if (!trends.repeatShortages.length) {
      html += `<div class="muted" style="font-size:13px;">No items have been short in two or more months yet.</div>`;
    } else {
      html += `<div class="table-scroll">
        <table class="data-table">
          <thead>
            <tr>
              <th>Item</th>
              <th class="num">Months Short</th>
              <th>Affected Months</th>
              <th class="num">Total Shortage (${cur})</th>
            </tr>
          </thead>
          <tbody>
            ${trends.repeatShortages.map((it) => `
              <tr>
                <td><strong>${esc(it.name)}</strong><div class="size-hint"><code>${esc(it.code)}</code></div></td>
                <td class="num"><span class="badge badge-warn">${it.monthCount}</span></td>
                <td>${it.months.map((x) => `<span class="badge badge-pending">${esc(x.monthId)}: −${x.lossAed.toFixed(0)}</span>`).join(' ')}</td>
                <td class="num val-shortage">−${it.totalShortageAed.toFixed(2)}</td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>`;
    }
    el.innerHTML = html;
  }

  function switchTab(tabId) {
    closeColFilterPopover();
    closeAllCombos();
    state.activeTab = tabId;
    $$('.tab-btn').forEach((b) => b.classList.toggle('active', b.dataset.tab === tabId));
    $$('.tab-panel').forEach((p) => p.classList.toggle('active', p.id === `tab-${tabId}`));
    if (typeof window !== 'undefined' && window.scrollY > 0) {
      window.scrollTo({ top: 0, behavior: 'auto' });
    }
    if (tabId === 'stock') renderStockTable();
    if (tabId === 'mapping') renderMappingList();
    if (tabId === 'variance') {
      renderVarianceReport();
      if (!state.locked && !state.lockPrompted && countValidRecipes() > 0) {
        setTimeout(maybePromptLockRecipes, 120);
      }
    }
    if (tabId === 'trends') renderTrendsTab();
  }

  function updateTabBadges() {
    const stockBadge = $('#badge-stock-count');
    const activeStock = state.stockItems.filter((s) => s.totalQty > 0).length;
    if (state.stockItems.length > 0) {
      stockBadge.textContent = `${activeStock} active`;
      stockBadge.classList.remove('hidden');
    } else stockBadge.classList.add('hidden');

    const effRecipes = getEffectiveRecipes();
    const effSettings = getEffectiveSettings();
    const rep = computeVarianceReport(state.stockItems, state.salesItems, effRecipes, state.closingCounts, state.transferOuts, effSettings.toleranceUnits, state.transfers, effSettings.transferMode);
    state.lastReport = rep;

    const uBadge = $('#badge-unmapped-count');
    const warnTotal = rep.summary.unmappedSalesCount + rep.summary.incompleteRecipeCount;
    if (state.salesItems.length > 0 && warnTotal > 0) {
      uBadge.textContent = rep.summary.incompleteRecipeCount > 0
        ? `${rep.summary.unmappedSalesCount} unm · ${rep.summary.incompleteRecipeCount} inc`
        : `${rep.summary.unmappedSalesCount} unmapped`;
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
      const rawManualOut = state.transferOuts[item.key];
      const hasManualOut = rawManualOut !== undefined && rawManualOut !== null && rawManualOut !== '' && parseNumber(rawManualOut) !== null;
      const manualOut = hasManualOut ? parseNumber(rawManualOut) : 0;
      if (useOverride) {
        const entry = matchTransferEntry(item, state.transfers);
        item.transferInQty = entry ? entry.transferIn : 0;
        const effectiveOut = hasManualOut ? manualOut : (entry ? entry.transferOut : 0);
        // Never touch carried item.openingQty; only update Transfer In/Out & Total
        item.totalQty = item.openingQty + item.transferInQty - effectiveOut;
      } else {
        item.transferInQty = item.stockTransferInQty;
        // Preserve carried openingQty in Continue mode; only update Transfer In & Total
        item.totalQty = item.openingQty + item.stockTransferInQty;
      }
    }
    updateTabBadges();
  }

  function renderUploadPanel(kind) {
    const info = state.uploads[kind];
    const dz = $(`#dropzone-${kind}`);
    const meta = $(`#meta-${kind}`);
    const panelCard = kind === 'transfers' ? $('.transfer-upload-card') : $(`#panel-${kind}`);
    const badgeEl = $(`#status-badge-${kind}`);
    if (!info) {
      dz.classList.remove('hidden'); meta.classList.add('hidden');
      $(`#detected-${kind}-badge`).classList.add('hidden');
      if (panelCard) panelCard.classList.remove('is-loaded');
      if (badgeEl) {
        badgeEl.textContent = kind === 'transfers' ? 'Optional' : 'Required';
        badgeEl.className = `badge ${kind === 'transfers' ? 'badge-ignored' : 'badge-pending'} panel-status`;
      }
      if (kind === 'transfers') {
        state.transfers = null;
        const modeWrap = $('#transfer-mode-wrap');
        if (modeWrap) modeWrap.classList.add('hidden');
        if (state.ui.varFilter === 'transMismatch') state.ui.varFilter = 'all';
        reapplyTransferReport();
      }
      updateImportButton();
      renderPersistenceStatus();
      return;
    }
    if (panelCard) panelCard.classList.add('is-loaded');
    if (badgeEl) {
      badgeEl.textContent = '✓ Ready';
      badgeEl.className = 'badge badge-exact panel-status';
    }

    if (kind === 'sales' && !info._posChecked) {
      const det = detectPOSSalesFormat(info.matrix);
      info.isPOS = det.isPOS;
      info.detectedPeriod = det.period || '';
      if (det.isPOS) {
        info.headerRow = det.headerRow;
        if (det.period) {
          state.settings.periodLabel = det.period;
          if ($('#period-label')) $('#period-label').value = det.period;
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
      $(`#stats-transfers`).textContent = `${parsedTrf.approvedCount} Transfer Approved rows (${parsedTrf.uniqueCodes} items)${parsedTrf.approvedOutCount ? ` · ${parsedTrf.approvedOutCount} out` : ''}${parsedTrf.pendingCount ? ` · ${parsedTrf.pendingCount} pending requests ignored` : ''}${parsedTrf.ignoredOtherOutletCount ? ` · ${parsedTrf.ignoredOtherOutletCount} other-outlet rows ignored` : ''}${parsedTrf.rejectedRows && parsedTrf.rejectedRows.length ? ` · ${parsedTrf.rejectedRows.length} invalid numbers rejected` : ''}`;
      if (parsedTrf.rejectedRows && parsedTrf.rejectedRows.length) {
        showImportWarnings([`Transfer Report — rejected ${parsedTrf.rejectedRows.length} invalid numeric value(s): ${formatRejectedSummary(parsedTrf.rejectedRows)}`]);
      }
      reapplyTransferReport();
      if (state.settings.transferMode === 'override' && state.stockItems.length) {
        showToast('Override mode is active — Transfer In & Out updated from Transfer Report.');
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
    const importTabBtn = $('.tab-btn[data-tab="import"]');
    if (importTabBtn) importTabBtn.classList.toggle('is-complete', ready);
    $('#btn-process-imports').disabled = !ready || state.locked;
    $('#btn-process-manual').disabled = !ready;
    $('#import-status-msg').textContent = !ready
      ? 'Upload your Stock On Hand & POS Sales Excel files. Food & soft beverages are excluded automatically.'
      : state.locked
        ? 'Reports ready! Your frozen recipes will be applied automatically when you click "Open Monthly Report →".'
        : 'Ready! Choose "Import & Map Manually" to link every drink yourself with search, or "Import w/ 7SB Presets" for a quick head start.';
  }

  function processImports(goToTab = 'variance', applyPresets = false, isNewImport = true) {
    const stockUp = state.uploads.stock;
    const salesUp = state.uploads.sales;
    if (!stockUp || !salesUp) return;
    if (isNewImport && !guardMonthOpen('import new reports')) return;

    // Ensure an active month record exists
    const hadNoMonth = !state.activeMonthId;
    const incomingPeriod = (salesUp.isPOS && salesUp.detectedPeriod) ? salesUp.detectedPeriod : '';
    const activeMonth = ensureActiveMonthForData(detectMonthIdFromPeriod(incomingPeriod));
    if (hadNoMonth && activeMonth && activeMonth.monthId) {
      BarStockDB.putUploads(DRAFT_UPLOADS_KEY, { stock: null, sales: null, transfers: null }).catch(() => {});
    }

    // Fix 2: Detect incoming report period & protect against silently reusing stale monthly counts/notes
    if (isNewImport && hasMonthlyData()) {
      const savedP = cleanLabel(state.dataPeriod);
      const samePeriod = incomingPeriod && savedP && normKey(incomingPeriod) === normKey(savedP);
      if (!samePeriod) {
        const oldLbl = savedP ? `"${savedP}"` : 'an unknown/older period';
        const newLbl = incomingPeriod ? `"${incomingPeriod}"` : 'an unknown period';
        const clearOld = confirm(
          `Saved closing counts, transfer outs, or notes belong to ${oldLbl}, and this upload is for ${newLbl}.\n\n` +
          `Click OK to CLEAR old closing counts, transfer outs & notes for the new report.\n` +
          `Click Cancel to KEEP the existing counts & notes.`
        );
        if (clearOld) {
          state.closingCounts = {};
          state.closingBreakdown = {};
          state.estimatedCounts = {};
          state.transferOuts = {};
          state.notes = {};
          state.dataPeriod = incomingPeriod;
        }
      }
    } else if (incomingPeriod && !hasMonthlyData()) {
      state.dataPeriod = incomingPeriod;
    }

    // Always update Period Label from the new POS file when detected
    if (incomingPeriod) {
      state.settings.periodLabel = incomingPeriod;
      if ($('#period-label')) $('#period-label').value = incomingPeriod;
    }

    const sNameCol = $('#map-stock-name').value;
    const sQtyCol = $('#map-stock-qty').value;
    const sBopCol = $('#map-stock-bop').value;
    const sCodeCol = $('#map-stock-code').value;
    const sSizeCol = $('#map-stock-size').value;
    const sCostCol = $('#map-stock-cost').value;
    const sUnit = $('#map-stock-unit').value;
    const sPhysCol = $('#map-stock-physical').value;

    const stockRejected = [];
    const salesRejected = [];

    const stockMap = new Map();
    for (const row of stockUp.table.rows) {
      const name = cleanLabel(row[sNameCol]);
      if (!name) continue;
      const key = normKey(name);
      const rawQty = row[sQtyCol];
      if (isRejectedNumber(rawQty)) stockRejected.push({ rowLabel: name, field: 'Stock Lvl.', value: cleanLabel(rawQty) });
      const totalStockLvl = parseNumber(rawQty) || 0;

      const rawBop = sBopCol ? row[sBopCol] : '';
      if (sBopCol && isRejectedNumber(rawBop)) stockRejected.push({ rowLabel: name, field: 'B.O.P. Lvl.', value: cleanLabel(rawBop) });
      const bop = sBopCol ? (parseNumber(rawBop) || 0) : totalStockLvl;
      const transferIn = sBopCol ? (totalStockLvl - bop) : 0;
      const code = sCodeCol ? cleanLabel(row[sCodeCol]) : '';
      const rawSizeStr = sSizeCol ? cleanLabel(row[sSizeCol]) : '';
      const rawCost = sCostCol ? row[sCostCol] : '';
      if (sCostCol && isRejectedNumber(rawCost)) stockRejected.push({ rowLabel: name, field: 'Unit Cost', value: cleanLabel(rawCost) });
      const fileCost = sCostCol ? (parseNumber(rawCost) || 0) : 0;

      const sizeInfo = detectContainerSize(name, rawSizeStr, state.settings.defaultBottleMl);
      const cat = classifyStockItem(name);
      const saved = state.stockMeta[key];

      const sizeMl = (saved && saved.sizeMl) ? saved.sizeMl : sizeInfo.sizeMl;
      const type = (saved && saved.type) ? saved.type : sizeInfo.type;
      const cost = (saved && saved.cost > 0) ? saved.cost : fileCost;
      const convItem = { type, sizeMl };
      const bopConv = convertStockQtyToContainers(bop, sUnit, convItem);
      const totalConv = convertStockQtyToContainers(totalStockLvl, sUnit, convItem);
      const transferInConv = convertStockQtyToContainers(transferIn, sUnit, convItem);

      if (!stockMap.has(key)) {
        stockMap.set(key, {
          name,
          key,
          code,
          stockSizeLabel: rawSizeStr || (type === 'keg' ? `${sizeMl / 1000}L KEG` : type === 'each' ? `BTL/CAN ${sizeMl}ML` : `${sizeMl}ML`),
          group: cat.group,
          typeLabel: cat.typeLabel,
          openingQty: bopConv,
          stockTransferInQty: transferInConv,
          stockTotalQty: totalConv,
          transferInQty: transferInConv,
          totalQty: totalConv,
          stockUnit: 'units',
          rawStockUnit: sUnit,
          sizeMl,
          type,
          cost,
          sizeWarning: sizeInfo.sizeWarning || '',
        });
      } else {
        const ex = stockMap.get(key);
        ex.openingQty += bopConv;
        ex.stockTransferInQty += transferInConv;
        ex.stockTotalQty += totalConv;
        ex.transferInQty += transferInConv;
        ex.totalQty += totalConv;
        if (!ex.code && code) ex.code = code;
        if (!(ex.cost > 0) && cost > 0) ex.cost = cost;
      }

      if (sPhysCol && row[sPhysCol] !== '' && row[sPhysCol] !== null && row[sPhysCol] !== undefined) {
        if (isRejectedNumber(row[sPhysCol])) {
          stockRejected.push({ rowLabel: name, field: 'Physical Count', value: cleanLabel(row[sPhysCol]) });
        } else {
          const ph = parseNumber(row[sPhysCol]);
          if (ph !== null && ph < 0) {
            stockRejected.push({ rowLabel: name, field: 'Physical Count (negative)', value: String(ph) });
          } else if (ph !== null) {
            state.closingCounts[key] = convertStockQtyToContainers(ph, sUnit, convItem);
            delete state.closingBreakdown[key];
            delete state.estimatedCounts[key];
          }
        }
      }
    }
    const rawStockItems = Array.from(stockMap.values()).map((it) => ({ ...it, bopQty: it.openingQty, reportBopQty: it.openingQty }));
    // Apply opening mode (Continue vs Start fresh) while ALWAYS keeping Transfer In = Stock Lvl - B.O.P.
    let pendingCarryIssues = [];
    const prevMonth = activeMonth.sourceMonthId ? state.months[activeMonth.sourceMonthId] : null;
    if (prevMonth) {
      const applied = applyOpeningMode(rawStockItems, prevMonth, {
        mode: activeMonth.openingMode || 'fresh',
        decisions: activeMonth.carryDecisions || {},
      });
      state.stockItems = applied.items;
      activeMonth.carryComparison = applied.comparison;
      activeMonth.carryIssues = applied.unresolvedIssues;
      activeMonth.carryResolved = applied.unresolvedIssues.length === 0;
      pendingCarryIssues = applied.unresolvedIssues;
    } else {
      state.stockItems = rawStockItems;
      activeMonth.carryComparison = null;
      activeMonth.carryIssues = [];
      activeMonth.carryResolved = true;
    }
    activeMonth.uploadsMeta = {
      stock: stockUp.fileName || null,
      sales: salesUp.fileName || null,
      transfers: state.uploads.transfers ? state.uploads.transfers.fileName : null,
    };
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
      if (parsed.rejectedRows && parsed.rejectedRows.length) {
        salesRejected.push(...parsed.rejectedRows);
      }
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
        const rawQty = row[slQtyCol];
        if (isRejectedNumber(rawQty)) {
          salesRejected.push({ rowLabel: name, field: 'Qty Sold', value: cleanLabel(rawQty) });
          continue;
        }
        const qty = parseNumber(rawQty) || 0;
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

    const warnMsgs = [];
    if (stockRejected.length) {
      warnMsgs.push(`Stock report — rejected ${stockRejected.length} invalid number(s): ${formatRejectedSummary(stockRejected)}`);
    }
    if (salesRejected.length) {
      warnMsgs.push(`Sales report — rejected ${salesRejected.length} invalid number(s): ${formatRejectedSummary(salesRejected)}`);
    }
    if (state.transfers && state.transfers.rejectedRows && state.transfers.rejectedRows.length) {
      warnMsgs.push(`Transfer report — rejected ${state.transfers.rejectedRows.length} invalid number(s): ${formatRejectedSummary(state.transfers.rejectedRows)}`);
    }
    showImportWarnings(warnMsgs);
    if (warnMsgs.length) {
      showToast(`Imported with ${stockRejected.length + salesRejected.length} rejected invalid number(s) — check warning banner.`, true);
    }

    // Apply 7SB starter presets only when unlocked & requested
    if (applyPresets && !state.locked) {
      const presets = buildSevenSBPresetRecipes(state.salesItems, state.stockItems, state.settings);
      let added = 0;
      for (const [k, rec] of Object.entries(presets)) {
        if (!state.recipes[k] || (!state.recipes[k].ignored && !(state.recipes[k].ingredients || []).length)) {
          state.recipes[k] = rec;
          syncRecipeKeyToActiveMonth(k);
          added++;
        }
      }
      if (added > 0) showToast(`Applied ${added} 7'S Sport Bar mappings (including (Z) drinks, HH & starter cocktails).`);
    }

    // Snapshot live recipes/settings into the active open month
    if (activeMonth && activeMonth.status === 'open') {
      activeMonth.recipesUsed = deepClone(state.recipes);
      activeMonth.stockMeta = deepClone(state.stockMeta);
      activeMonth.settingsSnapshot = deepClone(state.settings);
    }
    if (isNewImport) markActiveMonthEdited();

    saveState();
    persistActiveUploads();
    renderMonthBanners();
    renderCarryComparison();
    if (pendingCarryIssues.length > 0 && isNewImport) {
      openCarryReviewModal();
    }
    if (applyPresets && !state.locked && countValidRecipes() > 0) {
      setTimeout(maybePromptLockRecipes, 180);
    }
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
    const effRecipes = getEffectiveRecipes();
    const isReadOnly = state.locked || isActiveMonthClosed();
    let cAll = 0, cUnm = 0, cMap = 0, cInc = 0, cCock = 0, cIgn = 0;

    const classified = state.salesItems.map((sale) => {
      const rec = effRecipes[sale.key] || { salesName: sale.name, ignored: false, ingredients: [], notes: '' };
      const activeIngs = (rec.ingredients || []).filter((i) => i.stockName && Number(i.ml) > 0);
      const validIngs = activeIngs.filter((i) => stockByKey.has(normKey(i.stockName)));
      const missingIngs = activeIngs.filter((i) => !stockByKey.has(normKey(i.stockName)));
      let status = 'unmapped';
      if (rec.ignored) status = 'ignored';
      else if (missingIngs.length > 0) status = 'incomplete';
      else if (validIngs.length > 1) status = 'cocktail';
      else if (validIngs.length === 1) status = 'mapped';

      cAll++;
      if (status === 'unmapped') cUnm++;
      if (status === 'incomplete') cInc++;
      if (status === 'mapped' || status === 'cocktail') cMap++;
      if (status === 'cocktail') cCock++;
      if (status === 'ignored') cIgn++;
      return { sale, rec, status, missingIngs };
    });

    const pillLabels = {
      all: `All (${cAll})`,
      unmapped: `Unmapped (${cUnm})`,
      mapped: `Mapped (${cMap})`,
      incomplete: `Incomplete (${cInc})`,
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
      if (state.ui.mapFilter === 'incomplete' && status !== 'incomplete') return false;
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

    listEl.innerHTML = visible.map(({ sale, rec, status, missingIngs }) => {
      const missingNames = missingIngs.map((m) => m.stockName).join(', ');
      const tags = [
        sale.isHH ? '<span class="badge badge-hh">HH</span>' : '',
        sale.isZero ? '<span class="badge badge-z">(Z) Package</span>' : '',
        rec.starter && status !== 'unmapped'
          ? `<span class="badge badge-starter">Starter — Verify ml</span>${!isReadOnly ? ` <button type="button" class="btn btn-xs btn-ghost" data-verify-rec="${esc(sale.key)}" title="Mark this recipe as verified">✓ Verify</button>` : ''}`
          : '',
        status === 'incomplete' ? `<span class="badge badge-warn">Incomplete recipe · Missing: ${esc(missingNames)}</span>`
          : status === 'cocktail' ? `<span class="badge badge-cocktail">Cocktail (${(rec.ingredients || []).length})</span>`
            : status === 'mapped' ? '<span class="badge badge-exact">Mapped</span>'
              : status === 'ignored' ? '<span class="badge badge-ignored">Ignored</span>'
                : '<span class="badge badge-unmapped">Unmapped</span>',
      ].join(' ');

      let sugHtml = '';
      if (status === 'unmapped' && !isReadOnly) {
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
      const displayIngs = !rec.ignored && ings.length === 0 ? (isReadOnly ? [] : [{ stockName: '', ml: '', _draft: true }]) : ings;
      const ingHtml = rec.ignored ? '' : `
        ${rec.notes ? `<div class="size-hint" style="margin-top:-2px;">Note: ${esc(rec.notes)}</div>` : ''}
        <div class="ing-list">
          ${displayIngs.length === 0 && isReadOnly ? `<div class="muted" style="font-size:12.5px;">Not mapped (${isActiveMonthClosed() ? 'month closed' : 'unlock to map'}).</div>` : ''}
          ${displayIngs.map((ing, idx) => {
            const stk = stockByKey.get(normKey(ing.stockName));
            const isEa = stk && (stk.type === 'each' || stk.type === 'unit');
            const fullMl = stk ? stk.sizeMl : 750;
            const totalDed = (Number(ing.ml) || 0) * sale.qty;
            if (isReadOnly) {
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
            ${isReadOnly ? '' : `<div class="btn-row">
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
    syncRecipeKeyToActiveMonth(salesKey);
    return state.recipes[salesKey];
  }

  function autoMatchAndPresets() {
    if (!guardMonthOpen('auto-match recipes')) return;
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
        syncRecipeKeyToActiveMonth(sale.key);
        count++;
        continue;
      }
      const sug = suggestStockMatch(sale.name, state.stockItems, state.settings);
      if (sug && sug.score >= 0.62) {
        state.recipes[sale.key] = { salesName: sale.name, ignored: false, starter: true, ingredients: [{ stockName: sug.stockName, ml: sug.pourMl }], notes: 'Auto-matched — please verify' };
        syncRecipeKeyToActiveMonth(sale.key);
        count++;
      }
    }
    if (count > 0) markActiveMonthEdited();
    saveState(); updateTabBadges(); renderMappingList();
    showToast(count > 0 ? `Mapped ${count} items! Review any "Starter — Verify ml" cocktails.` : 'All confident matches are already mapped.');
    if (count > 0) setTimeout(maybePromptLockRecipes, 180);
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
    const effRecipes = getEffectiveRecipes();
    const effSettings = getEffectiveSettings();
    const monthClosed = isActiveMonthClosed();
    const rep = computeVarianceReport(state.stockItems, state.salesItems, effRecipes, state.closingCounts, state.transferOuts, effSettings.toleranceUnits, state.transfers, effSettings.transferMode);
    state.lastReport = rep;
    const sum = rep.summary;
    const cur = effSettings.currency || 'AED';

    const period = effSettings.periodLabel ? `${effSettings.periodLabel} · ` : '';
    const monthTag = state.activeMonthId ? `[${state.activeMonthId}${monthClosed ? ' 🔒' : ''}] ` : '';
    $('#variance-subtitle').innerHTML = `${esc(monthTag)}${esc(period)}<code>Consumption = Total − Closing</code> · <code>Variation = Sales − Consumption</code> (negative = loss, positive = overage) · Exact ml math (<code>${effSettings.sgl}/${effSettings.dbl}ml</code> shots, <code>${effSettings.wine}ml</code> wine, <code>${effSettings.pint}/${effSettings.hp}ml</code> pints).`;
    renderCarryComparison();

    const alertEl = $('#unmapped-alert');
    if (sum.unmappedSalesCount > 0) {
      alertEl.classList.remove('hidden');
      const names = rep.unmappedSales.slice(0, 5).map((u) => u.name).join(', ');
      const extra = sum.unmappedSalesCount > 5 ? ` +${sum.unmappedSalesCount - 5} more` : '';
      $('#unmapped-alert-text').innerHTML = `<strong>${sum.unmappedSalesCount} unmapped POS item${sum.unmappedSalesCount === 1 ? '' : 's'}</strong> not deducted yet: ${esc(names)}${extra}.`;
    } else alertEl.classList.add('hidden');

    const incAlertEl = $('#incomplete-alert');
    if (incAlertEl) {
      if (sum.incompleteRecipeCount > 0) {
        incAlertEl.classList.remove('hidden');
        const sample = rep.incompleteRecipes.slice(0, 4).map((x) => `${x.salesName} (missing: ${x.missingIngredients.join(', ')})`).join('; ');
        const extra = sum.incompleteRecipeCount > 4 ? ` +${sum.incompleteRecipeCount - 4} more` : '';
        $('#incomplete-alert-text').innerHTML = `<strong>${sum.incompleteRecipeCount} incomplete recipe${sum.incompleteRecipeCount === 1 ? '' : 's'}</strong> — missing ingredient(s) not in current stock: ${esc(sample)}${extra}.`;
      } else incAlertEl.classList.add('hidden');
    }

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
        <div class="kpi-sub">${sum.mappedSalesCount} POS item${sum.mappedSalesCount === 1 ? '' : 's'} (${sum.cocktailCount} cocktail${sum.cocktailCount === 1 ? '' : 's'})</div>
      </div>
      <div class="kpi-card ${counted ? netCls : ''}">
        <div class="kpi-label">Net Variation Value</div>
        <div class="kpi-value">${counted ? `${sum.totalVarianceValue >= 0 ? '+' : '−'}${curEsc} ${Math.abs(sum.totalVarianceValue).toFixed(2)}` : '—'}</div>
        <div class="kpi-sub">${counted ? `${counted} item${counted === 1 ? '' : 's'} counted${exactDeltaTxt}` : 'Enter Closing Lvl. Qty'}</div>
      </div>
      <div class="kpi-card kpi-red">
        <div class="kpi-label">Total Shortages</div>
        <div class="kpi-value">${sum.shortageCount ? `−${curEsc} ${Math.abs(sum.shortageValue).toFixed(2)}` : `${curEsc} 0.00`}</div>
        <div class="kpi-sub">${sum.shortageCount} item${sum.shortageCount === 1 ? '' : 's'} short</div>
      </div>
      <div class="kpi-card kpi-green">
        <div class="kpi-label">Total Overages</div>
        <div class="kpi-value">${sum.overageCount ? `+${curEsc} ${sum.overageValue.toFixed(2)}` : `${curEsc} 0.00`}</div>
        <div class="kpi-sub">${sum.overageCount} item${sum.overageCount === 1 ? '' : 's'} over</div>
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
        <div class="kpi-sub">${sum.transferMatchedCount} matched · ${sum.transferPendingLineCount} pending req ignored${sum.transferIgnoredOutletCount ? ` · ${sum.transferIgnoredOutletCount} other-outlet ignored` : ''}</div>
      </div>` : ''}
    `;

    const trustChecks = computeTrustChecks(rep, {
      recipes: effRecipes,
      salesItems: state.salesItems,
      transfers: state.transfers,
      periodLabel: effSettings.periodLabel,
      salesPeriodLabel: state.dataPeriod || effSettings.periodLabel,
    });
    state.lastTrustChecks = trustChecks;
    const provBadge = $('#variance-provisional-badge');
    if (provBadge) {
      provBadge.classList.toggle('hidden', !rep.rows.length);
      provBadge.textContent = trustChecks.isProvisional ? `PROVISIONAL (${trustChecks.failingCount} check${trustChecks.failingCount === 1 ? '' : 's'})` : 'Ready / Verified ✓';
      provBadge.className = trustChecks.isProvisional ? 'badge badge-warn' : 'badge badge-exact';
    }
    const trustEl = $('#trust-checks-panel');
    if (trustEl) {
      if (!rep.rows.length) {
        trustEl.classList.add('hidden');
      } else {
        trustEl.classList.remove('hidden');
        trustEl.className = trustChecks.isProvisional ? 'banner banner-warning' : 'banner banner-success';
        trustEl.innerHTML = `
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
            <strong>${trustChecks.isProvisional ? `Check before trusting — Report is PROVISIONAL (${trustChecks.failingCount} item${trustChecks.failingCount === 1 ? '' : 's'} to review)` : 'Check before trusting — All 6 checks passed ✓'}</strong>
            <span class="muted" style="font-size:12px;">Exports are marked ${trustChecks.isProvisional ? '<code>[PROVISIONAL]</code>' : 'ready'} until all checks clear.</span>
          </div>
          <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:6px;">
            ${trustChecks.items.map((c) => `
              <div style="display:flex;align-items:flex-start;justify-content:space-between;gap:8px;padding:6px 9px;border-radius:8px;background:rgba(15,23,42,0.45);border:1px solid ${c.ok ? 'rgba(52,211,153,0.28)' : 'rgba(251,191,36,0.35)'};font-size:12px;">
                <div style="min-width:0;">
                  <div style="font-weight:700;color:${c.ok ? '#34d399' : '#fbbf24'};">${c.ok ? '✓' : '⚠'} ${esc(c.label)}</div>
                  <div class="muted" style="font-size:11.5px;margin-top:2px;">${esc(c.detail)}</div>
                </div>
                ${c.action ? `<button type="button" class="btn btn-xs btn-secondary" data-trust-action="${esc(c.action)}" style="flex-shrink:0;">Review</button>` : ''}
              </div>
            `).join('')}
          </div>
        `;
      }
    }

    const brandTotals = computeKegBrandTotals(rep.rows);
    const btEl = $('#keg-brand-totals');
    if (btEl) {
      if (!brandTotals.length) {
        btEl.classList.add('hidden');
      } else {
        btEl.classList.remove('hidden');
        btEl.innerHTML = `
          <div style="padding:10px 12px;border-radius:12px;background:var(--surface-subtle);border:1px solid var(--border);">
            <div style="font-size:12.5px;font-weight:700;margin-bottom:6px;">Combined Keg Brand Totals (Multi-Size Kegs, in Liters)</div>
            <div style="display:grid;gap:6px;">
              ${brandTotals.map((b) => `
                <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;font-size:12px;">
                  <span><strong>${esc(b.brand)}</strong> <span class="muted">(${esc(b.kegSizes.join(' + '))})</span></span>
                  <span style="font-family:var(--mono);">
                    Open: <strong>${b.openingL.toFixed(1)}L</strong> ·
                    In: <strong>${b.transferInL.toFixed(1)}L</strong> ·
                    Total: <strong>${b.totalL.toFixed(1)}L</strong> ·
                    Sales: <strong>${b.salesL.toFixed(1)}L</strong> ·
                    Closing: <strong>${b.countedAll ? `${b.closingL.toFixed(1)}L` : `Pending (${b.pendingItems})`}</strong>
                    ${b.countedAll ? ` · Var: <strong class="${b.varL < -0.5 ? 'val-shortage' : b.varL > 0.5 ? 'val-overage' : 'val-exact'}">${b.varL >= 0 ? '+' : ''}${b.varL.toFixed(1)}L (${b.varValue >= 0 ? '+' : '−'}${curEsc} ${Math.abs(b.varValue).toFixed(2)})</strong>` : ''}
                  </span>
                </div>
              `).join('')}
            </div>
          </div>
        `;
      }
    }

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
      if (!state.ui.showInactiveVar && !q && !isColFiltered('name') && (state.ui.varFilter === 'all' || state.ui.varFilter === 'pending') && !isActive) return false;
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
        const rowBadge = [
          r.soldWithZeroStock ? '<span class="badge badge-warn">0 Stock!</span>' : '',
          r.expectedClosingUnits < 0 ? '<span class="badge badge-warn" title="POS sales exceed available stock — check mapping, transfers, or opening">Sales exceed stock</span>' : '',
        ].filter(Boolean).join(' ');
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
            <td class="num" data-label="Transfer Out"><input type="number" inputmode="decimal" class="inline-num-sm" step="0.01" data-tout-field="1" ${isActiveMonthClosed() ? 'disabled' : ''} value="${r.manualOutQty !== null ? r.manualOutQty : (r.transferOutQty ? r.transferOutQty : '')}" placeholder="0" />${(() => {
              if (r.transferOutSource === 'report') return `<div class="size-hint" title="Applied from Stock Transfer Report (override mode). Type a number to override.">from Trf Report</div>`;
              if (r.transferCheck && r.transferCheck.reportOut > 0) {
                return `<div class="size-hint" title="Approved transfers OUT found in Stock Transfer Report">${r.transferOutSource === 'manual' ? 'manual · ' : ''}Trf Out: ${r.transferCheck.reportOut.toFixed(2)}</div>`;
              }
              return '';
            })()}</td>
            <td class="num" data-label="Total Avail"><strong>${r.totalQty.toFixed(2)}</strong></td>
            ${(() => {
              const estBadge = (r.closingQty !== null && state.estimatedCounts[r.key])
                ? ' <span class="badge badge-estimated" title="Filled automatically with Expected Closing — replace with a physical count">Estimated</span>'
                : '';
              if (r.type === 'bottle') {
                const split = getSafeClosingSplit(r);
                const fullVal = split.full !== undefined && split.full !== null ? split.full : '';
                const mlVal = split.openMl !== undefined && split.openMl !== null ? split.openMl : '';
                const exp = deriveSplitFromUnits(r, Math.max(0, r.expectedClosingUnits));
                const calcTxt = r.closingQty !== null
                  ? `= <strong>${r.closingQty.toFixed(2)}</strong> btl${mlVal !== '' && Number(mlVal) > 0 ? ` (${Number(mlVal)}/${r.sizeMl} ml)` : ''}${estBadge}`
                  : `Exp: ${exp.full} + ${exp.openMl || 0} ml`;
                return `<td class="num closing-cell" data-span="2" data-label="Closing Lvl. (Full + Open ml)">
                  <div class="closing-split">
                    <label class="closing-mini">
                      <span>Full</span>
                      <input type="number" inputmode="numeric" class="inline-num-xs" min="0" step="1" data-closing-part="full" ${isActiveMonthClosed() ? 'disabled' : ''} value="${esc(fullVal)}" placeholder="${exp.full}" />
                    </label>
                    <label class="closing-mini">
                      <span>Open ml</span>
                      <input type="number" inputmode="decimal" class="inline-num-xs" min="0" step="5" data-closing-part="openMl" ${isActiveMonthClosed() ? 'disabled' : ''} value="${esc(mlVal)}" placeholder="${exp.openMl || '0'}" />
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
                    calcTxt = `<span class="closing-warn">&lt; ${tareKg} kg empty → 0 L</span> · = <strong>${calc.units.toFixed(2)}</strong> keg${estBadge}`;
                  } else if (kgVal !== '' && Number(kgVal) === 0) {
                    calcTxt = `0 kg (empty) · = <strong>${calc.units.toFixed(2)}</strong> keg${estBadge}`;
                  } else if (kgVal !== '') {
                    calcTxt = `${Number(kgVal)}−${tareKg}=${calc.liquidKg.toFixed(1)}L/${kegL}L · = <strong>${calc.units.toFixed(2)}</strong> keg${estBadge}`;
                  } else {
                    calcTxt = `= <strong>${calc.units.toFixed(2)}</strong> keg${estBadge}`;
                  }
                } else {
                  calcTxt = `Tare −${tareKg} kg (${kegL}L keg)`;
                }
                const exp = deriveSplitFromUnits(r, Math.max(0, r.expectedClosingUnits));
                return `<td class="num closing-cell" data-span="2" data-label="Closing Lvl. (Full + Open Keg kg)">
                  <div class="closing-split">
                    <label class="closing-mini">
                      <span>Full</span>
                      <input type="number" inputmode="numeric" class="inline-num-xs" min="0" step="1" data-closing-part="full" ${isActiveMonthClosed() ? 'disabled' : ''} value="${esc(fullVal)}" placeholder="${exp.full}" />
                    </label>
                    <label class="closing-mini">
                      <span>Open kg</span>
                      <input type="number" inputmode="decimal" class="inline-num-xs" min="0" step="0.1" data-closing-part="grossKg" ${isActiveMonthClosed() ? 'disabled' : ''} value="${esc(kgVal)}" placeholder="−${tareKg}kg" />
                    </label>
                  </div>
                  <div class="closing-total">${calcTxt}</div>
                </td>`;
              }
              return `<td class="num" data-label="Closing Lvl."><input type="number" inputmode="decimal" class="inline-num" step="1" min="0" data-closing-field="1" ${isActiveMonthClosed() ? 'disabled' : ''} value="${r.closingQty !== null ? r.closingQty : ''}" placeholder="${Math.max(0, r.expectedClosingUnits).toFixed(0)}" />${estBadge ? `<div class="closing-total">${estBadge}</div>` : ''}</td>`;
            })()}
            <td class="num" data-label="Consumption">${r.consumptionQty !== null ? r.consumptionQty.toFixed(2) : '<span class="muted">—</span>'}</td>
            <td class="num" data-label="Sales (Units)"><strong>${r.salesUnits.toFixed(2)}</strong><div class="size-hint">${r.isUnitBased ? `${Math.round(r.soldRaw)} ea` : `${Math.round(r.soldRaw).toLocaleString()} ml`}</div></td>
            <td class="num ${vCls}" data-label="Var Qty">${r.variationQty !== null ? fmtSigned(r.variationQty, 2) : '<span class="muted">—</span>'}</td>
            <td class="num ${vCls}" data-label="Var Value (${esc(cur)})">${r.variationValue !== null ? fmtSigned(r.variationValue, 2) : '<span class="muted">—</span>'}</td>
            <td class="nowrap" data-span="2" data-label="Justification / Action Plan">
              <input type="text" class="note-input" data-note-field="justification" ${isActiveMonthClosed() ? 'disabled' : ''} value="${esc(note.justification)}" placeholder="Justification..." />
              <div style="margin-top:4px;"><input type="text" class="note-input" data-note-field="actionPlan" ${isActiveMonthClosed() ? 'disabled' : ''} value="${esc(note.actionPlan)}" placeholder="Action plan..." /></div>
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
    if (!guardMonthOpen('upload closing counts')) return;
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
      let fuzzyAccepted = 0;
      let fuzzySkipped = 0;
      const fuzzyCandidates = [];
      const unmatchedRows = [];
      const rejectedRows = [];

      const prevExistingKeys = Object.keys(state.closingCounts || {}).filter(
        (k) => state.closingCounts[k] !== undefined && state.closingCounts[k] !== null && state.closingCounts[k] !== ''
      );
      const touchedKeys = new Set();

      for (const row of tbl.rows) {
        const rawCode = codeCol ? cleanLabel(row[codeCol]) : '';
        const rawName = cleanLabel(row[nameCol]);
        const rawVal = row[closeCol];
        const rowLabel = rawCode && rawName ? `${rawCode} — ${rawName}` : (rawName || rawCode || '(unnamed row)');

        if (isRejectedNumber(rawVal)) {
          rejectedRows.push({ rowLabel, field: 'Closing Lvl.', value: cleanLabel(rawVal) });
          continue;
        }
        const val = parseNumber(rawVal);
        if (val === null) continue;
        if (val < 0) {
          rejectedRows.push({ rowLabel, field: 'Closing Lvl. (negative)', value: String(val) });
          continue;
        }
        if (!rawCode && !rawName) continue;

        let target = null;
        if (rawCode) {
          const codeMatches = state.stockItems.filter((s) => String(s.code || '').toUpperCase() === rawCode.toUpperCase());
          if (codeMatches.length === 1) target = codeMatches[0];
        }
        if (!target && rawName) target = state.stockItems.find((s) => s.key === normKey(rawName));

        if (target) {
          state.closingCounts[target.key] = val;
          delete state.closingBreakdown[target.key];
          delete state.estimatedCounts[target.key];
          touchedKeys.add(target.key);
          updated++;
          continue;
        }

        if (rawName) {
          const sug = suggestStockMatch(rawName, state.stockItems, state.settings);
          if (sug && sug.score >= 0.72) {
            const sugTarget = state.stockItems.find((s) => s.name === sug.stockName);
            if (sugTarget) {
              fuzzyCandidates.push({ rawCode, rawName, val, target: sugTarget, score: sug.score });
              continue;
            }
          }
        }
        unmatchedRows.push({ label: rowLabel, val });
      }

      // Ask user to confirm any match made by name similarity
      for (let i = 0; i < fuzzyCandidates.length; i++) {
        const fc = fuzzyCandidates[i];
        const pct = Math.round(fc.score * 100);
        const ok = confirm(
          `Confirm similarity match (${i + 1}/${fuzzyCandidates.length}):\n` +
          `"${fc.rawName}" → "${fc.target.name}" (${pct}% match)\n` +
          `Closing count: ${fc.val}\n\n` +
          `Click OK to apply this count, or Cancel to skip.`
        );
        if (ok) {
          state.closingCounts[fc.target.key] = fc.val;
          delete state.closingBreakdown[fc.target.key];
          delete state.estimatedCounts[fc.target.key];
          touchedKeys.add(fc.target.key);
          updated++;
          fuzzyAccepted++;
        } else {
          fuzzySkipped++;
          unmatchedRows.push({ label: `${fc.rawCode ? `${fc.rawCode} — ` : ''}${fc.rawName} (skipped match → ${fc.target.name})`, val: fc.val });
        }
      }

      let clearedOldBlank = 0;
      let keptOldBlank = 0;
      const blankWithOld = prevExistingKeys.filter((k) => !touchedKeys.has(k));
      if (blankWithOld.length > 0) {
        const stockNameByKey = new Map(state.stockItems.map((s) => [s.key, s.name]));
        const sampleNames = blankWithOld.slice(0, 5).map((k) => stockNameByKey.get(k) || k).join(', ');
        const extraTxt = blankWithOld.length > 5 ? ` +${blankWithOld.length - 5} more` : '';
        const keepOld = confirm(
          `${blankWithOld.length} item${blankWithOld.length === 1 ? ' has' : 's have'} an older closing count, but ${blankWithOld.length === 1 ? 'is' : 'are'} blank or missing in this new file:\n` +
          `${sampleNames}${extraTxt}\n\n` +
          `Click OK to KEEP the older values, or Cancel to CLEAR them to blank (Pending).`
        );
        if (keepOld) {
          keptOldBlank = blankWithOld.length;
        } else {
          for (const k of blankWithOld) {
            delete state.closingCounts[k];
            delete state.closingBreakdown[k];
            delete state.estimatedCounts[k];
          }
          clearedOldBlank = blankWithOld.length;
        }
      }

      if (updated > 0 || clearedOldBlank > 0) markActiveMonthEdited();
      saveState(); renderVarianceReport();

      const summaryEl = $('#closing-import-summary');
      const summaryTxt = $('#closing-import-summary-text');
      const summaryLines = [];
      if (keptOldBlank) summaryLines.push(`Kept older closing values for ${keptOldBlank} blank/missing row(s).`);
      if (clearedOldBlank) summaryLines.push(`Cleared older closing values for ${clearedOldBlank} blank/missing row(s) (now Pending).`);
      if (unmatchedRows.length) {
        const sample = unmatchedRows.slice(0, 8).map((u) => `${u.label} (${u.val})`).join('; ');
        const extra = unmatchedRows.length > 8 ? ` +${unmatchedRows.length - 8} more` : '';
        summaryLines.push(`${unmatchedRows.length} unmatched closing row(s): ${sample}${extra}`);
      }
      if (rejectedRows.length) {
        summaryLines.push(`${rejectedRows.length} rejected invalid number(s): ${formatRejectedSummary(rejectedRows)}`);
      }
      if (summaryEl && summaryTxt) {
        if (summaryLines.length) {
          summaryTxt.innerHTML = summaryLines.map((ln) => `<div>${esc(ln)}</div>`).join('');
          summaryEl.classList.remove('hidden');
        } else {
          summaryEl.classList.add('hidden');
        }
      }

      const bits = [`Imported closing counts for ${updated} item${updated === 1 ? '' : 's'}`];
      if (keptOldBlank) bits.push(`${keptOldBlank} older kept`);
      if (clearedOldBlank) bits.push(`${clearedOldBlank} older cleared`);
      if (fuzzyAccepted) bits.push(`${fuzzyAccepted} confirmed by similarity`);
      if (fuzzySkipped) bits.push(`${fuzzySkipped} skipped`);
      if (unmatchedRows.length) bits.push(`${unmatchedRows.length} unmatched`);
      if (rejectedRows.length) bits.push(`${rejectedRows.length} invalid numbers rejected`);
      showToast(`${bits.join(' · ')}.`, unmatchedRows.length > 0 || rejectedRows.length > 0);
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

  const BACKUP_SETTINGS_KEYS = [
    'currency', 'defaultBottleMl', 'toleranceUnits',
    'sgl', 'dbl', 'wine', 'pint', 'hp',
    'incAlcohol', 'incZeroAlc', 'incNonAlc', 'incTobacco', 'incMixers',
    'transferMode',
  ];

  function buildStockMetaRows() {
    const out = [];
    for (const [k, meta] of Object.entries(state.stockMeta || {})) {
      if (UNSAFE_KEYS.has(k) || !meta || typeof meta !== 'object') continue;
      out.push({
        'Stock Key': k,
        'Size ml': meta.sizeMl !== undefined && meta.sizeMl !== null ? meta.sizeMl : '',
        Type: meta.type || '',
        Cost: meta.cost !== undefined && meta.cost !== null ? meta.cost : '',
      });
    }
    return out;
  }

  function buildSettingsRows() {
    return BACKUP_SETTINGS_KEYS.map((k) => ({ Key: k, Value: state.settings[k] }));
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
    const metaRows = buildStockMetaRows();
    const settingRows = buildSettingsRows();
    if (!rows.length && !metaRows.length) { showToast('No recipes mapped yet.', true); return; }
    if (!hasSheetJS()) { downloadCSV(rows, '7SB_Recipes.csv'); return; }
    const wb = root.XLSX.utils.book_new();
    root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(rows.length ? rows : [{ 'Sales Item': '', Status: '', 'Stock Item': '', 'ml or Unit per Sale': '', Notes: '' }]), 'Recipes');
    if (metaRows.length) {
      root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(metaRows), 'StockMeta');
    }
    root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(settingRows), 'Settings');
    root.XLSX.writeFile(wb, `7SB_Recipes_${new Date().toISOString().slice(0, 10)}.xlsx`);
    showToast(`Backup exported (${rows.length} recipe lines, ${metaRows.length} stock size/cost overrides, ${settingRows.length} settings).`);
  }

  function importRecipesFile(file) {
    if (!guardUnlocked('import recipes') || !guardMonthOpen('import recipes')) return;
    readSpreadsheetFile(file, (parsed) => {
      // Prefer explicit "Recipes" sheet when present; stay compatible with old single-sheet recipe files
      let recipeMatrix = parsed.matrix;
      if (parsed.workbook && parsed.workbook.Sheets && parsed.workbook.Sheets.Recipes) {
        recipeMatrix = root.XLSX.utils.sheet_to_json(parsed.workbook.Sheets.Recipes, { header: 1, defval: '' });
      }

      const check = parseRecipesImportMatrix(recipeMatrix, state.recipes, { overwriteExisting: false });
      if (!check.ok) {
        showRecipeImportFeedback(`Import failed for "${file.name}": ${check.error}`, 'error', false);
        showToast(check.error, true);
        return;
      }

      // Ask explicitly before replacing any valid existing mapping (never silently overwrite user data!)
      let overwriteExisting = false;
      if (check.conflicts.length > 0) {
        const sampleNames = check.conflicts.slice(0, 6).map((c) => c.salesName).join(', ');
        const extra = check.conflicts.length > 6 ? ` +${check.conflicts.length - 6} more` : '';
        overwriteExisting = confirm(
          `${check.conflicts.length} recipe(s) in "${file.name}" differ from your existing saved mappings:\n${sampleNames}${extra}\n\n` +
          `Click OK to REPLACE those ${check.conflicts.length} existing recipe(s).\n` +
          `Click Cancel to KEEP your existing valid mappings and import only new recipes.`
        );
      }

      const res = parseRecipesImportMatrix(recipeMatrix, state.recipes, { overwriteExisting });
      let appliedCount = 0;
      for (const [k, rec] of Object.entries(res.incoming)) {
        const cur = state.recipes[k];
        const curHasData = !!(cur && (cur.ignored || (Array.isArray(cur.ingredients) && cur.ingredients.some((i) => i.stockName && (Number(i.ml) || 0) > 0))));
        if (curHasData && !overwriteExisting) continue;
        state.recipes[k] = rec;
        syncRecipeKeyToActiveMonth(k);
        appliedCount++;
      }

      // Restore StockMeta sheet if present
      let metaRestored = 0;
      const rejectedRows = res.rejectedRows.slice();
      const VALID_TYPES = new Set(['bottle', 'keg', 'each', 'unit']);
      if (parsed.workbook && parsed.workbook.Sheets && parsed.workbook.Sheets.StockMeta) {
        const metaMatrix = root.XLSX.utils.sheet_to_json(parsed.workbook.Sheets.StockMeta, { header: 1, defval: '' });
        const mTbl = matrixToTable(metaMatrix, 1);
        for (const row of mTbl.rows) {
          const sk = normKey(row['Stock Key'] || row['stock key'] || '');
          if (!sk || UNSAFE_KEYS.has(sk)) continue;
          const next = { ...(state.stockMeta[sk] || {}) };
          const rawSize = row['Size ml'];
          if (rawSize !== '' && rawSize !== undefined && rawSize !== null) {
            if (isRejectedNumber(rawSize)) rejectedRows.push({ rowLabel: `StockMeta ${sk}`, field: 'Size ml', value: cleanLabel(rawSize) });
            else {
              const sz = parseNumber(rawSize);
              if (sz && sz > 0) next.sizeMl = sz;
            }
          }
          const rawType = cleanLabel(row.Type || '').toLowerCase();
          if (VALID_TYPES.has(rawType)) next.type = rawType;
          const rawCost = row.Cost;
          if (rawCost !== '' && rawCost !== undefined && rawCost !== null) {
            if (isRejectedNumber(rawCost)) rejectedRows.push({ rowLabel: `StockMeta ${sk}`, field: 'Cost', value: cleanLabel(rawCost) });
            else {
              const cst = parseNumber(rawCost);
              if (cst !== null && cst >= 0) next.cost = cst;
            }
          }
          if (Object.keys(next).length) {
            state.stockMeta[sk] = next;
            metaRestored++;
          }
        }
      }

      // Restore Settings sheet if present
      let settingsRestored = 0;
      const allowedSet = new Set(BACKUP_SETTINGS_KEYS);
      if (parsed.workbook && parsed.workbook.Sheets && parsed.workbook.Sheets.Settings) {
        const sMatrix = root.XLSX.utils.sheet_to_json(parsed.workbook.Sheets.Settings, { header: 1, defval: '' });
        const sTbl = matrixToTable(sMatrix, 1);
        const BOOL_KEYS = new Set(['incAlcohol', 'incZeroAlc', 'incNonAlc', 'incTobacco', 'incMixers']);
        const INT_KEYS = new Set(['defaultBottleMl', 'sgl', 'dbl', 'wine', 'pint', 'hp']);
        for (const row of sTbl.rows) {
          const sk = cleanLabel(row.Key || '');
          if (!allowedSet.has(sk) || UNSAFE_KEYS.has(sk)) continue;
          const raw = row.Value;
          if (BOOL_KEYS.has(sk)) {
            if (typeof raw === 'boolean') state.settings[sk] = raw;
            else {
              const low = cleanLabel(raw).toLowerCase();
              if (low === 'true' || low === '1' || low === 'yes') state.settings[sk] = true;
              else if (low === 'false' || low === '0' || low === 'no') state.settings[sk] = false;
            }
            settingsRestored++;
          } else if (INT_KEYS.has(sk)) {
            const n = parseNumber(raw);
            if (n !== null && n > 0) { state.settings[sk] = Math.round(n); settingsRestored++; }
          } else if (sk === 'toleranceUnits') {
            const n = parseNumber(raw);
            if (n !== null && n >= 0) { state.settings[sk] = n; settingsRestored++; }
          } else if (sk === 'transferMode') {
            const low = cleanLabel(raw).toLowerCase();
            state.settings[sk] = low === 'override' ? 'override' : 'check';
            settingsRestored++;
          } else if (sk === 'currency') {
            const c = cleanLabel(raw);
            if (c) { state.settings[sk] = c; settingsRestored++; }
          }
        }
      }

      // Apply restored stockMeta onto currently loaded stock items if any
      if (metaRestored && state.stockItems.length) {
        for (const item of state.stockItems) {
          const m = state.stockMeta[item.key];
          if (!m) continue;
          if (m.sizeMl && m.sizeMl > 0) item.sizeMl = m.sizeMl;
          if (m.type) item.type = m.type;
          if (m.cost >= 0 && m.cost !== undefined) item.cost = m.cost;
        }
      }

      syncSettingsUI();
      saveState(); updateTabBadges(); renderMappingList(); renderPersistenceStatus();
      if (state.activeTab === 'stock') renderStockTable();
      if (state.activeTab === 'variance') renderVarianceReport();

      // Cross-check imported recipes against currently loaded POS sales
      const lines = [`Imported from "${file.name}": ${res.addedCount} new recipe(s)`];
      if (res.updatedCount > 0) lines[0] += `, ${res.updatedCount} replaced`;
      if (res.skippedExistingCount > 0) lines[0] += `, ${res.skippedExistingCount} existing kept safe`;
      if (metaRestored) lines.push(`Restored ${metaRestored} stock size/cost override(s).`);
      if (settingsRestored) lines.push(`Restored ${settingsRestored} setting(s).`);
      if (res.duplicateIngredients.length) {
        const dupSample = res.duplicateIngredients.slice(0, 4).map((d) => `${d.salesName} / ${d.stockName}`).join('; ');
        lines.push(`Ignored ${res.duplicateIngredients.length} duplicate ingredient row(s) to prevent double-pouring: ${dupSample}${res.duplicateIngredients.length > 4 ? '…' : ''}`);
      }
      if (rejectedRows.length) {
        lines.push(`Rejected ${rejectedRows.length} invalid number(s): ${formatRejectedSummary(rejectedRows)}`);
        showImportWarnings([`Recipe import — rejected ${rejectedRows.length} invalid number(s): ${formatRejectedSummary(rejectedRows)}`]);
      }

      let hasWarnings = res.duplicateIngredients.length > 0 || rejectedRows.length > 0 || (res.sanityWarnings && res.sanityWarnings.length > 0);
      if (res.sanityWarnings && res.sanityWarnings.length) {
        lines.push(`⚠ ${res.sanityWarnings.length} recipe sanity warning(s) to review:`);
        res.sanityWarnings.slice(0, 8).forEach((w) => lines.push(`• ${w}`));
        if (res.sanityWarnings.length > 8) lines.push(`• +${res.sanityWarnings.length - 8} more warning(s)`);
      }
      if (state.salesItems.length > 0) {
        const audit = auditRecipesAgainstSales(getEffectiveRecipes(), state.salesItems, state.stockItems);
        lines.push(`POS cross-check: ${audit.matchedSales.length} matched · ${audit.unmappedSales.length} unmapped · ${audit.incompleteRecipes.length} incomplete · ${audit.ambiguousSales.length} ambiguous.`);
        if (audit.ambiguousSales.length) {
          lines.push(`Ambiguous POS item(s): ${audit.ambiguousSales.slice(0, 4).map((a) => `"${a.salesName}" ≈ ${a.possibleRecipes.join('/')}`).join('; ')}`);
          hasWarnings = true;
        }
        if (audit.incompleteRecipes.length) hasWarnings = true;
      }

      showRecipeImportFeedback(lines.join('\n'), hasWarnings ? 'warn' : 'success', state.salesItems.length > 0);
      showToast(`Imported ${res.addedCount} new${res.updatedCount ? `, ${res.updatedCount} replaced` : ''}${res.skippedExistingCount ? `, ${res.skippedExistingCount} kept` : ''} recipe(s).`, hasWarnings ? 'warn' : false);
      if (appliedCount > 0 && !state.locked) setTimeout(maybePromptLockRecipes, 180);
    });
  }

  /* Export exact 7SB-July 2026 format with LIVE Excel formulas! */
  function exportVarianceExcel() {
    const rep = state.lastReport;
    if (!rep || !rep.rows.length) { showToast('No data to export.', true); return; }

    const period = state.settings.periodLabel || new Date().toISOString().slice(0, 7);
    const trustChecks = state.lastTrustChecks || computeTrustChecks(rep, {
      recipes: getEffectiveRecipes(),
      salesItems: state.salesItems,
      transfers: state.transfers,
      periodLabel: period,
      salesPeriodLabel: state.dataPeriod || period,
    });
    const provTag = trustChecks.isProvisional ? '_PROVISIONAL' : '';
    const exp = buildVarianceExportData(rep, state.notes, period, state.estimatedCounts, { isProvisional: trustChecks.isProvisional });
    const activeRows = exp.activeRows;

    if (!hasSheetJS()) {
      downloadCSV(activeRows.map((r) => ({
        Group: r.group, Type: r.typeLabel, Product: r.code, 'Product Description': r.name, 'Stock Size': r.stockSizeLabel,
        'Ave. Price': r.cost, 'Opening Lvl. Qty': r.openingQty, 'Transfer In Qty': r.transferInQty, 'Transfer Out Qty': r.transferOutQty,
        Total: r.totalQty, 'Closing Lvl. Qty': r.closingQty ?? '', 'Consumption Qty': r.consumptionQty ?? '',
        'Sales (Units)': Number(r.salesUnits.toFixed(4)), 'Variation Qty': r.variationQty ?? '', 'Variation Value': r.variationValue ?? '',
        'Closing Status': (r.closingQty !== null && state.estimatedCounts[r.key]) ? 'Estimated' : '',
      })), `7SB_Variance_Report${provTag}.csv`);
      return;
    }

    const wb = root.XLSX.utils.book_new();
    const ws = root.XLSX.utils.aoa_to_sheet(exp.aoa);
    ws['!merges'] = exp.merges;
    ws['!autofilter'] = exp.autofilter;

    // Format input numeric cells as 0.00 while preserving >= 4 decimals underneath
    for (const [ref, z] of Object.entries(exp.numFormats)) {
      if (ws[ref] && ws[ref].t === 'n') ws[ref].z = z;
    }
    for (const [ref, cell] of Object.entries(exp.formulas)) {
      ws[ref] = cell;
    }

    root.XLSX.utils.book_append_sheet(wb, ws, exp.sheetName);

    const checkRows = [
      { Check: 'Report Status', Status: trustChecks.isProvisional ? 'PROVISIONAL' : 'READY / VERIFIED', Count: trustChecks.failingCount, Details: trustChecks.isProvisional ? `${trustChecks.failingCount} check(s) still need review` : 'All checks passed' },
      ...trustChecks.items.map((c) => ({ Check: c.label, Status: c.ok ? 'PASS' : 'REVIEW', Count: c.count, Details: c.detail })),
    ];
    root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(checkRows), 'Checks');

    const bd = [];
    for (const r of activeRows) {
      for (const b of r.breakdown) {
        bd.push({
          'Product Code': r.code, 'Stock Item': r.name, 'POS Item': b.salesName,
          'Qty Sold': b.qtySold, 'Deduct / Sale': b.perUnit, Unit: r.isUnitBased ? 'ea' : 'ml',
          'Total Deducted': roundExport(b.totalDed), 'Unit Equivalent': roundExport(b.totalDed / r.divisor),
          'Incomplete Recipe': b.isIncomplete ? 'Yes' : '',
        });
      }
    }
    if (bd.length) root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(bd), 'Consumption Breakdown');

    const rr = buildRecipeRows();
    if (rr.length) root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(rr), 'Recipes');

    if (exp.incompleteRows.length) {
      root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(exp.incompleteRows), 'Incomplete Recipes');
    }

    if (rep.unmappedSales.length) {
      root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(rep.unmappedSales.map((u) => ({ 'Unmapped POS Item': u.name, 'Qty Sold': u.qty, Category: u.category }))), 'Unmapped Sales');
    }

    if (state.transfers) {
      const tcRows = rep.rows
        .filter((r) => r.transferCheck && (r.totalQty > 0 || r.transferCheck.reportIn > 0 || r.transferCheck.reportOut > 0 || r.transferCheck.pendingQty > 0 || Math.abs(r.transferCheck.diff) > 0.01))
        .map((r) => ({
          'Product Code': r.code,
          'Product Description': r.name,
          'Stock Lvl - B.O.P.': roundExport(r.transferCheck.stockCalcIn),
          'Transfer Approved In': roundExport(r.transferCheck.reportIn),
          'Transfer Approved Out': roundExport(r.transferCheck.reportOut),
          'Net Transfer Qty': roundExport(r.transferCheck.netReportIn),
          'Diff (Stock - Net Trf)': roundExport(r.transferCheck.diff),
          Status: r.transferCheck.status === 'match' ? 'Match' : r.transferCheck.status === 'mismatch' ? 'Mismatch' : r.transferCheck.status === 'pendingOnly' ? 'Pending Only' : 'No Transfer',
          'Approved Lines': r.transferCheck.lines.length,
          'Pending Req Qty': roundExport(r.transferCheck.pendingQty),
          'Pending Lines': r.transferCheck.pendingLines.length,
        }));
      if (tcRows.length) root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.json_to_sheet(tcRows), 'Transfer Check');
    }

    root.XLSX.writeFile(wb, `7SB_Variance_Report_${period.replace(/[^A-Za-z0-9_-]/g, '_')}${provTag}.xlsx`);
    showToast(trustChecks.isProvisional
      ? `Exported PROVISIONAL 7SB Variance Excel (${trustChecks.failingCount} check${trustChecks.failingCount === 1 ? '' : 's'} remaining).`
      : 'Exported 7SB Variance Excel report with live formulas!');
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
    renderUploadPanel('stock');
    renderUploadPanel('sales');
    renderUploadPanel('transfers');
    state.uploads.sales.detectedPeriod = 'Nov 2026 (Demo)';
    state.settings.periodLabel = 'Nov 2026 (Demo)';
    syncSettingsUI();
    processImports('variance', true);
  }

  /* =========================================================================
     Month Lifecycle, New Month Modal, Close/Reopen & Full JSON Backup/Restore
     ========================================================================= */

  function selectMonth(monthId) {
    if (!monthId || !state.months[monthId] || monthId === state.activeMonthId) return;
    if (state.activeMonthId && state.months[state.activeMonthId] && state.months[state.activeMonthId].status !== 'closed') {
      const prev = snapshotActiveMonth();
      if (prev) BarStockDB.putMonth(prev).catch(() => {});
    }
    hydrateMonth(monthId);
    BarStockDB.putMeta({
      activeMonthId: state.activeMonthId,
      locked: state.locked,
      recipes: deepClone(state.recipes),
      stockMeta: deepClone(state.stockMeta),
      settings: deepClone(state.settings),
      migratedFromLegacy: !!state.migratedFromLegacy,
      updatedAt: new Date().toISOString(),
    }).catch(() => {});
  }

  function updateNewMonthOverwriteWarn() {
    const inp = $('#new-month-input');
    const warn = $('#nm-overwrite-warn');
    if (!inp || !warn) return;
    const id = inp.value;
    if (id && state.months[id]) {
      warn.textContent = `Month ${id} already exists${state.months[id].status === 'closed' ? ' (CLOSED)' : ''}. Creating it will ask for confirmation before overwriting.`;
      warn.classList.remove('hidden');
    } else {
      warn.classList.add('hidden');
    }
  }

  function openNewMonthModal() {
    const ids = getSortedMonthIds();
    const latest = ids.length ? ids[ids.length - 1] : '';
    const defaultNext = latest ? nextMonthId(latest) : nextMonthId('');
    $('#new-month-input').value = defaultNext;
    const prevSel = $('#new-month-prev');
    prevSel.innerHTML = ids.length
      ? ids.slice().reverse().map((id) => `<option value="${esc(id)}" ${id === latest ? 'selected' : ''}>${esc(id)}${state.months[id].status === 'closed' ? ' (Closed)' : ''}</option>`).join('')
      : `<option value="">— No previous month yet —</option>`;
    const hasPrev = ids.length > 0;
    $('#nm-mode-continue').disabled = !hasPrev;
    $('#nm-mode-continue').checked = hasPrev;
    $('#nm-mode-fresh').checked = !hasPrev;
    $('#nm-prev-wrap').classList.toggle('hidden', !hasPrev);
    updateNewMonthOverwriteWarn();
    $('#new-month-modal').classList.remove('hidden');
  }

  function createOrReplaceMonth() {
    const monthId = ($('#new-month-input').value || '').trim();
    if (!isValidMonthId(monthId)) {
      showToast('Please choose a valid month (YYYY-MM).', true);
      return;
    }
    const mode = $('#nm-mode-continue').checked ? 'continue' : 'fresh';
    const sourceMonthId = mode === 'continue' ? ($('#new-month-prev').value || '') : '';
    if (mode === 'continue' && (!sourceMonthId || !state.months[sourceMonthId])) {
      showToast('Select a previous month to continue from, or choose Start fresh.', true);
      return;
    }
    if (state.months[monthId]) {
      if (!confirm(`Month ${monthId} already exists${state.months[monthId].status === 'closed' ? ' (currently CLOSED)' : ''}.\n\nOverwrite it with a new empty ${mode === 'continue' ? `continued (from ${sourceMonthId})` : 'fresh'} month?`)) return;
    }

    // Save outgoing active open month before switching away
    if (state.activeMonthId && state.activeMonthId !== monthId && state.months[state.activeMonthId] && state.months[state.activeMonthId].status !== 'closed') {
      const prevActive = snapshotActiveMonth();
      if (prevActive) BarStockDB.putMonth(prevActive).catch(() => {});
    }

    const rec = createEmptyMonthRecord(monthId, {
      periodLabel: monthId,
      openingMode: mode,
      sourceMonthId,
      transferMode: state.settings.transferMode,
      stockMeta: state.stockMeta,
      recipesUsed: state.recipes,
      settingsSnapshot: state.settings,
    });
    state.months[monthId] = rec;
    BarStockDB.putMonth(rec).catch(() => {});
    $('#new-month-modal').classList.add('hidden');
    showImportWarnings([]);
    if ($('#closing-import-summary')) $('#closing-import-summary').classList.add('hidden');
    hydrateMonth(monthId);
    saveState();
    switchTab('import');
    showToast(mode === 'continue'
      ? `Created ${monthId} (Continue from ${sourceMonthId}). Upload the new Stock & POS Sales reports.`
      : `Created ${monthId} (Start fresh). Upload the new Stock & POS Sales reports.`);
  }

  function toggleCloseMonth() {
    const m = getActiveMonth();
    if (!m) { showToast('No active month selected.', true); return; }
    if (m.status === 'closed') {
      const later = getLaterMonths(m.monthId);
      const msg = later.length
        ? `Reopen month ${m.monthId}?\n\nNote: Later month(s) (${later.join(', ')}) exist. Editing ${m.monthId} will show a warning that later openings may be out of date — they will NOT be updated automatically.`
        : `Reopen month ${m.monthId} for editing?`;
      if (!confirm(msg)) return;
      m.status = 'open';
      m.closedAt = '';
      m.updatedAt = new Date().toISOString();
      BarStockDB.putMonth(m).catch(() => {});
      applyLockUI(); renderMonthBar(); renderMonthBanners();
      if (state.activeTab === 'mapping') renderMappingList();
      if (state.activeTab === 'variance') renderVarianceReport();
      showToast(`Reopened month ${m.monthId}.`);
    } else {
      if (!confirm(`Close month ${m.monthId} and make it read-only?\n\nIts stock, sales, counts, recipes snapshot, and variance results will be locked.`)) return;
      snapshotActiveMonth();
      m.status = 'closed';
      m.closedAt = new Date().toISOString();
      m.updatedAt = m.closedAt;
      BarStockDB.putMonth(m).catch(() => {});
      applyLockUI(); renderMonthBar(); renderMonthBanners();
      if (state.activeTab === 'mapping') renderMappingList();
      if (state.activeTab === 'variance') renderVarianceReport();
      showToast(`Month ${m.monthId} closed (read-only).`);
    }
  }

  function applyCarryDecisionsFromModal() {
    const m = getActiveMonth();
    if (!m || !guardMonthOpen('apply opening choices')) return;
    if (!m.carryDecisions) m.carryDecisions = {};
    const rows = Array.from(document.querySelectorAll('#carry-review-body tr[data-carry-key]'));
    for (const tr of rows) {
      const key = tr.dataset.carryKey;
      const sel = tr.querySelector('[data-carry-action]');
      const inp = tr.querySelector('[data-carry-custom]');
      if (!sel) continue;
      const action = sel.value;
      if (action === 'custom') {
        const val = parseNumber(inp ? inp.value : '');
        if (val === null || val < 0) {
          showToast('Enter a valid non-negative custom quantity.', true);
          return;
        }
        m.carryDecisions[key] = { action: 'custom', value: val };
      } else {
        m.carryDecisions[key] = { action };
      }
    }
    const prevMonth = m.sourceMonthId ? state.months[m.sourceMonthId] : null;
    if (prevMonth) {
      const applied = applyOpeningMode(state.stockItems, prevMonth, { mode: m.openingMode, decisions: m.carryDecisions });
      state.stockItems = applied.items;
      m.carryComparison = applied.comparison;
      m.carryIssues = applied.unresolvedIssues;
      m.carryResolved = applied.unresolvedIssues.length === 0;
      if (state.transfers) reapplyTransferReport();
    }
    $('#carry-review-modal').classList.add('hidden');
    markActiveMonthEdited();
    saveState();
    renderMonthBanners();
    renderCarryComparison();
    if (state.activeTab === 'stock') renderStockTable();
    if (state.activeTab === 'variance') renderVarianceReport();
    showToast('Opening stock choices applied! Transfer In kept from new report.');
  }

  function openBackupRestoreModal() {
    const mCount = getSortedMonthIds().length;
    const rCount = Object.keys(state.recipes).length;
    const txt = $('#backup-summary-text');
    if (txt) {
      txt.textContent = `Includes ${mCount} saved month${mCount === 1 ? '' : 's'}, ${rCount} recipe mapping${rCount === 1 ? '' : 's'}, stock size/cost overrides, and settings in one .json file.`;
    }
    $('#backup-restore-modal').classList.remove('hidden');
  }

  function exportFullBackupJSON() {
    snapshotActiveMonth();
    const payload = {
      app: 'barstock-7sb',
      schemaVersion: 1,
      exportedAt: new Date().toISOString(),
      activeMonthId: state.activeMonthId || '',
      locked: !!state.locked,
      recipes: deepClone(state.recipes),
      stockMeta: deepClone(state.stockMeta),
      settings: deepClone(state.settings),
      months: deepClone(state.months),
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `BarStock_Full_Backup_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast('Full JSON backup downloaded (all months, recipes & settings).');
  }

  function importFullBackupJSON(file) {
    const reader = new FileReader();
    reader.onerror = () => showToast(`Could not read ${file.name}.`, true);
    reader.onload = async (e) => {
      try {
        const parsed = JSON.parse(String(e.target.result || ''));
        if (!parsed || typeof parsed !== 'object' || parsed.app !== 'barstock-7sb' || typeof parsed.months !== 'object') {
          showToast('Invalid BarStock backup JSON file.', true);
          return;
        }
        const monthIds = Object.keys(parsed.months || {}).filter(isValidMonthId);
        const recCount = Object.keys(parsed.recipes || {}).length;
        if (!confirm(`Restore backup from ${parsed.exportedAt ? parsed.exportedAt.slice(0, 10) : 'file'}?\n\nThis will replace current months, recipes, and settings with:\n• ${monthIds.length} month(s)\n• ${recCount} recipe mapping(s)`)) return;

        const cleanMonths = {};
        for (const id of monthIds) {
          cleanMonths[id] = deepClone(parsed.months[id]);
          cleanMonths[id].monthId = id;
        }
        await BarStockDB.clearAllMonths();
        for (const id of monthIds) await BarStockDB.putMonth(cleanMonths[id]);

        const nextMeta = {
          activeMonthId: (parsed.activeMonthId && cleanMonths[parsed.activeMonthId]) ? parsed.activeMonthId : (monthIds.sort()[monthIds.length - 1] || ''),
          locked: !!parsed.locked,
          recipes: sanitizePlainMap(parsed.recipes),
          stockMeta: sanitizePlainMap(parsed.stockMeta),
          settings: { ...state.settings, ...sanitizePlainMap(parsed.settings) },
          migratedFromLegacy: true,
          updatedAt: new Date().toISOString(),
        };
        await BarStockDB.putMeta(nextMeta);

        state.months = cleanMonths;
        state.activeMonthId = nextMeta.activeMonthId;
        state.locked = nextMeta.locked;
        state.recipes = nextMeta.recipes;
        state.stockMeta = nextMeta.stockMeta;
        state.settings = nextMeta.settings;
        state.migratedFromLegacy = true;

        $('#backup-restore-modal').classList.add('hidden');
        if (state.activeMonthId && state.months[state.activeMonthId]) {
          hydrateMonth(state.activeMonthId);
        } else {
          state.stockItems = []; state.salesItems = []; state.transfers = null; state.lastReport = null;
          syncSettingsUI(); applyLockUI(); renderMonthBar(); renderMonthBanners(); renderCarryComparison(); updateTabBadges();
        }
        renderSavedSummary();
        if (state.activeTab === 'trends') renderTrendsTab();
        showToast(`Restored ${monthIds.length} month(s), ${recCount} recipe(s), and settings.`);
      } catch (err) {
        showToast(`Failed to restore backup: ${err.message}`, true);
      }
    };
    reader.readAsText(file);
  }

  /* =========================================================================
     Event Binding
     ========================================================================= */

  async function init() {
    await loadSavedState();
    syncSettingsUI();
    renderSavedSummary();
    applyLockUI();
    renderMonthBar();
    renderMonthBanners();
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
    if ($('#btn-fix-incomplete')) $('#btn-fix-incomplete').addEventListener('click', () => { state.ui.mapFilter = 'incomplete'; switchTab('mapping'); });
    if ($('#btn-dismiss-import-warnings')) $('#btn-dismiss-import-warnings').addEventListener('click', () => showImportWarnings([]));
    if ($('#btn-dismiss-closing-summary')) $('#btn-dismiss-closing-summary').addEventListener('click', () => { const el = $('#closing-import-summary'); if (el) el.classList.add('hidden'); });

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
    $('#btn-backup-restore').addEventListener('click', openBackupRestoreModal);
    $('#btn-month-new').addEventListener('click', openNewMonthModal);
    $('#btn-clear-month').addEventListener('click', openNewMonthModal);
    $('#btn-month-close-toggle').addEventListener('click', toggleCloseMonth);
    $('#btn-reopen-from-banner').addEventListener('click', toggleCloseMonth);
    $('#btn-dismiss-outdated').addEventListener('click', () => {
      const m = getActiveMonth();
      if (m) { m.laterOutOfDateWarn = false; BarStockDB.putMonth(m).catch(() => {}); }
      renderMonthBanners();
    });
    $('#btn-open-carry-review').addEventListener('click', openCarryReviewModal);
    $('#btn-review-carry-from-card').addEventListener('click', openCarryReviewModal);
    $('#month-tabs').addEventListener('click', (e) => {
      const btn = e.target.closest('[data-select-month]');
      if (btn) selectMonth(btn.dataset.selectMonth);
    });
    $('#new-month-modal').addEventListener('click', (e) => {
      if (e.target.hasAttribute('data-close-new-month')) $('#new-month-modal').classList.add('hidden');
    });
    $('#new-month-input').addEventListener('input', updateNewMonthOverwriteWarn);
    $('#nm-mode-continue').addEventListener('change', () => $('#nm-prev-wrap').classList.toggle('hidden', !$('#nm-mode-continue').checked));
    $('#nm-mode-fresh').addEventListener('change', () => $('#nm-prev-wrap').classList.toggle('hidden', !$('#nm-mode-continue').checked));
    $('#btn-confirm-new-month').addEventListener('click', createOrReplaceMonth);
    $('#carry-review-modal').addEventListener('click', (e) => {
      if (e.target.hasAttribute('data-close-carry-review')) $('#carry-review-modal').classList.add('hidden');
      if (e.target.id === 'btn-apply-carry-decisions') applyCarryDecisionsFromModal();
    });
    $('#carry-review-body').addEventListener('change', (e) => {
      if (!e.target.matches('[data-carry-action]')) return;
      const custom = e.target.closest('.carry-choice-row').querySelector('[data-carry-custom]');
      if (custom) custom.classList.toggle('hidden', e.target.value !== 'custom');
    });
    $('#backup-restore-modal').addEventListener('click', (e) => {
      if (e.target.hasAttribute('data-close-backup-restore')) $('#backup-restore-modal').classList.add('hidden');
    });
    $('#btn-export-full-json').addEventListener('click', exportFullBackupJSON);
    $('#input-restore-full-json').addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) { importFullBackupJSON(e.target.files[0]); e.target.value = ''; }
    });
    $('#btn-reset-all').addEventListener('click', async () => {
      if (!guardUnlocked('reset all data')) return;
      if (!confirm('Clear all months, saved recipes, and sizes from IndexedDB?\n(Your original localStorage backup "barstock_7sb_v2", if any, is kept untouched.)')) return;
      resetUIFilters();
      await BarStockDB.clearAllMonths();
      await BarStockDB.clearAllUploads();
      state.locked = false;
      state.lockPrompted = false;
      state.months = {};
      state.activeMonthId = '';
      state.migratedFromLegacy = true;
      state.recipes = {}; state.stockMeta = {}; state.closingCounts = {}; state.closingBreakdown = {}; state.estimatedCounts = {}; state.transferOuts = {}; state.notes = {};
      state.dataPeriod = '';
      state.uploads = { stock: null, sales: null, transfers: null }; state.stockItems = []; state.salesItems = []; state.transfers = null; state.lastReport = null;
      state.settings = { periodLabel: '', currency: 'AED', defaultBottleMl: 750, toleranceUnits: 0.05, sgl: 30, dbl: 60, wine: 150, pint: 540, hp: 284, incAlcohol: true, incZeroAlc: true, incNonAlc: false, incTobacco: true, incMixers: false, transferMode: 'check' };
      await BarStockDB.putMeta({ activeMonthId: '', locked: false, recipes: {}, stockMeta: {}, settings: deepClone(state.settings), migratedFromLegacy: true, updatedAt: new Date().toISOString() });
      showImportWarnings([]);
      if ($('#closing-import-summary')) $('#closing-import-summary').classList.add('hidden');
      $('#file-stock').value = ''; $('#file-sales').value = '';
      if ($('#file-transfers')) $('#file-transfers').value = '';
      syncSettingsUI(); applyLockUI(); renderMonthBar(); renderMonthBanners(); renderCarryComparison(); renderSavedSummary(); renderUploadPanel('stock'); renderUploadPanel('sales'); renderUploadPanel('transfers'); updateTabBadges(); switchTab('import');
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
        if (state.uploads.sales && key.startsWith('inc')) processImports(false, false, false);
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
    bindSetting('#std-pint', 'pint', (t) => Math.max(1, parseInt(t.value, 10) || 540));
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
        if (e.target.files && e.target.files[0]) readSpreadsheetFile(e.target.files[0], (p) => { state.uploads[kind] = p; renderUploadPanel(kind); persistActiveUploads(); if (kind === 'transfers') { if (state.activeTab === 'stock') renderStockTable(); if (state.activeTab === 'variance') renderVarianceReport(); } });
      });
      ['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('dragover'); }));
      ['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('dragover'); }));
      dz.addEventListener('drop', (e) => {
        const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
        if (f) readSpreadsheetFile(f, (p) => { state.uploads[kind] = p; renderUploadPanel(kind); persistActiveUploads(); if (kind === 'transfers') { if (state.activeTab === 'stock') renderStockTable(); if (state.activeTab === 'variance') renderVarianceReport(); } });
      });
      $(`#sheet-select-${kind}`).addEventListener('change', (e) => {
        const info = state.uploads[kind]; if (!info || !info.workbook) return;
        info.activeSheet = e.target.value; info._posChecked = false; info._trfChecked = false;
        info.matrix = root.XLSX.utils.sheet_to_json(info.workbook.Sheets[info.activeSheet], { header: 1, defval: '' });
        renderUploadPanel(kind);
        persistActiveUploads();
        if (kind === 'transfers') { if (state.activeTab === 'stock') renderStockTable(); if (state.activeTab === 'variance') renderVarianceReport(); }
      });
      $(`#header-row-${kind}`).addEventListener('change', (e) => {
        const info = state.uploads[kind]; if (!info) return;
        info.headerRow = Math.max(1, parseInt(e.target.value, 10) || 1); info._posChecked = true; info._trfChecked = true;
        renderUploadPanel(kind);
        persistActiveUploads();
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
        persistActiveUploads();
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
      if (!guardUnlocked('edit stock sizes or costs') || !guardMonthOpen('edit stock sizes or costs')) { renderStockTable(); return; }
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
      markActiveMonthEdited();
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
      if (!confirm('Clear all saved drink mappings so you can map everything manually from scratch?\n(Closed or saved earlier months keep their own recipe snapshots.)')) return;
      state.recipes = {};
      const m = getActiveMonth();
      if (m && m.status === 'open') m.recipesUsed = {};
      saveState(); updateTabBadges(); renderMappingList();
      showToast('All live mappings cleared. Earlier months keep their own snapshots.');
    });
    $('#mapping-search').addEventListener('input', (e) => { state.ui.mapSearch = e.target.value; debouncedMappingRender(); });
    $('#mapping-search').addEventListener('search', (e) => { debouncedMappingRender.cancel(); state.ui.mapSearch = e.target.value; renderMappingList(); });
    $('#opt-map-show-zero').addEventListener('change', (e) => { state.ui.mapShowZero = e.target.checked; closeAllCombos(); });
    $('#mapping-filters').addEventListener('click', (e) => {
      const pill = e.target.closest('[data-map-filter]'); if (!pill) return;
      state.ui.mapFilter = pill.dataset.mapFilter; renderMappingList();
    });

    const commitStockPick = (row, stockName) => {
      if (!guardUnlocked('edit recipes') || !guardMonthOpen('edit recipes')) return;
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
      const ver = e.target.closest('[data-verify-rec]');
      if (ver) {
        if (!guardUnlocked('verify recipes')) return;
        const rec = ensureRecipe(ver.dataset.verifyRec);
        rec.starter = false;
        saveState(); updateTabBadges(); renderMappingList();
        if (countUnverifiedRecipes() === 0) setTimeout(maybePromptLockRecipes, 180);
        else showToast(`Marked "${rec.salesName || 'recipe'}" as verified.`);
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
        if (!guardUnlocked('change pour sizes') || !guardMonthOpen('change pour sizes')) return;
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
      if (!guardUnlocked('change pour sizes') || !guardMonthOpen('change pour sizes')) { renderMappingList(); return; }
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
      if (!guardMonthOpen('fill closing counts')) return;
      if (!state.lastReport) return;
      const res = applyFillExpectedClosing(state.lastReport.rows, state.closingCounts, state.estimatedCounts);
      state.closingCounts = res.closingCounts;
      state.estimatedCounts = res.estimatedCounts;
      for (const k of res.filledKeys) delete state.closingBreakdown[k];
      if (res.filled) markActiveMonthEdited();
      saveState(); renderVarianceReport();
      if (!res.filled && res.salesExceedStockKeys.length) {
        showToast(`${res.salesExceedStockKeys.length} item(s) left blank — "Sales exceed stock".`, 'warn');
      } else if (res.filled && res.salesExceedStockKeys.length) {
        showToast(`Filled ${res.filled} item(s) (Estimated, unrounded) · left ${res.salesExceedStockKeys.length} blank ("Sales exceed stock").`, 'warn');
      } else if (res.filled) {
        showToast(`Filled ${res.filled} blank items with exact expected closing (marked Estimated).`);
      } else {
        showToast('No blank active items left.');
      }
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
      if (!guardMonthOpen('edit this month')) { renderVarianceReport(); return; }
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
          delete state.estimatedCounts[key];
        } else {
          state.closingBreakdown[key] = next;
          state.closingCounts[key] = Number(computed.units.toFixed(4));
          delete state.estimatedCounts[key];
        }
        markActiveMonthEdited();
        saveState(); rerenderKeepingVarFocus();
      } else if (e.target.dataset.closingField) {
        delete state.closingBreakdown[key];
        delete state.estimatedCounts[key];
        if (e.target.value.trim() === '') {
          delete state.closingCounts[key];
        } else {
          const v = parseFloat(e.target.value);
          if (Number.isFinite(v) && v >= 0) state.closingCounts[key] = v;
          else showToast('Closing count cannot be negative.', true);
        }
        markActiveMonthEdited();
        saveState(); rerenderKeepingVarFocus();
      } else if (e.target.dataset.toutField) {
        const raw = e.target.value.trim();
        if (raw === '') {
          delete state.transferOuts[key];
        } else {
          const v = parseFloat(raw);
          if (Number.isFinite(v) && v >= 0) state.transferOuts[key] = v;
          else {
            delete state.transferOuts[key];
            showToast('Transfer Out cannot be negative.', true);
          }
        }
        markActiveMonthEdited();
        saveState(); rerenderKeepingVarFocus();
      } else if (e.target.dataset.noteField) {
        if (!state.notes[key]) state.notes[key] = { justification: '', actionPlan: '' };
        state.notes[key][e.target.dataset.noteField] = e.target.value;
        markActiveMonthEdited();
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
    // Visible recipe import labels stay clickable so locked/closed state explains why instead of ignoring clicks
    ['#lbl-import-recipes', '#lbl-import-recipes-2'].forEach((sel) => {
      const lbl = $(sel);
      if (!lbl) return;
      lbl.addEventListener('click', (e) => {
        if (state.locked) {
          e.preventDefault();
          showToast('Recipes are locked! Click "Unlock" first to import recipes.', 'warn');
          return;
        }
        if (isActiveMonthClosed()) {
          e.preventDefault();
          showToast(`Month ${state.activeMonthId} is closed. Reopen it first to import recipes.`, 'warn');
        }
      });
      lbl.addEventListener('keydown', (e) => {
        if (e.key !== 'Enter' && e.key !== ' ') return;
        e.preventDefault();
        const inp = lbl.querySelector('input[type="file"]');
        if (state.locked) { showToast('Recipes are locked! Click "Unlock" first to import recipes.', 'warn'); return; }
        if (isActiveMonthClosed()) { showToast(`Month ${state.activeMonthId} is closed. Reopen it first to import recipes.`, 'warn'); return; }
        if (inp) inp.click();
      });
    });
    if ($('#btn-dismiss-recipe-feedback')) $('#btn-dismiss-recipe-feedback').addEventListener('click', () => showRecipeImportFeedback(''));
    if ($('#btn-review-imported-recipes')) $('#btn-review-imported-recipes').addEventListener('click', () => { state.ui.mapFilter = 'all'; switchTab('mapping'); });
    if ($('#btn-reload-latest')) {
      $('#btn-reload-latest').addEventListener('click', async () => {
        $('#sync-updated-banner').classList.add('hidden');
        await loadSavedState();
        syncSettingsUI(); renderSavedSummary(); applyLockUI(); renderMonthBar(); renderMonthBanners(); renderPersistenceStatus();
        showToast('Loaded latest saved data from another tab.');
      });
    }
    if ($('#btn-dismiss-sync')) $('#btn-dismiss-sync').addEventListener('click', () => $('#sync-updated-banner').classList.add('hidden'));
    window.addEventListener('storage', (e) => {
      if (e.key !== SYNC_PING_KEY || !e.newValue) return;
      try {
        const msg = JSON.parse(e.newValue);
        if (msg && msg.tabId !== TAB_ID) {
          const b = $('#sync-updated-banner');
          if (b) b.classList.remove('hidden');
        }
      } catch { /* ignore malformed ping */ }
    });
    ['#input-import-recipes', '#input-import-recipes-2'].forEach((s) => $(s).addEventListener('change', (e) => {
      if (!guardUnlocked('import recipes') || !guardMonthOpen('import recipes')) { e.target.value = ''; return; }
      if (e.target.files[0]) { importRecipesFile(e.target.files[0]); e.target.value = ''; }
    }));
    $('#input-physical-file').addEventListener('change', (e) => { if (e.target.files[0]) { handleClosingUpload(e.target.files[0]); e.target.value = ''; } });
    $('#btn-export-variance-xlsx').addEventListener('click', exportVarianceExcel);
    $('#btn-print-variance').addEventListener('click', () => window.print());
    $('#trust-checks-panel')?.addEventListener('click', (e) => {
      const btn = e.target.closest('[data-trust-action]');
      if (!btn) return;
      const act = btn.dataset.trustAction;
      if (act === 'tab-map-unmapped') { state.ui.mapFilter = 'unmapped'; switchTab('mapping'); }
      else if (act === 'tab-map-all') { state.ui.mapFilter = 'all'; switchTab('mapping'); }
      else if (act === 'filter-pending') { state.ui.varFilter = 'pending'; renderVarianceReport(); }
      else if (act === 'filter-transMismatch') { state.ui.varFilter = 'transMismatch'; renderVarianceReport(); }
      else if (act === 'zeroStock') { state.ui.varFilter = 'zeroStockSold'; renderVarianceReport(); }
    });
    $('#btn-export-variance-csv').addEventListener('click', () => {
      const rep = state.lastReport; if (!rep) { showToast('No data to export yet.', true); return; }
      const tc = state.lastTrustChecks || computeTrustChecks(rep, {
        recipes: getEffectiveRecipes(),
        salesItems: state.salesItems,
        transfers: state.transfers,
        periodLabel: state.settings.periodLabel,
        salesPeriodLabel: state.dataPeriod || state.settings.periodLabel,
      });
      const d = new Date();
      const localDay = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      const provTag = tc.isProvisional ? '_PROVISIONAL' : '';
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
      if (downloadCSV(rows, `7SB_Variance_${localDay}${provTag}.csv`)) {
        showToast(tc.isProvisional ? 'Exported PROVISIONAL CSV variance report.' : 'CSV variance report exported.');
      }
    });

    $('#breakdown-modal').addEventListener('click', (e) => { if (e.target.hasAttribute('data-close-modal')) $('#breakdown-modal').classList.add('hidden'); });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        $('#breakdown-modal').classList.add('hidden');
        $('#new-month-modal').classList.add('hidden');
        $('#carry-review-modal').classList.add('hidden');
        $('#backup-restore-modal').classList.add('hidden');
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
