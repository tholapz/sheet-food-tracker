/**
 * Food Tracker — Google Apps Script
 * See design.md for full spec.
 *
 * Sheets: Meal Log, FoodCache (hidden), Daily Summary
 * Stack: Google Sheets + Apps Script + Gemini API
 */

// ============================================================
// CONSTANTS
// ============================================================

const SHEET_MEAL_LOG = 'Meal Log';
const SHEET_FOOD_CACHE = 'FoodCache';
const SHEET_DAILY_SUMMARY = 'Daily Summary';

const COL_M_DATE  = 1;
const COL_M_MEAL  = 2;
const COL_M_FOOD  = 3;
const COL_M_GRAMS = 4;
const COL_M_CAL   = 5;
const COL_M_PRO   = 6;

const COL_C_FOOD = 1;
const COL_C_CAL  = 2;
const COL_C_PRO  = 3;
const COL_C_DATE = 4;
const COL_C_SRC  = 5;

const COL_S_DATE = 1;
const COL_S_PRO  = 2;
const COL_S_CAL  = 3;

const SRC_SEED   = 'Seed';
const SRC_GEMINI = 'Gemini';
const SRC_MANUAL = 'Manual';
const SRC_ERROR  = 'ERROR';

const GEMINI_MODEL = 'gemini-2.5-flash';

const HEADERS_MEAL_LOG    = ['Date', 'Meal', 'Food', 'Grams', 'Calories', 'Protein'];
const HEADERS_FOOD_CACHE  = ['Food', 'Calories / 100g', 'Protein / 100g', 'Last Updated', 'Source'];
const HEADERS_DAILY_SUMMARY = ['Date', 'Total Protein', 'Total Calories'];

const SEEDED_FOODS = [
  ['chicken breast',   120, 23   ],
  ['chicken thigh',    135, 19   ],
  ['egg',              155, 13   ],
  ['egg white',         52, 11   ],
  ['white rice',       365,  7   ],
  ['brown rice',       367,  7.5 ],
  ['banana',            89,  1.1 ],
  ['apple',             52,  0.3 ],
  ['rolled oats',      389, 16.9 ],
  ['greek yogurt',      59, 10   ],
  ['broccoli',          34,  2.8 ],
  ['sweet potato',      86,  1.6 ],
  ['olive oil',        884,  0   ],
  ['whole milk',        61,  3.3 ],
  ['cottage cheese',    98, 11   ],
];

const COOKING_METHODS = [
  'grilled', 'fried', 'roasted', 'baked', 'boiled', 'steamed',
  'sautéed', 'pan.seared', 'broiled', 'poached', 'charcoal',
  'bbq', 'smoked', 'stir.fried', 'deep.fried', 'air.fried',
  'cooked', 'raw',
];

const COSMETIC_DESCRIPTORS = [
  'organic', 'fresh', 'frozen', 'wild', 'farm', 'farm.raised',
  'free.range', 'pasture.raised', 'cage.free', 'grass.fed',
  'large', 'medium', 'small', 'extra.large', 'jumbo', 'mini',
  'diet', 'lite', 'low.fat', 'nonfat', 'reduced.fat',
];

// ============================================================
// MENU
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Food Tracker')
    .addItem('Setup tracker', 'setup')
    .addSeparator()
    .addItem('Refresh cache', 'refreshCache')
    .addItem('Rebuild dropdown', 'rebuildDropdown')
    .addToUi();
}

// ============================================================
// SETUP (Section 6.1)
// ============================================================

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const mealLog = getOrCreateSheet(ss, SHEET_MEAL_LOG, 0);
  const cache   = getOrCreateSheet(ss, SHEET_FOOD_CACHE);
  const summary = getOrCreateSheet(ss, SHEET_DAILY_SUMMARY);

  setHeaders(mealLog, HEADERS_MEAL_LOG);
  setHeaders(cache, HEADERS_FOOD_CACHE);
  setHeaders(summary, HEADERS_DAILY_SUMMARY);

  seedFoodCache(cache);

  setMealLogFormulas(mealLog);
  setupDailySummary(summary);

  rebuildDropdownForSheet(cache, mealLog);

  cache.hideSheet();

  registerOnEditTrigger(ss);
}

function getOrCreateSheet(ss, name, index) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name, index != null ? index : ss.getSheets().length);
  }
  return sheet;
}

function setHeaders(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
}

function seedFoodCache(cache) {
  if (cache.getLastRow() > 1) return;

  const now = new Date();
  const rows = SEEDED_FOODS.map(r => [r[0], r[1], r[2], now, SRC_SEED]);
  cache.getRange(2, 1, rows.length, 5).setValues(rows);
}

function setMealLogFormulas(sheet) {
  sheet.getRange('E2:E').setFormula(
    '=IF(C2="","", D2 * XLOOKUP(C2, FoodCache!A:A, FoodCache!B:B) / 100)'
  );
  sheet.getRange('F2:F').setFormula(
    '=IF(C2="","", D2 * XLOOKUP(C2, FoodCache!A:A, FoodCache!C:C) / 100)'
  );
}

function setupDailySummary(sheet) {
  const today = new Date();
  const dates = [];
  for (let i = 0; i < 365; i++) {
    const d = new Date(today);
    d.setDate(d.getDate() + i);
    dates.push([d]);
  }
  sheet.getRange(2, 1, 365, 1).setValues(dates);

  sheet.getRange('B2:B366').setFormula(
    '=SUMIFS(\'Meal Log\'!F:F, \'Meal Log\'!A:A, A2)'
  );
  sheet.getRange('C2:C366').setFormula(
    '=SUMIFS(\'Meal Log\'!E:E, \'Meal Log\'!A:A, A2)'
  );
}

function registerOnEditTrigger(ss) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'onEditHandler') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('onEditHandler')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
}

// ============================================================
// INSTALLABLE ON-EDIT TRIGGER (Section 6.3)
// ============================================================

function onEditHandler(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_MEAL_LOG) return;
  if (e.range.getColumn() !== COL_M_FOOD) return;

  const raw = (e.value || '').toString().trim();
  if (!raw) return;

  const normalized = normalizeFoodName(raw);
  if (!normalized) return;

  const cache = e.source.getSheetByName(SHEET_FOOD_CACHE);
  if (isInCache(cache, normalized)) return;

  const result = callGeminiWithRetry(normalized);
  if (result) {
    cacheAppend(cache, normalized, result.calories, result.protein, SRC_GEMINI);
  } else {
    cacheAppend(cache, normalized, -1, -1, SRC_ERROR);
  }

  rebuildDropdownForSheet(cache, sheet);
}

function isInCache(cache, food) {
  const data = cache.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const cached = (data[i][COL_C_FOOD - 1] || '').toString().toLowerCase();
    if (cached === food) return true;
  }
  return false;
}

function cacheAppend(cache, food, calories, protein, source) {
  cache.appendRow([food, calories, protein, new Date(), source]);
}

// ============================================================
// FOOD NAME NORMALISATION (Section 5)
// ============================================================

function normalizeFoodName(name) {
  let s = name.trim().toLowerCase();

  s = s.replace(/[-_]+/g, ' ');

  for (const m of COOKING_METHODS) {
    s = s.replace(new RegExp('\\b' + escapeRegex(m) + '\\b', 'g'), '');
  }

  for (const c of COSMETIC_DESCRIPTORS) {
    s = s.replace(new RegExp('\\b' + escapeRegex(c) + '\\b', 'g'), '');
  }

  s = s.replace(/\s+/g, ' ').trim();

  return s;
}

function escapeRegex(str) {
  return str.replace(/\./g, '\\.');
}

// ============================================================
// GEMINI API (Section 6.4)
// ============================================================

const GEMINI_PROMPT_TEMPLATE = [
  'Return nutrition per 100g for the raw, uncooked ingredient:',
  'Food: {food}',
  '',
  'Preserve distinctions for: cut/part (breast/thigh/etc.),',
  'fat or dairy variant (skim/whole), and whole-vs-component (egg/egg white).',
  'Ignore cosmetic descriptors (fresh, organic, brand, size).',
  '',
  'Output JSON only:',
  '{',
  '  "calories": number,',
  '  "protein": number',
  '}',
].join('\n');

function callGeminiWithRetry(foodName) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    console.error('GEMINI_API_KEY not set in Script Properties');
    return null;
  }

  const url = `https://generativelanguage.googleapis.com/v1/models/${GEMINI_MODEL}:generateContent?key=${apiKey}`;

  const prompt = GEMINI_PROMPT_TEMPLATE.replace('{food}', foodName);

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
    timeoutMillis: 15000,
  };

  for (let attempt = 1; attempt <= 2; attempt++) {
    try {
      const response = UrlFetchApp.fetch(url, options);
      const body = JSON.parse(response.getContentText());
      const text = body.candidates?.[0]?.content?.parts?.[0]?.text;
      if (!text) throw new Error('Empty response');

      const clean = text.replace(/```(?:json)?\s*/gi, '').replace(/```/g, '').trim();
      const data = JSON.parse(clean);

      return {
        calories: Number(data.calories),
        protein: Number(data.protein),
      };
    } catch (err) {
      console.warn(`Gemini attempt ${attempt} failed for "${foodName}": ${err.message}`);
    }
  }

  return null;
}

// ============================================================
// CACHE MANAGEMENT (Section 6.5)
// ============================================================

function refreshCache() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cache = ss.getSheetByName(SHEET_FOOD_CACHE);
  const data = cache.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const src = (data[i][COL_C_SRC - 1] || '').toString();

    if (src === SRC_MANUAL || src === SRC_SEED) continue;

    const food = (data[i][COL_C_FOOD - 1] || '').toString();
    if (!food) continue;

    const row = i + 1;
    const result = callGeminiWithRetry(food);

    if (result) {
      cache.getRange(row, COL_C_CAL).setValue(result.calories);
      cache.getRange(row, COL_C_PRO).setValue(result.protein);
      cache.getRange(row, COL_C_DATE).setValue(new Date());
      cache.getRange(row, COL_C_SRC).setValue(SRC_GEMINI);
    } else {
      cache.getRange(row, COL_C_CAL).setValue(-1);
      cache.getRange(row, COL_C_PRO).setValue(-1);
      cache.getRange(row, COL_C_DATE).setValue(new Date());
      cache.getRange(row, COL_C_SRC).setValue(SRC_ERROR);
    }
  }
}

// ============================================================
// DROPDOWN (Section 8)
// ============================================================

function rebuildDropdown() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cache = ss.getSheetByName(SHEET_FOOD_CACHE);
  const mealLog = ss.getSheetByName(SHEET_MEAL_LOG);
  if (cache && mealLog) {
    rebuildDropdownForSheet(cache, mealLog);
  }
}

function rebuildDropdownForSheet(cache, targetSheet) {
  const lastRow = cache.getLastRow();
  if (lastRow < 2) return;

  const range = cache.getRange('A2:A' + lastRow);
  const validation = SpreadsheetApp.newDataValidation()
    .requireValueInRange(range, true)
    .setAllowInvalid(true)
    .build();

  targetSheet.getRange('C2:C').setDataValidation(validation);
}
