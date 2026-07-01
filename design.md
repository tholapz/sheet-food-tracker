# Food Tracker (Google Sheets + Apps Script + Gemini) — Design Document v2

**Status:** Revised after design review. Changes from v1 are marked **[REVISED]**.

---

## 1. Overview

Spreadsheet-based nutrition tracker for personal use. Single raw ingredients only — no composite meals or recipes.

User inputs:

* food name (dropdown + free add)
* meal type
* grams (raw, pre-cook weight)

System outputs:

* calories (per 100g model, scaled)
* protein (per 100g model, scaled)
* **[REVISED]** daily totals against protein/calorie targets

Core engine:

* Google Sheets formulas
* Apps Script automation
* Gemini API for nutrition estimation on non-staple ingredients only
* Manually seeded values for staple ingredients
* Local cache in sheet

---

## 2. Goals

**Primary**

* Fast food logging
* Minimal user friction
* Automatic nutrition estimation for non-staple foods
* Persistent food cache
* **[REVISED]** Visible daily protein/calorie totals against target

**Secondary**

* Self-expanding food database
* Zero backend infrastructure
* Fully Google-native stack

**Non-goals**

* Clinical accuracy nutrition
* Multi-country official food database
* Micronutrient tracking (future only)
* Composite meals / recipes — raw single ingredients only
* Cooked-weight tracking — raw pre-cook weight only

---

## 3. System Architecture

```
Google Sheets UI
    ↓
Data entry (Meal Log sheet)
    ↓
Dropdown (FoodCache range)
    ↓
XLOOKUP formulas
    ↓
Apps Script (installable onEdit trigger + setup + cache mgmt)
    ↓
Gemini API (nutrition estimation — non-staples only)
    ↓
FoodCache sheet (persistent cache: seeded staples + Gemini entries)
    ↓
Daily Summary sheet (SUMIFS aggregation)
```

---

## 4. Sheets Design

### 4.1 Meal Log

| Column | Field |
|---|---|
| A | Date |
| B | Meal |
| C | Food (dropdown) |
| D | Grams (raw weight; oil/butter/sauce logged as separate rows) |
| E | Calories |
| F | Protein |

**Formulas**

Calories (E2):
```
=IF(C2="","", D2 * XLOOKUP(C2, FoodCache!A:A, FoodCache!B:B) / 100)
```

Protein (F2):
```
=IF(C2="","", D2 * XLOOKUP(C2, FoodCache!A:A, FoodCache!C:C) / 100)
```

### 4.2 FoodCache (hidden)

| Column | Field |
|---|---|
| A | Food (canonical name) |
| B | Calories / 100g |
| C | Protein / 100g |
| D | Last Updated |
| E | Source — one of: `Seed`, `Gemini`, `Manual`, `ERROR` |

**[REVISED]** `Source` column now drives two behaviors:
- `Manual` rows are skipped by "Refresh cache" — see Section 6.2.
- `ERROR` rows carry placeholder values (`-1`, `-1`) — see Section 11.

### 4.3 Daily Summary **[NEW]**

| Column | Field |
|---|---|
| A | Date |
| B | Total Protein |
| C | Total Calories |

**Formulas**

Total Protein (B2):
```
=SUMIFS(MealLog!F:F, MealLog!A:A, A2)
```

Total Calories (C2):
```
=SUMIFS(MealLog!E:E, MealLog!A:A, A2)
```

Conditional formatting:
- Column B: green if ≥ 160, red if < 160
- Column C: red if > target ceiling (set per current deficit target)

---

## 5. Food Identity Model

Canonical normalization:

**Rules:**

* lowercase transform
* trim spaces
* strip cosmetic descriptors: freshness, organic, brand, size adjectives ("large," "medium") when weighed in grams anyway
* **[REVISED]** preserve essential descriptors — hardcoded, not inferred:
  - **cut/part**: breast, thigh, drumstick, wing, etc.
  - **fat/dairy variant**: skim vs. whole, skinless vs. skin-on
  - **whole vs. component**: egg vs. egg white
* cooking-method descriptors are dropped entirely — all entries are raw, pre-cook weight (Section 3, non-goals)
* store single entry per canonical food

**Example mapping:**

| Raw input | Canonical |
|---|---|
| Chicken Breast | chicken breast |
| Organic Chicken Breast | chicken breast |
| Chicken Thigh | chicken thigh *(distinct entry — essential)* |
| Egg | egg |
| Egg White | egg white *(distinct entry — essential)* |

Handled in Apps Script before lookup, and enforced as an explicit instruction in the Gemini prompt (Section 6.4) — not left to model inference.

---

## 6. Apps Script Modules

### 6.1 setup()

* Create sheets (including `Daily Summary`)
* Apply headers
* Create dropdown validation (allow-with-warning — see Section 8)
* **[REVISED]** Seed 10–15 staple ingredients with verified values (source: USDA FoodData Central or equivalent), `Source = "Seed"`
* Insert sample foods for dropdown population
* Hide `FoodCache`
* Format columns
* **[REVISED]** Register installable `onEdit` trigger:
  ```javascript
  ScriptApp.newTrigger('onEditHandler')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
  ```

### 6.2 onOpen()

Adds menu:

* Setup tracker
* Refresh cache — **[REVISED]** skips any row where `Source = "Manual"`
* Rebuild dropdown

### 6.3 onEditHandler(e) **[REVISED — installable trigger, not simple trigger]**

> **Note:** A simple `onEdit(e)` trigger cannot call `UrlFetchApp` (Gemini API) — Apps Script blocks external service calls from simple triggers due to authorization scope. This must be registered as an installable trigger via `setup()` (Section 6.1).

Trigger:

* Column C (Food)

Flow:

1. Normalize food name (Section 5 rules)
2. Check `FoodCache`
3. If exists → stop
4. If missing → call Gemini
5. Append to `FoodCache` (or `-1` placeholder on failure — Section 11)
6. Dropdown auto-updates

### 6.4 askGemini(foodName)

**[REVISED]** Prompt now includes explicit normalization instructions:

```
Return nutrition per 100g for the raw, uncooked ingredient:
Food: {food}

Preserve distinctions for: cut/part (breast/thigh/etc.),
fat or dairy variant (skim/whole), and whole-vs-component (egg/egg white).
Ignore cosmetic descriptors (fresh, organic, brand, size).

Output JSON only:
{
  "calories": number,
  "protein": number
}
```

Parse JSON response. One retry on timeout or malformed JSON.

### 6.5 cacheFood()

Append row:

```
food | calories | protein | timestamp | source
```

**[REVISED]** On Gemini failure after retry, append placeholder row instead of skipping:

```
food | -1 | -1 | timestamp | "ERROR"
```

This makes `XLOOKUP` return `-1` (visible in daily totals) instead of `#N/A` (easy to miss).

---

## 7. Gemini Integration

**Endpoint:** Google Generative Language API
**Model:** gemini-2.5-flash

**Use case:**

* infer nutrition per 100g for non-staple, raw ingredients
* normalize ambiguous food names per the hardcoded essential/cosmetic split (Section 5)

**[REVISED] Scope limitation:** Gemini is called only for ingredients not already seeded as staples (Section 6.1). Staples use verified values and never hit the model.

**Important limitation:**

* outputs are approximate for non-staple items
* not authoritative nutrition database
* accuracy risk is scoped down to the long tail of infrequently-logged foods

---

## 8. Dropdown System

Source range: `FoodCache!A2:A`

Auto-applies via `DataValidation.requireValueInRange()`.

**[REVISED]** Explicitly set `setAllowInvalid(true)` — allow-with-warning, not strict-reject. Strict-reject would block "free add" of genuinely new ingredients, breaking the self-expanding cache. Trade-off accepted: occasional typo creates a near-duplicate `FoodCache` entry (e.g., "chiken breast"); no fuzzy-matching is built to prevent this — clean up by hand as encountered.

Effect:

* instant updates
* no manual maintenance
* accepted low-volume typo risk

---

## 9. Data Flow (Write Path)

```
User selects/types food
    ↓
onEditHandler trigger (installable)
    ↓
normalize food name (hardcoded essential/cosmetic rules)
    ↓
lookup FoodCache
    ↓
IF found → done
IF not found →
    call Gemini (retry once on failure)
    ↓
    IF success → parse JSON → append FoodCache row (Source: Gemini)
    IF failure → append placeholder row (-1, -1, Source: ERROR)
    ↓
dropdown auto-updated
```

---

## 10. Data Flow (Read Path)

```
User logs:
Food (raw weight) + Grams
    ↓
Sheet formulas:
XLOOKUP → per-100g values
    ↓
scaled by grams
    ↓
Calories + Protein computed per row
    ↓
Daily Summary: SUMIFS by date
    ↓
Conditional formatting against 160g protein / calorie ceiling
```

---

## 11. Error Handling

* Gemini timeout → retry once
* **[REVISED]** invalid JSON after retry → append `-1`/`-1` placeholder row with `Source = "ERROR"`, do not skip — this surfaces as a visible negative number in Daily Summary rather than a silent `#N/A`
* empty food input → ignore edit
* duplicate entries → skip append (existing canonical match found)

---

## 12. Performance

* `FoodCache` lookup O(n) (acceptable < 2000 rows)
* Optional future upgrade: in-memory map cache
* Gemini call only on cache miss for non-staple foods

---

## 13. Limitations

* Nutrition accuracy not guaranteed for non-staple, Gemini-estimated items
* No micronutrients
* No cooked-weight tracking (by design — raw weight only)
* No portion standardization
* No composite meals/recipes (by design — single ingredients only)
* Depends on Gemini consistency for the long tail

---

## 14. Security

* API key stored in Script Properties
* no user-facing exposure
* no external DB

---

## 15. Future Enhancements

* barcode scanner (mobile sheet input)
* weight tracking correlation
* multi-user support
* USDA hybrid database (upgrade path beyond manual staple seeding)
* structured food objects (state, brand)
* fuzzy-match on free-add to reduce typo duplicates (deferred — not worth it at personal-use volume)

---

## 16. Build Phases

**Phase 1**
* sheet creation (including `Daily Summary`)
* dropdown
* formulas

**Phase 2**
* Apps Script setup + installable `onEdit` trigger
* `FoodCache` logic
* staple seeding

**Phase 3**
* Gemini integration with hardcoded normalization prompt

**Phase 4**
* caching + normalization hardening
* error placeholder handling

---

## 17. Core Risk

**Single major risk:** Gemini hallucinated nutrition values — for non-staple, infrequently logged foods only.

**Mitigation:**

* staple ingredients (majority of logged volume) bypass Gemini entirely via manual seeding
* cache consistency via `Source` column (`Seed` / `Gemini` / `Manual` / `ERROR`)
* manual correction via direct cell edit + `Source → Manual` flag (no dedicated override feature built)
* no retry queue — failures surface as visible `-1` values rather than silent gaps