# Changelog

## [unreleased] — 2026-12-03

### Page 4 (Bill) auto-fill & fields
- `दर` (col 8) auto-filled on all three rows from `दर्जा` post rates (कम्प्युटर अधिकृत 1600, सर्भेक्षक 1200, अमिन 1200, नापी अधिकृत 1600)
- `भ्रमण साधन` (col 5) defaults to `ट्याक्सी`, sourced from page 1 `भ्रमण गर्ने साधन`
- `फुटकर विवरण` (col 13) defaults to `ट्याक्सी`; `फुटकर खर्च` (col 14) defaults to `500`
- `भ्रमण गर्ने अवधिः सम्म` auto-fills as `देखि + 6` days (BS calendar-aware)
- Stay row cols 1–4 merged into two date pickers (`स्टे अवधि देखि` / `स्टे अवधि सम्म`), defaulting to `देखि+1` / `सम्म-1`
- Stay row col 7 (`स्टे दिन`) = inclusive days from stay dates; col 9 = `स्टे दिन × दर`; col 15 = stay total
- Return row col 1 (`फर्कने पहुँच स्थान`) ← page 1 `भ्रमण गर्ने स्थान`; col 3 (`कार्यालय`) ← page 1 `कार्यालय`
- Return row col 7 = `0.25`; col 13–14 mirror outbound row
- All auto-filled fields remain editable and overwritable

### Saved data priority & autofill refresh
- On edit load, saved values are preserved: `autoFillPage4()` runs with `force=false` and only fills empty fields
- New 🔄 Autofill refresh button calls `autoFillPage4(true)` to overwrite all fields with computed values
- `applyRate(force)` respects the same rule: doesn't overwrite saved `दर` unless forced

### Page 4 header layout
- `नत्थी रसिद, बिल आदिको संख्या:` moved right above `भ्रमणको उद्देश्य`
- Both rows centered horizontally via `.doc-row-center` CSS class
- `कार्यालय` on its own row above

### Return row col 13 fix
- `फुटकर विवरण` (col 13) now auto-fills `ट्याक्सी` on return row (was only on outbound because `field()` returned first match only; now uses `querySelectorAll` for all matching inputs)

### Page 4 bill table print layout (exact Word widths + wrapping)
- Print page 4 bill uses `table-layout: fixed` with exact column widths from Word `tblGrid` (twips → %)
- `white-space: normal`, `overflow-wrap: break-word`, `vertical-align: top`, `height: auto` on print bill cells so text wraps and rows grow instead of clipping
- All 16 column widths match Word exactly (col 1: 8.05%, col 2: 9.10%, ..., col 16: 4.91%)
- Print borders now `1px solid #000` (black) so they're visible on paper; `box-sizing: border-box` on cells
- `calc-stay-daily` replaces `calc-stay`; `calc-stay-total` shows stay total

### Bill summary table borders and layout
- Main bill table borders visible on print (`1px solid #000`)
- bill-summary table borders visible on print and screen (`1px solid #000`) for col 1–2 only; col 3 borders hidden
- bill-summary col1 width = 34.3%, col2 = 8% (half of previous 16%), col3 = 57.7%
- bill-summary col2 shows computed data from bill table total-row (R4):
  - R1 col2 = total-row col 6 (total fare = जाने भाडा + फर्कने भाडा)
  - R2 col2 = total-row col 9 (total allowance = दैनिक भत्ता दैनिक×दर + स्टे भत्ता + फर्कने भत्ता)
  - R4 col2 = total-row col 14 (total incidental = sum of फुटकर खर्च from all rows)
  - R5 col2 = total-row col 15 (grand total)
- Added calc-total-incidental cell to main table total-row col 14
- Added bs_col2_r1/r2/r4/r5 computed values in webapp.py print_records AND edit_record (totals now show on both /edit and /print)
- Added bs_total_days() module-level helper
- Live updates: bill-summary col2 values recompute on-the-fly in browser when table 1 fields change (जाने भाडा, फर्कने भाडा, दर, दैनिक भत्ता दिन, स्टे दिन, होटल बास दर, फर्किने जम्मा दिन, फुटकर खर्च)
- Added id="bs-r1|r2|r4|r5" to bill-summary col2 cells in both templates
- Added updateBillSummary() JS function wired to input/change events
- All bill-summary col2 amounts show /- suffix (e.g. 5400/-) on both server render and live updates
- All amount input fields on page 4 form show /- suffix span next to them (going fare, rates, incidental on all 3 rows)
- All amount fill cells on page 4 print show /- suffix span next to them
- Added .unit CSS class for small gray /- suffix styling with white-space: nowrap (keeps /- inline)
- Bill table cells: white-space: normal + overflow-wrap: anywhere for text wrapping
- Col 5 width: 10.89% → 7.00%, col 6: 7.70% → 11.59%; col 5 text wraps to 2 lines if needed

### Dependencies
- `webapp.py`: `add_bs_days`, `stay_merged_text`, `stay_days_count` helpers; `BS_LENGTHS` template context
- `static/app.js`: BS date arithmetic, `inclusiveDays`, `setValueEverywhere` sync across duplicate inputs
- `templates/form.html`: `window.BS_LENGTHS`, stay date inputs, return row col 3/13/14 inputs
