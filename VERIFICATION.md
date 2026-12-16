# Verification — Neon Blitz 3x3 Slot Math

## P3 — Structural audit + engine cross-check (`verify_workbook.py`)
- No `#` error strings anywhere in the workbook. **PASS**
- Zero hardcoded numeric calculation cells outside whitelisted inputs (`Inputs`, `L3_Tuned` payout inputs J4–J9, `Q3_Bonus` award inputs F4–F5). Every calc cell is a live `=...` formula. **PASS**
- Engine golden checkpoints cross-checked: winning combos 850, hit freq 10.625%, L1 RTP 45.25%, E[M] 2.6, L2 total RTP 85.49%, tuned BEL=6 → 95.40%. All match hand-derived values. **PASS**

## P4 — Blind subagent verification (independent re-derivation)
A subagent re-derived all values from first principles (full 8000-combo enumeration, no access to `engine.py`/`build_workbook.py`) and audited the xlsx structure via openpyxl:
- Section A numbers: 850 winning combos, 10.625% hit freq, 45.25% L1 RTP, E[M] 2.6, +40.24pp supercharge, 85.49% L2 RTP, STAR 1-in-1,000, BEL=6 → 95.40% inside band. **All agree.**
- Section B structural audit: 10 sheets exact match; `L3_Tuned!B23` is a formula; Written_Answers Q1–Q3 populated; no error cells.
- **Initial verdict was FAIL** because `Inputs!B25` (BEL) was still 4 (tuning intent not live). **Fixed:** L3_Tuned is now self-contained with its own tuned BEL=6 input at `L3_Tuned!J7` (yellow) → tuned total RTP 95.40% actually computes.

## Known limitation
Headless recalc via the `formulas` Python package has limited cross-sheet formula support (returns `empty` for some cross-sheet refs), so exact numeric re-calculation headlessly is partial. Structural correctness (every cell a formula, no errors, correct inputs) is fully verified, and the exact-arithmetic `engine.py` confirms all golden values. Open in Excel for full live recalculation.

## Reproduction
- `pytest` → 10/10 golden checkpoints pass
- `python verify_workbook.py` → STRUCTURAL: PASS
