# Methodology — Neon Blitz 3x3 Slot Math

## Ground truth (engine.py)
Exact-arithmetic Python engine using `fractions.Fraction` (no floating point). Enumerates all 20³ = 8000 centre-payline combos and independently derives the closed form per symbol. Cross-checks:
- Closed-form combos per symbol vs brute-force enumeration
- Total winning combos = 850
- Pure W-W-W (2 combos) excluded from all four symbol totals (avoids naive double-count → 858/10.725% is WRONG)

## Layer math
- **Layer 1 (Base):** natural wins + wild-assisted wins; STAR pays 0x; pure WWW flat 50x (no wheel)
- **Layer 2 (Supercharge):** wild-assisted wins spin wheel 2x(60%)/3x(30%)/5x(10%), E[M]=2.6; extra RTP = wild-assisted base × (E[M]−1)
- **Layer 3 (Tuned):** self-contained copy of L1/L2; BEL payout changed 4x→6x (yellow input) → total RTP recomputed

## Workbook build
`build_workbook.py` generates every cell via openpyxl. Blue = editable input, black = formula, yellow = changed in L3. All calculation cells are live formulas referencing `Inputs` (or local tuned inputs on `L3_Tuned`). No cached values; Excel recalculates on open.

## Verification stack
1. `test_engine.py` — 10 golden-checkpoint pytest tests vs hand-derived values (10/10 pass)
2. `verify_workbook.py` — structural audit (no `#` error strings; no hardcoded numeric calc cells outside whitelisted inputs)
3. Blind subagent — independent full 8000-combo re-derivation + openpyxl structural audit; numbers agree; overall verdict was FAIL only because L3_Tuned input cell wasn't live (now fixed: BEL=6 at `L3_Tuned!J7` → 95.40%)
