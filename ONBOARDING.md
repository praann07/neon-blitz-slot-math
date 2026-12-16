# Onboarding — Neon Blitz 3x3 Slot Math

## How to review this submission
1. **Open** `Neon_Blitz_Slot_Math.xlsx` in Excel. All results are live formulas — change any blue cell on `Inputs` and the whole workbook recalculates (Summary, Checks, L3_Tuned update automatically).
2. **Start at `Summary`** — headline dashboard with RTP waterfall and traps/judgements.
3. **Read `Written_Answers`** — Q1/Q2/Q3 written answers (2–3 sentences each, with numbers).
4. **Verify on `Checks`** — every assertion must read PASS / OK.
5. **Cross-check ground truth** — `engine.py` (exact-arithmetic) + `test_engine.py` (10 golden checkpoints, run `pytest`, all pass).

## File map
| File | Purpose |
|------|---------|
| `Neon_Blitz_Slot_Math.xlsx` | The deliverable workbook (10 sheets, formula-driven) |
| `build_workbook.py` | Script that generates the workbook (source of truth for cell layout) |
| `engine.py` | Exact-arithmetic ground-truth engine (`fractions.Fraction`) |
| `test_engine.py` | 10 golden-checkpoint pytest tests |
| `verify_workbook.py` | Structural audit + engine cross-check (run to confirm no error cells, no hardcoded calc cells) |
| `tune_search*.py`, `tune_single.py`, `q3_scenario.py` | Exploration scripts for Q1 tuning and Q3 bonus scenarios |
| `README.md`, `METHODOLOGY.md`, `DECISIONS.md`, `INTERVIEW_NOTES.md`, `ONBOARDING.md` | Documentation |

## Commands
- `pytest` — run ground-truth golden checkpoints (expect 10/10 pass)
- `python build_workbook.py` — regenerate the xlsx
- `python verify_workbook.py` — structural + golden-checkpoint audit (expect STRUCTURAL: PASS)

## Repo
Private: https://github.com/praann07/neon-blitz-slot-math (main branch, tagged v1.0.0)
