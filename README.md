# Neon Blitz 3x3 — Slot Math Take-Home

**Role:** Game Analyst Intern — Underpin Technology  
**Author:** Praaan Som Praneeth, B.Tech CSE (AI), Amrita Vishwa Vidyapeetham  
**Repo (private):** https://github.com/praann07/neon-blitz-slot-math  
**Deadline:** 17 Dec 2026

## Deliverable
`Neon_Blitz_Slot_Math.xlsx` — a fully formula-driven Excel workbook (10 sheets) plus an exact-arithmetic Python ground-truth engine (`engine.py`) with 10 golden-checkpoint pytest tests (all pass).

## Contents
| Sheet | Purpose |
|-------|---------|
| Summary | Headline dashboard + RTP waterfall + traps/judgements |
| Inputs | Blue editable inputs (bet, reel length, counts, payouts, wheel, bonus RTP) |
| L1_BaseGame | Layer 1 closed-form: natural vs wild-assisted vs pure WWW, hit freq, RTP |
| L2_Supercharge | Layer 2 wheel multiplier E[M]=2.6, extra RTP, total RTP |
| L3_Tuned | Self-contained tuned model, BEL 4x→6x (yellow) → 95.40% total RTP |
| Proof_216 | All 6×6×6 symbol triples cross-check vs closed form |
| Volatility | Exact variance/SD per layer; Game A vs Game B judgement |
| Q3_Bonus | Bonus trigger frequency vs award scaling (hold Bonus RTP constant) |
| Written_Answers | Q1/Q2/Q3 written answers (2–3 sentences each, with numbers) |
| Checks | Every assertion must read PASS/OK |

## Key results
- Winning combos: **850 / 8000** → hit frequency **10.625%**
- Layer 1 base RTP: **45.25%**; E[M] wheel = **2.6**
- Layer 2 total game RTP: **85.49%** (below 95–96% target)
- **Q1 tuned:** BEL payout 4x→6x (single cell, hierarchy preserved) → **95.40%** total RTP (0.40pp above 95%, 0.60pp below 96%)
- **Q2:** Game B (rare 500x) is higher volatility than Game A (steady 2x); identical 96% RTP, different player fit
- **Q3:** STAR trigger 1-in-1,000 spins; raise STAR stops 2,2,2→3,3,3 (~3.4x more often) and scale award ×8/27 to hold Bonus RTP constant

## Verification
- `pytest` golden checkpoints: 10/10 pass
- Structural audit: no `#` error cells; zero hardcoded calc cells outside inputs; every calc cell a live formula
- Blind subagent re-derivation: independent numbers match (tuned 95.40% inside band)

## How to open
Open `Neon_Blitz_Slot_Math.xlsx` in Excel. All results are live formulas — change any blue input on `Inputs` and the whole workbook recalculates. (Headless `formulas` recalc has limited cross-sheet support; structural correctness confirmed.)
