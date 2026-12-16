# Neon Blitz 3x3 Slot Math

Formula-driven Excel model of a 3-reel, 1-payline slot (Underpin Technology, Game Analyst Intern assignment): base game, Supercharge wild multiplier, and RTP tuning to 95-96%.

## Key results

| Item | Result |
|---|---|
| Layer 1 winning combinations | 850 of 8,000 |
| Layer 1 line hit frequency | 10.625% |
| Layer 1 base RTP | 45.25% |
| Layer 2 expected multiplier E[M] | 2.6 |
| Layer 2 RTP (base + Supercharge) | 85.49% (+40.24 pts) |
| Layer 3 tuned RTP | 95.40% (BEL 3OAK pay 4x to 6x) |

## Where to look

- Workbook: [submission/neon_blitz.xlsx](submission/neon_blitz.xlsx)
- Written answers: [submission/Answers.pdf](submission/Answers.pdf) (same text as the `Answers` tab)
- Assignment brief: [assignment/Game_Analyst_Assignment.pdf](assignment/Game_Analyst_Assignment.pdf)

Workbook tabs (every result is a formula that points at `Inputs`):

- `Inputs`: reel counts, 3OAK paytable, wheel weights (2x/60, 3x/30, 5x/10)
- `Layer1`: combinations, probability (/8000) and RTP per symbol, plus totals
- `Layer2`: E[M], natural vs wild-assisted split, new RTP and the extra RTP
- `Layer3_Tuned`: copy of Layer 2 with the changed cell in yellow and an old-vs-new log
- `Answers`: the three Layer 3 answers

## Method

- **Wild substitution:** for 7, BAR, BEL and CHR, combinations = (S+W) on each reel multiplied together, minus the 2 W-W-W combinations. W does not substitute for STAR.
- **Pure W-W-W:** pays a flat 50x and never spins the wheel.
- **Natural vs wild-assisted:** natural = S1 x S2 x S3 and pays 1x. Wild-assisted = total minus natural, and pays the paytable value x E[M], where E[M] = sum of (multiplier x weight) / total weight.
- **Tuning:** one change only, BEL 3OAK pay 4x to 6x. It is a single input cell, leaves hit frequency unchanged and lands inside 95.00-96.00%.

## Run it

```
pip install -r requirements.txt
python src/build_neon_blitz.py && python src/build_answers_pdf.py
```

Check results with `python src/verify_xlsx.py` (prints every formula result and compares it to the expected values). `python -m pytest src` runs an independent brute-force check of the math.

If LibreOffice is on the PATH the build uses it to recalculate the workbook. Otherwise `src/cache_values.py` stores computed values with the `formulas` package, and Excel recalculates on open.
