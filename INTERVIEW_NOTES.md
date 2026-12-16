# Interview Notes — Neon Blitz 3x3 Slot Math

## Traps caught (and how each was handled)
1. **Pure W-W-W double-count trap.** Naive per-symbol summation counts W-W-W (2 combos) in all four symbols' "wild-assisted" buckets → 858 winning combos / 10.725% hit freq. **Correct:** exclude pure WWW from all symbol totals; count it once (pays flat 50x, no wheel). Result: 850 / 10.625%.
2. **Symbol hierarchy must be preserved when tuning.** W 50 > 7 20 > BAR 10 > BEL 4 > CHR 2. Tuning BEL 4→6 keeps it (BEL 6 < BAR 10). Tuning CHR or BAR risks inversion.
3. **RTP ≠ hit frequency.** Two games can share 96% RTP but differ wildly in volatility (SD). Don't optimise RTP alone.
4. **Bonus RTP is separate from base RTP.** Bonus trigger frequency × average award = Bonus RTP%. You can raise trigger frequency without raising Bonus RTP% by scaling the award down by the same factor.

## Assumptions made (flag for reviewer)
- Bonus RTP default = 0.00% (`Inputs!B37`); the 95–96% band is scored on Base + Supercharge only. Enter a non-zero bonus RTP to fold it into Total RTP.
- Wheel distribution 2x/3x/5x = 60%/30%/10% → E[M] = 2.6 (`Inputs!B31:B33`, blue editable).
- Wild substitutes 7/BAR/BEL/CHR only, NOT STAR; pure W-W-W pays flat 50x, no wheel.
- Q3 "average bonus award" assumed $100 (`Q3_Bonus!F4`) purely to demonstrate the scaling math; replace with actual bonus payout table if available.

## Open questions for the hiring manager
- Is the Q1 target band inclusive of exactly 95.00% / 96.00%? (Current tuned 95.40% is safely interior either way.)
- Should Bonus RTP be included in the 95–96% band, or scored separately? (Workbook treats it separately by default.)
- Any preferred bonus trigger symbol or payout table for Q3 beyond the STAR assumption?

## Headline numbers (for quick reference)
- Winning combos: 850 / 8000; hit freq 10.625%
- L1 base RTP: 45.25%; E[M]: 2.6; L2 total RTP: 85.49%
- Tuned (BEL 4→6): 95.40% total RTP (inside 95–96%)
- STAR trigger: 1-in-1,000 spins (current); ~1-in-296 (3,3,3 stops)
