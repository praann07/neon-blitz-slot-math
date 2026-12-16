# Decisions — Neon Blitz 3x3 Slot Math

## Q1 — Tuning to 95–96% total RTP
- **Chosen:** Single-cell change — BEL payout 4x → 6x (`L3_Tuned!J7`, yellow). Result **95.40%**, centered in band (0.40pp above 95%, 0.60pp below 96%). Hit frequency unchanged at 10.625%.
- **Why BEL:** smallest payout whose +2x move lands inside band with minimal symbol-hierarchy disruption (W 50 > 7 20 > BAR 10 > BEL 6 > CHR 2 preserved).
- **Rejected alternatives:** Double changes (e.g. 7=28x + BAR=11x → 95.52%) hit closer to center but touch two cells and break hierarchy less cleanly; single-cell is preferred for minimal, reviewable change. Raising W or STAR would break game logic (W=50x pure WWW fixed; STAR=0x trigger).

## Q2 — Volatility Game A vs Game B
- **Judgement:** Game B is higher volatility (long zero-pay stretches, rare 500x jackpot); Game A lower volatility (steady near-every-spin 2x). Both can share 96% RTP — RTP is the mean, volatility is the spread (SD). Game A suits casual/risk-averse players; Game B suits thrill-seekers.

## Q3 — Bonus trigger more often, same Bonus RTP%
- **Mechanism:** STAR-STAR-STAR = 8/8000 = 1-in-1,000 spins. Raise STAR stops (e.g. 2,2,2 → 3,3,3 → 1-in-296 spins, ~3.4x more often) and scale average bonus award down by same factor (×8/27) so trigger-probability × average-award (Bonus RTP%) stays constant.
- **Base RTP:** STAR pays 0x directly, so base RTP unaffected by stop change alone; retune one paytable cell if needed to stay in 95–96%.

## Data assumptions
- Bonus RTP default 0.00% (`Inputs!B37`); 95–96% band scored on Base + Supercharge only. Enter non-zero bonus RTP to see its effect on Total RTP.
- Wheel distribution 2x/3x/5x = 60%/30%/10% → E[M]=2.6 (hardcoded in `Inputs!B31:B33`, blue editable).
