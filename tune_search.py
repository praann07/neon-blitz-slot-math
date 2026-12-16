"""Layer 3 tuning search: find paytable-only changes landing total RTP in 95.00%-96.00%."""
import itertools
from fractions import Fraction
from engine import closed_form, layer1, layer2, E_M, PAYING_SYMBOLS, TOTAL_COMBOS

BASE_PAYOUT = {s: closed_form()[0][s]["payout"] for s in PAYING_SYMBOLS}
ROWS = closed_form()[0]

def total_rtp(payouts):
    rows, _ = closed_form()
    # override payouts
    for s in PAYING_SYMBOLS:
        rows[s] = dict(rows[s], payout=payouts[s])
    l1, _, l1_rtp = layer1(rows)
    extra, l2_rtp = layer2(rows, l1_rtp)
    return l1_rtp, extra, l2_rtp

BASE = {s: BASE_PAYOUT[s] for s in PAYING_SYMBOLS}
base_l1, base_extra, base_l2 = total_rtp(BASE)
print(f"Base Layer 1 RTP = {float(base_l1)*100:.4f}%")
print(f"Base Layer 2 total RTP = {float(base_l2)*100:.4f}%")

TARGET_LO = Fraction(95, 100)
TARGET_HI = Fraction(96, 100)
CENTER = Fraction(955, 1000)  # 95.5%

results = []
symbols = list(PAYING_SYMBOLS)

# single-symbol changes
for sym in symbols:
    for new_p in range(1, 60):
        p = dict(BASE); p[sym] = new_p
        l1, extra, l2 = total_rtp(p)
        if TARGET_LO <= l2 <= TARGET_HI:
            results.append((abs(l2 - CENTER), "single", sym, new_p, l1, extra, l2))

# two-symbol changes
for s1, s2 in itertools.combinations(symbols, 2):
    for p1 in range(1, 60):
        for p2 in range(1, 60):
            p = dict(BASE); p[s1] = p1; p[s2] = p2
            l1, extra, l2 = total_rtp(p)
            if TARGET_LO <= l2 <= TARGET_HI:
                results.append((abs(l2 - CENTER), "double", f"{s1}+{s2}", f"{p1}/{p2}", l1, extra, l2))

results.sort()
print(f"\nFound {len(results)} tunings in band. Top 10 (closest to 95.5%):")
for r in results[:10]:
    print(f"  {r[1]:6s} {r[2]:12s} pay={r[3]:>6s}  L1={float(r[4])*100:6.2f}%  extra={float(r[5])*100:6.2f}%  L2={float(r[6])*100:6.2f}%  dist={float(r[0])*100:.4f}%")
