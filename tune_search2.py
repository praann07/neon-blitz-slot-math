"""Refined tuning search: preserve symbol payout hierarchy (rarer = pays more)."""
import itertools
from fractions import Fraction
from engine import closed_form, layer1, layer2, E_M, PAYING_SYMBOLS, TOTAL_COMBOS

ROWS, _ = closed_form()
BASE_PAYOUT = {s: ROWS[s]["payout"] for s in PAYING_SYMBOLS}

def total_rtp(payouts):
    rows, _ = closed_form()
    for s in PAYING_SYMBOLS:
        rows[s] = dict(rows[s], payout=payouts[s])
    l1, _, l1_rtp = layer1(rows)
    extra, l2_rtp = layer2(rows, l1_rtp)
    return l1_rtp, extra, l2_rtp

BASE = {s: BASE_PAYOUT[s] for s in PAYING_SYMBOLS}
TARGET_LO = Fraction(95, 100); TARGET_HI = Fraction(96, 100)
CENTER = Fraction(955, 1000)

# hierarchy: W > 7 > BAR > BEL > CHR  (for wild-assisted, payout is the symbol's)
def preserves_hierarchy(p):
    return p["7"] > p["BAR"] > p["BEL"] > p["CHR"]

results = []
symbols = list(PAYING_SYMBOLS)

def record(kind, syms, newp, l1, extra, l2):
    if not preserves_hierarchy({k: newp[k] for k in symbols if k in newp}):
        return
    results.append((abs(l2 - CENTER), kind, syms, newp, l1, extra, l2))

# single changes
for sym in symbols:
    for newp in range(1, 200):
        p = dict(BASE); p[sym] = newp
        l1, extra, l2 = total_rtp(p)
        if TARGET_LO <= l2 <= TARGET_HI:
            record("single", sym, p, l1, extra, l2)

# double changes (only among regular symbols 7,BAR,BEL,CHR to keep W pure=50)
regular = ("7", "BAR", "BEL", "CHR")
for s1, s2 in itertools.combinations(regular, 2):
    for p1 in range(1, 60):
        for p2 in range(1, 60):
            p = dict(BASE); p[s1] = p1; p[s2] = p2
            l1, extra, l2 = total_rtp(p)
            if TARGET_LO <= l2 <= TARGET_HI:
                record("double", f"{s1}+{s2}", p, l1, extra, l2)

results.sort(key=lambda r: r[0])
print(f"Hierarchy-preserving tunings in band: {len(results)}")
print("Top 12 (closest to 95.5%):")
for r in results[:12]:
    changes = {k: v for k, v in r[3].items() if v != BASE[k]}
    print(f"  {r[1]:6s} {r[2]:14s} changed={changes}  L1={float(r[4])*100:6.2f}%  extra={float(r[5])*100:6.2f}%  L2={float(r[6])*100:6.2f}%  dist={float(r[0])*100:.4f}%")
