"""Refined tuning search v2: up to 3-symbol combos, hierarchy preserved, clean values."""
import itertools
from fractions import Fraction
from engine import closed_form, layer1, layer2, E_M, PAYING_SYMBOLS

ROWS, _ = closed_form()
BASE = {s: ROWS[s]["payout"] for s in PAYING_SYMBOLS}

def tr(p):
    rows, _ = closed_form()
    for s in PAYING_SYMBOLS:
        rows[s] = dict(rows[s], payout=p[s])
    l1, _, l1r = layer1(rows)
    ex, l2r = layer2(rows, l1r)
    return l1r, ex, l2r

LO = Fraction(95, 100); HI = Fraction(96, 100); C = Fraction(955, 1000)
reg = ("7", "BAR", "BEL", "CHR")
best = []

def ok_hierarchy(p):
    return p["7"] > p["BAR"] > p["BEL"] > p["CHR"]

for r in (1, 2, 3):
    for combo in itertools.combinations(reg, r):
        for vals in itertools.product(range(1, 120), repeat=r):
            p = dict(BASE)
            for s, v in zip(combo, vals):
                p[s] = v
            if not ok_hierarchy(p):
                continue
            l1, ex, l2 = tr(p)
            if LO <= l2 <= HI:
                changes = {k: v for k, v in p.items() if v != BASE[k]}
                best.append((abs(l2 - C), combo, changes, l1, ex, l2))

best.sort(key=lambda x: x[0])
print(f"Total hierarchy-preserving tunings in band: {len(best)}")
print("Top 15 closest to 95.5% center:")
for b in best[:15]:
    print(f"  dist={float(b[0])*100:.4f}%  {b[1]} changed={b[2]}  "
          f"L1={float(b[3])*100:6.2f}%  extra={float(b[4])*100:6.2f}%  L2={float(b[5])*100:6.2f}%")
