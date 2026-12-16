"""Single-symbol tuning search, wider range, hierarchy preserved."""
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
results = []

def ok_hierarchy(p):
    return p["7"] > p["BAR"] > p["BEL"] > p["CHR"]

for sym in ("7", "BAR", "BEL", "CHR"):
    for newp in range(1, 300):
        p = dict(BASE); p[sym] = newp
        if not ok_hierarchy(p):
            continue
        l1, ex, l2 = tr(p)
        if LO <= l2 <= HI:
            results.append((abs(l2 - C), sym, newp, l1, ex, l2))

results.sort(key=lambda x: x[0])
print("Single-symbol tunings in band (closest to 95.5% first):")
for d, sym, np, l1, ex, l2 in results[:20]:
    print(f"  {sym}: {BASE[sym]}x -> {np}x   L1={float(l1)*100:6.2f}%  extra={float(ex)*100:6.2f}%  L2={float(l2)*100:6.2f}%  dist={float(d)*100:.4f}%")
