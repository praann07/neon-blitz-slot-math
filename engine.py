"""Neon Blitz 3x3 slot math ground-truth engine.

Exact arithmetic with fractions. Enumerates all 20^3 = 8000 stop combinations
and cross-checks against closed-form counts. Source of truth for every number
that lands in the workbook.
"""
from fractions import Fraction
from itertools import product

# ---------------------------------------------------------------- inputs ----
REELS = {
    "W":  {"counts": (1, 1, 2), "payout": 50,  "wild": True,  "pure_only": True},
    "7":  {"counts": (2, 2, 2), "payout": 20,  "wild": False, "pure_only": False},
    "BAR":{"counts": (3, 4, 3), "payout": 10,  "wild": False, "pure_only": False},
    "BEL":{"counts": (5, 5, 4), "payout": 4,   "wild": False, "pure_only": False},
    "CHR":{"counts": (7, 6, 7), "payout": 2,   "wild": False, "pure_only": False},
    "STAR":{"counts": (2, 2, 2), "payout": 0,   "wild": False, "pure_only": False, "bonus": True},
}

W_SYMBOL = "W"
PAYING_SYMBOLS = ("W", "7", "BAR", "BEL", "CHR")
REEL_LEN = 20
N_REELS = 3
TOTAL_COMBOS = REEL_LEN ** N_REELS  # 8000

WHEEL = [(2, Fraction(60, 100)), (3, Fraction(30, 100)), (5, Fraction(10, 100))]
E_M = sum(m * p for m, p in WHEEL)  # 13/5 = 2.6

# ------------------------------------------------------------- closed form ----
def closed_form():
    """Return per-symbol dict with natural / wild-assisted / total combos."""
    w_counts = REELS[W_SYMBOL]["counts"]
    pure_www = Fraction(w_counts[0] * w_counts[1] * w_counts[2])
    rows = {}
    for sym, spec in REELS.items():
        if sym == W_SYMBOL:
            continue
        counts = spec["counts"]
        natural = Fraction(counts[0] * counts[1] * counts[2])
        # STAR: wild does NOT substitute for STAR, so STAR-STAR-STAR is the only
        # STAR win (natural only). No wild-assisted STAR wins exist.
        if spec.get("bonus"):
            rows[sym] = {
                "natural": natural,
                "wild_assisted": Fraction(0),
                "total_winning": natural,
                "payout": spec["payout"],
            }
            continue
        total_with_wild = Fraction(
            (counts[0] + w_counts[0]) *
            (counts[1] + w_counts[1]) *
            (counts[2] + w_counts[2])
        )
        total_winning = total_with_wild - pure_www   # exclude pure W-W-W
        wild_assisted = total_winning - natural
        rows[sym] = {
            "natural": natural,
            "wild_assisted": wild_assisted,
            "total_winning": total_winning,
            "payout": spec["payout"],
        }
    # W row: pure W-W-W only
    rows[W_SYMBOL] = {
        "natural": Fraction(0),
        "wild_assisted": Fraction(0),
        "total_winning": pure_www,
        "payout": REELS[W_SYMBOL]["payout"],
    }
    return rows, pure_www


def layer1(rows):
    """Base-game RTP and hit frequency."""
    total_combos = Fraction(TOTAL_COMBOS)
    rtp = Fraction(0)
    total_winning = Fraction(0)
    out = {}
    for sym in PAYING_SYMBOLS:
        r = rows[sym]
        prob = r["total_winning"] / total_combos
        contrib = prob * r["payout"]
        rtp += contrib
        total_winning += r["total_winning"]
        out[sym] = {
            "winning_combos": r["total_winning"],
            "probability": prob,
            "payout": r["payout"],
            "rtp_contrib": contrib,
        }
    hit_freq = total_winning / total_combos
    return out, hit_freq, rtp


def layer2(rows, l1_rtp):
    """Supercharge multiplier layer."""
    extra = Fraction(0)
    for sym in ("7", "BAR", "BEL", "CHR"):
        r = rows[sym]
        extra += (r["wild_assisted"] / TOTAL_COMBOS) * r["payout"] * (E_M - 1)
    new_rtp = l1_rtp + extra
    return extra, new_rtp


# ------------------------------------------------------------- enumeration ----
def symbol_at(reel_index, stop, symbol_counts):
    """Which symbol occupies `stop` on reel `reel_index`."""
    # Build the ordered symbol list for the reel: each symbol repeated count times.
    # Stop position maps into that list.
    raise NotImplementedError("use enumerate_combos instead")


def build_reel_strips():
    """Ordered list of symbols per reel (length 20 each)."""
    strips = {}
    for reel_index in range(N_REELS):
        strip = []
        for sym, spec in REELS.items():
            strip.extend([sym] * spec["counts"][reel_index])
        assert len(strip) == REEL_LEN, f"reel {reel_index} len {len(strip)}"
        strips[reel_index] = strip
    return strips


def payout_for(triple, rows):
    """Evaluate the payout multiplier for a symbol triple (r1, r2, r3)."""
    # Pure W-W-W
    if triple == ("W", "W", "W"):
        return REELS[W_SYMBOL]["payout"], "W"
    # Count wilds
    n_wild = sum(1 for s in triple if s == W_SYMBOL)
    # Determine the "target" regular symbol: all non-wild symbols must match,
    # and that symbol must not be STAR (wild doesn't substitute STAR).
    non_wild = [s for s in triple if s != W_SYMBOL]
    if not non_wild:
        # all wilds but not pure WWW (impossible with 3 reels unless all W)
        return 0, None
    target = non_wild[0]
    if any(s != target for s in non_wild):
        return 0, None          # mixed regular symbols -> no win
    if target == "STAR":
        if triple == ("STAR", "STAR", "STAR"):
            return 0, "STAR"    # bonus trigger, 0 direct pay
        return 0, None
    # Wild substitutes for 7/BAR/BEL/CHR -> win on `target`
    return rows[target]["payout"], target


def enumerate_all(rows):
    """Enumerate all 8000 combinations; return per-symbol combo totals and detail."""
    strips = build_reel_strips()
    totals = {sym: 0 for sym in REELS}
    totals["_no_win"] = 0
    detail = []
    for combo in product(strips[0], strips[1], strips[2]):
        weight = 1  # each stop is equally likely; one combo per stop-triple
        mult, target = payout_for(combo, rows)
        if target is None:
            totals["_no_win"] += 1
        elif target == "STAR":
            totals["STAR"] += 1
        else:
            totals[target] += 1
        detail.append((combo, mult, target))
    return totals, detail


def main():
    rows, pure_www = closed_form()
    l1, hit_freq, l1_rtp = layer1(rows)
    extra, l2_rtp = layer2(rows, l1_rtp)

    print("=== Closed form ===")
    for sym in ("W", "7", "BAR", "BEL", "CHR"):
        r = rows[sym]
        print(f"{sym:4s} natural={r['natural']} wild_assisted={r['wild_assisted']} "
              f"total={r['total_winning']} payout={r['payout']}x")
    print(f"pure W-W-W = {pure_www}")
    print(f"Total winning combos = {sum(rows[s]['total_winning'] for s in PAYING_SYMBOLS)}")
    print(f"Hit frequency = {hit_freq} = {float(hit_freq)*100:.4f}%")
    print(f"Layer 1 RTP = {l1_rtp} = {float(l1_rtp)*100:.4f}%")
    print(f"E[M] = {E_M} = {float(E_M)}")
    print(f"Layer 2 extra RTP = {extra} = {float(extra)*100:.4f} pp")
    print(f"Layer 2 total RTP = {l2_rtp} = {float(l2_rtp)*100:.4f}%")

    print("\n=== Enumeration cross-check ===")
    totals, _ = enumerate_all(rows)
    print("Enumerated totals:", totals)
    print("Sum combos:", sum(totals.values()))
    assert sum(totals.values()) == TOTAL_COMBOS, "combos must sum to 8000"
    for sym in ("W", "7", "BAR", "BEL", "CHR"):
        assert totals[sym] == rows[sym]["total_winning"], f"{sym} mismatch"
    print("Closed form == enumeration: OK")

    return {
        "rows": rows,
        "pure_www": pure_www,
        "hit_freq": hit_freq,
        "l1_rtp": l1_rtp,
        "E_M": E_M,
        "extra": extra,
        "l2_rtp": l2_rtp,
    }


if __name__ == "__main__":
    main()
