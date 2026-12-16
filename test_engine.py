"""Pytest golden checkpoints for the Neon Blitz ground-truth engine.

These are independently hand-derived tripwires (see docs/DECISIONS.md).
The engine must reproduce them exactly.
"""
from fractions import Fraction
from engine import (
    REELS, REEL_LEN, N_REELS, TOTAL_COMBOS, E_M, WHEEL,
    closed_form, layer1, layer2, enumerate_all,
)

EXPECTED = {
    "total_combos": 8000,
    "hit_freq": Fraction(850, 8000),
    "l1_rtp": Fraction(3620, 8000),
    "l2_rtp": Fraction(68392, 80000),  # 85.49%
    "extra_rtp": Fraction(32192, 80000),  # 40.24%
    "E_M": Fraction(13, 5),
    "pure_www": 2,
    "rows": {
        "W":   {"natural": 0, "wild_assisted": 0, "total_winning": 2,   "payout": 50},
        "7":   {"natural": 8, "wild_assisted": 26,  "total_winning": 34, "payout": 20},
        "BAR": {"natural": 36, "wild_assisted": 62,  "total_winning": 98, "payout": 10},
        "BEL": {"natural": 100, "wild_assisted": 114, "total_winning": 214, "payout": 4},
        "CHR": {"natural": 294, "wild_assisted": 208, "total_winning": 502, "payout": 2},
    },
}


def test_reel_lengths():
    # Each reel (across all symbols) must sum to 20 stops.
    for reel_index in range(N_REELS):
        reel_sum = sum(spec["counts"][reel_index] for spec in REELS.values())
        assert reel_sum == REEL_LEN, f"reel {reel_index} sums to {reel_sum}, expected 20"


def test_total_combos():
    assert TOTAL_COMBOS == 8000


def test_closed_form_rows():
    rows, pure_www = closed_form()
    assert pure_www == EXPECTED["pure_www"]
    for sym, exp in EXPECTED["rows"].items():
        r = rows[sym]
        assert r["natural"] == exp["natural"], f"{sym} natural"
        assert r["wild_assisted"] == exp["wild_assisted"], f"{sym} wild_assisted"
        assert r["total_winning"] == exp["total_winning"], f"{sym} total"


def test_total_winning_combos():
    rows, _ = closed_form()
    total = sum(rows[s]["total_winning"] for s in ("W", "7", "BAR", "BEL", "CHR"))
    assert total == 850, f"expected 850 got {total}"


def test_hit_frequency():
    rows, _ = closed_form()
    l1, hit_freq, rtp = layer1(rows)
    assert hit_freq == EXPECTED["hit_freq"]


def test_layer1_rtp():
    rows, _ = closed_form()
    l1, hit_freq, rtp = layer1(rows)
    assert rtp == EXPECTED["l1_rtp"]


def test_w_contribution():
    rows, _ = closed_form()
    l1, _, _ = layer1(rows)
    assert l1["W"]["rtp_contrib"] == Fraction(100, 8000)  # 1.25%


def test_em():
    assert E_M == EXPECTED["E_M"]


def test_layer2_rtp():
    rows, _ = closed_form()
    l1, _, l1_rtp = layer1(rows)
    extra, l2_rtp = layer2(rows, l1_rtp)
    assert extra == EXPECTED["extra_rtp"]
    assert l2_rtp == EXPECTED["l2_rtp"]
    assert l2_rtp == l1_rtp + extra


def test_enumeration_matches_closed_form():
    rows, _ = closed_form()
    totals, detail = enumerate_all(rows)
    assert sum(totals.values()) == 8000
    for sym in ("W", "7", "BAR", "BEL", "CHR"):
        assert totals[sym] == rows[sym]["total_winning"], f"{sym} enumeration mismatch"
