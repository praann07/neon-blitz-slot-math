"""Q3 scenario: more frequent STAR bonus, same Bonus RTP, then retune."""
from fractions import Fraction
from engine import closed_form, layer1, layer2, E_M, PAYING_SYMBOLS, TOTAL_COMBOS

def make_rows(star_counts, chr_counts, payouts):
    """Build rows dict with given reel counts and payouts."""
    w = (1, 1, 2)
    rows = {
        "W":   {"natural": 0, "wild_assisted": 0, "total_winning": w[0]*w[1]*w[2], "payout": payouts["W"]},
    }
    specs = {
        "7":  ((2,2,2), payouts["7"], False),
        "BAR":((3,4,3), payouts["BAR"], False),
        "BEL":((5,5,4), payouts["BEL"], False),
        "CHR":(chr_counts, payouts["CHR"], False),
        "STAR":(star_counts, 0, True),
    }
    pure_www = w[0]*w[1]*w[2]
    for sym,(counts,pay,bonus) in specs.items():
        natural = counts[0]*counts[1]*counts[2]
        if bonus:
            rows[sym]={"natural":natural,"wild_assisted":0,"total_winning":natural,"payout":pay}
            continue
        tot_w = (counts[0]+w[0])*(counts[1]+w[1])*(counts[2]+w[2]) - pure_www
        rows[sym]={"natural":natural,"wild_assisted":tot_w-natural,"total_winning":tot_w,"payout":pay}
    return rows, pure_www

def rtp(rows):
    l1,_,l1r=layer1(rows); ex,l2r=layer2(rows,l1r); return l1r,ex,l2r

base_pay={"W":50,"7":20,"BAR":10,"BEL":6,"CHR":2}  # BEL already tuned to 6

# Scenario A: current baseline (tuned)
rows,_=make_rows((2,2,2),(7,6,7),base_pay)
print("Baseline (tuned BEL=6):", [f"{float(x)*100:.4f}%" for x in rtp(rows)])

# Scenario B: STAR 3/3/3, take 1 CHR from each reel -> CHR 6/6/7? keep total 20.
# To keep symmetry take 1 from each reel of CHR: 7->6 each reel => CHR 6/6/6? but R3 was 7.
# Simplest symmetric: STAR 3/3/3, CHR 6/6/6 (remove 1 CHR from R1,R2 and 1 from R3's 7)
# But R3 CHR was 7; 7->6. R1,R2 CHR 7->6? R1 was 7, R2 was 6. Let's do CHR 6/6/6.
rowsB,_=make_rows((3,3,3),(6,6,6),base_pay)
l1B,exB,l2B=rtp(rowsB)
triggerB = 27/8000
print("Scenario B (STAR 3/3/3, CHR 6/6/6):", [f"{float(x)*100:.4f}%" for x in (l1B,exB,l2B)], "trigger=",Fraction(27,8000),"=1 in",Fraction(8000,27))

# Scale bonus award by 8/27 to keep Bonus RTP constant -> Bonus RTP unchanged.
# Need to retune base to get back in band. Try BEL 6->? 
print("\nRetune Scenario B (adjust BEL payout):")
for newbel in range(6,14):
    p=dict(base_pay); p["BEL"]=newbel
    rows,_=make_rows((3,3,3),(6,6,6),p)
    l1,ex,l2=rtp(rows)
    if Fraction(95,100)<=l2<=Fraction(96,100):
        print(f"  BEL {newbel}x: L2={float(l2)*100:.4f}%")
