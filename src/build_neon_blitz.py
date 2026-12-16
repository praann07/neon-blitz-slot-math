"""Build submission/neon_blitz.xlsx: formula-driven Neon Blitz slot math workbook.

Every result cell is an Excel formula that traces back to the Inputs tab
(reel counts, paytable, Supercharge multiplier weights). The only typed numbers
are the inputs themselves and the single tuned paytable value on Layer3_Tuned.

Steps: build raw workbook with openpyxl -> recalculate with LibreOffice headless
(so cached values are stored in the file) -> write submission/neon_blitz.xlsx.
"""
import os
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(HERE, "submission")
OUT_FILE = os.path.join(OUT_DIR, "neon_blitz.xlsx")

SYMS = ["W", "7", "BAR", "BEL", "CHR", "STAR"]
REELS = {  # stops per reel (each reel sums to 20)
    "W": (1, 1, 2),
    "7": (2, 2, 2),
    "BAR": (3, 4, 3),
    "BEL": (5, 5, 4),
    "CHR": (7, 6, 7),
    "STAR": (2, 2, 2),
}
PAY = {"W": 50, "7": 20, "BAR": 10, "BEL": 4, "CHR": 2, "STAR": 0}
WHEEL = [(2, 60), (3, 30), (5, 10)]
TUNE_SYM, TUNE_NEW = "BEL", 6  # Layer 3 change: BEL 3OAK 4x -> 6x

HDR_FILL = PatternFill("solid", fgColor="1F2A44")
HDR_FONT = Font(bold=True, color="FFFFFF")
YELLOW = PatternFill("solid", fgColor="FFFF00")
INPUT_FONT = Font(color="0000FF")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
thin = Side(style="thin", color="999999")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
PCT = "0.00%"

REEL_ROW = {s: 4 + i for i, s in enumerate(SYMS)}   # reel table rows 4-9
PAY_ROW = {s: 14 + i for i, s in enumerate(SYMS)}   # paytable rows 14-19
CALC_SYMS = ["7", "BAR", "BEL", "CHR"]  # W substitutes for these; STAR is scatter-only
L1_ROW = {"7": 4, "BAR": 5, "BEL": 6, "CHR": 7, "W": 8}


def header(ws, row, labels, col=1):
    for i, text in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=text)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def put(ws, ref, value, fmt=None, font=None, fill=None):
    c = ws[ref]
    c.value = value
    if fmt:
        c.number_format = fmt
    if font:
        c.font = font
    if fill:
        c.fill = fill
    c.border = BOX
    return c


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def text_formula(parts):
    """Build ="..."&expr&"..." from parts: str = literal text, ('f', expr) = formula piece.

    Excel limits a string literal inside a formula to 255 chars, so literals are chunked.
    """
    out = []
    for p in parts:
        if isinstance(p, tuple):
            out.append(p[1])
        else:
            text = p.replace('"', '""')
            for i in range(0, len(text), 200):
                out.append('"' + text[i:i + 200] + '"')
    return "=" + "&".join(out)


def write_input_block(ws, linked=False, tuned=None):
    """Reel table rows 3-11, paytable 13-19, wheel 21-26 on `ws`.

    linked=False -> typed inputs (Inputs tab).
    linked=True  -> every cell links to the Inputs tab, except `tuned` pay overrides,
                    which are typed and yellow-filled (Layer3_Tuned).
    """
    header(ws, 3, ["Symbol", "Reel 1", "Reel 2", "Reel 3"])
    for s in SYMS:
        r = REEL_ROW[s]
        put(ws, f"A{r}", s, font=BOLD)
        for j, col in enumerate("BCD"):
            if linked:
                put(ws, f"{col}{r}", f"=Inputs!{col}{r}")
            else:
                put(ws, f"{col}{r}", REELS[s][j], font=INPUT_FONT)
    put(ws, "A10", "Stops per reel", font=BOLD)
    for col in "BCD":
        put(ws, f"{col}10", f"=SUM({col}4:{col}9)")
    put(ws, "A11", "Total combinations", font=BOLD)
    put(ws, "B11", "=B10*C10*D10", fmt="#,##0")

    header(ws, 13, ["Symbol (3 of a kind)", "Pay (x bet)", "Note"])
    notes = {"W": "W-W-W flat, never multiplied", "STAR": "Scatter: triggers bonus, no line pay"}
    for s in SYMS:
        r = PAY_ROW[s]
        put(ws, f"A{r}", s, font=BOLD)
        if tuned and s in tuned:
            put(ws, f"B{r}", tuned[s], font=Font(bold=True, color="0000FF"), fill=YELLOW)
        elif linked:
            put(ws, f"B{r}", f"=Inputs!B{r}")
        else:
            put(ws, f"B{r}", PAY[s], font=INPUT_FONT)
        put(ws, f"C{r}", notes.get(s, ""))

    ws["A21"] = "Supercharge multiplier weights"
    ws["A21"].font = BOLD
    header(ws, 22, ["Multiplier", "Weight"])
    for i, (m, w) in enumerate(WHEEL):
        r = 23 + i
        if linked:
            put(ws, f"A{r}", f"=Inputs!A{r}")
            put(ws, f"B{r}", f"=Inputs!B{r}")
        else:
            put(ws, f"A{r}", m, font=INPUT_FONT)
            put(ws, f"B{r}", w, font=INPUT_FONT)
        ws[f"A{r}"].number_format = '0"x"'
    put(ws, "A26", "Total weight", font=BOLD)
    put(ws, "B26", "=SUM(B23:B25)")


def build_inputs(wb):
    ws = wb.active
    ws.title = "Inputs"
    ws["A1"] = "Neon Blitz - Inputs (blue = typed input)"
    ws["A1"].font = TITLE
    write_input_block(ws)
    widths(ws, {"A": 30, "B": 14, "C": 36, "D": 12})


def build_layer1(wb):
    ws = wb.create_sheet("Layer1")
    ws["A1"] = "Layer 1 - Base game 3-of-a-kind (W substitutes for 7/BAR/BEL/CHR, not STAR)"
    ws["A1"].font = TITLE
    header(ws, 3, ["Symbol", "Reel 1 stops (sym+W)", "Reel 2 stops (sym+W)", "Reel 3 stops (sym+W)",
                   "Raw combos (S+W product)", "Less W-W-W combos", "Winning combinations",
                   "Probability (/total)", "3OAK pay (x)", "RTP %"])
    ws.row_dimensions[3].height = 45
    for s in CALC_SYMS:
        r = L1_ROW[s]
        ir = REEL_ROW[s]
        put(ws, f"A{r}", s, font=BOLD)
        for col in "BCD":
            put(ws, f"{col}{r}", f"=Inputs!{col}{ir}+Inputs!{col}$4")
        put(ws, f"E{r}", f"=B{r}*C{r}*D{r}")
        put(ws, f"F{r}", "=$E$8")  # the W-W-W combos counted inside each symbol's product
        put(ws, f"G{r}", f"=E{r}-F{r}")
        put(ws, f"H{r}", f"=G{r}/Inputs!$B$11", fmt="0.0000%")
        put(ws, f"I{r}", f"=Inputs!B{PAY_ROW[s]}")
        put(ws, f"J{r}", f"=H{r}*I{r}", fmt=PCT)
    put(ws, "A8", "W (W-W-W)", font=BOLD)
    for col in "BCD":
        put(ws, f"{col}8", f"=Inputs!{col}4")
    put(ws, "E8", "=B8*C8*D8")
    put(ws, "F8", "=E8-G8")
    put(ws, "G8", "=B8*C8*D8")
    put(ws, "H8", "=G8/Inputs!$B$11", fmt="0.0000%")
    put(ws, "I8", "=Inputs!B14")
    put(ws, "J8", "=H8*I8", fmt=PCT)
    put(ws, "A9", "TOTAL", font=BOLD)
    for col in "BCDEFI":
        put(ws, f"{col}9", "")
    put(ws, "G9", "=SUM(G4:G8)", font=BOLD)
    put(ws, "H9", "=SUM(H4:H8)", fmt="0.000%", font=BOLD)
    put(ws, "J9", "=SUM(J4:J8)", fmt=PCT, font=BOLD)
    ws["A11"] = "Line hit frequency % (winning combinations / total combinations)"
    ws["A11"].font = BOLD
    put(ws, "J11", "=G9/Inputs!B11", fmt="0.000%", font=BOLD)
    ws["A12"] = "Base RTP % (sum of symbol RTP)"
    ws["A12"].font = BOLD
    put(ws, "J12", "=J9", fmt=PCT, font=BOLD)
    widths(ws, {"A": 16, "B": 13, "C": 13, "D": 13, "E": 14, "F": 13, "G": 14, "H": 14, "I": 11, "J": 12})


def layer2_block(ws, top, pay_ref, inp, comb_formula):
    """Natural vs wild-assisted split + Supercharge E[M], starting with header at row `top`.

    pay_ref(s) -> pay cell ref; inp(col, row) -> reel/wheel cell ref; comb_formula(s) -> winning-combo formula.
    """
    h = top
    header(ws, h, ["Symbol", "Winning combinations", "Natural wins (S1*S2*S3)", "Wild-assisted (total - natural)",
                   "3OAK pay (x)", "RTP % natural / flat", "RTP % wild-assisted x E[M]", "Layer 2 RTP %",
                   "Layer 1 RTP %"])
    ws.row_dimensions[h].height = 45
    syms = CALC_SYMS + ["W"]
    rows = {}
    total_combos = inp("B", 11)
    tot = h + 1 + len(syms)
    em = tot + 3
    for i, s in enumerate(syms):
        r = h + 1 + i
        rows[s] = r
        ir = REEL_ROW[s]
        put(ws, f"A{r}", "W (W-W-W)" if s == "W" else s, font=BOLD)
        put(ws, f"B{r}", comb_formula(s))
        put(ws, f"C{r}", f"={inp('B', ir)}*{inp('C', ir)}*{inp('D', ir)}")
        put(ws, f"D{r}", f"=B{r}-C{r}")
        put(ws, f"E{r}", f"={pay_ref(s)}")
        put(ws, f"F{r}", f"=C{r}*E{r}/{total_combos}", fmt=PCT)
        if s == "W":
            put(ws, f"G{r}", f"=D{r}*E{r}/{total_combos}", fmt=PCT)  # D=0 for W-W-W; flat 50x, no E[M]
        else:
            put(ws, f"G{r}", f"=D{r}*E{r}*$B${em}/{total_combos}", fmt=PCT)
        put(ws, f"H{r}", f"=F{r}+G{r}", fmt=PCT)
        put(ws, f"I{r}", f"=B{r}*E{r}/{total_combos}", fmt=PCT)
    put(ws, f"A{tot}", "TOTAL", font=BOLD)
    for col in "BCD":
        put(ws, f"{col}{tot}", f"=SUM({col}{h + 1}:{col}{tot - 1})", font=BOLD)
    put(ws, f"E{tot}", "")
    for col in "FGHI":
        put(ws, f"{col}{tot}", f"=SUM({col}{h + 1}:{col}{tot - 1})", fmt=PCT, font=BOLD)
    ws[f"A{tot + 1}"] = "Supercharge expected multiplier"
    ws[f"A{tot + 1}"].font = BOLD
    put(ws, f"A{em}", "E[M] = sum(mult x weight) / sum(weight)")
    put(ws, f"B{em}", f"=SUMPRODUCT({inp('A', 23)}:A25,{inp('B', 23)}:B25)/{inp('B', 26)}",
        fmt="0.00", font=BOLD)
    put(ws, f"A{em + 1}", "Layer 1 base RTP %")
    put(ws, f"B{em + 1}", f"=I{tot}", fmt=PCT)
    put(ws, f"A{em + 2}", "Layer 2 total RTP %")
    put(ws, f"B{em + 2}", f"=H{tot}", fmt=PCT, font=BOLD)
    put(ws, f"A{em + 3}", "Extra RTP vs Layer 1 (percentage points)")
    put(ws, f"B{em + 3}", f"=(B{em + 2}-B{em + 1})*100", fmt="0.00", font=BOLD)
    return {"tot": tot, "em": em, "rtp": f"B{em + 2}", "extra": f"B{em + 3}", "base": f"B{em + 1}"}


def build_layer2(wb):
    ws = wb.create_sheet("Layer2")
    ws["A1"] = "Layer 2 - Supercharge multiplier on wild-assisted wins (W-W-W stays flat 50x)"
    ws["A1"].font = TITLE
    info = layer2_block(
        ws, 3,
        pay_ref=lambda s: f"Inputs!B{PAY_ROW[s]}",
        inp=lambda c, r: f"Inputs!{c}{r}",
        comb_formula=lambda s: f"=Layer1!G{L1_ROW[s]}",
    )
    widths(ws, {"A": 40, "B": 14, "C": 14, "D": 15, "E": 11, "F": 14, "G": 15, "H": 13, "I": 13})
    return info


def build_layer3(wb, l2):
    ws = wb.create_sheet("Layer3_Tuned")
    ws["A1"] = "Layer 3 - Tuned copy of Layer 2 (changed cell in yellow); target total RTP 95.00%-96.00%"
    ws["A1"].font = TITLE
    write_input_block(ws, linked=True, tuned={TUNE_SYM: TUNE_NEW})
    ws["A28"] = "Layer 1 + Layer 2 calculation on the tuned inputs above"
    ws["A28"].font = BOLD

    def comb(s):
        if s == "W":
            return "=B4*C4*D4"
        r = REEL_ROW[s]
        return f"=(B{r}+B$4)*(C{r}+C$4)*(D{r}+D$4)-B$4*C$4*D$4"

    info = layer2_block(ws, 29, pay_ref=lambda s: f"B{PAY_ROW[s]}",
                        inp=lambda c, r: f"{c}{r}", comb_formula=comb)
    em = info["em"]
    put(ws, f"A{em + 4}", "Total RTP within 95.00%-96.00%?", font=BOLD)
    put(ws, f"B{em + 4}", f'=IF(AND({info["rtp"]}>=0.95,{info["rtp"]}<=0.96),"PASS","FAIL")', font=BOLD)
    info["pass"] = f"B{em + 4}"

    c = em + 7
    ws[f"A{c - 1}"] = "Change log (old vs new)"
    ws[f"A{c - 1}"].font = BOLD
    header(ws, c, ["Changed item", "Old value", "New value", "Where"])
    pr = PAY_ROW[TUNE_SYM]
    put(ws, f"A{c + 1}", f"{TUNE_SYM} 3OAK pay (x bet)")
    put(ws, f"B{c + 1}", f"=Inputs!B{pr}")
    put(ws, f"C{c + 1}", f"=B{pr}", fill=YELLOW)
    put(ws, f"D{c + 1}", f"B{pr} (yellow)")
    put(ws, f"A{c + 2}", "Base (Layer 1) RTP %")
    put(ws, f"B{c + 2}", "=Layer1!J9", fmt=PCT)
    put(ws, f"C{c + 2}", f"={info['base']}", fmt=PCT, fill=YELLOW)
    put(ws, f"D{c + 2}", "result")
    put(ws, f"A{c + 3}", "Total RTP % (with Supercharge)")
    put(ws, f"B{c + 3}", f"=Layer2!{l2['rtp']}", fmt=PCT)
    put(ws, f"C{c + 3}", f"={info['rtp']}", fmt=PCT, fill=YELLOW)
    put(ws, f"D{c + 3}", "result")
    widths(ws, {"A": 40, "B": 14, "C": 15, "D": 17, "E": 11, "F": 14, "G": 15, "H": 13, "I": 13})
    return info


def build_answers(wb, l2, l3):
    ws = wb.create_sheet("Answers")
    ws["A1"] = "Neon Blitz - Written answers (numbers pulled live from the model by formula)"
    ws["A1"].font = TITLE
    pr = PAY_ROW[TUNE_SYM]
    trig_now = "Inputs!B9*Inputs!C9*Inputs!D9/Inputs!B11"
    trig_new = "(Inputs!B9+1)*(Inputs!C9+1)*(Inputs!D9+1)/Inputs!B11"
    factor = "(Inputs!B9+1)*(Inputs!C9+1)*(Inputs!D9+1)/(Inputs!B9*Inputs!C9*Inputs!D9)"

    qa = [
        ("(a) Current total RTP and what I changed", [
            "The current game (base reels plus the Supercharge multiplier, E[M] = ", ("f", f'TEXT(Layer2!B{l2["em"]},"0.0")'),
            ") has a total RTP of ", ("f", f'TEXT(Layer2!{l2["rtp"]},"0.00%")'),
            ", which is ", ("f", f'TEXT(Layer2!{l2["base"]},"0.00%")'), " base RTP plus ",
            ("f", f'TEXT(Layer2!{l2["extra"]},"0.00")'),
            " points from multiplied wild-assisted wins, far below the 95%-96% target. "
            f"I raised the {TUNE_SYM} three-of-a-kind pay from ", ("f", f"Inputs!B{pr}"), "x to ", ("f", f"Layer3_Tuned!B{pr}"),
            "x on Layer3_Tuned (reel counts unchanged), which lifts total RTP to ",
            ("f", f'TEXT(Layer3_Tuned!{l3["rtp"]},"0.00%")'), " (", ("f", f'Layer3_Tuned!{l3["pass"]}'),
            " for the 95.00%-96.00% band).",
        ]),
        ("(b) Volatility: Game A (2x often) vs Game B (500x rarely)", [
            "Game B is the more volatile game: at the same RTP almost all of its return comes from rare 500x hits, so most sessions "
            "lose steadily while a few win very large, giving high variance and long losing streaks. "
            "Game A pays small 2x wins often, so the balance moves in a narrow band and a bankroll lasts longer. "
            "Casual, entertainment-focused players with a small bankroll prefer Game A, while thrill-seekers and high rollers "
            "who accept big swings for a chance at a huge win prefer Game B.",
        ]),
        ("(c) Make STAR-STAR-STAR trigger more often without raising bonus RTP", [
            "Bonus RTP equals trigger probability times average bonus payout, so add STAR stops to the reels (for example from ",
            ("f", "Inputs!B9"), " to ", ("f", "Inputs!B9+1"), " per reel, taking the stop from CHR so each reel stays at ",
            ("f", "Inputs!B10"), " stops), which raises the trigger chance from ", ("f", f'TEXT({trig_now},"0.000%")'),
            " to ", ("f", f'TEXT({trig_new},"0.000%")'), " (", ("f", f'TEXT({factor},"0.00")'),
            "x as often). Then lower the average bonus payout by the same factor (smaller or fewer big bonus prizes) so "
            "frequency times payout stays constant and bonus RTP does not rise. "
            "Players see the bonus more often with smaller prizes; the CHR stops removed also trim base RTP slightly, so re-check the total.",
        ]),
    ]
    for i, (q, parts) in enumerate(qa):
        r = 3 + i
        a = ws.cell(row=r, column=1, value=q)
        a.font, a.alignment = BOLD, Alignment(wrap_text=True, vertical="top")
        b = ws.cell(row=r, column=2, value=text_formula(parts))
        b.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 120
    widths(ws, {"A": 34, "B": 120})


def find_soffice():
    for name in ("soffice", "soffice.exe", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def main():
    wb = Workbook()
    build_inputs(wb)
    build_layer1(wb)
    l2 = build_layer2(wb)
    l3 = build_layer3(wb, l2)
    build_answers(wb, l2, l3)

    os.makedirs(OUT_DIR, exist_ok=True)
    soffice = find_soffice()
    if not soffice:
        # Fallback when LibreOffice is unavailable: save, then embed cached results computed
        # by the pure-Python "formulas" engine. Excel also recalculates fully on open.
        from cache_values import embed_cached_values
        wb.calculation.fullCalcOnLoad = True
        wb.save(OUT_FILE)
        embed_cached_values(OUT_FILE)
        print("LibreOffice not found; wrote", OUT_FILE, "with cached values from the formulas engine")
        return
    with tempfile.TemporaryDirectory() as tmp:
        raw = os.path.join(tmp, "neon_blitz.xlsx")
        out = os.path.join(tmp, "recalc")
        os.makedirs(out)
        wb.save(raw)
        subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                        "--outdir", out, raw], check=True, timeout=300)
        shutil.copyfile(os.path.join(out, "neon_blitz.xlsx"), OUT_FILE)
    print("wrote", OUT_FILE)
    print("layer2 cells:", l2)
    print("layer3 cells:", l3)


if __name__ == "__main__":
    sys.exit(main())
