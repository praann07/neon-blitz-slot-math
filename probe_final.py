from formulas import ExcelModel
m = ExcelModel(); m.load("Neon_Blitz_Slot_Math.xlsx"); m.calculate()
c = m.cells
def get(sheet, cell):
    key = "'[Neon_Blitz_Slot_Math.xlsx]%s'!%s" % (sheet.upper(), cell)
    obj = c.get(key)
    return getattr(obj, "value", None) if obj else None
print("Inputs!B25 (base BEL):", get("Inputs","B25"))
print("L3_Tuned!J7 (tuned BEL):", get("L3_Tuned","J7"), "(should be 6)")
print("L3_Tuned!B23 (tuned total RTP):", get("L3_Tuned","B23"), "(should be 95.4)")
print("L3_Tuned!B29 (within band?):", get("L3_Tuned","B29"))
print("L2_Supercharge!B15 (L2 total RTP):", get("L2_Supercharge","B15"), "(should be 85.49)")
print("L1_BaseGame!H11 (winning combos):", get("L1_BaseGame","H11"), "(should be 850)")
print("L1_BaseGame!K11 (L1 RTP %):", get("L1_BaseGame","K11"), "(should be 45.25)")
