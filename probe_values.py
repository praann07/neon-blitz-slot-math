from formulas import ExcelModel
m = ExcelModel(); m.load("Neon_Blitz_Slot_Math.xlsx"); m.calculate()
c = m.cells
def get(sheet, cell):
    key = "'[Neon_Blitz_Slot_Math.xlsx]%s'!%s" % (sheet.upper(), cell)
    cellobj = c.get(key)
    if cellobj is None:
        return None
    return getattr(cellobj, "value", None)
for k in [("L1_BaseGame","H11"),("L1_BaseGame","I11"),("L1_BaseGame","K11"),
          ("L2_Supercharge","B12"),("L2_Supercharge","B15"),("L3_Tuned","B23"),
          ("Inputs","B7")]:
    print(k, "->", get(*k))
