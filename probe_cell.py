from formulas import ExcelModel
m = ExcelModel(); m.load("Neon_Blitz_Slot_Math.xlsx"); m.calculate()
c = m.cells
key = "'[Neon_Blitz_Slot_Math.xlsx]L1_BASEGAME'!H11"
cellobj = c.get(key)
print("type:", type(cellobj))
print("repr:", repr(cellobj))
print("str:", str(cellobj))
print("attrs:", [a for a in dir(cellobj) if not a.startswith("__")])
for a in ["value", "dtype", "value_type", "vt", "t"]:
    if hasattr(cellobj, a):
        print(a, "=", getattr(cellobj, a))
