from formulas import ExcelModel, EMPTY
m = ExcelModel(); m.load("Neon_Blitz_Slot_Math.xlsx"); m.calculate()
c = m.cells
key = "'[Neon_Blitz_Slot_Math.xlsx]INPUTS'!B7"
cellobj = c.get(key)
v = cellobj.value
print("value is EMPTY:", v is EMPTY)
print("repr value:", repr(v))
print("type value:", type(v))
# try inputs B6
key2 = "'[Neon_Blitz_Slot_Math.xlsx]INPUTS'!B6"
c2 = c.get(key2)
print("B6 value:", repr(getattr(c2, 'value', None)))
