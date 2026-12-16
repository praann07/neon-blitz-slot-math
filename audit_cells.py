import openpyxl
wb = openpyxl.load_workbook(r"C:\Users\Som Praneeth\neon-blitz-slot-math\Neon_Blitz_Slot_Math.xlsx")
out = []
for ws_name in wb.sheetnames:
    ws = wb[ws_name]
    out.append(f"\n===== {ws_name} =====")
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                v = str(c.value).replace("\u2192","->").replace("\u00d7","x").replace("\u00b7",".")
                display = v[:110] + ("..." if len(v) > 110 else "")
                out.append(f"  {c.coordinate}: {display}")
with open(r"C:\Users\Som Praneeth\neon-blitz-slot-math\audit_cells_out.txt","w",encoding="utf-8") as f:
    f.write("\n".join(out))
print("DONE", len(out), "lines")
