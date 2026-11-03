from pathlib import Path

from openpyxl import Workbook

root = Path(__file__).resolve().parent

src = Workbook()
ws = src.active
ws.title = "Claims"
ws.append(["Type", "Billed Charges", "Note"])
ws.append(["A", 100, "one"])
ws.append(["A", 250.5, "two"])
ws.append(["B", 999, "skip"])
ws.append(["A", 50, "three"])
src.save(root / "claims-source.xlsx")

tmpl = Workbook()
out = tmpl.active
out.title = "Summary"
out["A1"] = "Type A billed"
out["B1"] = "(filled)"
out["A2"] = "Tag"
out["B2"] = "$BILLED_A"
tmpl.save(root / "claims-template.xlsx")
print("wrote samples")
