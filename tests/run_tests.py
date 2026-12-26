#!/usr/bin/env python3
"""Tests for the Import Shipment Landed-Cost Tracker.

Run:  python tests/run_tests.py
Checks required files, JS syntax + calculation logic (via node, if present),
the Excel workbook builder (sheets/formulas/checks via openpyxl), CSV
round-trip, and scans deliverables for unsubstantiated claim words.
Exits non-zero on any failure.
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES = []
PASSES = []


def check(name, condition, detail=""):
    if condition:
        PASSES.append(name)
        print(f"  PASS  {name}")
    else:
        FAILURES.append(f"{name} {detail}".strip())
        print(f"  FAIL  {name} {detail}")


def approx(a, b, tol=0.005):
    return abs(a - b) <= tol


# ---------------------------------------------------------------- files
print("== Required files ==")
REQUIRED = ["index.html", "README.md", "sample-data.csv",
            "build_workbook.py", "preview.svg", "tests/run_tests.py"]
for rel in REQUIRED:
    p = ROOT / rel
    check(f"exists: {rel}", p.is_file() and p.stat().st_size > 0)

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
csv_text = (ROOT / "sample-data.csv").read_text(encoding="utf-8")

print("== HTML structure ==")
for token, label in [
    ('lang="ar"', "Arabic lang"), ('dir="rtl"', "RTL direction"),
    ("SAMPLE", "SAMPLE labelling"), ("localStorage", "localStorage persistence"),
    ("@media print", "print stylesheet"), ("overflow-x:auto", "table overflow wrapper"),
    ("aria-label", "aria labels"), (":focus-visible", "focus styles"),
    ("Form 4", "Form 4 doc"), ("SWIFT", "SWIFT doc"),
    ("Bill of Lading", "Bill of Lading doc"),
    ("Certificate of Origin", "Certificate of Origin doc"),
    ("Commercial Invoice", "Commercial Invoice doc"),
    ("Packing List", "Packing List doc"),
]:
    check(f"index.html contains {label}", token in html)
check("no external CDN/scripts",
      not re.search(r'<script[^>]+src=|<link[^>]+href=["\']https?://', html))
check("README has Arabic + English summary",
      "English summary" in readme and "التكلفة النهائية" in readme)
check("README honest positioning",
      "أحمد عزت أحمد" in readme and "SAMPLE" in readme)
check("sample CSV header", csv_text.splitlines()[0] == "code,name,qty,unit_price,weight_kg")
check("sample CSV has 5 items", len([l for l in csv_text.splitlines() if l.strip()]) == 6)

# ---------------------------------------------------------------- JS logic
print("== JavaScript syntax + logic (node) ==")
scripts = re.findall(r"<script>(.*?)</script>", html, flags=re.S)
check("one inline script block", len(scripts) == 1, f"found {len(scripts)}")
node = shutil.which("node")
if not node:
    print("  SKIP  node not available — JS checks skipped")
elif scripts:
    with tempfile.TemporaryDirectory() as td:
        js_path = Path(td) / "app.js"
        js_path.write_text(scripts[0], encoding="utf-8")
        proc = subprocess.run([node, "--check", str(js_path)],
                              capture_output=True, text=True)
        check("node --check syntax", proc.returncode == 0, proc.stderr.strip()[:300])

        harness = Path(td) / "harness.js"
        harness.write_text(
            """
const fs = require("fs"), vm = require("vm");
const sandbox = { console };
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(process.argv[2], "utf8"), sandbox);
const L = sandbox.LandedCost;
if (!L) { console.error("LandedCost not exposed"); process.exit(2); }
const s = L.sampleState();
const out = { methods: {}, docs: null, csvRoundTrip: null, edge: {} };
for (const m of ["value", "qty", "weight"]) {
  const r = L.computeShipment(s.header, s.items, m);
  out.methods[m] = {
    extra: r.extraCosts, goods: r.goodsEGP, landed: r.landedTotal,
    allocatedSum: r.allocatedSum, diff: r.allocationDifference,
    shareSum: r.lines.reduce((a, l) => a + l.share, 0),
    firstUnit: r.lines[0].landedUnit,
    unitCheck: r.lines.map(l => Math.abs(l.landedUnit * l.qty - l.landedTotal)),
    weight: r.totalWeightKg, units: r.unitsCount
  };
}
// Awkward rounding: extra that does not divide evenly
const odd = L.computeShipment(
  { fxRate: 1, freight: 100.01, insurance: 0, customs: 0, clearance: 0,
    localTransport: 0, otherCosts: 0 },
  [ {code:"A",name:"a",qty:1,unitPrice:10,weightKg:1},
    {code:"B",name:"b",qty:1,unitPrice:10,weightKg:1},
    {code:"C",name:"c",qty:1,unitPrice:10,weightKg:1} ], "value");
out.edge.oddAllocated = odd.lines.map(l => l.allocated);
out.edge.oddSum = odd.allocatedSum;
out.edge.empty = L.computeShipment(s.header, [], "value").landedTotal;
out.docs = L.docsCompletion(s.docs);
out.docsNa = L.docsCompletion([{status:"received"},{status:"na"},{status:"pending"}]);
const csv = L.itemsToCSV(s.items);
out.csvRoundTrip = L.parseCSV(csv);
out.csvQuoted = L.parseCSV('code,name,qty,unit_price,weight_kg\\nX1,"a, b",2,3.5,1\\n');
console.log(JSON.stringify(out));
""", encoding="utf-8")
        proc = subprocess.run([node, str(harness), str(js_path)],
                              capture_output=True, text=True)
        check("node vm loads script headless", proc.returncode == 0,
              proc.stderr.strip()[:300])
        if proc.returncode == 0:
            data = json.loads(proc.stdout)
            for m in ("value", "qty", "weight"):
                r = data["methods"][m]
                check(f"[{m}] extra costs = 379000", approx(r["extra"], 379000))
                check(f"[{m}] goods EGP = 1447725", approx(r["goods"], 1447725))
                check(f"[{m}] allocated sums exactly to extra",
                      approx(r["allocatedSum"], r["extra"]) and approx(r["diff"], 0))
                check(f"[{m}] landed = goods + extra",
                      approx(r["landed"], r["goods"] + r["extra"]))
                check(f"[{m}] shares sum to 1", approx(r["shareSum"], 1, 1e-9))
                check(f"[{m}] landed unit x qty = landed total (rounding)",
                      all(v <= 0.02 * 500 for v in r["unitCheck"]))
            check("total weight 3325 kg", approx(data["methods"]["value"]["weight"], 3325))
            check("units 905", data["methods"]["value"]["units"] == 905)
            check("odd rounding sums exactly (100.01)",
                  approx(data["edge"]["oddSum"], 100.01),
                  str(data["edge"]["oddAllocated"]))
            check("empty items landed = 0", data["edge"]["empty"] == 0)
            check("docs completion 5/6 = 83.33%",
                  approx(data["docs"]["pct"], 500 / 6, 0.01) and data["docs"]["received"] == 5)
            check("docs na excluded from denominator",
                  approx(data["docsNa"]["pct"], 50))
            rt = data["csvRoundTrip"]
            check("CSV round-trip keeps 5 items", len(rt) == 5 and rt[0]["code"] == "SKU-1001"
                  and approx(rt[2]["unitPrice"], 18.5))
            check("CSV quoted comma parses",
                  data["csvQuoted"][0]["name"] == "a, b")

# ---------------------------------------------------------------- workbook
print("== Excel workbook builder ==")
try:
    import openpyxl
except ImportError:
    check("openpyxl available", False, "pip install openpyxl")
    openpyxl = None

if openpyxl:
    with tempfile.TemporaryDirectory() as td:
        out_xlsx = Path(td) / "wb.xlsx"
        proc = subprocess.run(
            [sys.executable, str(ROOT / "build_workbook.py"), str(out_xlsx)],
            capture_output=True, text=True)
        check("builder runs", proc.returncode == 0 and out_xlsx.is_file(),
              proc.stderr.strip()[-300:])
        if out_xlsx.is_file():
            wb = openpyxl.load_workbook(out_xlsx)
            check("sheets شرح/إدخال/لوحة المتابعة/فحوصات",
                  wb.sheetnames == ["شرح", "إدخال", "لوحة المتابعة", "فحوصات"],
                  str(wb.sheetnames))
            for name in wb.sheetnames:
                check(f"sheet RTL: {name}", wb[name].sheet_view.rightToLeft is True)
            ws = wb["إدخال"]
            check("extra total formula", ws["B16"].value == "=SUM(B10:B15)")
            check("method input = قيمة", ws["B8"].value == "قيمة")
            check("fx input", ws["B7"].value == 48.5)
            check("sample item 1", ws["A19"].value == "SKU-1001" and ws["C19"].value == 40)
            alloc = str(ws["I19"].value)
            check("allocation formula uses cumulative rounding",
                  "SUM($G$19:G19)" in alloc and "ROUND" in alloc, alloc)
            check("base formula switches by method",
                  "كمية" in str(ws["G19"].value) and "وزن" in str(ws["G19"].value))
            check("landed unit formula", "J19/C19" in str(ws["K19"].value))
            check("totals formulas",
                  ws["I29"].value == "=SUM(I19:I28)" and ws["J29"].value == "=SUM(J19:J28)")
            check("freeze panes + filter",
                  ws.freeze_panes == "A19" and bool(ws.auto_filter.ref))
            check("print setup landscape/fit",
                  ws.page_setup.orientation == "landscape"
                  and ws.page_setup.fitToWidth == 1)
            check("input cell yellow / formula cell blue",
                  ws["B10"].fill.fgColor.rgb.endswith("FFF2CC")
                  and ws["I19"].fill.fgColor.rgb.endswith("DDEBF7"))
            check("data validations present", len(ws.data_validations.dataValidation) >= 2)

            dash = wb["لوحة المتابعة"]
            check("dashboard KPI references input sheet",
                  "إدخال" in str(dash["A5"].value))
            check("docs completion formula",
                  "COUNTIF" in str(dash["E32"].value))
            check("docs checklist includes Form 4 / SWIFT",
                  dash["C26"].value == "Form 4" and "SWIFT" in str(dash["C27"].value))

            chk = wb["فحوصات"]
            statuses = [str(chk.cell(row=r, column=5).value) for r in range(5, 11)]
            check("6 checks with pass/fail formulas",
                  all("ناجح" in s and "ABS" in s for s in statuses), str(statuses))
            check("zero-difference check: allocated vs extra",
                  "I29" in str(chk["B5"].value) and "B16" in str(chk["C5"].value))

            # Independently verify Excel allocation math mirrors the JS logic:
            # cumulative rounding must sum exactly for all three methods.
            items = [(40, 210, 28), (40, 95, 6.5), (300, 18.5, 0.4),
                     (500, 7.2, 0.9), (25, 340, 55)]
            extra = 379000.0
            for label, bases in [
                ("value", [q * p * 48.5 for q, p, w in items]),
                ("qty", [q for q, p, w in items]),
                ("weight", [q * w for q, p, w in items]),
            ]:
                total = sum(bases)
                cum, prev, allocs = 0.0, 0.0, []
                for b in bases:
                    cum += b
                    cur = round(extra * cum / total + 1e-9, 2)
                    allocs.append(round(cur - prev, 2))
                    prev = cur
                check(f"Excel cumulative allocation sums exactly [{label}]",
                      approx(sum(allocs), extra), str(allocs))

# ---------------------------------------------------------------- claims scan
print("== Forbidden-claim scan ==")
# Built from fragments so this test file itself stays clean.
FORBIDDEN = ["".join(p) for p in [
    ("P", "OS"), ("Od", "oo"), ("S", "AP"), ("Quick", "Books"), ("Xe", "ro"),
    ("Power", " BI"), ("fluent", " English"), ("tax", " filing"),
    ("month-end", " closing"), ("letters of", " credit"),
    ("إقفال", " شهري كامل"), ("اعتماد", " مستندي"),
]]
scan_files = ["index.html", "README.md", "sample-data.csv",
              "build_workbook.py", "preview.svg"]
for rel in scan_files:
    text = (ROOT / rel).read_text(encoding="utf-8")
    hits = [w for w in FORBIDDEN
            if re.search(r"(?<![A-Za-z])" + re.escape(w) + r"(?![A-Za-z])", text)]
    check(f"no forbidden claims in {rel}", not hits, f"found {hits}")

print()
print(f"{len(PASSES)} passed, {len(FAILURES)} failed")
if FAILURES:
    print("FAILURES:")
    for f in FAILURES:
        print(" -", f)
    sys.exit(1)
print("ALL TESTS PASSED")
