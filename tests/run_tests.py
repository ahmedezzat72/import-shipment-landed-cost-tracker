#!/usr/bin/env python3
"""Tests for Import Shipment Landed Cost Tracker v5.

Run: python tests/run_tests.py
Checks files, JS logic via node, workbook structure and formulas, CSV,
forbidden claims, and LibreOffice recalculation when available.
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES, PASSES = [], []

def check(name, condition, detail=""):
    if condition:
        PASSES.append(name); print(f"  PASS  {name}")
    else:
        FAILURES.append(f"{name} {detail}".strip()); print(f"  FAIL  {name} {detail}")

def approx(a, b, tol=0.005):
    return abs(a - b) <= tol

print("== Required files ==")
for rel in ["index.html", "README.md", "sample-data.csv", "build_workbook.py",
            "preview.svg", "tests/run_tests.py",
            "import-shipment-landed-cost-tracker.xlsx"]:
    p = ROOT / rel
    check(f"exists: {rel}", p.is_file() and p.stat().st_size > 0)

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
builder = (ROOT / "build_workbook.py").read_text(encoding="utf-8")
csv_text = (ROOT / "sample-data.csv").read_text(encoding="utf-8")

print("== HTML v5 structure ==")
for token, label in [
    ('lang="ar"', "Arabic lang"), ('dir="rtl"', "RTL"),
    ("الإصدار 5", "version 5 header"), ("01/01/2027", "version date DMY"), ("أرضيات المحطة", "terminal storage"), ("فاتورة الخط", "carrier invoice check"), ("آخر يوم سماح", "last free day"), ("المتوقع مقابل الفعلي", "estimate variance plain"), ("رسوم تأخير الحاوية", "demurrage plain"), ("هامش الربح الذي تريده", "target margin plain"),
    ("يوم/شهر/سنة", "dates DMY note"), ("مدة التأخير", "doc aging plain"), ("فرق التكلفة بند بند", "component variance"),
    ("في صالحك", "favorable"), ("لا نسب جمركية أو ضريبية جاهزة", "no invented rates"),
    ("SAMPLE", "SAMPLE labelling"), ("localStorage", "localStorage"),
    ("import-shipment-landed-cost-tracker-v1", "v1 migration key"),
    ("import-shipment-landed-cost-tracker-v5", "v5 storage key"), ("import-shipment-landed-cost-tracker-v4", "v4 migration key"), ("import-shipment-landed-cost-tracker-v3", "v3 migration key"), ("import-shipment-landed-cost-tracker-v2", "v2 migration key"),
    ("مسح", "wipe typing word"), ("@media print", "print styles"),
    ("prefers-reduced-motion", "reduced motion"),
    (":focus-visible", "focus visible"), ("tabular-nums", "tabular nums"),
    ("min-height:44px", "44px touch targets"),
    ("Form 4", "Form 4"), ("SWIFT", "SWIFT"), ("Bill of Lading", "BL"),
    ("Certificate of Origin", "COO"), ("Commercial Invoice", "invoice doc"),
    ("Packing List", "packing doc"),
    ("تأثير تغير سعر الصرف", "FX plain"), ("الاستلام الجزئي", "partial receipts"),
    ("أقساط المورد", "payment schedule"), ("مدة التأخير", "aging plain"), ("إضافة مستند", "add doc"),
    ("تصفية المستندات", "doc filter"), ("تاريخ الاستلام", "received date"), ("تاريخ الدفع", "paid date"),
    ("لا ترسل ولا تقدم", "ETA no submission disclaimer"),
    ("ولا تقدم استشارة ضريبية", "ETA no advice disclaimer"),
    ("قفل شهر الشحنة", "month lock"), ("سجل الأحداث", "audit log"),
    ("دليل الاستخدام", "Arabic guide"),
    ("بالحجم", "volume basis"), ("تصدير تقرير Excel", "Excel export"),
    ("نسخة JSON", "JSON backup"),
]:
    check(f"index contains {label}", token in html)
check("no external scripts or CDN",
      not re.search(r'<script[^>]+src=|<link[^>]+href=["\']https?://', html))
check("no http references at all", "http://" not in html and "https://" not in html)
small = re.findall(r"font-size:(\.\d+rem|\d+px)", html)
def px(v):
    return float(v[:-3]) * 16 if v.endswith("rem") else float(v[:-2])
check("all CSS font sizes at least 13px", all(px(v) >= 13 for v in small), str(small))
check("README v5 date DMY and disclaimer",
      "01/01/2027" in readme and "لا ترسل ولا تقدم" in readme and "English summary" in readme
      and "يوم/شهر/سنة" in readme)
check("builder v5 date DMY, Home first, guide last wording",
      "01/01/2027" in builder and "dd/mm/yyyy" in builder and "الرئيسية" in builder
      and "العودة إلى الرئيسية" in builder)
check("no unclear old wording in html builder readme",
      all(w not in html + builder + readme for w in
          ["حساسية سعر الصرف", "اعمار المتبقي", "نصيب ما بيع", "تجهيز الفاتورة"]))
check("no shadda in html readme builder",
      "\u0651" not in html and "\u0651" not in readme and "\u0651" not in builder)
check("sample CSV header",
      csv_text.splitlines()[0] == "code,name,qty,unitPrice,weightKg,volumeCbm,receivedQty,soldQty,hsCode,sellPriceEGP")
check("sample CSV 5 items", len([l for l in csv_text.splitlines() if l.strip()]) == 6)

print("== JavaScript logic via node ==")
scripts = re.findall(r"<script>(.*?)</script>", html, flags=re.S)
check("two script blocks, logic and UI", len(scripts) == 2, f"found {len(scripts)}")
node = shutil.which("node")
if not node:
    check("node available", False, "node is required for JS logic tests")
else:
    with tempfile.TemporaryDirectory() as td:
        paths = []
        for i, s in enumerate(scripts):
            p = Path(td) / f"s{i}.js"; p.write_text(s, encoding="utf-8"); paths.append(p)
            proc = subprocess.run([node, "--check", str(p)], capture_output=True, text=True)
            check(f"node syntax script {i}", proc.returncode == 0, proc.stderr.strip()[:300])
        harness = Path(td) / "harness.js"
        harness.write_text(r"""
const L = require(process.argv[2]);
const out = {};
const empty = L.emptyState();
out.empty = {items: empty.items.length, payments: empty.payments.length,
  docs: empty.docs.length, docsPending: empty.docs.every(d => d.status === "pending"),
  version: empty.version};
const s = L.sampleState();
out.methods = {};
for (const m of L.METHODS) {
  const r = L.computeShipment(s.header, s.items, m);
  out.methods[m] = {extra:r.extraCosts, goods:r.goodsEGP, goodsFC:r.goodsFC,
    landed:r.landedTotal, allocated:r.allocatedSum, diff:r.allocationDifference,
    shareSum:r.lines.reduce((a,l)=>a+l.share,0), units:r.unitsCount,
    received:r.receivedUnits, remaining:r.remainingUnits,
    remainingLanded:r.remainingLanded, weight:r.totalWeightKg, volume:r.totalVolumeCbm};
}
out.docs = L.docsCompletion(s.docs, "2026-12-27");
out.docsNa = L.docsCompletion([{key:"form4",status:"received"},{key:"swift",status:"na"},
  {key:"bl",status:"pending",dueDate:"2026-12-01"}], "2026-12-27");
out.pay = L.paymentSummary(s.payments, "2026-12-27", 48.5);
out.fx = L.fxSensitivity(s.header, s.items, "value", 5);
out.eta = L.etaSummary(s.eta);
// migration preserves v1 and fills new fields
const v1 = {header:{reference:"OLD-1",supplier:"Old",currency:"USD",fxRate:50,freight:100},
  method:"weight", items:[{code:"A1",name:"a",qty:2,unitPrice:10,weightKg:3}],
  docs:[{key:"form4",status:"received"},{key:"coo",status:"pending"}]};
const mig = L.migrateState(v1);
out.mig = {ref:mig.header.reference, method:mig.method, items:mig.items.length,
  received:mig.items[0].receivedQty, volume:mig.items[0].volumeCbm,
  docs:mig.docs.length, form4:mig.docs[0].status, payments:mig.payments.length};
// validation
out.valItemBad = L.validateItem({code:"",name:"",qty:0,unitPrice:-1,weightKg:0,volumeCbm:0,receivedQty:5}, []);
out.valItemDup = L.validateItem({code:"A",name:"a",qty:1,unitPrice:1,weightKg:0,volumeCbm:0,receivedQty:2}, ["A"]);
out.valPayBad = L.validatePayment({label:"",term:"advance",amountFC:10,paidFC:20,dueDate:"bad"});
out.valEtaBad = L.validateEta({invoiceStatus:"uploaded",reference:"",vatStatus:"prepared"});
// backup round trip and rejection
const backup = L.makeBackup(s);
const restored = L.restoreBackup(JSON.parse(JSON.stringify(backup)));
out.backup = {app:backup.app, items:restored.items.length, payments:restored.payments.length};
out.backupErrors = [];
for (const bad of [{app:"other",state:s},
    {app:L.APP_ID,state:Object.assign({},s,{items:[s.items[0],s.items[0]]})},
    {app:L.APP_ID,state:Object.assign({},s,{payments:[s.payments[0],s.payments[0]]})},
    {app:L.APP_ID,state:Object.assign({},s,{docs:[{key:"nope",status:"pending"}]})}]) {
  try { L.restoreBackup(JSON.parse(JSON.stringify(bad))); out.backupErrors.push("accepted"); }
  catch(e) { out.backupErrors.push(e.message); }
}
// import items Arabic headers with a bad row and duplicate
const arRows = [["كود الصنف","اسم الصنف","الكمية","سعر الوحدة","وزن الوحدة","حجم الوحدة","المستلم"],
  ["X1","صنف اول","2","10","1","0.1","1"],
  ["X2","صنف ثان","ليس رقما","10","1","0.1","0"],
  ["X1","مكرر","1","5","1","0.1","0"],
  ["X3","مستلم زائد","1","5","1","0.1","9"]];
out.importAr = L.importPreview(arRows, "items", []);
const enRows = [["code","name","qty","unitPrice","weightKg","volumeCbm","receivedQty"],
  ["Y1","item","3","2.5","0.5","0.02","3"]];
out.importEn = L.importPreview(enRows, "items", []);
out.importDocs = L.importPreview([["المستند","الحالة","المسؤول","الاستحقاق","المرجع"],
  ["شهادة المنشأ","مستلم","احمد","2026-12-28","R1"],
  ["مستند وهمي","منتظر","","",""],
  ["Form 4","حالة وهمية","","",""]], "docs", s.docs);
out.importPay = L.importPreview([["بيان الدفعة","شرط الدفع","المبلغ بالعملة","الاستحقاق","المدفوع بالعملة"],
  ["دفعة اولى","مقدم","1000","2027-01-01","250"],
  ["دفعة خاطئة","عند الوصول","100","2027-01-02","500"]], "payments", []);
try { L.importPreview([["foo","bar"],["1","2"]], "items", []); out.importMissing = "accepted"; }
catch(e) { out.importMissing = e.message; }
// csv round trip and sample csv shape
out.csvRoundTrip = L.parseCSV(L.itemsToCSV(s.items));
// lock and unlock
const st = L.sampleState();
out.lock1 = L.lockMonth(st, "2026-12");
out.guard = L.guardEditable(st);
out.unlockNoReason = L.unlockMonth(st, "2026-12", "");
out.unlockReason = L.unlockMonth(st, "2026-12", "تصحيح موثق");
out.auditActions = st.auditLog.map(e => e.action);
// excel xml local export
const xml = L.buildExcelXml([{name:"ملخص",headers:["البند","القيمة"],
  rows:[["الاجمالي",1826725]],totalRow:0}], "29/12/2026");
out.xml = {hasWorkbook: xml.includes("<Workbook"), hasNumber: xml.includes('ss:Type="Number"'),
  rtl: xml.includes("DisplayRightToLeft"), version: xml.includes("29/12/2026")};
// odd rounding exactness in every basis
out.odd = {};
for (const m of L.METHODS) {
  const r = L.computeShipment({fxRate:1,freight:100.01},
    [{code:"A",name:"a",qty:1,unitPrice:10,weightKg:1,volumeCbm:1,receivedQty:0},
     {code:"B",name:"b",qty:1,unitPrice:10,weightKg:1,volumeCbm:1,receivedQty:0},
     {code:"C",name:"c",qty:1,unitPrice:10,weightKg:1,volumeCbm:1,receivedQty:0}], m);
  out.odd[m] = r.allocatedSum;
}
out.compare = L.allocationComparison(s.header, s.items);
out.stage = {stage:s.header.stage, incoterm:s.header.incoterm, acid:s.header.acidRef,
  delay:L.stageDelayDays(s.header, "2026-12-27"),
  late:L.stageDelayDays({expectedArrival:"2026-12-20"}, "2026-12-27"),
  margin:L.computeShipment(s.header, s.items, "value").lines[0].marginPct,
  hs:s.items[0].hsCode};
out.v3 = {ev:L.estimateVariance(s.header, s.items, "value"),
  dm:L.demurrageSummary({actualArrival:"2026-12-20", freeDays:7, demurragePerDayEGP:4500, demurrageEndDate:"2026-12-30"}, "2026-12-28"),
  dmFree:L.demurrageSummary({actualArrival:"2026-12-25", freeDays:7, demurragePerDayEGP:4500}, "2026-12-28"),
  ma:L.marginAlerts(s.header, s.items, "value"),
  soldBad:L.validateItem({code:"X",name:"x",qty:10,unitPrice:1,weightKg:1,volumeCbm:1,receivedQty:5,soldQty:6}, [])};

// v4: doc aging buckets, filter, custom doc, component variance, schedule, dates, round trip
const agingDocs = [
  {key:"form4",status:"pending",expectedDate:"2026-12-25"},
  {key:"swift",status:"pending",expectedDate:"2026-12-10"},
  {key:"bl",status:"pending",expectedDate:"2026-11-01"},
  {key:"coo",status:"pending",expectedDate:"2027-01-03"},
  {key:"custom-9",labelAr:"مستند خاص",status:"received",expectedDate:"2026-12-01",receivedDate:"2026-12-20"},
  {key:"invoice",status:"na",expectedDate:"2026-01-01"}];
out.v4 = {};
out.v4.aging = L.docsAging(agingDocs, "2026-12-29");
out.v4.filterOverdue = L.filterDocLines(out.v4.aging.lines, "overdue").length;
out.v4.filterBucket = L.filterDocLines(out.v4.aging.lines, "d31plus").map(x=>x.key);
out.v4.cv = L.costVariance(s.header, s.items, "value");
out.v4.cvLegacy = L.costVariance({fxRate:10,freight:100,estimatedExtraEGP:80},
  [{code:"A",name:"a",qty:1,unitPrice:10}], "value");
const multiPay = s.payments.concat([{label:"قسط يورو",term:"other",currency:"EUR",
  amountFC:500,dueDate:"2027-02-01",paidFC:100,paidDate:"2027-01-20"}]);
out.v4.sched = L.paymentSchedule(multiPay, "2026-12-29", 48.5, "USD");
out.v4.dates = {fmt:L.fmtDateDMY("2026-12-29"), parse:L.parseImportDate("29/12/2026"),
  parseShort:L.parseImportDate("5/1/2027"), serial:L.parseImportDate("46385"),
  bad:L.parseImportDate("31/02/2026")};
out.v4.migV3 = L.migrateState({version:3,docs:[{key:"coo",status:"pending",dueDate:"2026-12-20"}],
  payments:[{label:"old",amountFC:10,dueDate:"2026-12-01",paidFC:0}]});
out.v4.migV4Empty = L.migrateState({version:4,docs:[],items:[],payments:[]});
const rtState = L.sampleState();
rtState.docs.push(L.normalizeDoc({key:"custom-123",labelAr:"شهادة فحص خاصة (SAMPLE)",
  status:"pending",owner:"المخلص (SAMPLE)",expectedDate:"2026-12-05"}));
rtState.payments.push(L.normalizePayment({label:"قسط يورو (SAMPLE)",term:"other",currency:"EUR",
  amountFC:500,dueDate:"2027-02-01",paidFC:100,paidDate:"2027-01-20"}));
const rtSheets = L.buildExportSheets(rtState, "2026-12-29");
const rtXml = L.buildExcelXml(rtSheets, L.fmtDateDMY("2026-12-29"));
out.v4.rt = {sheetNames:rtSheets.map(x=>x.name), isoDate:/20\d\d-\d\d-\d\d/.test(rtXml),
  dmy:rtXml.includes("20/12/2026") && rtXml.includes("01/02/2027")};
for (const [sheet,entity] of [["الأصناف","items"],["المستندات ومدة التأخير","docs"],["جدول أقساط المورد","payments"]]) {
  const rows = L.rowsFromExcelXml(rtXml, sheet);
  const prev = L.importPreview(rows.slice(2), entity, []);
  out.v4.rt[entity] = {rows:rows.length, accepted:prev.accepted.length, rejected:prev.rejected,
    data:prev.accepted};
}
const rtItems = L.computeShipment(rtState.header, out.v4.rt.items.data, "value");
out.v4.rt.itemsTotals = {goods:rtItems.goodsEGP, landed:rtItems.landedTotal,
  units:rtItems.unitsCount, sold:rtItems.soldUnits, received:rtItems.receivedUnits};
out.v4.rt.payGroups = L.paymentSchedule(out.v4.rt.payments.data, "2026-12-29", 48.5, "USD").byCurrency;
out.v4.rt.docAging = L.docsAging(out.v4.rt.docs.data, "2026-12-29");

out.v5 = {};
out.v5.sampleDm = L.demurrageSummary(s.header, "2027-01-06");
out.v5.tiered = L.demurrageSummary({actualArrival:"2026-12-20", freeDays:5, demurragePerDayEGP:100,
  demurrageTier1Days:3, demurrageTier2PerDayEGP:200, storageFreeDays:7, storagePerDayEGP:50,
  containerCount:2, carrierInvoiceEGP:9999, carrierCreditEGP:99, disputeStatus:"disputed"},
  "2026-12-31");
out.v5.open = L.demurrageSummary({actualArrival:"2026-12-20", freeDays:5, demurragePerDayEGP:100,
  storageFreeDays:5, storagePerDayEGP:10}, "2026-12-24");
out.v5.legacy = L.demurrageSummary({actualArrival:"2026-12-20", freeDays:7, demurragePerDayEGP:4500,
  demurrageEndDate:"2026-12-30"}, "2026-12-28");
out.v5.migV4 = L.migrateState({version:4, header:{reference:"OLD4", freeDays:7, demurragePerDayEGP:4500},
  items:[], docs:[], payments:[]});
out.v5.badHeader = L.validateHeader({currency:"USD", fxRate:1, containerCount:0,
  disputeStatus:"nope", carrierInvoiceEGP:100, carrierCreditEGP:200, disputeDueDate:"bad"});
out.v5.exportDm = L.buildExportSheets(s, "2027-01-06")
  .filter(x=>x.name==="المتوقع والفعلي ورسوم التأخير")[0].rows;
console.log(JSON.stringify(out));
""", encoding="utf-8")
        proc = subprocess.run([node, str(harness), str(paths[0])],
                              capture_output=True, text=True)
        check("node harness runs", proc.returncode == 0, proc.stderr.strip()[:400])
        if proc.returncode == 0:
            d = json.loads(proc.stdout)
            check("empty start, version 5, six pending docs",
                  d["empty"] == {"items": 0, "payments": 0, "docs": 6,
                                 "docsPending": True, "version": 5}, str(d["empty"]))
            for m in ("value", "qty", "weight", "volume"):
                r = d["methods"][m]
                check(f"[{m}] SAMPLE goods 1447725 extra 379000 landed 1826725",
                      approx(r["goods"], 1447725) and approx(r["extra"], 379000)
                      and approx(r["landed"], 1826725) and approx(r["goodsFC"], 29850))
                check(f"[{m}] allocation zero diff and shares sum 1",
                      approx(r["diff"], 0) and approx(r["allocated"], 379000)
                      and approx(r["shareSum"], 1, 1e-9))
                check(f"[{m}] receipts 790 received 115 remaining of 905",
                      r["units"] == 905 and r["received"] == 790 and r["remaining"] == 115)
                check(f"[{m}] odd rounding sums to 100.01", approx(d["odd"][m], 100.01))
            check("weight 3325 and volume 33.35",
                  approx(d["methods"]["value"]["weight"], 3325)
                  and approx(d["methods"]["value"]["volume"], 33.35, 0.001))
            check("remaining landed value basis 206233.60",
                  approx(d["methods"]["value"]["remainingLanded"], 206233.60))
            check("docs 5 of 6, one overdue coo",
                  approx(d["docs"]["pct"], 500 / 6, 0.01) and d["docs"]["overdue"] == 1
                  and d["docs"]["overdueKeys"] == ["coo"])
            check("docs na excluded and overdue counted",
                  approx(d["docsNa"]["pct"], 50) and d["docsNa"]["overdue"] == 1)
            pay = d["pay"]
            check("payments total 29850 paid 18955 remaining 10895",
                  approx(pay["totalFC"], 29850) and approx(pay["paidFC"], 18955)
                  and approx(pay["remainingFC"], 10895)
                  and approx(pay["remainingEGP"], 528407.50))
            check("payment aging buckets",
                  approx(pay["buckets"]["notDue"], 5970)
                  and approx(pay["buckets"]["d1_30"], 4925)
                  and approx(pay["overdueFC"], 4925) and pay["overdueCount"] == 1)
            check("fx sensitivity plus and minus 5 percent",
                  approx(d["fx"]["down"]["landedTotal"], 1754338.75)
                  and approx(d["fx"]["base"]["landedTotal"], 1826725)
                  and approx(d["fx"]["up"]["landedTotal"], 1899111.25)
                  and approx(d["fx"]["up"]["diffFromBase"], 72386.25))
            check("eta readiness sample 100 with disclaimer",
                  approx(d["eta"]["pct"], 100) and "لا إرسال" in d["eta"]["disclaimer"])
            check("v1 migration preserved",
                  d["mig"]["ref"] == "OLD-1" and d["mig"]["method"] == "weight"
                  and d["mig"]["received"] == 2 and d["mig"]["docs"] == 6
                  and d["mig"]["form4"] == "received" and d["mig"]["payments"] == 0)
            check("strict item validation", len(d["valItemBad"]) >= 4 and len(d["valItemDup"]) >= 2)
            check("strict payment validation", len(d["valPayBad"]) >= 3)
            check("eta uploaded needs reference", len(d["valEtaBad"]) == 1)
            check("backup round trip", d["backup"]["items"] == 5 and d["backup"]["payments"] == 3)
            check("foreign duplicate orphan backups rejected",
                  all(e != "accepted" for e in d["backupErrors"]) and len(d["backupErrors"]) == 4,
                  str(d["backupErrors"]))
            ia = d["importAr"]
            check("Arabic import preview numbered errors",
                  len(ia["accepted"]) == 1 and [r["row"] for r in ia["rejected"]] == [3, 4, 5],
                  str(ia))
            check("English import preview", len(d["importEn"]["accepted"]) == 1
                  and d["importEn"]["accepted"][0]["receivedQty"] == 3)
            check("docs import preview", len(d["importDocs"]["accepted"]) == 1
                  and d["importDocs"]["accepted"][0]["key"] == "coo"
                  and [r["row"] for r in d["importDocs"]["rejected"]] == [3, 4])
            check("payments import preview", len(d["importPay"]["accepted"]) == 1
                  and d["importPay"]["rejected"][0]["row"] == 3)
            check("missing import columns rejected", "غير موجودة" in d["importMissing"])
            check("CSV round trip keeps volume and received",
                  len(d["csvRoundTrip"]) == 5
                  and approx(d["csvRoundTrip"][1]["volumeCbm"], 0.06)
                  and d["csvRoundTrip"][1]["receivedQty"] == 30)
            check("month lock guard and documented unlock",
                  d["lock1"]["ok"] and "مقفول" in d["guard"]
                  and not d["unlockNoReason"]["ok"] and d["unlockReason"]["ok"]
                  and len(d["auditActions"]) == 2)
            check("local Excel XML formatted RTL v4 DMY", all(d["xml"].values()))
            check("inside-inspection fields stage incoterm acid hs margin",
                  d["stage"]["stage"] == "customs" and d["stage"]["incoterm"] == "FOB"
                  and d["stage"]["acid"] == "ACID-SAMPLE-001" and d["stage"]["late"] == 7
                  and d["stage"]["margin"] is not None and "SAMPLE" in d["stage"]["hs"])
            v3 = d["v3"]
            check("v3 estimate variance 29000 split zero check",
                  approx(v3["ev"]["estimatedExtra"], 350000) and approx(v3["ev"]["actualExtra"], 379000)
                  and approx(v3["ev"]["variance"], 29000) and approx(v3["ev"]["splitCheck"], 0)
                  and v3["ev"]["soldUnits"] == 287 and v3["ev"]["varianceToCogs"] > 0)
            check("v3 demurrage separate 3 days 13500 and free countdown",
                  v3["dm"]["chargeableDays"] == 3 and approx(v3["dm"]["amountEGP"], 13500)
                  and v3["dm"]["includedInLanded"] is False and v3["dmFree"]["freeDaysLeft"] == 4)
            check("v3 margin alerts target 25 suggested price",
                  v3["ma"]["targetMarginPct"] == 25 and len(v3["ma"]["lines"]) == 5
                  and all(x["suggestedPriceEGP"] > x["landedUnit"] for x in v3["ma"]["lines"]))
            check("v3 sold greater than received rejected", len(v3["soldBad"]) >= 1)
            check("allocation comparison four bases",
                  len(d["compare"]) == 5 and all(
                      d["compare"][0][m] > 0 for m in ("value","qty","weight","volume")))
            v4 = d["v4"]
            check("v4 doc aging buckets 0-7 8-30 31+ and filter",
                  v4["aging"]["buckets"] == {"d0_7": 1, "d8_30": 1, "d31plus": 1}
                  and v4["aging"]["overdueCount"] == 3 and v4["aging"]["overdueCheck"] == 0
                  and v4["aging"]["dueSoonCount"] == 1 and v4["aging"]["receivedLateCount"] == 1
                  and v4["filterOverdue"] == 3 and v4["filterBucket"] == ["bl"], str(v4["aging"]))
            cv = v4["cv"]
            check("v4 component variance totals tie zero",
                  approx(cv["estimatedTotal"], 1750000) and approx(cv["actualTotal"], 1826725)
                  and approx(cv["varianceTotal"], 76725) and approx(cv["componentCheck"], 0)
                  and approx(cv["actualCheck"], 0) and approx(cv["landedCheck"], 0)
                  and approx(cv["extraVariance"], 29000)
                  and [x["direction"] for x in cv["lines"]].count("favorable") == 1
                  and [x["direction"] for x in cv["lines"]].count("unfavorable") == 6, str(cv))
            check("v4 legacy estimate variance still ties",
                  v4["cvLegacy"]["legacyMode"] and approx(v4["cvLegacy"]["varianceTotal"], 20)
                  and approx(v4["cvLegacy"]["componentCheck"], 0))
            sched = {g["currency"]: g for g in v4["sched"]["byCurrency"]}
            check("v4 payment schedule by currency zero checks, no invented FX",
                  v4["sched"]["allChecksZero"] and approx(sched["USD"]["remaining"], 10895)
                  and approx(sched["EUR"]["remaining"], 400)
                  and v4["sched"]["unconvertedCount"] == 1
                  and len(v4["sched"]["overdue"]) == 1 and len(v4["sched"]["upcoming"]) == 2,
                  str(v4["sched"]["byCurrency"]))
            check("v4 dates DMY display and import parse incl Excel serial",
                  v4["dates"] == {"fmt": "29/12/2026", "parse": "2026-12-29",
                                  "parseShort": "2027-01-05", "serial": "2026-12-29",
                                  "bad": "31/02/2026"}, str(v4["dates"]))
            check("v4 migration v3 docs default checklist, v4 empty stays empty",
                  len(v4["migV3"]["docs"]) == 6
                  and v4["migV3"]["docs"][3]["expectedDate"] == "2026-12-20"
                  and len(v4["migV4Empty"]["docs"]) == 0 and len(v4["migV4Empty"]["items"]) == 0)
            rt = v4["rt"]
            check("round trip export sheets, no ISO dates, DMY present",
                  "المستندات ومدة التأخير" in rt["sheetNames"]
                  and "جدول أقساط المورد" in rt["sheetNames"]
                  and "فرق التكلفة بند بند" in rt["sheetNames"]
                  and rt["isoDate"] is False and rt["dmy"] is True, str(rt["sheetNames"]))
            check("round trip items reimport totals preserved",
                  rt["items"]["accepted"] == 5 and rt["items"]["rejected"] == []
                  and approx(rt["itemsTotals"]["goods"], 1447725)
                  and approx(rt["itemsTotals"]["landed"], 1826725)
                  and rt["itemsTotals"]["units"] == 905 and rt["itemsTotals"]["sold"] == 287
                  and rt["itemsTotals"]["received"] == 790, str(rt["itemsTotals"]))
            check("round trip docs reimport dates and custom doc preserved",
                  rt["docs"]["accepted"] == 7 and rt["docs"]["rejected"] == []
                  and rt["docAging"]["buckets"] == {"d0_7": 0, "d8_30": 2, "d31plus": 0}
                  and any(x["key"] == "custom-123" and x["expectedDate"] == "2026-12-05"
                          for x in rt["docs"]["data"])
                  and any(x["key"] == "coo" and x["expectedDate"] == "2026-12-20"
                          for x in rt["docs"]["data"]), str(rt["docs"]))
            pay_groups = {g["currency"]: g for g in rt["payGroups"]}
            check("round trip payments reimport totals and dates preserved",
                  rt["payments"]["accepted"] == 4 and rt["payments"]["rejected"] == []
                  and approx(pay_groups["USD"]["scheduled"], 29850)
                  and approx(pay_groups["USD"]["paid"], 18955)
                  and approx(pay_groups["USD"]["remaining"], 10895)
                  and approx(pay_groups["EUR"]["remaining"], 400)
                  and all(g["check"] == 0 for g in rt["payGroups"])
                  and any(x["dueDate"] == "2027-02-01" and x["paidDate"] == "2027-01-20"
                          for x in rt["payments"]["data"]), str(rt["payments"]))

            v5 = d["v5"]
            check("v5 sample demurrage tier and storage and invoice",
                  v5["sampleDm"]["amountEGP"] == 13500 and v5["sampleDm"]["storageAmountEGP"] == 3600
                  and v5["sampleDm"]["totalExposureEGP"] == 17100
                  and v5["sampleDm"]["invoiceVarianceEGP"] == 1900
                  and v5["sampleDm"]["invoiceVerdict"] == "overbilled"
                  and v5["sampleDm"]["netAfterCreditEGP"] == 18500
                  and v5["sampleDm"]["lastFreeDay"] == "2027-01-03"
                  and v5["sampleDm"]["check"] == 0, str(v5["sampleDm"]))
            check("v5 tiered two containers storage separate",
                  v5["tiered"]["elapsedDays"] == 11 and v5["tiered"]["chargeableDays"] == 6
                  and v5["tiered"]["tier1Days"] == 3 and v5["tiered"]["tier2Days"] == 3
                  and v5["tiered"]["amountEGP"] == 1800 and v5["tiered"]["storageAmountEGP"] == 400
                  and v5["tiered"]["totalExposureEGP"] == 2200 and v5["tiered"]["check"] == 0,
                  str(v5["tiered"]))
            check("v5 open forecast and next day",
                  v5["open"]["freeDaysLeft"] == 1 and v5["open"]["totalExposureEGP"] == 0
                  and v5["open"]["nextDayCostEGP"] == 0 and v5["open"]["forecast7EGP"] == 660,
                  str(v5["open"]))
            check("v5 legacy single rate unchanged",
                  v5["legacy"]["amountEGP"] == 13500 and v5["legacy"]["containerCount"] == 1
                  and v5["legacy"]["storageAmountEGP"] == 0, str(v5["legacy"]))
            check("v5 migration v4 defaults containers one",
                  v5["migV4"]["header"]["reference"] == "OLD4"
                  and v5["migV4"]["header"]["containerCount"] == 1
                  and v5["migV4"]["header"]["disputeStatus"] == "none", str(v5["migV4"]["header"]))
            check("v5 header validation catches dispute fields", len(v5["badHeader"]) >= 4, str(v5["badHeader"]))
            check("v5 export carries exposure and invoice rows",
                  any(r[0] == "إجمالي التعرض لرسوم التأخير والأرضيات جنيه" and r[1] == 17100 for r in v5["exportDm"])
                  and any(r[0] == "فحص مجموع الشرائح والأرضيات ناقص الإجمالي" and r[1] == 0 for r in v5["exportDm"]),
                  str(v5["exportDm"][-8:]))

print("== Excel workbook builder ==")
try:
    import openpyxl
except ImportError:
    openpyxl = None
    check("openpyxl available", False, "pip install openpyxl")

EXPECTED_SHEETS = ["الرئيسية", "إدخال", "لوحة المتابعة", "المستندات والأقساط",
                   "سعر الصرف والمتابعة", "المتوقع والفعلي", "فحوصات", "شرح"]
if openpyxl:
    with tempfile.TemporaryDirectory() as td:
        out_xlsx = Path(td) / "wb.xlsx"
        proc = subprocess.run([sys.executable, str(ROOT / "build_workbook.py"), str(out_xlsx)],
                              capture_output=True, text=True)
        check("builder runs", proc.returncode == 0 and out_xlsx.is_file(),
              proc.stderr.strip()[-300:])
        if out_xlsx.is_file():
            wb = openpyxl.load_workbook(out_xlsx)
            check("eight sheets, Home first, guide last", wb.sheetnames == EXPECTED_SHEETS,
                  str(wb.sheetnames))
            for name in wb.sheetnames:
                check(f"sheet RTL: {name}", wb[name].sheet_view.rightToLeft is True)
            home = wb["الرئيسية"]
            links = [home.cell(row=r, column=1).hyperlink.location
                     for r in range(5, 12) if home.cell(row=r, column=1).hyperlink]
            check("Home links to every other sheet", len(links) == 7, str(links))
            for name in EXPECTED_SHEETS[1:]:
                c = wb[name]["A3"]
                check(f"back link: {name}",
                      c.value == "العودة إلى الرئيسية" and c.hyperlink is not None
                      and "الرئيسية" in c.hyperlink.location)
            ws = wb["إدخال"]
            check("extra total formula", ws["B23"].value == "=SUM(B17:B22)")
            check("method and fx inputs", ws["B9"].value == "قيمة" and ws["B8"].value == 48.5)
            check("sample item with volume and received",
                  ws["A26"].value == "SKU-1001" and ws["F26"].value == 0.18
                  and ws["G26"].value == 40 and "SAMPLE" in str(ws["P26"].value)
                  and ws["B11"].value == "FOB" and ws["B15"].value == "ACID-SAMPLE-001")
            check("remaining formula", "C26-G26" in str(ws["H26"].value))
            check("base formula switches value qty weight volume",
                  all(w in str(ws["J26"].value) for w in ("كمية", "وزن", "حجم")))
            check("allocation cumulative rounding",
                  "SUM($J$26:J26)" in str(ws["L26"].value) and "ROUND" in str(ws["L26"].value))
            check("totals formulas",
                  ws["L38"].value == "=SUM(L26:L37)" and ws["M38"].value == "=SUM(M26:M37)"
                  and ws["H38"].value == "=SUM(H26:H37)")
            check("freeze filter print",
                  ws.freeze_panes == "A26" and bool(ws.auto_filter.ref)
                  and ws.page_setup.orientation == "landscape"
                  and ws.page_setup.fitToWidth == 1)
            check("input yellow formula blue",
                  ws["B17"].fill.fgColor.rgb.endswith("FFF2CC")
                  and ws["L26"].fill.fgColor.rgb.endswith("DDEBF7"))
            check("validations present", len(ws.data_validations.dataValidation) >= 2)
            dp = wb["المستندات والأقساط"]
            check("docs owner expected received overdue aging formulas DMY",
                  dp["D9"].value == "المورد (SAMPLE)" and "TODAY()" in str(dp["H9"].value)
                  and "متأخر 0 إلى 7 أيام" in str(dp["I9"].value)
                  and dp["B6"].value == "Form 4"
                  and dp["E6"].number_format == "dd/mm/yyyy"
                  and dp["F6"].number_format == "dd/mm/yyyy")
            check("docs completion formula", "COUNTIF" in str(dp["B18"].value))
            check("payment currency paid date remaining formulas DMY",
                  dp["C23"].value == "USD" and dp["E23"].number_format == "dd/mm/yyyy"
                  and dp["G23"].number_format == "dd/mm/yyyy"
                  and "ROUND(D23-F23" in str(dp["H23"].value)
                  and "عملة أخرى" in str(dp["I23"].value), str(dp["H23"].value))
            var = wb["المتوقع والفعلي"]
            check("component variance formulas and direction",
                  var["B5"].value == "=SUM(B35:B40)" and var["B34"].value == 1400000
                  and "SUM(D34:D40)" in str(var["D41"].value)
                  and "في صالحك" in str(var["F40"].value))
            fx = wb["سعر الصرف والمتابعة"]
            check("fx scenarios and eta disclaimer",
                  "B$5" in str(fx["B7"].value)
                  and any("لا ترسل ولا تقدم" in str(c.value or "")
                          for row in fx.iter_rows() for c in row))
            chk = wb["فحوصات"]
            statuses = [str(chk.cell(row=r, column=5).value) for r in range(6, 21)]
            check("15 zero checks with status formulas",
                  len(statuses) == 15 and all("ناجح" in s and "ABS" in s for s in statuses),
                  str(statuses))
            # LibreOffice recalculation, zero differences in the checks sheet
            soffice = shutil.which("soffice") or shutil.which("libreoffice")
            if soffice:
                lo_dir = Path(td) / "lo"; lo_dir.mkdir()
                proc = subprocess.run(
                    [soffice, "--headless", "--calc", "--convert-to", "xlsx",
                     "--outdir", str(lo_dir), str(out_xlsx)],
                    capture_output=True, text=True, timeout=180)
                converted = lo_dir / out_xlsx.name
                check("LibreOffice recalc converts", proc.returncode == 0 and converted.is_file(),
                      (proc.stdout + proc.stderr).strip()[-300:])
                if converted.is_file():
                    wb2 = openpyxl.load_workbook(converted, data_only=True)
                    diffs = [wb2["فحوصات"].cell(row=r, column=4).value for r in range(6, 21)]
                    check("LibreOffice zero checks all zero",
                          all(v is not None and abs(v) < 0.01 for v in diffs), str(diffs))
                    check("LibreOffice landed total 1826725",
                          approx(wb2["إدخال"]["M38"].value, 1826725),
                          str(wb2["إدخال"]["M38"].value))
                    check("LibreOffice allocated 379000",
                          approx(wb2["إدخال"]["L38"].value, 379000))
                    check("LibreOffice remaining units 115",
                          approx(wb2["إدخال"]["H38"].value, 115))
            else:
                print("  SKIP  LibreOffice not available")

print("== Forbidden claim scan ==")
FORBIDDEN = ["".join(p) for p in [
    ("P", "OS"), ("Od", "oo"), ("S", "AP"), ("Quick", "Books"), ("Xe", "ro"),
    ("Power", " BI"), ("fluent", " English"), ("tax", " filing"),
    ("month-end", " closing"), ("letters of", " credit"),
    ("إقفال", " شهري كامل"), ("اعتماد", " مستندي"),
]]
for rel in ["index.html", "README.md", "sample-data.csv", "build_workbook.py", "preview.svg"]:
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
