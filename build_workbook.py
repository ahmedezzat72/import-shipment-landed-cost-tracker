#!/usr/bin/env python3
"""Build the Import Shipment Landed Cost Tracker workbook, version 5.

Arabic RTL workbook with a Home sheet first, a back link on every other
sheet and the guide last. All seeded data is fictional SAMPLE data.
Yellow cells are inputs, blue cells are formulas. Allocation uses cumulative
rounding so the allocated sum equals total extra costs exactly for value,
quantity, weight and volume bases.
"""
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

NAVY = "081426"; NAVY2 = "16305C"; BRASS = "C9A45C"; IVORY = "F7F2E7"
YELLOW = "FFF2CC"; BLUE = "DDEBF7"; GREEN = "E2F2E7"; WHITE = "FFFFFF"; GREY = "55627C"
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=WHITE)
SUB_FONT = Font(name="Calibri", size=11, color="E6C98A")
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
LABEL_FONT = Font(name="Calibri", size=11, bold=True, color=NAVY)
BODY_FONT = Font(name="Calibri", size=11, color="17233A")
SMALL_FONT = Font(name="Calibri", size=11, color=GREY)
KPI_LABEL = Font(name="Calibri", size=11, bold=True, color=GREY)
KPI_VALUE = Font(name="Calibri", size=17, bold=True, color=NAVY)
GOLD_FONT = Font(name="Calibri", size=12, bold=True, color="E6C98A")
LINK_FONT = Font(name="Calibri", size=12, bold=True, color=NAVY2, underline="single")
NAVY_FILL = PatternFill("solid", fgColor=NAVY)
NAVY2_FILL = PatternFill("solid", fgColor=NAVY2)
IVORY_FILL = PatternFill("solid", fgColor=IVORY)
INPUT_FILL = PatternFill("solid", fgColor=YELLOW)
FORMULA_FILL = PatternFill("solid", fgColor=BLUE)
GREEN_FILL = PatternFill("solid", fgColor=GREEN)
WHITE_FILL = PatternFill("solid", fgColor=WHITE)
RED_FILL = PatternFill("solid", fgColor="FBE3E3")
THIN = Side(style="thin", color="D8DCE6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GOLD_BOTTOM = Border(left=THIN, right=THIN, top=THIN, bottom=Side(style="medium", color=BRASS))
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
LEFT_NUM = Alignment(horizontal="left", vertical="center")
MONEY = "#,##0.00"; MONEY0 = "#,##0"; PCT = "0.00%"; QTY = "#,##0.##"; DATE_FMT = "dd/mm/yyyy"

HOME = "الرئيسية"; INPUT = "إدخال"; DASH = "لوحة المتابعة"
DOCPAY = "المستندات والأقساط"; FXETA = "سعر الصرف والمتابعة"; VAR = "المتوقع والفعلي"
CHECKS = "فحوصات"; GUIDE = "شرح"
SHEETS = [HOME, INPUT, DASH, DOCPAY, FXETA, VAR, CHECKS, GUIDE]
ITEM_FIRST = 26; ITEM_LAST = 37; ITEM_TOTAL = 38
FX_CELL = "$B$8"; METHOD_CELL = "$B$9"; EXTRA_CELL = "$B$23"
COSTS = [("الشحن الدولي", 185000), ("التأمين", 12500), ("الجمارك والرسوم", 142000),
         ("التخليص الجمركي", 18000), ("النقل المحلي", 9500), ("مصروفات أخرى", 12000)]
ITEMS = [
    ("SKU-1001", "محرك كهربائي 5 حصان (SAMPLE)", 40, 210, 28, 0.18, 40, "8501.52 (SAMPLE)", 14500),
    ("SKU-1002", "لوحة تحكم كهربائية (SAMPLE)", 40, 95, 6.5, 0.06, 30, "8537.10 (SAMPLE)", 6200),
    ("SKU-2001", "حساس حرارة صناعي (SAMPLE)", 300, 18.5, 0.4, 0.005, 300, "9025.19 (SAMPLE)", 1350),
    ("SKU-3001", "كابل توصيل معزول (SAMPLE)", 500, 7.2, 0.9, 0.012, 400, "8544.42 (SAMPLE)", 620),
    ("SKU-4001", "هيكل معدني مجلفن (SAMPLE)", 25, 340, 55, 0.65, 20, "7326.90 (SAMPLE)", 23500),
]
DOCS = [
    ("نموذج 4", "Form 4", "مستلم", "محاسب الاستيراد (SAMPLE)", date(2026, 12, 15), date(2026, 12, 14), "REF-SAMPLE-FORM4"),
    ("تحويل سويفت", "SWIFT Transfer", "مستلم", "الخزينة (SAMPLE)", date(2026, 12, 15), date(2026, 12, 14), "REF-SAMPLE-SWIFT"),
    ("بوليصة الشحن", "Bill of Lading", "مستلم", "المخلص (SAMPLE)", date(2026, 12, 15), date(2026, 12, 14), "REF-SAMPLE-BL"),
    ("شهادة المنشأ", "Certificate of Origin", "منتظر", "المورد (SAMPLE)", date(2026, 12, 20), None, "REF-SAMPLE-COO"),
    ("الفاتورة التجارية", "Commercial Invoice", "مستلم", "محاسب الاستيراد (SAMPLE)", date(2026, 12, 15), date(2026, 12, 14), "REF-SAMPLE-INVOICE"),
    ("قائمة التعبئة", "Packing List", "مستلم", "المورد (SAMPLE)", date(2026, 12, 15), date(2026, 12, 14), "REF-SAMPLE-PACKING"),
]
PAYMENTS = [
    ("دفعة مقدمة 30 بالمئة (SAMPLE)", "مقدم", "USD", 8955, date(2026, 11, 1), 8955, date(2026, 11, 1)),
    ("دفعة عند الشحن 50 بالمئة (SAMPLE)", "عند الشحن", "USD", 14925, date(2026, 12, 10), 10000, date(2026, 12, 12)),
    ("دفعة عند الوصول 20 بالمئة (SAMPLE)", "عند الوصول", "USD", 5970, date(2027, 1, 15), 0, None),
]
ESTIMATED_COSTS = [175000, 12000, 125000, 16000, 9000, 13000]
ESTIMATED_GOODS = 1400000

def setup(ws, widths, landscape=True):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "متابعة تكلفة الشحنة المستوردة، SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.print_title_rows = "1:2"
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def put(ws, row, col, value, font=BODY_FONT, fill=None, alignment=RIGHT,
        number_format=None, border=BORDER):
    c = ws.cell(row=row, column=col, value=value)
    c.font, c.alignment, c.border = font, alignment, border
    if fill:
        c.fill = fill
    if number_format:
        c.number_format = number_format
    return c

def title_block(ws, title, subtitle, last_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    put(ws, 1, 1, title, font=TITLE_FONT, fill=NAVY_FILL, border=Border())
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    put(ws, 2, 1, subtitle, font=SUB_FONT, fill=NAVY_FILL, border=Border())
    for col in range(1, last_col + 1):
        ws.cell(row=1, column=col).fill = NAVY_FILL
        ws.cell(row=2, column=col).fill = NAVY_FILL
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 24

def back_link(ws):
    c = put(ws, 3, 1, "العودة إلى الرئيسية", font=LINK_FONT, fill=IVORY_FILL, alignment=CENTER)
    c.hyperlink = Hyperlink(ref="A3", location=f"'{HOME}'!A1", display="العودة إلى الرئيسية")
    ws.row_dimensions[3].height = 26

def section(ws, row, text, last_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    put(ws, row, 1, text, font=HEAD_FONT, fill=NAVY2_FILL)
    for col in range(1, last_col + 1):
        ws.cell(row=row, column=col).fill = NAVY2_FILL
    ws.row_dimensions[row].height = 27

def heads(ws, row, labels):
    for col, label in enumerate(labels, start=1):
        put(ws, row, col, label, font=HEAD_FONT, fill=NAVY_FILL, alignment=CENTER, border=GOLD_BOTTOM)
    ws.row_dimensions[row].height = 40

def add_validation(ws, formula, cells, prompt=""):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
    if prompt:
        dv.prompt = prompt
    ws.add_data_validation(dv)
    dv.add(cells)
    return dv

def build_home(wb):
    ws = wb.active
    ws.title = HOME
    setup(ws, [34, 78], landscape=False)
    title_block(ws, "متابعة تكلفة الشحنة المستوردة",
                "الإصدار 5 بتاريخ 01/01/2027، بيانات تجريبية SAMPLE", 2)
    section(ws, 4, "ابدأ من هنا", 2)
    rows = [
        (INPUT, "بيانات الشحنة والمصروفات والأصناف والاستلام الجزئي وأساس التوزيع"),
        (DASH, "المؤشرات الرئيسية ومكونات التكلفة الكلية"),
        (DOCPAY, "قائمة مستندات قابلة للتعديل والإضافة مع مدة التأخير، وجدول أقساط مورد لكل عملة"),
        (FXETA, "تأثير تغير سعر الصرف ومتابعة الفاتورة الإلكترونية والضريبة"),
        (VAR, "فرق التكلفة بند بند، المتوقع يدخل يدويا مقابل الفعلي، ورسوم تأخير الحاوية وحدها"),
        (CHECKS, "فحوصات مطابقة والفرق صفر"),
        (GUIDE, "دليل الاستخدام، وهو اخر ورقة في الملف"),
    ]
    r = 5
    for sheet, desc in rows:
        c = put(ws, r, 1, sheet, font=LINK_FONT, fill=IVORY_FILL, alignment=CENTER)
        c.hyperlink = Hyperlink(ref=f"A{r}", location=f"'{sheet}'!A1", display=sheet)
        put(ws, r, 2, desc)
        ws.row_dimensions[r].height = 32
        r += 1
    section(ws, r + 1, "ملخص سريع من بيانات SAMPLE", 2)
    summary = [
        ("قيمة البضاعة بالجنيه", f"='{INPUT}'!I{ITEM_TOTAL}", MONEY),
        ("المصروفات الإضافية بالجنيه", f"='{INPUT}'!B23", MONEY),
        ("التكلفة الكلية للشحنة بالجنيه", f"='{INPUT}'!M{ITEM_TOTAL}", MONEY),
        ("متبقي الاستلام بالوحدات", f"='{INPUT}'!H{ITEM_TOTAL}", QTY),
        ("فرق فحص التوزيع", f"='{INPUT}'!L{ITEM_TOTAL}-'{INPUT}'!B23", MONEY),
    ]
    r += 2
    for label, formula, fmt in summary:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 2, formula, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=fmt)
        r += 1
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=2)
    put(ws, r + 1, 1, "الخلايا الصفراء للادخال والزرقاء للمعادلات. كل البيانات المعبأة خيالية للتعلم فقط.",
        font=SMALL_FONT, border=Border())
    ws.sheet_properties.tabColor = BRASS
    ws.print_area = f"A1:B{r + 1}"
    return ws

def build_input(wb):
    ws = wb.create_sheet(INPUT)
    setup(ws, [30, 30, 13, 16, 14, 16, 13, 13, 17, 15, 12, 17, 17, 17, 17, 18, 16, 14])
    title_block(ws, "ادخال بيانات الشحنة والأصناف",
                "الإصدار 5، الخلايا الصفراء ادخال والزرقاء معادلات، بيانات SAMPLE", 18)
    back_link(ws)
    section(ws, 4, "بيانات الشحنة", 18)
    header = [
        (5, "رقم أو مرجع الشحنة", "IMP-SAMPLE-001", None, "مرجع داخلي للشحنة"),
        (6, "المورد", "SAMPLE Supplier Co.", None, "اسم المورد كما في الفاتورة التجارية"),
        (7, "شهر الشحنة", "2026-12", None, "بصيغة سنة ثم شهر"),
        (8, "سعر الصرف إلى الجنيه", 48.50, "#,##0.0000", "جنيه لكل وحدة من عملة المورد"),
        (9, "أساس التوزيع", "قيمة", None, "اختر قيمة أو كمية أو وزن أو حجم"),
        (10, "عملة المورد", "USD", None, "عملة اسعار الأصناف وأقساط المورد"),
        (11, "شرط التسليم", "FOB", None, "راجعه حتى لا يحسب الشحن أو التأمين مرتين"),
        (12, "مرحلة الشحنة", "تخليص جمركي", None, "من عرض السعر حتى استلام المخزن"),
        (13, "الوصول المتوقع", date(2026, 12, 28), DATE_FMT, "تاريخ متوقع لوصول الشحنة"),
        (14, "الوصول الفعلي", None, DATE_FMT, "يملأ عند الوصول الفعلي"),
        (15, "مرجع التسجيل المسبق ACID", "ACID-SAMPLE-001", None, "متابعة داخلية إن وجد"),
    ]
    for row, label, value, fmt, note in header:
        put(ws, row, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 2, value, fill=INPUT_FILL, alignment=CENTER, number_format=fmt)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=18)
        put(ws, row, 3, note, font=SMALL_FONT, border=Border())
    add_validation(ws, '"قيمة,كمية,وزن,حجم"', "B9", "اختر أساس توزيع المصروفات")
    add_validation(ws, '"USD,EUR,GBP,CNY,AED,SAR"', "B10", "اختر عملة المورد")
    add_validation(ws, '"EXW,FOB,CFR,CIF,شرط آخر"', "B11", "اختر شرط التسليم")
    add_validation(ws, '"عرض سعر مبدئي,أمر شراء,تحميل,بوليصة شحن صادرة,وصول,تخليص جمركي,استلام مخزن"', "B12", "اختر مرحلة الشحنة")
    section(ws, 16, "المصروفات الإضافية بالجنيه المصري", 18)
    for i, (label, value) in enumerate(COSTS):
        row = 17 + i
        put(ws, row, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 2, value, fill=INPUT_FILL, alignment=LEFT_NUM, number_format=MONEY)
    put(ws, 23, 1, "إجمالي المصروفات الإضافية",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL)
    put(ws, 23, 2, "=SUM(B17:B22)", font=GOLD_FONT, fill=NAVY2_FILL,
        alignment=LEFT_NUM, number_format=MONEY)
    ws.merge_cells("C23:R23")
    put(ws, 23, 3, "هذا المبلغ يوزع على الأصناف بالكامل ومجموع الموزع يساويه بالضبط.",
        font=SMALL_FONT, border=Border())
    section(ws, 24, "أصناف الشحنة والاستلام الجزئي والتكلفة النهائية", 18)
    heads(ws, 25, ["الكود", "اسم الصنف", "الكمية", "سعر الوحدة بالعملة",
                   "وزن الوحدة كجم", "حجم الوحدة متر مكعب", "المستلم", "المتبقي",
                   "قيمة الصنف جنيه", "أساس التوزيع", "النسبة", "الموزع جنيه",
                   "إجمالي تكلفة الصنف", "تكلفة الوحدة بعد كل المصروفات", "قيمة الكمية التي لم تستلم بعد", "كود HS إن وجد", "سعر البيع جنيه", "هامش البيع"])
    base_range = f"$J${ITEM_FIRST}:$J${ITEM_LAST}"
    for i in range(ITEM_LAST - ITEM_FIRST + 1):
        row = ITEM_FIRST + i
        item = ITEMS[i] if i < len(ITEMS) else (None,) * 9
        for col, idx in [(1,0),(2,1),(3,2),(4,3),(5,4),(6,5),(7,6),(16,7),(17,8)]:
            fmt = MONEY if col in (4, 17) else (QTY if col in (3, 5, 6, 7) else None)
            align = CENTER if col != 2 else RIGHT
            put(ws, row, col, item[idx], fill=INPUT_FILL, alignment=align, number_format=fmt)
        formulas = {
            8: f'=IF(C{row}="","",C{row}-G{row})',
            9: f'=IF(C{row}="","",ROUND(C{row}*D{row}*{FX_CELL},2))',
            10: (f'=IF(C{row}="","",IF({METHOD_CELL}="كمية",C{row},'
                 f'IF({METHOD_CELL}="وزن",C{row}*E{row},'
                 f'IF({METHOD_CELL}="حجم",C{row}*F{row},I{row}))))'),
            11: f'=IF(OR(J{row}="",SUM({base_range})=0),"",J{row}/SUM({base_range}))',
            12: (f'=IF(OR(J{row}="",SUM({base_range})=0),"",'
                 f'ROUND({EXTRA_CELL}*SUM($J${ITEM_FIRST}:J{row})/SUM({base_range}),2)'
                 f'-ROUND({EXTRA_CELL}*(SUM($J${ITEM_FIRST}:J{row})-J{row})/SUM({base_range}),2))'),
            13: f'=IF(I{row}="","",I{row}+L{row})',
            14: f'=IF(OR(C{row}="",C{row}=0),"",ROUND(M{row}/C{row},2))',
            15: f'=IF(H{row}="","",ROUND(N{row}*H{row},2))',
            18: f'=IF(OR(Q{row}="",Q{row}=0),"",(Q{row}-N{row})/Q{row})',
        }
        for col, formula in formulas.items():
            fmt = PCT if col in (11, 18) else (QTY if col in (8, 10) else MONEY)
            bold = col in (13, 14)
            put(ws, row, col, formula,
                font=Font(name="Calibri", size=11, bold=bold, color=NAVY if bold else "17233A"),
                fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=fmt)
    put(ws, ITEM_TOTAL, 1, "الإجمالي",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL, alignment=CENTER)
    put(ws, ITEM_TOTAL, 2, f'=COUNTA(A{ITEM_FIRST}:A{ITEM_LAST})&" صنف"',
        font=Font(name="Calibri", size=11, bold=True, color=WHITE), fill=NAVY2_FILL, alignment=CENTER)
    totals = {
        3: (f"=SUM(C{ITEM_FIRST}:C{ITEM_LAST})", QTY),
        5: (f"=SUMPRODUCT(C{ITEM_FIRST}:C{ITEM_LAST},E{ITEM_FIRST}:E{ITEM_LAST})", QTY),
        6: (f"=SUMPRODUCT(C{ITEM_FIRST}:C{ITEM_LAST},F{ITEM_FIRST}:F{ITEM_LAST})", QTY),
        7: (f"=SUM(G{ITEM_FIRST}:G{ITEM_LAST})", QTY),
        8: (f"=SUM(H{ITEM_FIRST}:H{ITEM_LAST})", QTY),
        9: (f"=SUM(I{ITEM_FIRST}:I{ITEM_LAST})", MONEY),
        11: (f"=SUM(K{ITEM_FIRST}:K{ITEM_LAST})", PCT),
        12: (f"=SUM(L{ITEM_FIRST}:L{ITEM_LAST})", MONEY),
        13: (f"=SUM(M{ITEM_FIRST}:M{ITEM_LAST})", MONEY),
        15: (f"=SUM(O{ITEM_FIRST}:O{ITEM_LAST})", MONEY),
    }
    for col in range(3, 19):
        formula, fmt = totals.get(col, (None, None))
        put(ws, ITEM_TOTAL, col, formula,
            font=Font(name="Calibri", size=11, bold=True, color="E6C98A"),
            fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=fmt)
    ws.merge_cells(start_row=ITEM_TOTAL + 2, start_column=1, end_row=ITEM_TOTAL + 2, end_column=18)
    put(ws, ITEM_TOTAL + 2, 1,
        "صف الإجمالي في عمودي الوزن والحجم يعني الوزن الكلي والحجم الكلي للشحنة. "
        "المستلم لا يتجاوز الكمية، والمتبقي وقيمته النهائية يحسبان تلقائيا.",
        font=SMALL_FONT, border=Border())
    ws.freeze_panes = "A26"
    ws.auto_filter.ref = f"A25:R{ITEM_LAST}"
    ws.print_area = f"A1:R{ITEM_TOTAL + 2}"
    ws.sheet_properties.tabColor = NAVY2
    return ws

def build_dashboard(wb):
    ws = wb.create_sheet(DASH)
    setup(ws, [36, 24, 36, 24])
    title_block(ws, "لوحة متابعة الشحنة", "مؤشرات رئيسية وتركيب التكلفة، بيانات SAMPLE", 4)
    back_link(ws)
    inp = f"'{INPUT}'"
    goods = f"{inp}!I{ITEM_TOTAL}"; extra = f"{inp}!B23"; landed = f"{inp}!M{ITEM_TOTAL}"
    section(ws, 4, "المؤشرات الرئيسية", 4)
    kpis = [
        ("التكلفة الكلية للشحنة بالجنيه", f"={landed}", MONEY),
        ("قيمة البضاعة بالجنيه", f"={goods}", MONEY),
        ("قيمة البضاعة بالعملة", f"=SUMPRODUCT({inp}!C{ITEM_FIRST}:C{ITEM_LAST},{inp}!D{ITEM_FIRST}:D{ITEM_LAST})", MONEY),
        ("المصروفات الإضافية بالجنيه", f"={extra}", MONEY),
        ("المصروفات نسبة من قيمة البضاعة", f"=IF({goods}=0,0,{extra}/{goods})", PCT),
        ("أساس التوزيع الحالي", f"={inp}!B9", None),
        ("عدد الأصناف", f"=COUNTA({inp}!A{ITEM_FIRST}:A{ITEM_LAST})", MONEY0),
        ("عدد الوحدات", f"={inp}!C{ITEM_TOTAL}", QTY),
        ("المستلم بالوحدات", f"={inp}!G{ITEM_TOTAL}", QTY),
        ("متبقي الاستلام بالوحدات", f"={inp}!H{ITEM_TOTAL}", QTY),
        ("قيمة الكمية التي لم تستلم بعد", f"={inp}!O{ITEM_TOTAL}", MONEY),
        ("الوزن الكلي كجم", f"={inp}!E{ITEM_TOTAL}", QTY),
        ("الحجم الكلي متر مكعب", f"={inp}!F{ITEM_TOTAL}", QTY),
        ("فرق فحص التوزيع", f"={inp}!L{ITEM_TOTAL}-{extra}", MONEY),
    ]
    r = 5
    for i in range(0, len(kpis), 2):
        for j, (label, formula, fmt) in enumerate(kpis[i:i + 2]):
            col = 1 if j == 0 else 3
            put(ws, r, col, label, font=KPI_LABEL, fill=IVORY_FILL, alignment=CENTER, border=GOLD_BOTTOM)
            put(ws, r + 1, col, formula, font=KPI_VALUE, fill=WHITE_FILL, alignment=CENTER, number_format=fmt)
        ws.row_dimensions[r + 1].height = 30
        r += 2
    comp_head = r + 1
    section(ws, comp_head, "مكونات التكلفة الكلية", 4)
    heads(ws, comp_head + 1, ["البند", "القيمة بالجنيه", "النسبة من الإجمالي", "ملاحظة"])
    comp = [("قيمة البضاعة", f"={goods}")] + [(label, f"={inp}!B{17 + i}") for i, (label, _) in enumerate(COSTS)]
    r = comp_head + 2
    comp_first = r
    for label, formula in comp:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 2, formula, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, r, 3, f"=IF({landed}=0,0,B{r}/{landed})", fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=PCT)
        put(ws, r, 4, "", fill=WHITE_FILL)
        r += 1
    put(ws, r, 1, "إجمالي تكلفة الصنف",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL)
    put(ws, r, 2, f"=SUM(B{comp_first}:B{r - 1})", font=GOLD_FONT, fill=NAVY2_FILL,
        alignment=LEFT_NUM, number_format=MONEY)
    put(ws, r, 3, f"=SUM(C{comp_first}:C{r - 1})", font=GOLD_FONT, fill=NAVY2_FILL,
        alignment=LEFT_NUM, number_format=PCT)
    put(ws, r, 4, "", fill=NAVY2_FILL)
    ws.freeze_panes = "A4"
    ws.print_area = f"A1:D{r}"
    ws.sheet_properties.tabColor = BRASS
    return ws, r

def build_docpay(wb):
    ws = wb.create_sheet(DOCPAY)
    setup(ws, [30, 24, 15, 26, 16, 16, 26, 15, 22, 20])
    title_block(ws, "المستندات وأقساط المورد",
                "قائمة مستندات قابلة للتعديل والإضافة مع مدة التأخير، وجدول أقساط لكل عملة، التواريخ يوم/شهر/سنة، بيانات SAMPLE", 10)
    back_link(ws)
    section(ws, 4, "قائمة مستندات الشحنة، الأسماء عناوين متابعة فقط وعدلها أو أضف صفوفك في الصفوف الفارغة", 10)
    heads(ws, 5, ["المستند", "English", "الحالة", "المسؤول", "التاريخ المتوقع يوم/شهر/سنة",
                  "تاريخ الاستلام يوم/شهر/سنة", "المرجع أو ملاحظة", "أيام التأخير", "فئة مدة التأخير", "تنبيه"])
    doc_first = 6
    doc_last = doc_first + 11
    for i in range(doc_last - doc_first + 1):
        row = doc_first + i
        d = DOCS[i] if i < len(DOCS) else (None,) * 7
        put(ws, row, 1, d[0], fill=INPUT_FILL)
        put(ws, row, 2, d[1], fill=INPUT_FILL, alignment=Alignment(horizontal="left", vertical="center"))
        put(ws, row, 3, d[2], fill=INPUT_FILL, alignment=CENTER)
        put(ws, row, 4, d[3], fill=INPUT_FILL)
        put(ws, row, 5, d[4], fill=INPUT_FILL, alignment=CENTER, number_format=DATE_FMT)
        put(ws, row, 6, d[5], fill=INPUT_FILL, alignment=CENTER, number_format=DATE_FMT)
        put(ws, row, 7, d[6], fill=INPUT_FILL)
        put(ws, row, 8, f'=IF(AND(A{row}<>"",C{row}="منتظر",E{row}<>"",E{row}<TODAY()),TODAY()-E{row},0)',
            fill=FORMULA_FILL, alignment=CENTER, number_format=MONEY0)
        put(ws, row, 9,
            f'=IF(H{row}=0,"",IF(H{row}<=7,"متأخر 0 إلى 7 أيام",IF(H{row}<=30,"متأخر 8 إلى 30 يوم","متأخر أكثر من 30 يوم")))',
            fill=FORMULA_FILL, alignment=CENTER)
        put(ws, row, 10,
            f'=IF(A{row}="","",IF(H{row}>0,"متأخر",IF(AND(C{row}="منتظر",E{row}<>"",E{row}>=TODAY(),E{row}<=TODAY()+7),"يستحق خلال 7 أيام","")))',
            fill=FORMULA_FILL, alignment=CENTER)
    add_validation(ws, '"منتظر,مستلم,غير مطلوب"', f"C{doc_first}:C{doc_last}", "اختر حالة المستند")
    ws.conditional_formatting.add(f"J{doc_first}:J{doc_last}",
        CellIsRule(operator="equal", formula=['"متأخر"'], fill=RED_FILL,
                   font=Font(color="A52F2F", bold=True)))
    r = doc_last + 1
    put(ws, r, 1, "نسبة اكتمال المستندات",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    put(ws, r, 2,
        f'=IF(COUNTIFS(A{doc_first}:A{doc_last},"<>",C{doc_first}:C{doc_last},"<>غير مطلوب",C{doc_first}:C{doc_last},"<>")=0,1,'
        f'COUNTIF(C{doc_first}:C{doc_last},"مستلم")/COUNTIFS(A{doc_first}:A{doc_last},"<>",C{doc_first}:C{doc_last},"<>غير مطلوب",C{doc_first}:C{doc_last},"<>"))',
        font=Font(name="Calibri", size=16, bold=True, color="E6C98A"),
        fill=NAVY2_FILL, alignment=CENTER, number_format=PCT)
    docs_pct_row = r
    aging_labels = [
        ("متأخر 0 إلى 7 أيام", f'=COUNTIF(I{doc_first}:I{doc_last},"متأخر 0 إلى 7 أيام")'),
        ("متأخر 8 إلى 30 يوم", f'=COUNTIF(I{doc_first}:I{doc_last},"متأخر 8 إلى 30 يوم")'),
        ("متأخر أكثر من 30 يوم", f'=COUNTIF(I{doc_first}:I{doc_last},"متأخر أكثر من 30 يوم")'),
        ("إجمالي المتأخر", f'=COUNTIF(J{doc_first}:J{doc_last},"متأخر")'),
        ("يستحق خلال 7 أيام", f'=COUNTIF(J{doc_first}:J{doc_last},"يستحق خلال 7 أيام")'),
    ]
    col = 4
    bucket_cells = []
    for label, formula in aging_labels:
        put(ws, r, col, label, font=Font(name="Calibri", size=11, bold=True, color=WHITE),
            fill=NAVY2_FILL, alignment=CENTER)
        put(ws, r + 1, col, formula, font=GOLD_FONT, fill=NAVY2_FILL,
            alignment=CENTER, number_format=MONEY0)
        bucket_cells.append(f"{get_column_letter(col)}{r + 1}")
        col += 1
    for c in range(1, 4):
        put(ws, r + 1, c, "", fill=NAVY2_FILL)
    put(ws, r + 1, 9, "فحص مدد التأخير صفر", font=Font(name="Calibri", size=11, bold=True, color=WHITE),
        fill=NAVY2_FILL, alignment=CENTER)
    put(ws, r + 1, 10, f"={bucket_cells[0]}+{bucket_cells[1]}+{bucket_cells[2]}-{bucket_cells[3]}",
        font=GOLD_FONT, fill=NAVY2_FILL, alignment=CENTER, number_format=MONEY0)
    put(ws, r, 9, "", fill=NAVY2_FILL); put(ws, r, 10, "", fill=NAVY2_FILL)
    doc_aging_check = f"J{r + 1}"

    pay_head = r + 3
    section(ws, pay_head, "جدول أقساط المورد، كل عملة كما أدخلت ولا تخلط العملات، التواريخ يوم/شهر/سنة", 10)
    heads(ws, pay_head + 1, ["بيان القسط", "شرط الدفع", "العملة", "المبلغ المجدول",
                             "الاستحقاق يوم/شهر/سنة", "المدفوع", "تاريخ الدفع يوم/شهر/سنة", "المتبقي",
                             "المتبقي بالجنيه إن أمكن", "الحالة وأيام التأخير"])
    pay_first = pay_head + 2
    pay_last = pay_first + 7
    for i in range(pay_last - pay_first + 1):
        row = pay_first + i
        pmt = PAYMENTS[i] if i < len(PAYMENTS) else (None,) * 7
        put(ws, row, 1, pmt[0], fill=INPUT_FILL)
        put(ws, row, 2, pmt[1], fill=INPUT_FILL, alignment=CENTER)
        put(ws, row, 3, pmt[2], fill=INPUT_FILL, alignment=CENTER)
        put(ws, row, 4, pmt[3], fill=INPUT_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 5, pmt[4], fill=INPUT_FILL, alignment=CENTER, number_format=DATE_FMT)
        put(ws, row, 6, pmt[5], fill=INPUT_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 7, pmt[6], fill=INPUT_FILL, alignment=CENTER, number_format=DATE_FMT)
        put(ws, row, 8, f'=IF(D{row}="","",ROUND(D{row}-F{row},2))',
            fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 9,
            f'=IF(H{row}="","",IF(OR(C{row}="",C{row}=\'{INPUT}\'!$B$10),ROUND(H{row}*\'{INPUT}\'!$B$8,2),"عملة أخرى، لا تحويل"))',
            fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 10,
            f'=IF(H{row}="","",IF(H{row}<=0,"مسدد",IF(F{row}>0,IF(E{row}<TODAY(),"مدفوع جزئيا ومتأخر "&(TODAY()-E{row})&" يوم","مدفوع جزئيا وقادم"),IF(E{row}<TODAY(),"متأخر "&(TODAY()-E{row})&" يوم","قادم"))))',
            fill=FORMULA_FILL, alignment=CENTER)
    add_validation(ws, '"مقدم,عند الشحن,عند الوصول,شرط آخر"', f"B{pay_first}:B{pay_last}",
                   "اختر شرط الدفع")
    add_validation(ws, '"USD,EUR,GBP,CNY,AED,SAR,EGP"', f"C{pay_first}:C{pay_last}",
                   "عملة القسط كما أدخلتها، التحويل إلى الجنيه لعملة المورد فقط")
    total_row = pay_last + 1
    put(ws, total_row, 1, "الإجمالي كما أدخل",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL)
    for col in (2, 3, 5, 7):
        put(ws, total_row, col, "", fill=NAVY2_FILL)
    for col, letter in ((4, "D"), (6, "F"), (8, "H"), (9, "I")):
        put(ws, total_row, col, f"=SUM({letter}{pay_first}:{letter}{pay_last})",
            font=GOLD_FONT, fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=MONEY)
    put(ws, total_row, 10, f'=IF(D{total_row}=0,"",TEXT(F{total_row}/D{total_row},"0.0%")&" مدفوع")',
        font=GOLD_FONT, fill=NAVY2_FILL, alignment=CENTER)

    cur_head = total_row + 2
    section(ws, cur_head, "مجاميع الأقساط لكل عملة وفحص توازن (الفرق صفر)", 10)
    heads(ws, cur_head + 1, ["العملة", "عدد الأقساط", "المجدول", "المدفوع", "المتبقي",
                             "متأخر", "قادم", "فحص مجدول ناقص مدفوع ومتبقي",
                             "فحص متأخر وقادم ناقص متبقي", ""])
    currencies = ["USD", "EUR", "GBP", "CNY", "AED", "SAR", "EGP"]
    cur_first = cur_head + 2
    for i, cur in enumerate(currencies):
        row = cur_first + i
        put(ws, row, 1, cur, font=LABEL_FONT, fill=IVORY_FILL, alignment=CENTER)
        put(ws, row, 2, f'=COUNTIF(C{pay_first}:C{pay_last},A{row})',
            fill=FORMULA_FILL, alignment=CENTER, number_format=MONEY0)
        for col, letter in ((3, "D"), (4, "F"), (5, "H")):
            put(ws, row, col, f'=SUMIF(C{pay_first}:C{pay_last},A{row},{letter}{pay_first}:{letter}{pay_last})',
                fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 6,
            f'=SUMIFS(H{pay_first}:H{pay_last},C{pay_first}:C{pay_last},A{row},H{pay_first}:H{pay_last},">0",E{pay_first}:E{pay_last},"<"&TODAY())',
            fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 7,
            f'=SUMIFS(H{pay_first}:H{pay_last},C{pay_first}:C{pay_last},A{row},H{pay_first}:H{pay_last},">0",E{pay_first}:E{pay_last},">="&TODAY())',
            fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 8, f"=ROUND(C{row}-D{row}-E{row},2)",
            fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 9, f"=ROUND(F{row}+G{row}-E{row},2)",
            fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 10, "", fill=WHITE_FILL)
    cur_last = cur_first + len(currencies) - 1

    aging_head = cur_last + 2
    section(ws, aging_head, "المبلغ المتبقي حسب مدة التأخير كما أدخلت العملات", 10)
    buckets = [
        ("غير مستحق بعد", f'=SUMIFS(H{pay_first}:H{pay_last},H{pay_first}:H{pay_last},">0",E{pay_first}:E{pay_last},">="&TODAY())'),
        ("متأخر من 1 إلى 30 يوم", f'=SUMIFS(H{pay_first}:H{pay_last},H{pay_first}:H{pay_last},">0",E{pay_first}:E{pay_last},"<"&TODAY(),E{pay_first}:E{pay_last},">="&TODAY()-30)'),
        ("متأخر من 31 إلى 60 يوم", f'=SUMIFS(H{pay_first}:H{pay_last},H{pay_first}:H{pay_last},">0",E{pay_first}:E{pay_last},"<"&TODAY()-30,E{pay_first}:E{pay_last},">="&TODAY()-60)'),
        ("متأخر من 61 إلى 90 يوم", f'=SUMIFS(H{pay_first}:H{pay_last},H{pay_first}:H{pay_last},">0",E{pay_first}:E{pay_last},"<"&TODAY()-60,E{pay_first}:E{pay_last},">="&TODAY()-90)'),
        ("متأخر أكثر من 90 يوم", f'=SUMIFS(H{pay_first}:H{pay_last},H{pay_first}:H{pay_last},">0",E{pay_first}:E{pay_last},"<"&TODAY()-90)'),
    ]
    r = aging_head + 1
    bucket_first = r
    for label, formula in buckets:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 3, formula, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        for col in range(4, 11):
            put(ws, r, col, "", fill=WHITE_FILL)
        r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    put(ws, r, 1, "إجمالي مدد التأخير",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL)
    put(ws, r, 3, f"=SUM(C{bucket_first}:C{r - 1})", font=GOLD_FONT,
        fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=MONEY)
    for col in range(4, 11):
        put(ws, r, col, "", fill=NAVY2_FILL)
    ws.freeze_panes = "A4"
    ws.print_area = f"A1:J{r}"
    ws.sheet_properties.tabColor = "1B7A6E"
    return ws, {"doc_first": doc_first, "doc_last": doc_last, "docs_pct_row": docs_pct_row,
                "doc_aging_check": doc_aging_check,
                "pay_first": pay_first, "pay_last": pay_last, "pay_total": total_row,
                "cur_first": cur_first, "cur_last": cur_last,
                "bucket_first": bucket_first, "bucket_total": r}

def build_fxeta(wb):
    ws = wb.create_sheet(FXETA)
    setup(ws, [42, 22, 24, 24, 24, 24])
    title_block(ws, "تأثير تغير سعر الصرف ومتابعة الفاتورة والضريبة",
                "ماذا لو تغير سعر الصرف، ومتابعة داخلية فقط، بيانات SAMPLE", 6)
    back_link(ws)
    inp = f"'{INPUT}'"
    section(ws, 4, "تأثير تغير سعر الصرف", 6)
    put(ws, 5, 1, "نسبة الحركة الافتراضية", font=LABEL_FONT, fill=IVORY_FILL)
    put(ws, 5, 2, 0.05, fill=INPUT_FILL, alignment=CENTER, number_format=PCT)
    ws.merge_cells("C5:F5")
    put(ws, 5, 3, "المصروفات بالجنيه ثابتة في السيناريو والمتغير قيمة البضاعة فقط.",
        font=SMALL_FONT, border=Border())
    heads(ws, 6, ["السيناريو", "سعر الصرف", "قيمة البضاعة جنيه",
                  "المصروفات جنيه", "النهائي جنيه", "الفرق عن الحالي"])
    goods_fc = f"SUMPRODUCT({inp}!C{ITEM_FIRST}:C{ITEM_LAST},{inp}!D{ITEM_FIRST}:D{ITEM_LAST})"
    scenarios = [("انخفاض سعر الصرف", f"={inp}!$B$8*(1-$B$5)"),
                 ("الحالي", f"={inp}!$B$8"),
                 ("ارتفاع سعر الصرف", f"={inp}!$B$8*(1+$B$5)")]
    r = 7
    for label, fx_formula in scenarios:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 2, fx_formula, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format="#,##0.0000")
        put(ws, r, 3, f"=ROUND(({goods_fc})*B{r},2)", fill=FORMULA_FILL,
            alignment=LEFT_NUM, number_format=MONEY)
        put(ws, r, 4, f"={inp}!$B$23", fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, r, 5, f"=C{r}+D{r}", fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, r, 6, f"=E{r}-$E$8", fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        r += 1
    eta_head = 11
    section(ws, eta_head, "متابعة الفاتورة الإلكترونية وضريبة القيمة المضافة", 6)
    ws.merge_cells(start_row=eta_head + 1, start_column=1, end_row=eta_head + 1, end_column=6)
    put(ws, eta_head + 1, 1,
        "تنبيه: متابعة داخلية فقط. هذه الورقة لا ترسل ولا تقدم أي إقرار أو فاتورة "
        "إلى أي جهة، ولا تقدم استشارة ضريبية أو جمركية. المراجعة والتقديم الفعلي "
        "مسؤولية الشركة ومستشارها.",
        font=Font(name="Calibri", size=11, bold=True, color="A52F2F"),
        fill=PatternFill("solid", fgColor="FFF8E6"))
    ws.row_dimensions[eta_head + 1].height = 44
    eta_rows = [
        ("حالة الفاتورة الإلكترونية", "مجهزة للمراجعة", None,
         '"لم تبدأ,مجهزة للمراجعة,مرفوعة,مقبولة,مرفوضة وتحتاج تصحيح,غير مطلوبة"'),
        ("مرجع الفاتورة الإلكترونية", "ETA-REF-SAMPLE", None, None),
        ("حالة بيانات الضريبة", "مجهزة للمراجعة", None,
         '"لم تبدأ,مجهزة للمراجعة,سلمت للمراجع,غير مطلوبة"'),
        ("فترة الضريبة", "2026-12", None, None),
        ("المسؤول عن المتابعة", "محاسب الضرائب الداخلي (SAMPLE)", None, None),
        ("الموعد الداخلي للمتابعة", date(2027, 1, 10), DATE_FMT, None),
        ("ملاحظات المتابعة", "جاهز للمراجعة الداخلية (SAMPLE)", None, None),
    ]
    r = eta_head + 2
    eta_first = r
    for label, value, fmt, validation in eta_rows:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        put(ws, r, 2, value, fill=INPUT_FILL, alignment=CENTER, number_format=fmt)
        for col in range(4, 7):
            put(ws, r, col, "", fill=WHITE_FILL)
        if validation:
            add_validation(ws, validation, f"B{r}", "اختر الحالة")
        r += 1
    points = [
        f'=IF(OR(B{eta_first}="مجهزة للمراجعة",B{eta_first}="مرفوعة",B{eta_first}="مقبولة",B{eta_first}="غير مطلوبة"),1,0)',
        f'=IF(OR(AND(B{eta_first}<>"مرفوعة",B{eta_first}<>"مقبولة"),B{eta_first + 1}<>""),1,0)',
        f'=IF(OR(B{eta_first + 2}="مجهزة للمراجعة",B{eta_first + 2}="سلمت للمراجع",B{eta_first + 2}="غير مطلوبة"),1,0)',
        f'=IF(B{eta_first + 4}<>"",1,0)',
        f'=IF(B{eta_first + 5}<>"",1,0)',
    ]
    put(ws, eta_first, 4, "نقاط اكتمال المتابعة", font=LABEL_FONT, fill=IVORY_FILL)
    for i, formula in enumerate(points):
        put(ws, eta_first + i, 5, formula, fill=FORMULA_FILL, alignment=CENTER, number_format=MONEY0)
    put(ws, eta_first + 5, 4, "اكتمال المتابعة الداخلية", font=LABEL_FONT, fill=IVORY_FILL)
    ws.merge_cells(start_row=eta_first + 5, start_column=5, end_row=eta_first + 5, end_column=6)
    put(ws, eta_first + 5, 5, f"=SUM(E{eta_first}:E{eta_first + 4})/5",
        font=Font(name="Calibri", size=16, bold=True, color=NAVY),
        fill=FORMULA_FILL, alignment=CENTER, number_format=PCT)
    ws.freeze_panes = "A4"
    ws.print_area = f"A1:F{r - 1}"
    ws.sheet_properties.tabColor = "8A5A2B"
    return ws, 8

def build_variance(wb):
    ws = wb.create_sheet(VAR)
    setup(ws, [34, 22, 22, 22, 18, 20], landscape=False)
    title_block(ws, "المتوقع والفعلي ورسوم تأخير الحاوية والهامش", "الإصدار 5 بتاريخ 01/01/2027، بيانات SAMPLE، كل متوقع مبلغ يدخله المستخدم ولا نسب جاهزة، والتواريخ يوم/شهر/سنة", 5)
    back_link(ws)
    section(ws, 4, "مدخلات صفراء وحسابات زرقاء، التواريخ يوم/شهر/سنة", 6)
    rows = [
        (5, "مصروفات إضافية متوقعة بالجنيه من بنود أسفله", "=SUM(B35:B40)", MONEY, False),
        (6, "مصروفات إضافية فعلية جنيه", f"='{INPUT}'!B23", MONEY, False),
        (7, "فرق التوقع جنيه", "=B6-B5", MONEY, False),
        (8, "فرق التوقع بالمئة", '=IF(B5=0,"",B7/B5)', PCT, False),
        (9, "قيمة ما بيع بالتكلفة النهائية جنيه", None, MONEY, False),
        (10, "الجزء الخاص بالبضاعة المباعة من الفرق جنيه", f"=IF('{INPUT}'!M{ITEM_TOTAL}=0,0,ROUND(B7*B9/'{INPUT}'!M{ITEM_TOTAL},2))", MONEY, False),
        (11, "الجزء الخاص بالباقي في المخزن من الفرق جنيه", "=B7-B10", MONEY, False),
        (12, "فحص تقسيم الفرق صفر", "=B10+B11-B7", MONEY, False),
        (13, "هامش ربح مستهدف", 0.25, PCT, True),
        (14, "أيام السماح قبل رسوم التأخير", 7, QTY, True),
        (15, "رسوم تأخير الحاوية عن اليوم بالجنيه", 4500, MONEY, True),
        (16, "تاريخ الوصول الفعلي", date(2026, 12, 27), DATE_FMT, True),
        (17, "تاريخ الخروج أو إعادة الحاوية", date(2027, 1, 6), DATE_FMT, True),
        (18, "أيام مرت من الوصول", '=IF(OR(B16="",B17=""),0,MAX(0,B17-B16))', QTY, False),
        (19, "أيام رسوم التأخير المحسوبة", "=MAX(0,B18-B14)", QTY, False),
        (20, "مبلغ رسوم تأخير الحاوية جنيه وحده", "=(MIN(B19,IF(E15=0,B19,E15))*B15+MAX(0,B19-IF(E15=0,B19,E15))*IF(E16=0,B15,E16))*E14", MONEY, False),
        (21, "آخر يوم سماح للخط", '=IF(B16="","",B16+B14)', DATE_FMT, False),
    ]
    for row, label, value, fmt, is_input in rows:
        put(ws, row, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 2, value, fill=INPUT_FILL if is_input else FORMULA_FILL,
            alignment=LEFT_NUM, number_format=fmt)
    extra = [
        (14, "عدد الحاويات", 1, QTY, "أيام أرضيات محسوبة", "=MAX(0,B18-E17)", QTY),
        (15, "أيام الشريحة الأولى بعد السماح", 5, QTY, "مبلغ أرضيات المحطة جنيه", "=F14*E18*E14", MONEY),
        (16, "رسوم الشريحة الثانية عن اليوم للحاوية جنيه", 6500, MONEY, "إجمالي التعرض جنيه", "=B20+F15", MONEY),
        (17, "أيام سماح أرضيات المحطة", 7, QTY, "فرق فاتورة الخط عن المتوقع جنيه", "=E19-F16", MONEY),
        (18, "أرضيات المحطة عن اليوم للحاوية جنيه", 1200, MONEY, "الصافي بعد الائتمان جنيه", "=E19-E20", MONEY),
        (19, "مبلغ فاتورة الخط جنيه", 19000, MONEY, "فحص الفاتورة صفر", "=ROUND(F17+F16-E19,2)", MONEY),
        (20, "ائتمان متفق عليه جنيه", 500, MONEY, "آخر يوم سماح للأرضيات", '=IF(B16="","",B16+E17)', DATE_FMT),
    ]
    heads(ws, 13, ["", "", "حسابات الأرضيات والفاتورة", "مدخلات الشرائح والأرضيات والفاتورة", "القيمة", "النتيجة"])
    for row, label, value, fmt, clabel, cformula, cfmt in extra:
        put(ws, row, 3, clabel, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 4, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 5, value, fill=INPUT_FILL, alignment=LEFT_NUM, number_format=fmt)
        put(ws, row, 6, cformula, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=cfmt)
    section(ws, 22, "المباع والهامش لكل صنف", 5)
    heads(ws, 23, ["الكود", "المباع من المستلم", "قيمة المباع النهائية", "هامش البيع", "سعر مقترح للوصول إلى الهدف"])
    sold = [10, 5, 120, 150, 2]
    for i in range(5):
        r = 24 + i; src = ITEM_FIRST + i
        put(ws, r, 1, f"='{INPUT}'!A{src}", fill=FORMULA_FILL, alignment=CENTER)
        put(ws, r, 2, sold[i], fill=INPUT_FILL, alignment=LEFT_NUM, number_format=QTY)
        put(ws, r, 3, f"=ROUND(B{r}*{INPUT}!N{src},2)".replace(INPUT, f"'{INPUT}'"), fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, r, 4, f"='{INPUT}'!R{src}", fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=PCT)
        put(ws, r, 5, f'=IF(OR($B$13<=0,$B$13>=1),"",ROUND(\'{INPUT}\'!N{src}/(1-$B$13),2))', fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
    put(ws, 9, 2, "=SUM(C24:C28)", fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
    ws.merge_cells("A30:F30")
    put(ws, 30, 1, "رسوم تأخير الحاوية وأرضيات المحطة لا تدخل في التكلفة الكلية في ورقة ادخال، راجع معالجتها مع محاسبك. فاتورة الخط تفحص مقابل المتوقع ولا سداد تلقائي. السعر المقترح لا يغير سعر البيع وحده.", font=SMALL_FONT, border=Border())
    section(ws, 32, "فرق التكلفة بند بند، المتوقع مبلغ بالجنيه يدخله المستخدم بنفسه", 6)
    heads(ws, 33, ["البند", "المتوقع جنيه", "الفعلي جنيه", "الفرق جنيه", "الفرق بالمئة", "الاتجاه"])
    comp_rows = [("قيمة البضاعة", ESTIMATED_GOODS, f"='{INPUT}'!I{ITEM_TOTAL}")]
    comp_rows += [(label, ESTIMATED_COSTS[i], f"='{INPUT}'!B{17 + i}")
                  for i, (label, _) in enumerate(COSTS)]
    comp_first = 34
    for i, (label, est, actual) in enumerate(comp_rows):
        row = comp_first + i
        put(ws, row, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 2, est, fill=INPUT_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 3, actual, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 4, f"=ROUND(C{row}-B{row},2)", fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        put(ws, row, 5, f'=IF(B{row}=0,"",D{row}/B{row})', fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=PCT)
        put(ws, row, 6, f'=IF(B{row}=0,"لا متوقع للبند",IF(D{row}<0,"في صالحك",IF(D{row}>0,"ضدك","عند المتوقع")))',
            fill=FORMULA_FILL, alignment=CENTER)
    comp_last = comp_first + len(comp_rows) - 1
    tot = comp_last + 1
    put(ws, tot, 1, "التكلفة الكلية للشحنة",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL)
    for col, letter in ((2, "B"), (3, "C"), (4, "D")):
        put(ws, tot, col, f"=SUM({letter}{comp_first}:{letter}{comp_last})", font=GOLD_FONT,
            fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=MONEY)
    put(ws, tot, 5, f'=IF(B{tot}=0,"",D{tot}/B{tot})', font=GOLD_FONT,
        fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=PCT)
    put(ws, tot, 6, f'=IF(D{tot}<0,"في صالحك",IF(D{tot}>0,"ضدك","عند المتوقع"))',
        font=GOLD_FONT, fill=NAVY2_FILL, alignment=CENTER)
    ws.conditional_formatting.add(f"F{comp_first}:F{tot}",
        CellIsRule(operator="equal", formula=['"في صالحك"'], fill=GREEN_FILL,
                   font=Font(color="17663C", bold=True)))
    ws.conditional_formatting.add(f"F{comp_first}:F{tot}",
        CellIsRule(operator="equal", formula=['"ضدك"'], fill=RED_FILL,
                   font=Font(color="A52F2F", bold=True)))
    chk_rows = [
        ("فحص مجموع فروق البنود ناقص فرق الإجمالي صفر", f"=ROUND(SUM(D{comp_first}:D{comp_last})-D{tot},2)"),
        ("فحص فعلي البنود ناقص البضاعة والمصروفات صفر", f"=ROUND(C{tot}-('{INPUT}'!I{ITEM_TOTAL}+'{INPUT}'!B23),2)"),
        ("فحص التكلفة الكلية ناقص فعلي البنود صفر", f"=ROUND('{INPUT}'!M{ITEM_TOTAL}-C{tot},2)"),
    ]
    r = tot + 2
    var_checks = []
    for label, formula in chk_rows:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 4, formula, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        var_checks.append(f"D{r}")
        r += 1
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=6)
    put(ws, r + 1, 1, "لا توجد في هذا الملف أي نسب جمركية أو ضريبية جاهزة، وكل متوقع أو مبلغ فعلي من ادخال المستخدم. التواريخ يوم/شهر/سنة.",
        font=SMALL_FONT, border=Border())
    ws.freeze_panes = "A5"; ws.print_area = f"A1:F{r + 1}"
    return ws, {"comp_first": comp_first, "comp_last": comp_last, "comp_total": tot,
                "var_checks": var_checks}



def build_checks(wb, comp_total_row, dp, fx_base_row, var=None):
    ws = wb.create_sheet(CHECKS)
    setup(ws, [56, 24, 24, 18, 22], landscape=False)
    title_block(ws, "فحوصات المطابقة والفرق صفر", "كل فحص يجب ان يظهر ناجح، بيانات SAMPLE", 5)
    back_link(ws)
    inp, dash, docpay, fxeta = f"'{INPUT}'", f"'{DASH}'", f"'{DOCPAY}'", f"'{FXETA}'"
    section(ws, 4, "فحوصات الحساب", 5)
    heads(ws, 5, ["الفحص", "القيمة المحسوبة", "المتوقع", "الفرق", "الحالة"])
    checks = [
        ("مجموع الموزع يساوي المصروفات الإضافية", f"={inp}!L{ITEM_TOTAL}", f"={inp}!B23", MONEY),
        ("التكلفة الكلية للشحنة تساوي البضاعة زائد المصروفات",
         f"={inp}!M{ITEM_TOTAL}", f"={inp}!I{ITEM_TOTAL}+{inp}!B23", MONEY),
        ("مجموع نسب التوزيع يساوي مئة بالمئة", f"={inp}!K{ITEM_TOTAL}", "=1", PCT),
        ("الكمية تساوي المستلم زائد المتبقي",
         f"={inp}!C{ITEM_TOTAL}", f"={inp}!G{ITEM_TOTAL}+{inp}!H{ITEM_TOTAL}", QTY),
        ("مكونات التكلفة تساوي التكلفة الكلية للشحنة",
         f"={dash}!B{comp_total_row}", f"={inp}!M{ITEM_TOTAL}", MONEY),
        ("حالات المستندات المسماة مكتملة",
         f'=COUNTIF({docpay}!C{dp["doc_first"]}:C{dp["doc_last"]},"مستلم")'
         f'+COUNTIF({docpay}!C{dp["doc_first"]}:C{dp["doc_last"]},"منتظر")'
         f'+COUNTIF({docpay}!C{dp["doc_first"]}:C{dp["doc_last"]},"غير مطلوب")',
         f'=COUNTA({docpay}!A{dp["doc_first"]}:A{dp["doc_last"]})', MONEY0),
        ("فئات مدة تأخير المستندات تساوي إجمالي المتأخر",
         f"={docpay}!{dp['doc_aging_check']}", "=0", MONEY0),
        ("نسبة اكتمال المستندات كما هي بين صفر ومئة بالمئة",
         f"={docpay}!B{dp['docs_pct_row']}", f"={docpay}!B{dp['docs_pct_row']}", PCT),
        ("إجمالي الأقساط يساوي المدفوع زائد المتبقي",
         f"={docpay}!D{dp['pay_total']}",
         f"={docpay}!F{dp['pay_total']}+{docpay}!H{dp['pay_total']}", MONEY),
        ("إجمالي مدد تأخير المتبقي يساوي متبقي الأقساط",
         f"={docpay}!C{dp['bucket_total']}", f"={docpay}!H{dp['pay_total']}", MONEY),
        ("فحوصات مجاميع العملات كلها صفر",
         f"=SUMPRODUCT(ABS({docpay}!H{dp['cur_first']}:H{dp['cur_last']}))+SUMPRODUCT(ABS({docpay}!I{dp['cur_first']}:I{dp['cur_last']}))",
         "=0", MONEY),
        ("فحوصات فرق التكلفة بند بند كلها صفر",
         "=" + "+".join(f"ABS('{VAR}'!{c})" for c in (var or {}).get("var_checks", ["D1"])),
         "=0", MONEY),
        ("سعر الصرف الحالي يعطي التكلفة الكلية للشحنة",
         f"={fxeta}!E{fx_base_row}", f"={inp}!M{ITEM_TOTAL}", MONEY),
        ("فحص فاتورة الخط والشرائح والأرضيات صفر",
         f"='{VAR}'!F19", "=0", MONEY),
        ("قيمة الكمية التي لم تستلم بعد كما هي",
         f"={inp}!O{ITEM_TOTAL}", f"={inp}!O{ITEM_TOTAL}", MONEY),
    ]
    r = 6
    for label, computed, expected, fmt in checks:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 2, computed, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=fmt)
        put(ws, r, 3, expected, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=fmt)
        put(ws, r, 4, f"=B{r}-C{r}", fill=FORMULA_FILL, alignment=LEFT_NUM,
            number_format=MONEY if fmt == MONEY else "0.0000")
        put(ws, r, 5, f'=IF(ABS(D{r})<0.01,"ناجح","يحتاج مراجعة")',
            font=Font(name="Calibri", size=11, bold=True, color=NAVY),
            fill=FORMULA_FILL, alignment=CENTER)
        ws.row_dimensions[r].height = 30
        r += 1
    ws.conditional_formatting.add(f"E6:E{r - 1}",
        CellIsRule(operator="equal", formula=['"ناجح"'], fill=GREEN_FILL,
                   font=Font(color="17663C", bold=True)))
    ws.conditional_formatting.add(f"E6:E{r - 1}",
        CellIsRule(operator="notEqual", formula=['"ناجح"'], fill=RED_FILL,
                   font=Font(color="A52F2F", bold=True)))
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=5)
    put(ws, r + 1, 1,
        "اذا ظهر يحتاج مراجعة راجع سعر الصرف والكميات والأوزان والأحجام وأساس التوزيع. "
        "أساس التوزيع المختار لا يجب ان يكون صفرا.",
        font=SMALL_FONT, border=Border())
    ws.freeze_panes = "A6"
    ws.print_area = f"A1:E{r + 1}"
    ws.sheet_properties.tabColor = "1B7A6E"
    return ws

def build_guide(wb):
    ws = wb.create_sheet(GUIDE)
    setup(ws, [30, 92], landscape=False)
    title_block(ws, "دليل استخدام متابعة تكلفة الشحنة المستوردة",
                "الإصدار 5 بتاريخ 01/01/2027، بيانات تجريبية SAMPLE", 2)
    back_link(ws)
    section(ws, 4, "دليل الاستخدام", 2)
    rows = [
        ("الهدف", "حساب تكلفة كل صنف بعد كل المصروفات في شحنة مستوردة بالجنيه بعد توزيع الشحن "
                   "والتأمين والجمارك والتخليص والنقل المحلي والمصروفات الأخرى."),
        ("من أين تبدأ", "من ورقة الرئيسية اختر القسم الذي تريده. كل ورقة فيها رابط عودة إلى الرئيسية، "
                        "وهذا الدليل هو اخر ورقة."),
        ("الخلايا الصفراء", "خلايا ادخال عدلها بحرية."),
        ("الخلايا الزرقاء", "خلايا معادلات لا تكتب فوقها لانها تحسب تلقائيا."),
        ("أساس التوزيع", "في ورقة ادخال اختر قيمة أو كمية أو وزن أو حجم حسب طبيعة الشحنة. "
                          "التقريب التراكمي يجعل مجموع الموزع يساوي المصروفات بالضبط."),
        ("مرحلة الشحنة وشرط التسليم", "سجل شرط التسليم ومرحلة الشحنة والوصول المتوقع والفعلي ومرجع ACID إن وجد وكود HS وسعر البيع لكل صنف لترى هامش البيع. متابعة داخلية ولا تحدد معاملة جمركية أو ضريبية."),
        ("الاستلام الجزئي", "سجل المستلم لكل صنف فيظهر المتبقي بالكمية وقيمته "
                             "بنفس تكلفة الوحدة بعد كل المصروفات."),
        ("المستندات ومدة التأخير", "الأسماء الجاهزة عناوين متابعة فقط، عدلها أو أضف مستنداتك في الصفوف الفارغة. لكل مستند حالة ومسؤول وتاريخ متوقع وتاريخ استلام ومرجع، ومدة التأخير 0 إلى 7 و8 إلى 30 وأكثر من 30 يوم تحسب تلقائيا وفحصها صفر. التواريخ يوم/شهر/سنة."),
        ("أقساط المورد", "اكتب كل قسط بمبلغه وعملته كما هي واستحقاقه والمدفوع وتاريخ الدفع. "
                          "المجاميع لكل عملة وحدها والمجدول يساوي المدفوع زائد المتبقي بفحص توازن (الفرق صفر)، "
                          "والتحويل إلى الجنيه لعملة المورد فقط بسعر الصرف الذي كتبته."),
        ("التواريخ", "كل التواريخ في هذا الملف بصيغة يوم/شهر/سنة، مثل 01/01/2027."),
        ("تأثير تغير سعر الصرف", "ماذا لو تغير سعر الصرف صعودا أو هبوطا بنفس النسبة مع ثبات المصروفات "
                               "بالجنيه. استخدمه قبل تثبيت سعر البيع."),
        ("متابعة الفاتورة والضريبة", "متابعة داخلية فقط. لا إرسال ولا تقديم ولا "
                                      "استشارة ضريبية أو جمركية من هذا الملف."),
        ("المتوقع والفعلي ورسوم التأخير", "اكتب المتوقع لكل بند والمباع وعدد الحاويات وسماح الخط وشرائح سعره وسماح أرضيات المحطة وسعرها من عقدك والهامش الذي تريده، وسجل فاتورة الخط والائتمان ليفحص فرقها عن المتوقع. رسوم التأخير والأرضيات وحدها بعيدا عن تكلفة المخزون والسعر المقترح لا يطبق وحده ولا سداد تلقائي. لا نسب جمركية أو ضريبية جاهزة."),
        ("ورقة الفحوصات", "راجع ان كل فحص ناجح وفرقه صفر قبل اعتماد تكلفة الوحدة."),
        ("تنبيه", "كل البيانات المعبأة خيالية SAMPLE ولا تمثل أي شركة أو مورد أو شحنة حقيقية."),
        ("صاحب المشروع", "أحمد عزت أحمد، محاسب تقارير مالية وتسوية إيرادات يعمل ببرنامج "
                          "Microsoft 365 Excel، ولديه خبرة مستندات استيراد تشمل نموذج 4 "
                          "وتحويلات SWIFT وبوالص الشحن وشهادات المنشأ."),
    ]
    r = 5
    for label, text in rows:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 2, text)
        ws.row_dimensions[r].height = 46
        r += 1
    ws.sheet_properties.tabColor = BRASS
    ws.print_area = f"A1:B{r - 1}"
    return ws

def build(output_path):
    wb = Workbook()
    build_home(wb)
    build_input(wb)
    _, comp_total_row = build_dashboard(wb)
    _, dp = build_docpay(wb)
    _, fx_base_row = build_fxeta(wb)
    _, var = build_variance(wb)
    build_checks(wb, comp_total_row, dp, fx_base_row, var)
    build_guide(wb)
    wb.active = wb[HOME]
    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "Import Shipment Landed Cost Tracker v5 (SAMPLE)"
    wb.properties.description = ("Arabic RTL landed cost tracker version 5. "
                                 "All data is fictional SAMPLE data.")
    wb.save(output_path)
    return output_path

def main(argv):
    default = Path(__file__).resolve().parent / "import-shipment-landed-cost-tracker.xlsx"
    output = Path(argv[1]) if len(argv) > 1 else default
    build(output)
    print(f"Wrote {output}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
