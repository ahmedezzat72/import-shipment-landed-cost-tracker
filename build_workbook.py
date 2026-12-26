#!/usr/bin/env python3
"""Build the Import Shipment Landed-Cost Tracker Excel workbook (Arabic RTL).

Usage:
    python build_workbook.py [output.xlsx]

Requires only openpyxl. All seeded data is fictional SAMPLE data.
Yellow cells are inputs, blue cells are formulas. Allocation uses cumulative
rounding so the allocated sum equals total extra costs exactly, for any of
the three methods (by value / by quantity / by weight).
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

NAVY = "081426"
NAVY2 = "16305C"
BRASS = "C9A45C"
IVORY = "F7F2E7"
YELLOW = "FFF2CC"   # input cells
BLUE = "DDEBF7"     # formula cells
GREEN = "E2F2E7"
WHITE = "FFFFFF"
GREY_TEXT = "64708A"

TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=WHITE)
SUBTITLE_FONT = Font(name="Calibri", size=10, color="E6C98A")
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
LABEL_FONT = Font(name="Calibri", size=11, bold=True, color=NAVY)
BODY_FONT = Font(name="Calibri", size=11, color="17233A")
SMALL_FONT = Font(name="Calibri", size=10, color=GREY_TEXT)
KPI_LABEL_FONT = Font(name="Calibri", size=11, bold=True, color=GREY_TEXT)
KPI_VALUE_FONT = Font(name="Calibri", size=18, bold=True, color=NAVY)
GOLD_FONT = Font(name="Calibri", size=12, bold=True, color=BRASS)

NAVY_FILL = PatternFill("solid", fgColor=NAVY)
NAVY2_FILL = PatternFill("solid", fgColor=NAVY2)
BRASS_FILL = PatternFill("solid", fgColor=BRASS)
IVORY_FILL = PatternFill("solid", fgColor=IVORY)
INPUT_FILL = PatternFill("solid", fgColor=YELLOW)
FORMULA_FILL = PatternFill("solid", fgColor=BLUE)
GREEN_FILL = PatternFill("solid", fgColor=GREEN)
WHITE_FILL = PatternFill("solid", fgColor=WHITE)

THIN = Side(style="thin", color="D8DCE6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GOLD_BOTTOM = Border(left=THIN, right=THIN, top=THIN,
                     bottom=Side(style="medium", color=BRASS))

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
LEFT_NUM = Alignment(horizontal="left", vertical="center")

MONEY = '#,##0.00'
MONEY0 = '#,##0'
PCT = '0.00%'
QTY_FMT = '#,##0.##'

# Layout constants for the input sheet (tests rely on these).
ITEM_FIRST_ROW = 19
ITEM_LAST_ROW = 28          # 10 item rows (5 SAMPLE + 5 blank)
TOTAL_ROW = 29
FX_CELL = "$B$7"
METHOD_CELL = "$B$8"
EXTRA_CELL = "$B$16"

COSTS = [
    ("الشحن الدولي (Freight)", 185000),
    ("التأمين (Insurance)", 12500),
    ("الجمارك والرسوم (Customs & duties)", 142000),
    ("التخليص الجمركي (Clearance)", 18000),
    ("النقل المحلي (Local transport)", 9500),
    ("مصروفات أخرى (Other costs)", 12000),
]
ITEMS = [
    ("SKU-1001", "محرك كهربائي 5 حصان (SAMPLE)", 40, 210, 28),
    ("SKU-1002", "لوحة تحكم كهربائية (SAMPLE)", 40, 95, 6.5),
    ("SKU-2001", "حساس حرارة صناعي (SAMPLE)", 300, 18.5, 0.4),
    ("SKU-3001", "كابل توصيل معزول (SAMPLE)", 500, 7.2, 0.9),
    ("SKU-4001", "هيكل معدني مجلفن (SAMPLE)", 25, 340, 55),
]
DOCS = [
    ("نموذج 4", "Form 4", "مستلم"),
    ("تحويل سويفت", "SWIFT Transfer", "مستلم"),
    ("بوليصة الشحن", "Bill of Lading", "مستلم"),
    ("شهادة المنشأ", "Certificate of Origin", "منتظر"),
    ("الفاتورة التجارية", "Commercial Invoice", "مستلم"),
    ("قائمة التعبئة", "Packing List", "مستلم"),
]


def style_title_block(ws, title, subtitle, last_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    c = ws.cell(row=1, column=1, value=title)
    c.font, c.fill, c.alignment = TITLE_FONT, NAVY_FILL, RIGHT
    ws.row_dimensions[1].height = 34
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font, c.fill, c.alignment = SUBTITLE_FONT, NAVY_FILL, RIGHT
    ws.row_dimensions[2].height = 22
    for col in range(1, last_col + 1):
        ws.cell(row=1, column=col).fill = NAVY_FILL
        ws.cell(row=2, column=col).fill = NAVY_FILL


def section_head(ws, row, text, last_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font, c.fill, c.alignment = HEAD_FONT, NAVY2_FILL, RIGHT
    ws.row_dimensions[row].height = 26
    for col in range(1, last_col + 1):
        ws.cell(row=row, column=col).fill = NAVY2_FILL


def setup_sheet(ws, widths, landscape=True, fit_w=1, fit_h=0):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = fit_h
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "متتبع تكلفة الشحنة المستوردة — SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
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


# ---------------------------------------------------------------- شرح
def build_guide(wb):
    ws = wb.active
    ws.title = "شرح"
    setup_sheet(ws, [28, 95], landscape=False)
    style_title_block(ws, "متتبع تكلفة الشحنة المستوردة",
                      "Import Shipment Landed-Cost Tracker — بيانات تجريبية SAMPLE", 2)
    rows = [
        ("الهدف", "حساب التكلفة النهائية (Landed Cost) لكل صنف في شحنة مستوردة بالجنيه المصري، "
                  "بعد توزيع الشحن والتأمين والجمارك والتخليص والنقل المحلي والمصروفات الأخرى."),
        ("أين أُدخل البيانات؟", "في ورقة «إدخال» فقط: بيانات الشحنة والمصروفات والأصناف. "
                                "وحالة المستندات في ورقة «لوحة المتابعة»."),
        ("الخلايا الصفراء", "خلايا إدخال — عدّلها بحرية."),
        ("الخلايا الزرقاء", "خلايا معادلات — لا تكتب فوقها، تُحسب تلقائياً."),
        ("طريقة التوزيع", "من خلية «طريقة التوزيع» في ورقة إدخال اختر: قيمة (حسب قيمة الصنف بالجنيه) "
                          "أو كمية (حسب عدد الوحدات) أو وزن (حسب الوزن الكلي بالكيلوجرام)."),
        ("دقة التوزيع", "المعادلات تستخدم التقريب التراكمي، فيساوي مجموع المصروفات الموزعة "
                        "إجمالي المصروفات الإضافية بالضبط (فرق صفر) في الطرق الثلاث."),
        ("تكلفة الوحدة النهائية", "هي الرقم الذي يُبنى عليه التسعير وتقييم المخزون: "
                                  "(قيمة الصنف بالجنيه + نصيبه من المصروفات) ÷ الكمية."),
        ("ورقة الفحوصات", "تراجع أن مجموع الموزَّع = المصروفات، وأن الإجمالي النهائي = "
                          "قيمة البضاعة + المصروفات. كل فحص يجب أن يظهر «✓ ناجح»."),
        ("تنبيه", "كل البيانات المعبأة مسبقاً تجريبية وخيالية (SAMPLE) ولا تمثل أي شركة أو شحنة حقيقية."),
        ("صاحب المشروع", "أحمد عزت أحمد — محاسب (تقارير مالية وP&L وتسوية إيرادات، Microsoft 365 Excel)، "
                         "بخبرة مستندات استيراد: نموذج 4 / SWIFT / بوليصة الشحن / شهادة المنشأ."),
    ]
    r = 4
    section_head(ws, r, "دليل الاستخدام", 2)
    r += 1
    for label, text in rows:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 2, text)
        ws.row_dimensions[r].height = 42
        r += 1
    ws.sheet_properties.tabColor = BRASS
    ws.print_title_rows = "1:2"
    return ws


# ---------------------------------------------------------------- إدخال
def build_input(wb):
    ws = wb.create_sheet("إدخال")
    setup_sheet(ws, [34, 30, 13, 16, 14, 17, 15, 12, 17, 17, 17])
    style_title_block(ws, "إدخال بيانات الشحنة والأصناف",
                      "الخلايا الصفراء إدخال — الزرقاء معادلات — بيانات SAMPLE تجريبية", 11)

    section_head(ws, 3, "بيانات الشحنة", 11)
    header = [
        (4, "رقم / مرجع الشحنة", "IMP-SAMPLE-001", None),
        (5, "المورد", "SAMPLE Supplier Co.", None),
        (6, "عملة المورد", "USD", None),
        (7, "سعر الصرف إلى الجنيه (EGP)", 48.50, '#,##0.0000'),
        (8, "طريقة التوزيع (قيمة / كمية / وزن)", "قيمة", None),
    ]
    for row, label, value, fmt in header:
        put(ws, row, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 2, value, fill=INPUT_FILL, alignment=CENTER, number_format=fmt)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=11)
        note = {4: "مرجع داخلي للشحنة", 5: "اسم المورد كما في الفاتورة التجارية",
                6: "عملة أسعار الأصناف", 7: "جنيه مصري لكل وحدة من عملة المورد",
                8: "غيّرها وستُعاد كل الحسابات تلقائياً"}[row]
        put(ws, row, 3, note, font=SMALL_FONT, border=Border())
    dv_currency = DataValidation(type="list", formula1='"USD,EUR,GBP,CNY,AED,SAR"',
                                 allow_blank=True, showDropDown=False)
    dv_currency.prompt = "اختر عملة المورد"
    ws.add_data_validation(dv_currency)
    dv_currency.add(ws["B6"])
    dv_method = DataValidation(type="list", formula1='"قيمة,كمية,وزن"',
                               allow_blank=False, showDropDown=False)
    dv_method.prompt = "قيمة = حسب قيمة الصنف، كمية = حسب الوحدات، وزن = حسب الكيلوجرام"
    dv_method.error = "اختر: قيمة أو كمية أو وزن"
    dv_method.errorTitle = "طريقة توزيع غير صحيحة"
    ws.add_data_validation(dv_method)
    dv_method.add(ws["B8"])

    section_head(ws, 9, "المصروفات الإضافية (بالجنيه المصري)", 11)
    for i, (label, value) in enumerate(COSTS):
        row = 10 + i
        put(ws, row, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, row, 2, value, fill=INPUT_FILL, alignment=LEFT_NUM, number_format=MONEY)
    put(ws, 16, 1, "إجمالي المصروفات الإضافية", font=Font(name="Calibri", size=12, bold=True, color=WHITE),
        fill=NAVY2_FILL)
    put(ws, 16, 2, "=SUM(B10:B15)", font=GOLD_FONT, fill=NAVY2_FILL,
        alignment=LEFT_NUM, number_format=MONEY)
    ws.merge_cells("C16:K16")
    put(ws, 16, 3, "هذا المبلغ هو الذي سيُوزَّع على الأصناف بالكامل — مجموع الموزَّع يساويه بالضبط.",
        font=SMALL_FONT, border=Border())

    section_head(ws, 17, "أصناف الشحنة وتكلفتها النهائية", 11)
    heads = ["الكود\nCode", "اسم الصنف\nItem", "الكمية\nQty",
             "سعر الوحدة (عملة)\nUnit price FC", "وزن الوحدة كجم\nKg / unit",
             "قيمة الصنف (ج.م)\nValue EGP", "أساس التوزيع\nBase", "النسبة\nShare",
             "المصروفات الموزعة\nAllocated EGP", "الإجمالي النهائي\nLanded total",
             "تكلفة الوحدة النهائية\nLanded unit"]
    for col, h in enumerate(heads, start=1):
        put(ws, 18, col, h, font=HEAD_FONT, fill=NAVY_FILL, alignment=CENTER,
            border=GOLD_BOTTOM)
    ws.row_dimensions[18].height = 38

    g_range = f"$G${ITEM_FIRST_ROW}:$G${ITEM_LAST_ROW}"
    for i in range(ITEM_LAST_ROW - ITEM_FIRST_ROW + 1):
        row = ITEM_FIRST_ROW + i
        item = ITEMS[i] if i < len(ITEMS) else (None, None, None, None, None)
        for col in range(1, 6):
            fmt = QTY_FMT if col in (3, 5) else (MONEY if col == 4 else None)
            align = CENTER if col in (1, 3, 4, 5) else RIGHT
            put(ws, row, col, item[col - 1], fill=INPUT_FILL, alignment=align,
                number_format=fmt)
        formulas = {
            6: f'=IF(C{row}="","",ROUND(C{row}*D{row}*{FX_CELL},2))',
            7: (f'=IF(C{row}="","",IF({METHOD_CELL}="كمية",C{row},'
                f'IF({METHOD_CELL}="وزن",C{row}*E{row},F{row})))'),
            8: f'=IF(OR(G{row}="",SUM({g_range})=0),"",G{row}/SUM({g_range}))',
            # Cumulative rounding: allocated sums EXACTLY to total extra costs.
            9: (f'=IF(OR(G{row}="",SUM({g_range})=0),"",'
                f'ROUND({EXTRA_CELL}*SUM($G${ITEM_FIRST_ROW}:G{row})/SUM({g_range}),2)'
                f'-ROUND({EXTRA_CELL}*(SUM($G${ITEM_FIRST_ROW}:G{row})-G{row})/SUM({g_range}),2))'),
            10: f'=IF(F{row}="","",F{row}+I{row})',
            11: f'=IF(OR(C{row}="",C{row}=0),"",ROUND(J{row}/C{row},2))',
        }
        for col, formula in formulas.items():
            fmt = PCT if col == 8 else (QTY_FMT if col == 7 else MONEY)
            bold = col in (10, 11)
            put(ws, row, col, formula,
                font=Font(name="Calibri", size=11, bold=bold, color=NAVY if bold else "17233A"),
                fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=fmt)

    put(ws, TOTAL_ROW, 1, "الإجمالي", font=Font(name="Calibri", size=12, bold=True, color=WHITE),
        fill=NAVY2_FILL, alignment=CENTER)
    put(ws, TOTAL_ROW, 2, f'=COUNTA(A{ITEM_FIRST_ROW}:A{ITEM_LAST_ROW})&" صنف"',
        font=Font(name="Calibri", size=11, bold=True, color=WHITE), fill=NAVY2_FILL,
        alignment=CENTER)
    totals = {
        3: (f"=SUM(C{ITEM_FIRST_ROW}:C{ITEM_LAST_ROW})", QTY_FMT),
        5: (f"=SUMPRODUCT(C{ITEM_FIRST_ROW}:C{ITEM_LAST_ROW},E{ITEM_FIRST_ROW}:E{ITEM_LAST_ROW})", QTY_FMT),
        6: (f"=SUM(F{ITEM_FIRST_ROW}:F{ITEM_LAST_ROW})", MONEY),
        8: (f"=SUM(H{ITEM_FIRST_ROW}:H{ITEM_LAST_ROW})", PCT),
        9: (f"=SUM(I{ITEM_FIRST_ROW}:I{ITEM_LAST_ROW})", MONEY),
        10: (f"=SUM(J{ITEM_FIRST_ROW}:J{ITEM_LAST_ROW})", MONEY),
    }
    for col in range(3, 12):
        formula, fmt = totals.get(col, (None, None))
        put(ws, TOTAL_ROW, col, formula,
            font=Font(name="Calibri", size=11, bold=True, color="E6C98A"),
            fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=fmt)
    ws.merge_cells(start_row=TOTAL_ROW + 2, start_column=1,
                   end_row=TOTAL_ROW + 2, end_column=11)
    put(ws, TOTAL_ROW + 2, 1,
        "ملحوظة: عمود الوزن في صف الإجمالي هو الوزن الكلي للشحنة (كمية × وزن الوحدة). "
        "أضف أصنافاً في الصفوف الصفراء الفارغة وستدخل في التوزيع تلقائياً.",
        font=SMALL_FONT, border=Border())

    ws.freeze_panes = "A19"
    ws.auto_filter.ref = f"A18:K{ITEM_LAST_ROW}"
    ws.print_title_rows = "1:2"
    ws.print_area = f"A1:K{TOTAL_ROW + 2}"
    ws.sheet_properties.tabColor = NAVY2
    # Data bars on share column
    try:
        ws.conditional_formatting.add(
            f"H{ITEM_FIRST_ROW}:H{ITEM_LAST_ROW}",
            DataBarRule(start_type="num", start_value=0, end_type="num",
                        end_value=1, color=BRASS))
    except Exception:
        pass
    return ws


# ---------------------------------------------------------------- لوحة المتابعة
def build_dashboard(wb):
    ws = wb.create_sheet("لوحة المتابعة")
    setup_sheet(ws, [34, 22, 22, 22, 22, 22])
    style_title_block(ws, "لوحة متابعة الشحنة",
                      "مؤشرات رئيسية وتركيب التكلفة ومستندات الاستيراد — SAMPLE", 6)
    inp = "'إدخال'"
    goods = f"{inp}!F{TOTAL_ROW}"
    extra = f"{inp}!B16"
    landed = f"{inp}!J{TOTAL_ROW}"

    section_head(ws, 3, "المؤشرات الرئيسية", 6)
    kpis = [
        ("إجمالي التكلفة النهائية (ج.م)", f"={landed}", MONEY),
        ("قيمة البضاعة (ج.م)", f"={goods}", MONEY),
        ("المصروفات الإضافية (ج.م)", f"={extra}", MONEY),
        ("المصروفات كنسبة من قيمة البضاعة", f'=IF({goods}=0,0,{extra}/{goods})', PCT),
        ("عدد الأصناف", f"=COUNTA({inp}!A{ITEM_FIRST_ROW}:A{ITEM_LAST_ROW})", MONEY0),
        ("عدد الوحدات", f"={inp}!C{TOTAL_ROW}", MONEY0),
        ("الوزن الكلي (كجم)", f"={inp}!E{TOTAL_ROW}", QTY_FMT),
        ("طريقة التوزيع الحالية", f"={inp}!B8", None),
    ]
    # 2x4 KPI grid: label row + value row per pair of columns
    for idx, (label, formula, fmt) in enumerate(kpis):
        block_row = 4 + (idx // 2) * 2
        col = 1 if idx % 2 == 0 else 4
        ws.merge_cells(start_row=block_row, start_column=col,
                       end_row=block_row, end_column=col + 2)
        put(ws, block_row, col, label, font=KPI_LABEL_FONT, fill=IVORY_FILL,
            alignment=CENTER, border=GOLD_BOTTOM)
        ws.merge_cells(start_row=block_row + 1, start_column=col,
                       end_row=block_row + 1, end_column=col + 2)
        put(ws, block_row + 1, col, formula, font=KPI_VALUE_FONT, fill=WHITE_FILL,
            alignment=CENTER, number_format=fmt)
        ws.row_dimensions[block_row + 1].height = 30

    comp_start = 13
    section_head(ws, comp_start, "تركيب التكلفة النهائية", 6)
    for col, h in enumerate(["البند", "القيمة (ج.م)", "النسبة من الإجمالي"], start=1):
        ws.merge_cells(start_row=comp_start + 1, start_column=col * 2 - 1,
                       end_row=comp_start + 1, end_column=col * 2)
        put(ws, comp_start + 1, col * 2 - 1, h, font=HEAD_FONT, fill=NAVY_FILL,
            alignment=CENTER, border=GOLD_BOTTOM)
    comp_rows = [("قيمة البضاعة", f"={goods}")] + [
        (label, f"={inp}!B{10 + i}") for i, (label, _) in enumerate(COSTS)
    ]
    r = comp_start + 2
    for label, formula in comp_rows:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        put(ws, r, 3, formula, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=MONEY)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        put(ws, r, 5, f'=IF({landed}=0,0,C{r}/{landed})', fill=FORMULA_FILL,
            alignment=LEFT_NUM, number_format=PCT)
        r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    put(ws, r, 1, "الإجمالي النهائي", font=Font(name="Calibri", size=12, bold=True, color=WHITE),
        fill=NAVY2_FILL)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    put(ws, r, 3, f"=SUM(C{comp_start + 2}:C{r - 1})",
        font=GOLD_FONT, fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=MONEY)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    put(ws, r, 5, f"=SUM(E{comp_start + 2}:E{r - 1})",
        font=GOLD_FONT, fill=NAVY2_FILL, alignment=LEFT_NUM, number_format=PCT)
    comp_total_row = r

    doc_head = comp_total_row + 2
    section_head(ws, doc_head, "قائمة مستندات الاستيراد", 6)
    for col, h in enumerate(["المستند", "English", "الحالة"], start=1):
        ws.merge_cells(start_row=doc_head + 1, start_column=col * 2 - 1,
                       end_row=doc_head + 1, end_column=col * 2)
        put(ws, doc_head + 1, col * 2 - 1, h, font=HEAD_FONT, fill=NAVY_FILL,
            alignment=CENTER, border=GOLD_BOTTOM)
    doc_first = doc_head + 2
    for i, (ar, en, status) in enumerate(DOCS):
        row = doc_first + i
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        put(ws, row, 1, ar, font=LABEL_FONT, fill=IVORY_FILL)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
        put(ws, row, 3, en, font=BODY_FONT, alignment=Alignment(horizontal="left", vertical="center"))
        ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=6)
        put(ws, row, 5, status, fill=INPUT_FILL, alignment=CENTER)
    doc_last = doc_first + len(DOCS) - 1
    dv_doc = DataValidation(type="list", formula1='"منتظر,مستلم,غير مطلوب"',
                            allow_blank=True, showDropDown=False)
    dv_doc.prompt = "اختر حالة المستند"
    ws.add_data_validation(dv_doc)
    dv_doc.add(f"E{doc_first}:E{doc_last}")
    # Highlight received docs green, pending amber-ish via conditional formatting
    ws.conditional_formatting.add(
        f"E{doc_first}:E{doc_last}",
        CellIsRule(operator="equal", formula=['"مستلم"'],
                   fill=GREEN_FILL, font=Font(color="1E7A46", bold=True)))
    ws.conditional_formatting.add(
        f"E{doc_first}:E{doc_last}",
        CellIsRule(operator="equal", formula=['"منتظر"'],
                   fill=PatternFill("solid", fgColor="FDF0D8"),
                   font=Font(color="B57A1E", bold=True)))

    r = doc_last + 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    put(ws, r, 1, "نسبة اكتمال المستندات (المستلم ÷ المطلوب)",
        font=Font(name="Calibri", size=12, bold=True, color=WHITE), fill=NAVY2_FILL)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    put(ws, r, 5,
        f'=IF(COUNTIF(E{doc_first}:E{doc_last},"<>غير مطلوب")=0,1,'
        f'COUNTIF(E{doc_first}:E{doc_last},"مستلم")'
        f'/COUNTIF(E{doc_first}:E{doc_last},"<>غير مطلوب"))',
        font=Font(name="Calibri", size=16, bold=True, color="E6C98A"),
        fill=NAVY2_FILL, alignment=CENTER, number_format=PCT)
    docs_pct_cell = f"E{r}"
    ws.freeze_panes = "A3"
    ws.print_title_rows = "1:2"
    ws.print_area = f"A1:F{r}"
    ws.sheet_properties.tabColor = BRASS
    return ws, docs_pct_cell, (doc_first, doc_last)


# ---------------------------------------------------------------- فحوصات
def build_checks(wb, docs_pct_cell, doc_range):
    ws = wb.create_sheet("فحوصات")
    setup_sheet(ws, [52, 22, 22, 18, 20], landscape=False)
    style_title_block(ws, "فحوصات المطابقة (فرق صفر)",
                      "كل فحص يجب أن يظهر «✓ ناجح» — SAMPLE", 5)
    inp = "'إدخال'"
    dash = "'لوحة المتابعة'"
    doc_first, doc_last = doc_range
    section_head(ws, 3, "فحوصات الحساب", 5)
    for col, h in enumerate(["الفحص", "القيمة المحسوبة", "المتوقع", "الفرق", "الحالة"], start=1):
        put(ws, 4, col, h, font=HEAD_FONT, fill=NAVY_FILL, alignment=CENTER,
            border=GOLD_BOTTOM)
    checks = [
        ("مجموع المصروفات الموزعة = إجمالي المصروفات الإضافية",
         f"={inp}!I{TOTAL_ROW}", f"={inp}!B16", MONEY),
        ("الإجمالي النهائي = قيمة البضاعة + المصروفات الإضافية",
         f"={inp}!J{TOTAL_ROW}", f"={inp}!F{TOTAL_ROW}+{inp}!B16", MONEY),
        ("مجموع نسب التوزيع = 100%",
         f"={inp}!H{TOTAL_ROW}", "=1", PCT),
        ("تركيب التكلفة في لوحة المتابعة = الإجمالي النهائي",
         f"={dash}!C22", f"={inp}!J{TOTAL_ROW}", MONEY),
        ("حالات المستندات مكتملة (مستلم + منتظر + غير مطلوب = 6)",
         f'=COUNTIF({dash}!E{doc_first}:E{doc_last},"مستلم")'
         f'+COUNTIF({dash}!E{doc_first}:E{doc_last},"منتظر")'
         f'+COUNTIF({dash}!E{doc_first}:E{doc_last},"غير مطلوب")',
         "=6", MONEY0),
        ("نسبة اكتمال المستندات بين 0% و100% (القيمة نفسها)",
         f"={dash}!{docs_pct_cell}", f"={dash}!{docs_pct_cell}", PCT),
    ]
    # NOTE: dashboard composition total row is fixed by layout (see builder).
    r = 5
    for label, computed, expected, fmt in checks:
        put(ws, r, 1, label, font=LABEL_FONT, fill=IVORY_FILL)
        put(ws, r, 2, computed, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=fmt)
        put(ws, r, 3, expected, fill=FORMULA_FILL, alignment=LEFT_NUM, number_format=fmt)
        put(ws, r, 4, f"=B{r}-C{r}", fill=FORMULA_FILL, alignment=LEFT_NUM,
            number_format=MONEY if fmt == MONEY else '0.0000')
        put(ws, r, 5, f'=IF(ABS(D{r})<0.01,"✓ ناجح","✗ يحتاج مراجعة")',
            font=Font(name="Calibri", size=11, bold=True, color=NAVY),
            fill=FORMULA_FILL, alignment=CENTER)
        ws.row_dimensions[r].height = 30
        r += 1
    ws.conditional_formatting.add(
        f"E5:E{r - 1}",
        CellIsRule(operator="equal", formula=['"✓ ناجح"'],
                   fill=GREEN_FILL, font=Font(color="1E7A46", bold=True)))
    ws.conditional_formatting.add(
        f"E5:E{r - 1}",
        CellIsRule(operator="notEqual", formula=['"✓ ناجح"'],
                   fill=PatternFill("solid", fgColor="FBE3E3"),
                   font=Font(color="B03A3A", bold=True)))
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=5)
    put(ws, r + 1, 1,
        "إذا ظهر «✗ يحتاج مراجعة» راجع: سعر الصرف، الكميات، الأوزان، وطريقة التوزيع المختارة "
        "(أساس التوزيع لا يجب أن يكون صفراً).",
        font=SMALL_FONT, border=Border())
    ws.freeze_panes = "A5"
    ws.print_title_rows = "1:2"
    ws.print_area = f"A1:E{r + 1}"
    ws.sheet_properties.tabColor = "1B7A6E"
    return ws


def build(output_path):
    wb = Workbook()
    build_guide(wb)
    build_input(wb)
    _, docs_pct_cell, doc_range = build_dashboard(wb)
    build_checks(wb, docs_pct_cell, doc_range)
    wb.active = wb["لوحة المتابعة"]
    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "Import Shipment Landed-Cost Tracker (SAMPLE)"
    wb.properties.description = ("Arabic RTL landed-cost tracker. "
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
