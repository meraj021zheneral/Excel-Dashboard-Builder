#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Builds an Excel dashboard workbook (Persian, RTL).

Sheets: Guide / Data (input table) / Calc (formulas) / Dashboard (KPI + charts).
The user pastes their own rows in the Data sheet and everything recalculates.
"""

import os

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableStyleInfo

FONT = "Tahoma"
GREEN = "1B6E3A"
GOLD = "BF8F00"
RED = "C0392B"
GREY = "595959"
GRAY = "F2F2F2"
LIGHT_RED = "FBE4E1"
LIGHT_YELLOW = "FFF6D6"
WHITE = "FFFFFF"
GRID = "D9D9D9"

MAXROW = 2000  # every formula reads the data sheet up to this row

D = "داده"
C = "محاسبات"
G = "راهنما"
DB = "داشبورد"

# ---- calc sheet grid (kept as constants: the dashboard references these) ----
M_HDR, M_START, M_COUNT = 8, 9, 12
R_HDR, R_START, R_COUNT = 23, 24, 10
RS_HDR, RS_START = 36, 37
P_HDR, P_START, P_COUNT = 49, 50, 10
PS_HDR, PS_START = 62, 63

thin = Side(style="thin", color=GRID)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def style(cell, bold=False, size=11, color="000000", fill=None,
          align="right", wrap=False, fmt=None, italic=False):
    cell.font = Font(name=FONT, bold=bold, size=size, color=color, italic=italic)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal=align, vertical="center",
                               wrap_text=wrap, readingOrder=2)
    if fmt:
        cell.number_format = fmt
    cell.border = BOX
    return cell


# --------------------------------------------------------------------------- #
# 1) guide sheet
# --------------------------------------------------------------------------- #
def build_guide(ws):
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.column_dimensions["A"].width = 92
    ws.column_dimensions["B"].width = 34

    def para(row, text, bold=False, size=11, color="000000", fill=None, height=None):
        cell = ws.cell(row=row, column=1, value=text)
        style(cell, bold=bold, size=size, color=color, fill=fill, wrap=True)
        if fill:
            style(ws.cell(row=row, column=2), fill=fill)
        # wrapped text does not grow the row by itself
        lines = len(text) // 78 + 1
        ws.row_dimensions[row].height = height or max(19, lines * 16 + 5)

    def section(row, text):
        cell = ws.cell(row=row, column=1, value=text)
        style(cell, bold=True, size=13, color=WHITE, fill=GREEN)
        style(ws.cell(row=row, column=2), fill=GREEN)
        ws.row_dimensions[row].height = 25

    def setting(row, label, value):
        style(ws.cell(row=row, column=1, value=label), bold=True, fill=LIGHT_YELLOW, wrap=True)
        style(ws.cell(row=row, column=2, value=value), bold=True, fill=LIGHT_YELLOW, align="center")

    para(1, "راهنمای استفاده از داشبورد اکسل", bold=True, size=18, color=WHITE, fill=GREEN, height=34)
    para(2, "بر پایه‌ی چرخه‌ی تحلیل بصری Tableau: سؤال، داده، نمودار، مشاهده، بینش، اقدام", size=11, color=GREY)

    section(4, "تنظیمات (این دو خانه را می‌توانید عوض کنید)")
    setting(5, "عنوان داشبورد", "داشبورد فروش")
    setting(6, "واحد عددها", "میلیون تومان")

    section(8, "۱) داده‌های خود را در برگه‌ی «داده» بچسبانید")
    para(9, "۱- به برگه‌ی «داده» بروید. ردیف‌های نمونه را انتخاب و پاک کنید (فقط شش ستون سفید: تاریخ، ماه، منطقه، محصول، فروش، هدف).")
    para(10, "۲- داده‌های خود را از ردیف ۲ به بعد بچسبانید. جدول خودش گسترش می‌یابد و سه ستون خاکستری سمت چپ خودکار پر می‌شوند.")
    para(11, "۳- ستون «ماه» را یک‌دست و متنی بنویسید: مثلاً فروردین، اردیبهشت... یا 1405-01، 1405-02...")
    para(12, "۴- داده‌ها را بر اساس ماه مرتب وارد کنید؛ نمودار روند به همین ترتیب نمایش می‌دهد.")
    para(13, "۵- برای هر ردیف، ستون «هدف» را هم پر کنید تا داشبورد بتواند فروش را با هدف مقایسه کند. عدد بدون مقایسه، خبر نیست.")
    para(14, "۶- برگه‌های «محاسبات» و «داشبورد» را دستی تغییر ندهید؛ همه‌چیز با فرمول به داده وصل است.")

    section(16, "۲) معنی ستون‌های برگه‌ی داده")
    para(17, "تاریخ: تاریخ فروش یا رویداد (متن آزاد؛ فقط برای ثبت و پیگیری).")
    para(18, "ماه: برچسب ماه؛ همین ستون محور نمودار روند است.")
    para(19, "منطقه: استان، شهر، شعبه یا هر تقسیم‌بندی مکانی.")
    para(20, "محصول: کالا، خدمت یا گروه محصول.")
    para(21, "فروش: عدد فروش آن ردیف (فقط عدد، بدون واحد و بدون متن اضافه).")
    para(22, "هدف: هدف فروش همان ردیف؛ برای مقایسه‌ی هر ماه و هر منطقه با هدف.")

    section(24, "۳) ظرفیت داشبورد")
    para(25, "نمودار روند تا ۱۲ ماه، مقایسه‌ی مناطق تا ۱۰ منطقه و جدول محصول‌ها تا ۱۰ محصول را نشان می‌دهد.")
    para(26, "اگر داده‌ی شما از این بیشتر است، بگویید تا فایل را برای تعداد بیشتری بسازم.")
    para(27, "ستون‌های خاکستری «کد ماه / کد منطقه / کد محصول» خودکارند. اگر پاکشان کنید، داشبورد خالی می‌شود.")

    section(29, "۴) بعد از هر تغییر در داده")
    para(30, "اکسل معمولاً خودش همه‌چیز را حساب می‌کند. اگر عددها به‌روز نشد، کلید F9 را بزنید (کامپیوتر: Ctrl + Alt + F9).")
    para(31, "تاریخ به‌روزرسانی در بالای داشبورد دیده می‌شود؛ عددهای داشبورد را هرگز دستی تایپ نکنید.")
    para(32, "برای رسیدن به جزئیات یک عدد، در برگه‌ی داده فیلتر بگذارید و همان ردیف‌ها را ببینید.")

    section(34, "۵) چک‌لیست پیش از انتشار (از راهنمای طراحی داشبورد)")
    para(35, "☐ مخاطب و تصمیم او مشخص است؛ ۳ تا ۵ سؤال اصلی نوشته شده است.")
    para(36, "☐ تعریف هر شاخص روشن است و عدد با هدف یا دوره‌ی قبل مقایسه می‌شود.")
    para(37, "☐ جمع‌های داشبورد با داده‌ی خام تطبیق دارد.")
    para(38, "☐ نوع نمودار با نوع سؤال می‌خواند؛ رنگ معنی ثابت دارد و تنها نشانه نیست.")
    para(39, "☐ عنوان، واحد و بازه‌ی زمانی دیده می‌شود؛ مهم‌ترین عدد بالا-راست است.")
    para(40, "☐ داده‌ی پرت بررسی شده و شاهد مخالف فرضیه هم دیده شده است.")
    para(41, "☐ اقدام، مسئول و مهلت مشخص است و زمان دریافت بازخورد تعیین شده است.")
    para(42, "☐ داده‌ی محرمانه در برگه‌ی پنهان نمانده است (برگه‌ی پنهان، امنیت نیست).")

    section(44, "۶) نکته‌های طراحی (خلاصه‌ی راهنما)")
    para(45, "اول سؤال، بعد نمودار. عدد را با هدف مقایسه کنید و نرخ را با تعداد اشتباه نگیرید.")
    para(46, "خاکستری برای زمینه، یک رنگ برای پیام. سهم‌ها را با میله‌ی مرتب نشان دهید، نه دایره‌ای شلوغ.")
    para(47, "از بزرگ به کوچک مرتب کنید، جزئیات را در جدول بگذارید و هر بینش را به یک اقدام با مسئول و مهلت برسانید.")
    para(48, "داشبورد خوب زیباترین داشبورد نیست؛ داشبوردی است که مخاطب با آن سریع‌تر و درست‌تر تصمیم می‌گیرد.")


# --------------------------------------------------------------------------- #
# 2) data sheet
# --------------------------------------------------------------------------- #
MONTHS = ["فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور"]
TOTALS = [860, 910, 870, 820, 780, 740]
REGIONS = ["شمال", "جنوب", "شرق", "غرب"]
REGION_W = [0.34, 0.30, 0.20, 0.16]
PRODUCTS = ["لپ‌تاپ", "مانیتور"]
PRODUCT_W = [0.62, 0.38]


def build_data(ws):
    ws.sheet_view.rightToLeft = True
    headers = ["تاریخ", "ماه", "منطقه", "محصول", "فروش", "هدف",
               "کد ماه", "کد منطقه", "کد محصول"]
    widths = [14, 13, 12, 12, 11, 11, 11, 11, 11]
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=i, value=h)
        style(cell, bold=True, color=WHITE, fill=GREEN, align="center")
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[1].height = 22

    r = 2
    for mi, (month, total) in enumerate(zip(MONTHS, TOTALS)):
        for ri, region in enumerate(REGIONS):
            for pi, product in enumerate(PRODUCTS):
                sale = int(round(total * REGION_W[ri] * PRODUCT_W[pi]))
                day = ((ri * 3 + pi * 5) % 27) + 1
                date_txt = "1405/{:02d}/{:02d}".format(mi + 1, day)
                values = [date_txt, month, region, product, sale, 106]
                for ci, v in enumerate(values, start=1):
                    cell = ws.cell(row=r, column=ci, value=v)
                    style(cell, align="center" if ci <= 4 else "left",
                          fmt=None if ci <= 4 else "#,##0")
                ws.cell(row=r, column=7,
                        value='=IF($B{0}="","",IF(COUNTIF($B$2:$B{0},$B{0})=1,'
                              'MAX($G$1:$G{1})+1,""))'.format(r, r - 1))
                ws.cell(row=r, column=8,
                        value='=IF($C{0}="","",IF(COUNTIF($C$2:$C{0},$C{0})=1,'
                              'MAX($H$1:$H{1})+1,""))'.format(r, r - 1))
                ws.cell(row=r, column=9,
                        value='=IF($D{0}="","",IF(COUNTIF($D$2:$D{0},$D{0})=1,'
                              'MAX($I$1:$I{1})+1,""))'.format(r, r - 1))
                for ci in (7, 8, 9):
                    cell = ws.cell(row=r, column=ci)
                    style(cell, align="center", color=GREY, fill=GRAY)
                r += 1
    last = r - 1

    ws["G1"].comment = Comment("خودکار: شماره‌ی یکتای هر ماه. دست نزنید.", "داشبورد")
    ws["H1"].comment = Comment("خودکار: شماره‌ی یکتای هر منطقه. دست نزنید.", "داشبورد")
    ws["I1"].comment = Comment("خودکار: شماره‌ی یکتای هر محصول. دست نزنید.", "داشبورد")

    table = Table(displayName="tblSales", ref="A1:I{}".format(last))
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False,
                                          showColumnStripes=False, showFirstColumn=False,
                                          showLastColumn=False)
    try:
        table.autoFilter = AutoFilter(ref="A1:I{}".format(last))
    except Exception:
        pass
    ws.add_table(table)
    ws.freeze_panes = "A2"
    ws["A1"].comment = Comment("داده‌های نمونه را پاک کنید و داده‌ی خود را از ردیف ۲ بچسبانید.", "داشبورد")


# --------------------------------------------------------------------------- #
# 3) calc sheet
# --------------------------------------------------------------------------- #
def build_calc(ws):
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCD", (22, 16, 16, 14)):
        ws.column_dimensions[col].width = w

    def head(row, cells):
        for col, text in cells:
            style(ws["{}{}".format(col, row)], bold=True, color=WHITE, fill=GREEN, align="center")
            ws["{}{}".format(col, row)] = text
        ws.row_dimensions[row].height = 20

    style(ws["A1"], bold=True, size=14, color=GREEN)
    ws["A1"] = "برگه‌ی محاسبات (خودکار)"
    ws.merge_cells("A1:D1")

    # ---- KPI ----
    kpis = [
        ("فروش کل", "=SUM({0}!$E$2:$E${1})".format(D, MAXROW), "#,##0"),
        ("هدف کل", "=SUM({0}!$F$2:$F${1})".format(D, MAXROW), "#,##0"),
        ("تحقق هدف", "=IFERROR(B2/B3,0)", "0.0%"),
        ("تعداد ردیف‌های داده", "=COUNTA({0}!$E$2:$E${1})".format(D, MAXROW), "#,##0"),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, start=2):
        style(ws["A{}".format(i)], bold=True, fill=GRAY)
        ws["A{}".format(i)] = label
        cell = ws["B{}".format(i)]
        cell.value = formula
        style(cell, bold=True, align="center", fmt=fmt)

    # ---- months ----
    head(M_HDR, [("A", "ماه"), ("B", "فروش"), ("C", "هدف"), ("D", "تحقق")])
    for i in range(M_COUNT):
        r = M_START + i
        ws["A{}".format(r)] = ("=IFERROR(INDEX({0}!$B$2:$B${1},MATCH({2},{0}!$G$2:$G${1},0)),\"\")"
                               .format(D, MAXROW, i + 1))
        ws["B{}".format(r)] = ("=IF($A{0}=\"\",\"\",SUMIFS({1}!$E$2:$E${2},"
                               "{1}!$B$2:$B${2},$A{0}))".format(r, D, MAXROW))
        ws["C{}".format(r)] = ("=IF($A{0}=\"\",\"\",SUMIFS({1}!$F$2:$F${2},"
                               "{1}!$B$2:$B${2},$A{0}))".format(r, D, MAXROW))
        ws["D{}".format(r)] = "=IF($A{0}=\"\",\"\",IFERROR(B{0}/C{0},0))".format(r)
        style(ws["A{}".format(r)], align="center")
        style(ws["B{}".format(r)], align="center", fmt="#,##0")
        style(ws["C{}".format(r)], align="center", fmt="#,##0")
        style(ws["D{}".format(r)], align="center", fmt="0.0%")

    ws.conditional_formatting.add(
        "D{}:D{}".format(M_START, M_START + M_COUNT - 1),
        CellIsRule(operator="lessThan", formula=["1"],
                   fill=PatternFill("solid", fgColor=LIGHT_RED),
                   font=Font(name=FONT, color=RED, bold=True)))

    # ---- regions: unsorted helper + sorted block ----
    def dim_block(hdr, start, count, src_col, key_col, slots, label_src):
        head(hdr, [("A", label_src), ("B", "فروش"), ("C", "کلید مرتب‌سازی")])
        end = start + count - 1
        for i in range(count):
            r = start + i
            ws["A{}".format(r)] = ("=IFERROR(INDEX({0}!${2}$2:${2}${1},MATCH({3},"
                                   "{0}!${4}$2:${4}${1},0)),\"\")"
                                   .format(D, MAXROW, src_col, i + 1, key_col))
            ws["B{}".format(r)] = ("=IF($A{0}=\"\",\"\",SUMIFS({1}!$E$2:$E${2},"
                                   "{1}!${3}$2:${3}${2},$A{0}))".format(r, D, MAXROW, src_col))
            ws["C{}".format(r)] = "=IF($A{0}=\"\",\"\",B{0}+ROW()/100000)".format(r)
            style(ws["A{}".format(r)], align="center")
            style(ws["B{}".format(r)], align="center", fmt="#,##0")
            style(ws["C{}".format(r)], align="center", fmt="0.000000", color=GREY)
        return end

    reg_end = dim_block(R_HDR, R_START, R_COUNT, "C", "H", None, "منطقه")

    head(RS_HDR, [("A", "منطقه (مرتب)"), ("B", "فروش"), ("C", "سهم")])
    for i in range(R_COUNT):
        r = RS_START + i
        k = i + 1
        ws["B{}".format(r)] = ("=IF({0}>COUNT($C${1}:$C${2}),\"\",ROUND(LARGE($C${1}:$C${2},{0}),0))"
                               .format(k, R_START, reg_end))
        ws["A{}".format(r)] = ("=IF($B{0}=\"\",\"\",IFERROR(INDEX($A${1}:$A${2},"
                               "MATCH(LARGE($C${1}:$C${2},{3}),$C${1}:$C${2},0)),\"\"))"
                               .format(r, R_START, reg_end, k))
        ws["C{}".format(r)] = "=IF($B{0}=\"\",\"\",IFERROR($B{0}/$B$2,0))".format(r)
        style(ws["A{}".format(r)], align="center", bold=(i == 0))
        style(ws["B{}".format(r)], align="center", fmt="#,##0", bold=(i == 0))
        style(ws["C{}".format(r)], align="center", fmt="0.0%")

    # ---- products: unsorted helper + sorted block ----
    prd_end = dim_block(P_HDR, P_START, P_COUNT, "D", "I", None, "محصول")

    head(PS_HDR, [("A", "محصول (مرتب)"), ("B", "فروش"), ("C", "سهم")])
    for i in range(P_COUNT):
        r = PS_START + i
        k = i + 1
        ws["B{}".format(r)] = ("=IF({0}>COUNT($C${1}:$C${2}),\"\",ROUND(LARGE($C${1}:$C${2},{0}),0))"
                               .format(k, P_START, prd_end))
        ws["A{}".format(r)] = ("=IF($B{0}=\"\",\"\",IFERROR(INDEX($A${1}:$A${2},"
                               "MATCH(LARGE($C${1}:$C${2},{3}),$C${1}:$C${2},0)),\"\"))"
                               .format(r, P_START, prd_end, k))
        ws["C{}".format(r)] = "=IF($B{0}=\"\",\"\",IFERROR($B{0}/$B$2,0))".format(r)
        style(ws["A{}".format(r)], align="center")
        style(ws["B{}".format(r)], align="center", fmt="#,##0")
        style(ws["C{}".format(r)], align="center", fmt="0.0%")

    ws.column_dimensions["C"].width = 18


# --------------------------------------------------------------------------- #
# 4) dashboard sheet
# --------------------------------------------------------------------------- #
def card(ws, col_start, label, value_formula, fmt, sub_formula, highlight_red=False):
    c1, c2 = col_start, col_start + 2
    first = ws.cell(row=4, column=c1, value=label)
    style(first, bold=True, size=11, color=GREY, fill=GRAY, align="center")
    ws.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)

    val = ws.cell(row=5, column=c1, value=value_formula)
    style(val, bold=True, size=20, color=GREEN, fill=GRAY, align="center", fmt=fmt)
    ws.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)

    sub = ws.cell(row=6, column=c1, value=sub_formula)
    style(sub, size=10, color=GREY, fill=GRAY, align="center")
    ws.merge_cells(start_row=6, start_column=c1, end_row=6, end_column=c2)
    return val.coordinate


def text_cats(chart, col, first_row, last_row):
    """Text categories must be a string reference, not a numeric one."""
    ref = "'{}'!${}${}:${}${}".format(C, col, first_row, col, last_row)
    chart.series[0].cat = AxDataSource(strRef=StrRef(f=ref))


def build_dashboard(ws, ws_calc, ws_guide):
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    for col in "ABCDEFGHIJKL":
        ws.column_dimensions[col].width = 11

    title = ws.cell(row=1, column=1, value="={}!B5".format(G))
    style(title, bold=True, size=20, color=WHITE, fill=GREEN)
    ws.merge_cells("A1:L1")
    ws.row_dimensions[1].height = 34

    sub = ws.cell(row=2, column=1,
                  value='="واحد: "&{0}!B6&"   •   تاریخ باز شدن فایل: "&TEXT(TODAY(),"yyyy-mm-dd")'
                        .format(G))
    style(sub, size=10, color=GREY)
    ws.merge_cells("A2:L2")

    cards = [
        ("فروش کل", "={}!B2".format(C), "#,##0",
         '="هدف: "&TEXT({}!B3,"#,##0")'.format(C)),
        ("تحقق هدف", "={}!B4".format(C), "0.0%",
         '=IF({0}!B4<1,"▼ زیر هدف","▲ بالای هدف")'.format(C)),
        ("بهترین منطقه", '=IF({0}!A{1}="","—",{0}!A{1})'.format(C, RS_START), "General",
         '="فروش: "&TEXT({0}!B{1},"#,##0")'.format(C, RS_START)),
        ("پرفروش‌ترین محصول", '=IF({0}!A{1}="","—",{0}!A{1})'.format(C, PS_START), "General",
         '="فروش: "&TEXT({0}!B{1},"#,##0")'.format(C, PS_START)),
    ]
    for i, (label, formula, fmt, sub_formula) in enumerate(cards):
        coord = card(ws, 1 + i * 3, label, formula, fmt, sub_formula)
        if i == 1:
            ws.conditional_formatting.add(
                coord,
                CellIsRule(operator="lessThan", formula=["1"],
                           fill=PatternFill("solid", fgColor=LIGHT_RED),
                           font=Font(name=FONT, bold=True, size=20, color=RED)))
    ws.row_dimensions[5].height = 34

    # ---- chart 1: monthly sales vs target (columns + dashed line) ----
    ch1 = BarChart()
    ch1.type = "col"
    ch1.grouping = "clustered"
    ch1.title = "فروش ماهانه در برابر هدف"
    ch1.style = 10
    ch1.add_data(Reference(ws_calc, min_col=2, min_row=M_HDR,
                           max_row=M_START + M_COUNT - 1), titles_from_data=True)
    text_cats(ch1, "A", M_START, M_START + M_COUNT - 1)
    ch1.series[0].graphicalProperties = GraphicalProperties(solidFill=GREEN)
    ch1.series[0].graphicalProperties.line = LineProperties(solidFill=GREEN)
    ch1.y_axis.numFmt = "#,##0"
    ch1.y_axis.majorGridlines = None
    ch1.height = 8.5
    ch1.width = 18

    ln = LineChart()
    ln.add_data(Reference(ws_calc, min_col=3, min_row=M_HDR,
                          max_row=M_START + M_COUNT - 1), titles_from_data=True)
    ln.series[0].graphicalProperties = GraphicalProperties(
        ln=LineProperties(solidFill=RED, w=28000, prstDash="dash"))
    ch1 += ln
    ch1.x_axis.delete = False
    ch1.y_axis.delete = False
    ch1.legend.position = "t"
    ws.add_chart(ch1, "A8")

    # ---- chart 2: sales by region, sorted ----
    ch2 = BarChart()
    ch2.type = "bar"
    ch2.grouping = "clustered"
    ch2.title = "فروش به تفکیک منطقه (از بیشترین به کمترین)"
    ch2.style = 10
    ch2.add_data(Reference(ws_calc, min_col=2, min_row=RS_HDR,
                           max_row=RS_START + R_COUNT - 1), titles_from_data=True)
    text_cats(ch2, "A", RS_START, RS_START + R_COUNT - 1)
    ch2.series[0].graphicalProperties = GraphicalProperties(solidFill=GOLD)
    ch2.series[0].graphicalProperties.line = LineProperties(solidFill=GOLD)
    ch2.x_axis.scaling.orientation = "maxMin"
    ch2.x_axis.delete = False
    ch2.y_axis.delete = False
    ch2.y_axis.majorGridlines = None
    ch2.y_axis.numFmt = "#,##0"
    ch2.legend = None
    ch2.height = 8.5
    ch2.width = 18
    ws.add_chart(ch2, "A26")

    # ---- product table ----
    heading = ws.cell(row=44, column=1, value="پرفروش‌ترین محصول‌ها")
    style(heading, bold=True, size=13, color=GREEN)
    ws.merge_cells("A44:C44")
    for i, text in enumerate(["محصول", "فروش", "سهم"], start=1):
        cell = ws.cell(row=45, column=i, value=text)
        style(cell, bold=True, color=WHITE, fill=GREEN, align="center")
    for i in range(P_COUNT):
        r = 46 + i
        src = PS_START + i
        ws.cell(row=r, column=1,
                value='=IF({0}!A{1}="","",{0}!A{1})'.format(C, src))
        ws.cell(row=r, column=2,
                value='=IF({0}!B{1}="","",{0}!B{1})'.format(C, src))
        ws.cell(row=r, column=3,
                value='=IF({0}!C{1}="","",{0}!C{1})'.format(C, src))
        style(ws.cell(row=r, column=1), align="center", bold=(i == 0))
        style(ws.cell(row=r, column=2), align="center", fmt="#,##0", bold=(i == 0))
        style(ws.cell(row=r, column=3), align="center", fmt="0.0%")

    note = ws.cell(row=57, column=1,
                   value="داده‌ها را در برگه‌ی «داده» عوض کنید؛ داشبورد خودش به‌روز می‌شود. "
                         "اگر عددها به‌روز نشد، F9 را بزنید.")
    style(note, size=10, color=GREY, fill=LIGHT_YELLOW, wrap=True)
    ws.merge_cells("A57:L57")
    ws.row_dimensions[57].height = 30


def main():
    wb = Workbook()
    ws_guide = wb.active
    ws_guide.title = G
    ws_data = wb.create_sheet(D)
    ws_calc = wb.create_sheet(C)
    ws_dash = wb.create_sheet(DB)

    build_guide(ws_guide)
    build_data(ws_data)
    build_calc(ws_calc)
    build_dashboard(ws_dash, ws_calc, ws_guide)

    wb.calculation.fullCalcOnLoad = True
    wb.active = 0

    out_dir = "dist"
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir)
    path = os.path.join(out_dir, "Dashboard.xlsx")
    wb.save(path)
    print("saved " + path)


if __name__ == "__main__":
    main()
