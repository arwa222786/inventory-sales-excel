"""يولّد ملف inventory_sales.xlsx  |  Run: python scripts/build.py (needs openpyxl)"""
from datetime import date
from pathlib import Path
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

N = 500          # آخر صف مجهز بالمعادلات في المبيعات والمشتريات
P = 101          # آخر صف في المنتجات (100 منتج)
HEAD = PatternFill("solid", fgColor="1F4E78")
INPUT = PatternFill("solid", fgColor="FFF9E6")
thin = Side(style="thin", color="D0D7DE")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
MONEY, QTY, DAY = '#,##0.00', '#,##0', 'yyyy-mm-dd'

wb = Workbook()

def sheet(title, headers, widths, ws=None):
    ws = ws or wb.create_sheet(title)
    ws.title = title
    ws.sheet_view.rightToLeft = True
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(1, i, h)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "A2"
    return ws

def put(ws, r, col, value, fmt=None, is_input=False):
    c = ws.cell(r, col, value)
    c.font = Font(name="Arial", color="0000FF" if is_input else "000000")
    c.border = BOX
    if is_input: c.fill = INPUT
    if fmt: c.number_format = fmt
    return c

guide = sheet("دليل الاستخدام", ["طريقة الاستخدام"], [90], wb.active)
for r, t in enumerate([
    "1) أضف منتجاتك في ورقة (المنتجات).",
    "2) سجّل كل عملية شراء في ورقة (المشتريات).",
    "3) سجّل كل عملية بيع في ورقة (المبيعات).",
    "4) تابع النتائج في ورقة (لوحة التحكم).",
    "اكتب فقط في الخلايا الصفراء ذات الخط الأزرق، والباقي يُحسب تلقائياً.",
    "البيانات الموجودة أمثلة تجريبية: امسح محتوى الخلايا الصفراء وأدخل بياناتك.",
    "السعة: 100 منتج، و499 عملية بيع، و499 عملية شراء.",
    "الربح = الكمية × (سعر البيع − سعر الشراء المسجل في ورقة المنتجات).",
], 2):
    put(guide, r, 1, t)

products = [("P001","لابتوب","إلكترونيات",400,520,5,3),
    ("P002","طابعة","إلكترونيات",90,130,8,3),
    ("P003","فأرة","ملحقات",4,7,40,10),
    ("P004","لوحة مفاتيح","ملحقات",8,14,25,10),
    ("P005","شاشة","إلكترونيات",110,155,6,4),
    ("P006","ورق طباعة","قرطاسية",3,5,60,20)]
purchases = [(date(2026,11,2),"P001",4),(date(2026,11,5),"P003",30),
    (date(2026,11,12),"P006",50),(date(2026,11,20),"P005",3)]
sales = [(date(2026,11,3),"P001",2,520),(date(2026,11,6),"P003",25,7),
    (date(2026,11,9),"P002",6,130),(date(2026,11,15),"P004",8,14),
    (date(2026,11,18),"P006",45,5),(date(2026,11,25),"P005",4,155),
    (date(2026,12,1),"P001",3,515),(date(2026,12,4),"P003",12,7)]

pr = sheet("المنتجات", ["الكود","اسم المنتج","الفئة","سعر الشراء","سعر البيع",
    "رصيد أول المدة","حد الطلب","المشتريات","المبيعات","الرصيد الحالي","قيمة المخزون","الحالة"],
    [10,20,16,13,13,15,10,12,12,14,15,14])
for r in range(2, P+1):
    row = products[r-2] if r-2 < len(products) else [None]*7
    for col, (v, f) in enumerate(zip(row, [None,None,None,MONEY,MONEY,QTY,QTY]), 1):
        put(pr, r, col, v, f, True)
    put(pr,r,8, f'=IF(A{r}="","",SUMIFS(المشتريات!$D$2:$D${N},المشتريات!$B$2:$B${N},A{r}))', QTY)
    put(pr,r,9, f'=IF(A{r}="","",SUMIFS(المبيعات!$D$2:$D${N},المبيعات!$B$2:$B${N},A{r}))', QTY)
    put(pr,r,10, f'=IF(A{r}="","",F{r}+H{r}-I{r})', QTY)
    put(pr,r,11, f'=IF(A{r}="","",J{r}*D{r})', MONEY)
    put(pr,r,12, f'=IF(A{r}="","",IF(J{r}<0,"رصيد سالب",IF(J{r}<=G{r},"أعد الطلب","متوفر")))')
for text, color in [("رصيد سالب","F4B6B6"),("أعد الطلب","FFD59E")]:
    pr.conditional_formatting.add(f"L2:L{P}", FormulaRule(formula=[f'$L2="{text}"'],
        fill=PatternFill("solid", bgColor=color)))

def codes(ws):
    dv = DataValidation(type="list", formula1=f"المنتجات!$A$2:$A${P}", allow_blank=True,
        showErrorMessage=True, errorTitle="كود غير صحيح", error="اختر كوداً من ورقة المنتجات")
    ws.add_data_validation(dv); dv.add(f"B2:B{N}")
    num = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
        showErrorMessage=True, error="أدخل رقماً أكبر من صفر")
    ws.add_data_validation(num); num.add(f"D2:D{N}")

def name(r):
    return f'=IF(B{r}="","",IFERROR(INDEX(المنتجات!$B$2:$B${P},MATCH(B{r},المنتجات!$A$2:$A${P},0)),"كود غير معروف"))'

def lookup(r, col):
    return f'INDEX(المنتجات!${col}$2:${col}${P},MATCH(B{r},المنتجات!$A$2:$A${P},0))'

bu = sheet("المشتريات", ["التاريخ","الكود","اسم المنتج","الكمية","سعر الوحدة","الإجمالي"], [14,10,20,10,13,15])
for r in range(2, N+1):
    d, c, q = purchases[r-2] if r-2 < len(purchases) else (None,None,None)
    put(bu,r,1,d,DAY,True); put(bu,r,2,c,None,True); put(bu,r,3,name(r)); put(bu,r,4,q,QTY,True)
    put(bu,r,5,f'=IF(B{r}="","",IFERROR({lookup(r,"D")},0))',MONEY)
    put(bu,r,6,f'=IF(B{r}="","",D{r}*E{r})',MONEY)
codes(bu)

sa = sheet("المبيعات", ["التاريخ","الكود","اسم المنتج","الكمية","سعر البيع","الإجمالي","الربح"], [14,10,20,10,13,15,15])
for r in range(2, N+1):
    d, c, q, price = sales[r-2] if r-2 < len(sales) else (None,)*4
    put(sa,r,1,d,DAY,True); put(sa,r,2,c,None,True); put(sa,r,3,name(r))
    put(sa,r,4,q,QTY,True); put(sa,r,5,price,MONEY,True)
    put(sa,r,6,f'=IF(B{r}="","",D{r}*E{r})',MONEY)
    put(sa,r,7,f'=IF(B{r}="","",IFERROR(F{r}-D{r}*{lookup(r,"D")},0))',MONEY)
codes(sa)

db = sheet("لوحة التحكم", ["المؤشر","القيمة"], [28,18])
kpis = [("إجمالي المبيعات",f"=SUM(المبيعات!F2:F{N})",MONEY),
    ("إجمالي المشتريات",f"=SUM(المشتريات!F2:F{N})",MONEY),
    ("إجمالي الربح",f"=SUM(المبيعات!G2:G{N})",MONEY),
    ("هامش الربح","=IF(B2=0,0,B4/B2)",'0.0%'),
    ("قيمة المخزون الحالي",f"=SUM(المنتجات!K2:K{P})",MONEY),
    ("منتجات تحتاج إعادة طلب",f'=COUNTIF(المنتجات!L2:L{P},"أعد الطلب")',QTY),
    ("منتجات برصيد سالب",f'=COUNTIF(المنتجات!L2:L{P},"رصيد سالب")',QTY)]
for r, (label, f, fmt) in enumerate(kpis, 2):
    put(db,r,1,label); put(db,r,2,f,fmt)
for i, h in enumerate(["الفئة","المبيعات"], 1):
    c = db.cell(11, i, h); c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = HEAD
for r, cat in enumerate(["إلكترونيات","ملحقات","قرطاسية"], 12):
    put(db,r,1,cat,None,True)
for r in range(15, 20):
    put(db,r,1,None,None,True)
for r in range(12, 20):
    put(db,r,2,f'=IF(A{r}="","",SUMPRODUCT(SUMIFS(المبيعات!$F$2:$F${N},المبيعات!$B$2:$B${N},المنتجات!$A$2:$A${P})*(المنتجات!$C$2:$C${P}=A{r})))',MONEY)
ch = BarChart(); ch.title = "المبيعات حسب الفئة"; ch.roundedCorners = False
ch.add_data(Reference(db, min_col=2, min_row=11, max_row=19), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=12, max_row=19))
ch.legend = None; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False
db.add_chart(ch, "D2")

wb.move_sheet(db, offset=-3)
out = Path(__file__).resolve().parent.parent / "inventory_sales.xlsx"
wb.save(out); print(out)
