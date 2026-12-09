"""يولّد ملف inventory_sales.xlsx  |  Run: python scripts/build.py (needs openpyxl)"""
import random
from datetime import date, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

N = 1000          # آخر صف مجهز بالمعادلات في المبيعات والمشتريات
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
    "السعة: 100 منتج، و999 عملية بيع، و999 عملية شراء.",
    "الربح = الكمية × (سعر البيع − سعر الشراء المسجل في ورقة المنتجات).",
], 2):
    put(guide, r, 1, t)

# بيانات تجريبية مولّدة عشوائياً (ثابتة بسبب seed) للفترة 2025-12 إلى 2026-11
rng = random.Random(7)
# الكود، الاسم، الفئة، سعر الشراء، سعر البيع، رصيد أول المدة، حد الطلب، أقصى كمية للبيعة، وزن الطلب
catalog = [("P001","لابتوب","إلكترونيات",400,520,10,4,2,6),
    ("P002","طابعة","إلكترونيات",90,130,12,4,3,5),
    ("P003","فأرة","ملحقات",4,7,60,20,12,14),
    ("P004","لوحة مفاتيح","ملحقات",8,14,40,15,8,11),
    ("P005","شاشة","إلكترونيات",110,155,12,5,3,7),
    ("P006","ورق طباعة","قرطاسية",3,5,90,30,20,15),
    ("P007","سماعة","ملحقات",12,20,30,10,5,9),
    ("P008","قرص تخزين","ملحقات",35,52,20,8,4,8),
    ("P009","راوتر","إلكترونيات",28,42,18,6,3,6),
    ("P010","أقلام (علبة)","قرطاسية",2,4,80,25,15,10),
    ("P011","دفتر","قرطاسية",1,2,120,40,25,10),
    ("P012","كاميرا ويب","إلكترونيات",22,34,15,6,3,5)]
products = [c[:7] for c in catalog]
stock = {c[0]: c[5] for c in catalog}
sales, purchases = [], []
day = date(2025,12,1)
while day <= date(2026,11,30):
    for _ in range(rng.choice([0,1,1,2,2,3])):
        c = rng.choices(catalog, weights=[x[8] for x in catalog])[0]
        q = rng.randint(1, c[7])
        if stock[c[0]] - q <= c[6] and day < date(2026,11,15):
            add = c[5]
            purchases.append((day, c[0], add)); stock[c[0]] += add
        q = min(q, stock[c[0]])
        if q:
            price = round(c[4] * rng.choice([1,1,1,0.97,0.95]), 2)
            sales.append((day, c[0], q, price)); stock[c[0]] -= q
    day += timedelta(days=1)
assert len(sales) < N and len(purchases) < N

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
def head(r, titles):
    for i, h in enumerate(titles, 1):
        c = db.cell(r, i, h); c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = HEAD

db.column_dimensions["C"].width = 18
for r, cat in enumerate(["إلكترونيات","ملحقات","قرطاسية"], 12):
    put(db,r,1,cat,None,True)
    put(db,r,2,f'=SUMPRODUCT(SUMIFS(المبيعات!$F$2:$F${N},المبيعات!$B$2:$B${N},المنتجات!$A$2:$A${P})*(المنتجات!$C$2:$C${P}=A{r}))',MONEY)

head(17, ["الشهر","المبيعات","الربح"])
for r in range(18, 30):
    if r == 18: put(db,r,1,date(2025,12,1),'yyyy-mm',True)
    else: put(db,r,1,f"=DATE(YEAR(A{r-1}),MONTH(A{r-1})+1,1)",'yyyy-mm')
    for col, src in ((2,"F"),(3,"G")):
        put(db,r,col,f'=SUMIFS(المبيعات!${src}$2:${src}${N},المبيعات!$A$2:$A${N},">="&$A{r},المبيعات!$A$2:$A${N},"<"&DATE(YEAR($A{r}),MONTH($A{r})+1,1))',MONEY)

# أعمدة مساعدة: ربح كل منتج، ورقم ترتيب يمنع التعادل
for col, title in ((13,"ربح المنتج"),(14,"مساعد الترتيب")):
    c = pr.cell(1,col,title); c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = HEAD
    pr.column_dimensions[c.column_letter].width = 15
for r in range(2, P+1):
    put(pr,r,13,f'=IF(A{r}="","",SUMIFS(المبيعات!$G$2:$G${N},المبيعات!$B$2:$B${N},A{r}))',MONEY)
    put(pr,r,14,f'=IF(A{r}="","",M{r}+ROW()/1000000000)','0.00')

head(32, ["أعلى 5 منتجات ربحاً","الربح"])
for k, r in enumerate(range(33, 38), 1):
    m = f"MATCH(LARGE(المنتجات!$N$2:$N${P},{k}),المنتجات!$N$2:$N${P},0)"
    put(db,r,1,f'=IFERROR(INDEX(المنتجات!$B$2:$B${P},{m}),"")')
    put(db,r,2,f'=IFERROR(INDEX(المنتجات!$M$2:$M${P},{m}),0)',MONEY)

def chart(cls, title, cols, first, last, anchor):
    ch = cls(); ch.title = title; ch.roundedCorners = False
    for col in cols:
        ch.add_data(Reference(db, min_col=col, min_row=first-1, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(db, min_col=1, min_row=first, max_row=last))
    ch.title.overlay = False
    if cls is LineChart:
        for line in ch.series: line.smooth = False
    if len(cols) == 1: ch.legend = None
    else: ch.legend.position = "b"; ch.legend.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.width, ch.height = 18, 7.2
    db.add_chart(ch, anchor)

chart(LineChart, "المبيعات والربح شهرياً", [2,3], 18, 29, "E2")
db["A18"].number_format = 'yyyy-mm'
chart(BarChart, "المبيعات حسب الفئة", [2], 12, 14, "E17")
chart(BarChart, "أعلى 5 منتجات ربحاً", [2], 33, 37, "E32")
db.print_area = "A1:O46"
db.page_setup.orientation = "landscape"; db.page_setup.paperSize = 9
db.sheet_properties.pageSetUpPr.fitToPage = True

wb.move_sheet(db, offset=-3)
out = Path(__file__).resolve().parent.parent / "inventory_sales.xlsx"
wb.properties.creator = wb.properties.lastModifiedBy = "Arwa Yousif"
wb.save(out); print(out)
