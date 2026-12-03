"""Builds stok_satis_maliyet_ornek.xlsx: a sample stock, sales and cost workbook (synthetic data)."""
from datetime import date, timedelta
import random

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.properties import CalcProperties

random.seed(7)
F = "Arial"
HEAD = PatternFill("solid", fgColor="1F4E78")
INPUT_FONT = Font(name=F, color="0000FF")
BLACK = Font(name=F)
BOLD = Font(name=F, bold=True)
WHITE_BOLD = Font(name=F, bold=True, color="FFFFFF")
GREEN = Font(name=F, color="008000")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
TL = '#,##0 "TL";(#,##0 "TL");-'
PCT = "0.0%;(0.0%);-"

PRODUCTS = [  # name, category, price, cost, stock, min stock
    ("Ofis Sandalyesi", "Mobilya", 2400, 1500, 18, 10),
    ("Çalışma Masası", "Mobilya", 3900, 2600, 6, 8),
    ("Kitaplık", "Mobilya", 1800, 1150, 12, 5),
    ("Masa Lambası", "Aydınlatma", 450, 240, 40, 20),
    ("LED Panel", "Aydınlatma", 780, 430, 9, 15),
    ("Klasör (10'lu)", "Kırtasiye", 220, 120, 75, 40),
    ("A4 Kağıt (5 top)", "Kırtasiye", 650, 470, 30, 25),
    ("Beyaz Tahta", "Kırtasiye", 1250, 760, 4, 5),
]
MONTHS = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran"]

wb = Workbook()
wb.calculation = CalcProperties(fullCalcOnLoad=True)

def header(ws, row, labels, widths):
    for i, (lab, w) in enumerate(zip(labels, widths), 1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font, c.fill, c.border = WHITE_BOLD, HEAD, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[row].height = 30

# --- Ürünler (inputs) ---
pr = wb.active
pr.title = "Ürünler"
header(pr, 1, ["Ürün", "Kategori", "Satış Fiyatı (TL)", "Birim Maliyet (TL)", "Mevcut Stok", "Min. Stok",
               "Brüt Marj %", "Stok Durumu"], [20, 13, 14, 14, 11, 10, 11, 16])
for r, (n, cat, p, c, s, mn) in enumerate(PRODUCTS, 2):
    for col, v in enumerate([n, cat, p, c, s, mn], 1):
        cell = pr.cell(row=r, column=col, value=v)
        cell.font, cell.border = INPUT_FONT, BOX
    pr.cell(row=r, column=3).number_format = TL
    pr.cell(row=r, column=4).number_format = TL
    g = pr.cell(row=r, column=7, value=f"=IF(C{r}=0,0,(C{r}-D{r})/C{r})")
    g.number_format, g.font, g.border = PCT, BLACK, BOX
    d = pr.cell(row=r, column=8, value=f'=IF(E{r}<F{r},"SİPARİŞ VER","Yeterli")')
    d.font, d.border = BLACK, BOX
last_p = 1 + len(PRODUCTS)
pr.conditional_formatting.add(f"H2:H{last_p}", FormulaRule(formula=[f'$E2<$F2'],
                              fill=PatternFill("solid", fgColor="FFC7CE"), font=Font(name=F, color="9C0006", bold=True)))
pr["A12"] = "Nasıl kullanılır: mavi hücreler girdi; fiyat, maliyet ve stokları değiştirin, diğer tüm sayfalar otomatik güncellenir."
pr["A13"] = "Not: Tüm veriler örnek amaçlı uydurmadır (gerçek bir firmaya ait değildir)."
for a in ("A12", "A13"):
    pr[a].font = Font(name=F, italic=True, color="595959")
pr.freeze_panes = "A2"

# --- Satışlar (transactions) ---
sa = wb.create_sheet("Satışlar")
header(sa, 1, ["Tarih", "Ay", "Ürün", "Kategori", "Adet", "Ciro (TL)", "Maliyet (TL)", "Brüt Kâr (TL)"],
       [12, 10, 20, 13, 8, 13, 13, 13])
start = date(2026, 1, 1)
rows = []
for i in range(120):
    d = start + timedelta(days=random.randint(0, 180))
    p = random.choice(PRODUCTS)
    rows.append((d, p[0], random.randint(1, 6)))
rows.sort()
for r, (d, name, qty) in enumerate(rows, 2):
    sa.cell(row=r, column=1, value=d).number_format = "dd.mm.yyyy"
    sa.cell(row=r, column=1).font = INPUT_FONT
    sa.cell(row=r, column=2, value=f'=INDEX({{"Ocak","Şubat","Mart","Nisan","Mayıs","Haziran","Temmuz","Ağustos","Eylül","Ekim","Kasım","Aralık"}},MONTH(A{r}))').font = BLACK
    sa.cell(row=r, column=3, value=name).font = INPUT_FONT
    sa.cell(row=r, column=4, value=f"=INDEX(Ürünler!$B$2:$B${last_p},MATCH(C{r},Ürünler!$A$2:$A${last_p},0))").font = GREEN
    sa.cell(row=r, column=5, value=qty).font = INPUT_FONT
    sa.cell(row=r, column=6, value=f"=E{r}*INDEX(Ürünler!$C$2:$C${last_p},MATCH(C{r},Ürünler!$A$2:$A${last_p},0))").font = GREEN
    sa.cell(row=r, column=7, value=f"=E{r}*INDEX(Ürünler!$D$2:$D${last_p},MATCH(C{r},Ürünler!$A$2:$A${last_p},0))").font = GREEN
    sa.cell(row=r, column=8, value=f"=F{r}-G{r}").font = BLACK
    for col in (6, 7, 8):
        sa.cell(row=r, column=col).number_format = TL
    for col in range(1, 9):
        sa.cell(row=r, column=col).border = BOX
last_s = 1 + len(rows)
sa.auto_filter.ref = f"A1:H{last_s}"
sa.freeze_panes = "A2"

# --- Özet (summary) ---
oz = wb.create_sheet("Özet")
oz["A1"] = "Stok, Satış ve Maliyet Özeti (Ocak–Haziran 2026, örnek veri)"
oz["A1"].font = Font(name=F, bold=True, size=14)
header(oz, 3, ["Kategori", "Adet", "Ciro (TL)", "Maliyet (TL)", "Brüt Kâr (TL)", "Brüt Marj %"], [16, 10, 15, 15, 15, 12])
cats = ["Mobilya", "Aydınlatma", "Kırtasiye"]
for i, cat in enumerate(cats, 4):
    oz.cell(row=i, column=1, value=cat).font = BOLD
    oz.cell(row=i, column=2, value=f'=SUMIFS(Satışlar!$E$2:$E${last_s},Satışlar!$D$2:$D${last_s},$A{i})')
    oz.cell(row=i, column=3, value=f'=SUMIFS(Satışlar!$F$2:$F${last_s},Satışlar!$D$2:$D${last_s},$A{i})')
    oz.cell(row=i, column=4, value=f'=SUMIFS(Satışlar!$G$2:$G${last_s},Satışlar!$D$2:$D${last_s},$A{i})')
    oz.cell(row=i, column=5, value=f"=C{i}-D{i}")
    oz.cell(row=i, column=6, value=f"=IF(C{i}=0,0,E{i}/C{i})")
tot = 4 + len(cats)
oz.cell(row=tot, column=1, value="Toplam").font = BOLD
for col, L in zip(range(2, 6), "BCDE"):
    oz.cell(row=tot, column=col, value=f"=SUM({L}4:{L}{tot-1})").font = BOLD
oz.cell(row=tot, column=6, value=f"=IF(C{tot}=0,0,E{tot}/C{tot})").font = BOLD
for r in range(4, tot + 1):
    for col in range(1, 7):
        oz.cell(row=r, column=col).border = BOX
    for col in (3, 4, 5):
        oz.cell(row=r, column=col).number_format = TL
    oz.cell(row=r, column=6).number_format = PCT

m0 = tot + 3
header(oz, m0, ["Ay", "Ciro (TL)", "Brüt Kâr (TL)"], [16, 10, 15])
oz.column_dimensions["B"].width = 14
for i, mname in enumerate(MONTHS, m0 + 1):
    oz.cell(row=i, column=1, value=mname).font = BOLD
    oz.cell(row=i, column=2, value=f'=SUMIFS(Satışlar!$F$2:$F${last_s},Satışlar!$B$2:$B${last_s},$A{i})').number_format = TL
    oz.cell(row=i, column=3, value=f'=SUMIFS(Satışlar!$H$2:$H${last_s},Satışlar!$B$2:$B${last_s},$A{i})').number_format = TL
    for col in range(1, 4):
        oz.cell(row=i, column=col).border = BOX
m_last = m0 + len(MONTHS)

oz.cell(row=m_last + 2, column=1, value="Sipariş verilmesi gereken ürün sayısı:").font = BOLD
c = oz.cell(row=m_last + 2, column=3, value=f'=COUNTIF(Ürünler!$H$2:$H${last_p},"SİPARİŞ VER")')
c.font = Font(name=F, bold=True, color="9C0006")
c.comment = Comment("Mevcut stok, minimum stok seviyesinin altına düşen ürünler (Ürünler sayfası).", "Alper")

ch = BarChart()
ch.type = "col"
ch.title = "Aylık Ciro ve Brüt Kâr (TL)"
ch.add_data(Reference(oz, min_col=2, max_col=3, min_row=m0, max_row=m_last), titles_from_data=True)
ch.set_categories(Reference(oz, min_col=1, min_row=m0 + 1, max_row=m_last))
ch.height, ch.width = 8, 16
ch.roundedCorners = False
ch.legend.position = "b"
ch.legend.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.y_axis.numFmt = "#,##0"
oz.add_chart(ch, "H3")

wb.move_sheet("Özet", offset=-2)
wb.active = 0
wb.save("stok_satis_maliyet_ornek.xlsx")

# Python check of the same numbers (used for the preview image and to verify formulas)
price = {p[0]: (p[2], p[3], p[1]) for p in PRODUCTS}
cat_tot = {c: [0, 0, 0] for c in cats}
mon = {m: [0, 0] for m in MONTHS}
for d, name, q in rows:
    pz, cz, cat = price[name]
    cat_tot[cat][0] += q; cat_tot[cat][1] += q * pz; cat_tot[cat][2] += q * cz
    mon[MONTHS[d.month - 1]][0] += q * pz; mon[MONTHS[d.month - 1]][1] += q * (pz - cz)
print("categories:", {k: (v[0], v[1], v[1] - v[2], round((v[1] - v[2]) / v[1], 3)) for k, v in cat_tot.items()})
print("months:", mon)
print("reorder:", [p[0] for p in PRODUCTS if p[4] < p[5]])
import json; json.dump({"cat": cat_tot, "mon": mon}, open("check.json", "w"), ensure_ascii=False)
