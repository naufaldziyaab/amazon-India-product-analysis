import json, math, sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils import get_column_letter as L

clean, sent_csv, themes_json, out = sys.argv[1:5]
c = pd.read_excel(clean, sheet_name='Clean_Data')
s = pd.read_csv(sent_csv)[['product_id', 'n_reviews', 'avg_sentiment', 'pct_positive', 'pct_negative']]
d = c.merge(s, on='product_id', how='left')
themes = json.load(open(themes_json))['rows']
N = len(d); last = N + 1

NAVY = '1F3864'; BLUE = '2E75B6'; LIGHT = 'EEF3FA'; GREY = '595959'
F = lambda **k: Font(name='Arial', **k)
thin = Side(style='thin', color='D9D9D9')

wb = Workbook()
dash = wb.active; dash.title = 'Dashboard'
data = wb.create_sheet('Data'); calc = wb.create_sheet('Calc')

# ---------- Data sheet ----------
cols = ['product_id', 'product_name', 'main_category', 'sub_category', 'actual_price', 'discounted_price',
        'discount_percentage', 'rating', 'rating_count', 'n_reviews', 'avg_sentiment', 'pct_positive', 'pct_negative',
        'category_group', 'discount_band', 'price_band', 'rating_band']
data.append(cols)
for i, r in enumerate(d.itertuples(index=False), start=2):
    data.append([r.product_id, r.product_name, r.main_category, r.sub_category, r.actual_price, r.discounted_price,
                 r.discount_percentage, r.rating, int(r.rating_count), int(r.n_reviews), r.avg_sentiment, r.pct_positive, r.pct_negative,
                 f'=IF(C{i}="Electronics","Electronics",IF(C{i}="Home&Kitchen","Home and Kitchen",IF(C{i}="Computers&Accessories","Computers and Accessories",IF(C{i}="OfficeProducts","Office Products","Others"))))',
                 f'=IF(G{i}<=0.2,"Up to 20%",IF(G{i}<=0.4,"21 to 40%",IF(G{i}<=0.6,"41 to 60%",IF(G{i}<=0.8,"61 to 80%","Over 80%"))))',
                 f'=IF(F{i}<=500,"Under 500",IF(F{i}<=1000,"500 to 1K",IF(F{i}<=5000,"1K to 5K",IF(F{i}<=20000,"5K to 20K","Over 20K"))))',
                 f'=IF(H{i}<=3.5,"3.5 or below",IF(H{i}<=3.9,"3.6 to 3.9",IF(H{i}<=4.2,"4.0 to 4.2",IF(H{i}<=4.5,"4.3 to 4.5","Above 4.5"))))'])
fmt = {'E': '"₹"#,##0', 'F': '"₹"#,##0', 'G': '0%', 'H': '0.0', 'I': '#,##0', 'K': '0.00', 'L': '0%', 'M': '0%'}
widths = [13, 50, 22, 22, 12, 15, 18, 8, 12, 10, 13, 12, 12, 24, 13, 12, 13]
for j, w in enumerate(widths, 1): data.column_dimensions[L(j)].width = w
for row in data.iter_rows(min_row=2):
    for cell in row:
        cell.font = F(size=10)
        if cell.column_letter in fmt: cell.number_format = fmt[cell.column_letter]
for cell in data[1]:
    cell.font = F(bold=True, color='FFFFFF'); cell.fill = PatternFill('solid', start_color=NAVY)
for cell in data[1][13:]: cell.fill = PatternFill('solid', start_color=BLUE)
data.freeze_panes = 'A2'; data.auto_filter.ref = f'A1:Q{last}'

R = lambda col: f'Data!${col}$2:${col}${last}'

# ---------- Calc sheet ----------
def hdr(ws, row, labels, col=1):
    for k, t in enumerate(labels):
        cc = ws.cell(row=row, column=col + k, value=t)
        cc.font = F(bold=True, color='FFFFFF'); cc.fill = PatternFill('solid', start_color=NAVY)
def title(ws, row, text, col=1):
    ws.cell(row=row, column=col, value=text).font = F(bold=True, size=12, color=NAVY)

calc.column_dimensions['A'].width = 30
for col in 'BCDEF': calc.column_dimensions[col].width = 16
title(calc, 1, 'Summary tables that feed the Dashboard. All values are formulas on the Data sheet.')

# Overall KPIs rows 3-12
title(calc, 3, 'Overall')
kpis = [('Products', f'=COUNTA({R("A")})', '#,##0'),
        ('Average rating', f'=AVERAGE({R("H")})', '0.00'),
        ('Average discount', f'=AVERAGE({R("G")})', '0%'),
        ('Median price after discount', f'=MEDIAN({R("F")})', '"₹"#,##0'),
        ('Reviews analyzed', f'=SUM({R("J")})', '#,##0'),
        ('Positive reviews', f'=SUMPRODUCT({R("J")},{R("L")})/B8', '0%'),
        ('Negative reviews', f'=SUMPRODUCT({R("J")},{R("M")})/B8', '0%'),
        ('Neutral reviews', '=1-B9-B10', '0%'),
        ('Correlation discount vs rating', f'=CORREL({R("G")},{R("H")})', '0.00'),
        ('Correlation rating vs sentiment', f'=CORREL({R("H")},{R("K")})', '0.00')]
for k, (lab, f, nf) in enumerate(kpis):
    calc.cell(row=4 + k, column=1, value=lab).font = F()
    cc = calc.cell(row=4 + k, column=2, value=f); cc.font = F(); cc.number_format = nf
# rows: 4 products,5 rating,6 discount,7 median,8 reviews,9 pos,10 neg,11 neutral,12 corr d-r,13 corr r-s

# Category table rows 16-21
title(calc, 15, 'By category')
hdr(calc, 16, ['Category', 'Products', 'Avg rating', 'Avg discount', 'Median price'])
cats = ['Electronics', 'Home and Kitchen', 'Computers and Accessories', 'Office Products', 'Others']
for k, cat in enumerate(cats):
    r = 17 + k
    calc.cell(row=r, column=1, value=cat)
    calc.cell(row=r, column=2, value=f'=COUNTIF({R("N")},A{r})').number_format = '#,##0'
    calc.cell(row=r, column=3, value=f'=AVERAGEIFS({R("H")},{R("N")},A{r})').number_format = '0.00'
    calc.cell(row=r, column=4, value=f'=AVERAGEIFS({R("G")},{R("N")},A{r})').number_format = '0%'
    calc[f'E{r}'] = ArrayFormula(f'E{r}', f'=MEDIAN(IF({R("N")}=A{r},{R("F")}))'); calc[f'E{r}'].number_format = '"₹"#,##0'

def band_table(top, name, key_col, bands, extra=None):
    title(calc, top, name)
    hdr(calc, top + 1, ['Band', 'Products', 'Avg rating'] + ([extra[0]] if extra else []))
    for k, b in enumerate(bands):
        r = top + 2 + k
        calc.cell(row=r, column=1, value=b)
        calc.cell(row=r, column=2, value=f'=COUNTIF({R(key_col)},A{r})').number_format = '#,##0'
        calc.cell(row=r, column=3, value=f'=AVERAGEIFS({R("H")},{R(key_col)},A{r})').number_format = '0.00'
        if extra:
            calc.cell(row=r, column=4, value=f'=AVERAGEIFS({R(extra[1])},{R(key_col)},A{r})').number_format = extra[2]

band_table(24, 'By discount size', 'O', ['Up to 20%', '21 to 40%', '41 to 60%', '61 to 80%', 'Over 80%'])          # rows 26-30
band_table(33, 'By price range in rupees', 'P', ['Under 500', '500 to 1K', '1K to 5K', '5K to 20K', 'Over 20K'],
           ('Avg discount', 'G', '0%'))                                                                            # rows 35-39
band_table(42, 'Sentiment by rating group', 'Q', ['3.5 or below', '3.6 to 3.9', '4.0 to 4.2', '4.3 to 4.5', 'Above 4.5'],
           ('Negative reviews', 'M', '0%'))                                                                        # rows 44-48

# Rating distribution rows 52-68
title(calc, 51, 'Rating distribution')
hdr(calc, 52, ['Rating', 'Products'])
calc.cell(row=53, column=1, value='Below 3.5')
calc.cell(row=53, column=2, value=f'=COUNTIF({R("H")},"<3.45")')
for k, v in enumerate([x / 10 for x in range(35, 51)]):
    r = 54 + k
    calc.cell(row=r, column=1, value=f'{v:.1f}')
    calc.cell(row=r, column=2, value=f'=COUNTIFS({R("H")},">="&({v}-0.05),{R("H")},"<"&({v}+0.05))')

# Sentiment split rows 73-75
title(calc, 72, 'Review sentiment split')
hdr(calc, 73, ['Sentiment', 'Share'])
for k, (lab, ref) in enumerate([('Positive', '=B9'), ('Neutral', '=B11'), ('Negative', '=B10')]):
    calc.cell(row=74 + k, column=1, value=lab); calc.cell(row=74 + k, column=2, value=ref).number_format = '0%'

# Complaint themes rows 80+
title(calc, 79, 'Complaint themes from review keywords. Values computed by sentiment.py in Python')
hdr(calc, 80, ['Theme', 'Reviews mentioning', 'Share negative', 'Share of all complaints'])
for k, t in enumerate(themes):
    r = 81 + k
    calc.cell(row=r, column=1, value=t['theme'])
    calc.cell(row=r, column=2, value=t['n_reviews']).number_format = '#,##0'
    calc.cell(row=r, column=3, value=t['pct_negative']).number_format = '0%'
    calc.cell(row=r, column=4, value=t['share_of_complaints']).number_format = '0%'
    for col in (2, 3, 4): calc.cell(row=r, column=col).font = F(color='0000FF')
THEME_END = 80 + len(themes)
for row in calc.iter_rows():
    for cell in row:
        if cell.font is None or (not cell.font.bold and cell.font.color is None): cell.font = F()
        elif not cell.font.name or cell.font.name != 'Arial':
            cell.font = Font(name='Arial', bold=cell.font.bold, size=cell.font.size, color=cell.font.color)

# ---------- Dashboard sheet ----------
dash.sheet_view.showGridLines = False
for j in range(1, 27): dash.column_dimensions[L(j)].width = 9.5
dash.column_dimensions['A'].width = 2
dash['B2'] = 'Amazon India Product Dashboard'; dash['B2'].font = F(bold=True, size=20, color=NAVY)
dash['B3'] = '1,348 unique products and 9,336 customer reviews after cleaning. All figures update from the Data sheet. Rating charts start at 3.5 so small differences are visible.'
dash['B3'].font = F(size=10, color=GREY)

tiles = [('Products', '=Calc!B4', '#,##0'), ('Average rating', '=Calc!B5', '0.00'), ('Average discount', '=Calc!B6', '0%'),
         ('Median price', '=Calc!B7', '"₹"#,##0'), ('Positive reviews', '=Calc!B9', '0%'), ('Negative reviews', '=Calc!B10', '0%')]
for k, (lab, f, nf) in enumerate(tiles):
    c0 = 2 + k * 4
    dash.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c0 + 2)
    dash.merge_cells(start_row=6, start_column=c0, end_row=7, end_column=c0 + 2)
    a = dash.cell(row=5, column=c0, value=lab); a.font = F(size=10, color=GREY)
    v = dash.cell(row=6, column=c0, value=f); v.font = F(bold=True, size=22, color=NAVY); v.number_format = nf
    for rr in (5, 6, 7):
        for cc in range(c0, c0 + 3):
            dash.cell(row=rr, column=cc).fill = PatternFill('solid', start_color=LIGHT)
    a.alignment = Alignment(horizontal='left', vertical='bottom', indent=1)
    v.alignment = Alignment(horizontal='left', vertical='center', indent=1)
dash.row_dimensions[5].height = 20; dash.row_dimensions[6].height = 22; dash.row_dimensions[7].height = 22

def style(ch, t, ytitle=None, fmt_=None, pct=False):
    ch.title = t; ch.roundedCorners = False; ch.legend = None
    ch.height = 7.5; ch.width = 22
    ch.style = 10
    if hasattr(ch, 'x_axis'):
        ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.y_axis.majorGridlines = None
        if fmt_: ch.y_axis.numFmt = fmt_
        if ytitle: ch.y_axis.title = ytitle
    ch.title.overlay = False

def bar(ref_rows, cats_col, val_col, t, horiz=True, nf='0.00', ymin=None, color=BLUE):
    ch = BarChart(); ch.type = 'bar' if horiz else 'col'
    ch.add_data(Reference(calc, min_col=val_col, min_row=ref_rows[0], max_row=ref_rows[1]), titles_from_data=False)
    ch.set_categories(Reference(calc, min_col=cats_col, min_row=ref_rows[0], max_row=ref_rows[1]))
    style(ch, t, fmt_=nf)
    ser = ch.series[0]; ser.graphicalProperties.solidFill = color; ser.graphicalProperties.line.solidFill = color
    ser.dLbls = DataLabelList(); ser.dLbls.showVal = True; ser.dLbls.numFmt = nf
    for a in ('showSerName', 'showCatName', 'showLegendKey', 'showPercent'): setattr(ser.dLbls, a, False)
    ch.gapWidth = 60
    if horiz: ch.x_axis.scaling.orientation = 'maxMin'
    if ymin is not None: ch.y_axis.scaling.min = ymin
    return ch

dash.add_chart(bar((17, 21), 1, 3, 'Average rating by category', nf='0.00', ymin=3.5), 'B9')
dash.add_chart(bar((17, 21), 1, 4, 'Average discount by category', nf='0%'), 'N9')
dash.add_chart(bar((26, 30), 1, 3, 'Average rating by discount size', nf='0.00', ymin=3.5), 'B24')
dash.add_chart(bar((35, 39), 1, 3, 'Average rating by price range in rupees', nf='0.00', ymin=3.5), 'N24')
dash.add_chart(bar((53, 69), 1, 2, 'Rating distribution in number of products', horiz=False, nf='0'), 'B39')

dn = DoughnutChart(); dn.add_data(Reference(calc, min_col=2, min_row=74, max_row=76), titles_from_data=False)
dn.set_categories(Reference(calc, min_col=1, min_row=74, max_row=76))
dn.title = 'Review sentiment split'; dn.roundedCorners = False; dn.height = 7.5; dn.width = 22; dn.holeSize = 55
dn.title.overlay = False
from openpyxl.chart.series import DataPoint
for idx, colr in enumerate(['2E75B6', 'BFBFBF', 'C00000']):
    pt = DataPoint(idx=idx); pt.graphicalProperties.solidFill = colr; dn.series[0].dPt.append(pt)
dn.series[0].dLbls = DataLabelList(); dn.series[0].dLbls.showPercent = True
for a in ('showSerName', 'showCatName', 'showLegendKey', 'showVal'): setattr(dn.series[0].dLbls, a, False)
from openpyxl.chart.legend import Legend
dn.legend = Legend(); dn.legend.position = 'r'; dn.legend.overlay = False
dash.add_chart(dn, 'N39')

c1 = bar((44, 48), 1, 4, 'Share of negative reviews by star rating', nf='0%', color='C00000'); c1.height = 10
c2 = bar((81, THEME_END), 1, 3, 'Complaint themes by share of negative reviews', nf='0%', color='C00000'); c2.height = 10
dash.add_chart(c1, 'B54'); dash.add_chart(c2, 'N54')

# Insights and recommendations
top = 75
dash.cell(row=top, column=2, value='Key insights and recommendations').font = F(bold=True, size=14, color=NAVY)
heads = [('Insight', 2, 7), ('Evidence', 8, 15), ('Recommendation', 16, 25)]
for t, c1, c2 in heads:
    dash.merge_cells(start_row=top + 1, start_column=c1, end_row=top + 1, end_column=c2)
    h = dash.cell(row=top + 1, column=c1, value=t); h.font = F(bold=True, color='FFFFFF')
    for cc in range(c1, c2 + 1): dash.cell(row=top + 1, column=cc).fill = PatternFill('solid', start_color=NAVY)
    h.alignment = Alignment(indent=1, vertical='center')
rows = [
 ('1. Deep discounts do not win customers',
  '="Products discounted up to 20% average "&TEXT(Calc!C26,"0.00")&" stars while products discounted over 80% average "&TEXT(Calc!C30,"0.00")&". Correlation of discount with rating is "&TEXT(Calc!B12,"0.00")&"."',
  'Cap routine discounts around 40% and stop using very deep cuts as the main lever. Review every product that needs more than 60% off to sell and fix its quality or listing instead.'),
 ('2. Broken products and poor after sales service drive complaints',
  '="Reviews that mention a product breaking or stopping are "&TEXT(Calc!C81,"0%")&" negative. Reviews about returns and warranty are "&TEXT(Calc!C82,"0%")&" negative."',
  'Tighten quality checks with suppliers of electronics and accessories. Make replacement and warranty steps simple and visible on the product page to protect ratings.'),
 ('3. Review text confirms star ratings',
  '="Rating and review sentiment correlate at "&TEXT(Calc!B13,"0.00")&". Products rated 3.5 or below have "&TEXT(Calc!D44,"0%")&" negative reviews versus "&TEXT(Calc!D48,"0%")&" for products above 4.5."',
  'Track the share of negative reviews per product every month as an early warning. Flag any product that passes 25% negative reviews for supplier review before its rating drops.'),
 ('4. Premium products satisfy more',
  '="Products over 20K rupees average "&TEXT(Calc!C39,"0.00")&" stars with an average discount of "&TEXT(Calc!D39,"0%")&". Products under 500 rupees average "&TEXT(Calc!C35,"0.00")&" with "&TEXT(Calc!D35,"0%")&" off."',
  'Grow the mid to premium assortment and promote it on quality and warranty rather than price. Use bundles for cheap accessories instead of heavier discounts.'),
 ('5. Office Products is a small but strong category',
  '="Office Products averages "&TEXT(Calc!C20,"0.00")&" stars with only "&TEXT(Calc!D20,"0%")&" discount but holds just "&TEXT(Calc!B20,"0")&" products. Computers and Accessories discounts "&TEXT(Calc!D19,"0%")&" on average."',
  'Expand the Office Products range since customers rate it highly without big discounts. Treat its result with care until more products are added.'),
]
for k, (ins, ev, rec) in enumerate(rows):
    r = top + 2 + k
    dash.row_dimensions[r].height = 62
    for (txt, c1, c2), bold in zip([(ins, 2, 7), (ev, 8, 15), (rec, 16, 25)], [True, False, False]):
        dash.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        cell = dash.cell(row=r, column=c1, value=txt)
        cell.font = F(bold=bold, size=10, color=NAVY if bold else '000000')
        cell.alignment = Alignment(wrap_text=True, vertical='top', indent=1)
        for cc in range(c1, c2 + 1):
            dash.cell(row=r, column=cc).border = Border(bottom=thin)
            if k % 2 == 0: dash.cell(row=r, column=cc).fill = PatternFill('solid', start_color='F7F9FC')
note = top + 8
dash.cell(row=note, column=2, value='Notes. Sentiment uses the VADER model on review text. Complaint themes are keyword based and indicative. Office Products has few products so read its result with care. Source data is amazon.xlsx after cleaning.').font = F(size=9, color=GREY, italic=True)
dash.page_setup.orientation = 'landscape'; dash.page_setup.fitToWidth = 1; dash.page_setup.fitToHeight = 0
dash.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(out); print('saved')
