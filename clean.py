import pandas as pd, sys
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
src, out = sys.argv[1], sys.argv[2]
raw = pd.read_excel(src); n0=len(raw)
df = raw.copy()
num = lambda s: pd.to_numeric(s.astype(str).str.replace(r'[₹,%]','',regex=True).str.strip(), errors='coerce')
df['discounted_price']=num(df.discounted_price); df['actual_price']=num(df.actual_price)
df['discount_percentage']=num(df.discount_percentage)/100
df['rating']=pd.to_numeric(df.rating.astype(str).str.strip(), errors='coerce')
df['rating_count']=num(df.rating_count)
bad_rating=df.rating.isna().sum(); bad_count=df.rating_count.isna().sum()
df=df.dropna(subset=['rating','rating_count'])
url_rows=int(df.review_content.astype(str).str.contains('http').sum())
df['review_content']=df.review_content.astype(str).str.replace(r'https?://\S+','',regex=True).str.replace(r',\s*,',',',regex=True).str.strip(' ,')
sp_rows=int(df.product_name.str.contains('  ').sum())
df['product_name']=df.product_name.str.replace(r'\s+',' ',regex=True).str.strip()
n1=len(df)
df=df.drop_duplicates(subset='product_id', keep='first'); n2=len(df)
cat=df.category.str.split('|')
df['main_category']=cat.str[0]; df['sub_category']=cat.str[-1]
df['rating_count']=df.rating_count.astype(int)
df=df.drop(columns=['img_link','product_link','user_id','user_name','review_id','category'])
cols=['product_id','product_name','main_category','sub_category','actual_price','discounted_price','discount_percentage','rating','rating_count','about_product','review_title','review_content']
df=df[cols].reset_index(drop=True)
with pd.ExcelWriter(out, engine='openpyxl') as w:
    df.to_excel(w, sheet_name='Clean_Data', index=False)
    log=pd.DataFrame([
        ['Starting rows', n0, ''],
        ['Prices converted from text to numbers', '', 'Removed the rupee sign and thousand separators in discounted_price and actual_price'],
        ['Discount converted to a fraction', '', '64% becomes 0.64 in discount_percentage'],
        ['Removed rows with an invalid rating', int(bad_rating), 'Product B08L12N5H1 had a pipe character as its rating'],
        ['Removed rows with a missing rating count', int(bad_count), 'Products B0B94JPY2N and B0BQRJ3C47'],
        ['Removed duplicate product IDs', n1-n2, 'Kept the first row since duplicates differ only in reviews or rating count'],
        ['Removed image links from review text', url_rows, 'Rows whose review_content held a URL'],
        ['Fixed double spaces in product names', sp_rows, ''],
        ['Split the category path', '', 'main_category is the first level and sub_category is the last level'],
        ['Dropped columns', '', 'img_link product_link user_id user_name review_id category'],
        ['Added a formula column', '', 'discount_amount equals actual_price minus discounted_price'],
        ['Final rows', n2, ''],
    ], columns=['Step','Rows','Notes'])
    log.to_excel(w, sheet_name='Cleaning_Log', index=False)
wb=load_workbook(out); ws=wb['Clean_Data']
ws.insert_cols(7); ws['G1']='discount_amount'
for r in range(2, ws.max_row+1):
    ws[f'G{r}']=f'=E{r}-F{r}'
hdr=PatternFill('solid',start_color='1F3864'); 
widths={'A':13,'B':50,'C':22,'D':24,'E':13,'F':16,'G':16,'H':18,'I':9,'J':13,'K':40,'L':35,'M':40}
for s in wb.worksheets:
    for row in s.iter_rows():
        for c in row: c.font=Font(name='Arial', size=10)
    for c in s[1]:
        c.font=Font(name='Arial', bold=True, color='FFFFFF'); c.fill=hdr; c.alignment=Alignment(horizontal='center', vertical='center')
    s.freeze_panes='A2'
for k,v in widths.items(): ws.column_dimensions[k].width=v
for r in range(2, ws.max_row+1):
    for col in 'EFG': ws[f'{col}{r}'].number_format='"₹"#,##0'
    ws[f'H{r}'].number_format='0%'; ws[f'I{r}'].number_format='0.0'; ws[f'J{r}'].number_format='#,##0'
ws.auto_filter.ref=ws.dimensions
lg=wb['Cleaning_Log']
for k,v in {'A':48,'B':14,'C':55}.items(): lg.column_dimensions[k].width=v
wb.save(out)
print(n0,n1,n2, df.main_category.value_counts().to_dict())
