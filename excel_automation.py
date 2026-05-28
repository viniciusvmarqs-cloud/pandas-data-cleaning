import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

df=pd.read_excel("C:/Users/Vinícius/Documents/GitHub/Excel_automation/desorganized_excel.xlsx")
df=df.dropna()
df=df.drop_duplicates(subset="ID",keep="first")
df=df[df!="ERROR"].dropna()
df["Seller"]=df["Seller"].str.title()
df['Seller'] = df['Seller'].str.replace('Joã£O', 'João', regex=False)
df["ID"]=range(1, len(df)+1)
df=df.sort_values(by="ID",ascending=True)
df = df[['ID', 'Seller', 'Price', 'Region']]
print(df)
arqv="C:/Users/Vinícius/Documents/GitHub/Excel_automation/organized_excel.xlsx"
df.to_excel(arqv,index=False)
wb=load_workbook(arqv)
ws=wb.active
header_font=Font(bold=True,color="FFFFFF")
header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
alignment = Alignment(horizontal="center", vertical="center")
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                     top=Side(style='thin'), bottom=Side(style='thin'))
for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = alignment
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
    for cell in row:
        cell.alignment = alignment
        cell.border = thin_border
for col in ws.columns:
    max_length = 0
    column = col[0].column_letter
    for cell in col:
        if len(str(cell.value)) > max_length:
            max_length = len(str(cell.value))
    ws.column_dimensions[column].width = max_length + 2
wb.save(arqv)

