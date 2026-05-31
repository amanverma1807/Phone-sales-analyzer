# importing required libraries

# from itertools import groupby

import pandas as pd
from openpyxl import workbook,load_workbook
from openpyxl.styles import colors,fonts,borders,PatternFill,Alignment,Side,Border,NumberFormatDescriptor
from datetime import datetime
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart,Reference

# ----------------------------------
# --------work using pandas---------
# ----------------------------------

# reading excel file as input

df = pd.read_excel('C:\\python projects\\pandas practice\\Phone sales analyzer\\sales.xlsx')


# adding new column
df['Total'] = df['Qty'] * df['Price']
df = df.sort_values(by='Total',ascending=False)

# calculating total 

grandtotal = df['Total'].sum()
gst = grandtotal*0.18
final_total = grandtotal+gst


# calculating most and least sold phone names with their quaintity 

phone_sales = df.groupby('Model')['Qty'].sum()
phone_sales1 = df.groupby('Phone')['Qty'].sum()

most_sold_qty = phone_sales.max()
least_sold_qty = phone_sales.min()

most_sold_qty1 = phone_sales1.max()
least_sold_qty1 = phone_sales1.min()

most_sold_phone = phone_sales[phone_sales == most_sold_qty]
least_sold_phone = phone_sales[phone_sales == least_sold_qty]

most_sold_phone1 = phone_sales1[phone_sales1 == most_sold_qty1]
least_sold_phone1 = phone_sales1[phone_sales1 == least_sold_qty1]

# saving file 

df.to_excel('C:\\python projects\\pandas practice\\Phone sales analyzer\\output_folder\\Final_sales_report.xlsx',index=False)


# ---------------------------------------
# ---------work using openpyxl-----------
# ---------------------------------------

# loading excel file 

wb = load_workbook('C:\\python projects\\pandas practice\\Phone sales analyzer\\output_folder\\Final_sales_report.xlsx')
ws = wb.active

# adding 2 extra rows for additonal headings

ws.insert_rows(1,2)
start_row = 3
last_row = ws.max_row+2

# asigning new headings with realtime date data

ws['A'+ str(start_row-2)] = "Mobile Phone Sales Analyzer"
today = datetime.now().strftime('%d/%m/%Y')
ws["I"+str(start_row-2)] = f"Date :{today}"

# Adding new headings with total sale details

ws['A'+str(last_row)] = "Grand Total"
ws['B'+str(last_row)] = grandtotal


ws['A'+str(last_row+1)] = 'GST' 
ws['B'+str(last_row+1)] = gst


ws['A'+str(last_row+2)] = "Final total"
ws['B'+str(last_row+2)] = final_total

# numberformatting cash values

ws['B'+ str(last_row)].number_format = '"₹"#,##,##,##0'

ws['B'+ str(last_row+1)].number_format = '"₹"#,##,##,##0'

ws['B'+ str(last_row+2)].number_format = '"₹"#,##,##,##0'

for i in range(start_row+1,last_row+1):
    ws['D'+str(i)].number_format = '"₹"#,##,##,##0'
    ws['E'+str(i)].number_format = '"₹"#,##,##,##0'

# Adding new heading with phone selling details 

ws['G3']= "Most sold phones "
ws['H3']= 'Model'
ws['I3'] = 'Qty'

ws["G5"] = 'Least sold phones'
ws['H5']= 'Model'
ws['I5'] = 'Qty'

ws['G4'] = most_sold_phone1.index[0]
ws['H4'] = most_sold_phone.index[0]
ws['I4'] = most_sold_qty

ws['G6'] = least_sold_phone1.index[0]
ws['H6'] = least_sold_phone.index[0]
ws['I6'] = least_sold_qty

# filling every 2nd row with grey

grey_fill = PatternFill(start_color='EAEAEA',end_color='EAEAEA',fill_type="solid")

for row in range(start_row-1,ws.max_row+1):
    if row % 2 == 0:
        for col in range(1,ws.max_column+1):
            ws.cell(row=row,column=col).fill = grey_fill

# adding font style and color fill to heading

for i in range(1,ws.max_column+1):
    char = get_column_letter(i)
    ws[char+str(start_row)].font = fonts.Font(bold=True,color='F5F5DC')
    ws.column_dimensions[char].width = 18
    ws[char+str(start_row)].fill =PatternFill(start_color='36454F',end_color='36454F' ,fill_type='solid' )

# adding font style and color fill to last three cell in 1st column

for i in range(last_row,last_row+3):
    ws['A'+str(i)].font = fonts.Font(bold=True,color='E9DCC9')
    ws['A'+str(i)].fill = PatternFill(start_color='483C2E',end_color='483C2E' ,fill_type='solid' )

# aligning the headings in the center 

for i in range(1,ws.max_column+1):
    char = get_column_letter(i)
    ws[char+str(start_row)].alignment = Alignment(horizontal = 'center', vertical = 'center')

for i in range(7,ws.max_column+1):
    char = get_column_letter(i)
    ws[char +"5"].alignment = Alignment(horizontal = 'center', vertical = 'center')

# adding borders

thin = Side(style='thin' )
border = Border(
    left=thin,
    right=thin,
    top=thin,
    bottom=thin
)

for row in range(start_row-2,ws.max_row+1):
    for col in range(1,ws.max_column+1):
        cell = ws.cell(row=row, column=col)
        cell.border = border

# adding style to first row 

ws['A'+str(start_row-2)].font = fonts.Font(bold=True,color='EAEAEA')
ws['I'+str(start_row-2)].font = fonts.Font(bold=True,color='EAEAEA')


for i in range(1,ws.max_column+1):
    char = get_column_letter(i)
    ws[char+'1'].fill =PatternFill(start_color='36454F',end_color='36454F' ,fill_type='solid' )


for i in range(7,ws.max_column+1):
    char = get_column_letter(i)
    ws[char+str(start_row+2)].fill =PatternFill(start_color='36454F',end_color='36454F' ,fill_type='solid' )
    ws[char+str(start_row+2)].font = fonts.Font(bold=True,color='EAEAEA')

#  making chart

chart_data = df.groupby('Phone')['Total'].sum().reset_index()

ws2 = wb.create_sheet("chart_data")
ws2.sheet_state = 'hidden'

ws2['A1'] = 'Phone'
ws2['B1'] = 'Total'

for idx, row in chart_data.iterrows():
    ws2[f'A{2+idx}'] = row['Phone']
    ws2[f'B{2+idx}'] = row['Total']

    last = 1 + len(chart_data)

y_axis_value = Reference(ws2, min_col=2, min_row=2, max_row=last)
x_axis_value = Reference(ws2, min_col=1, min_row=2, max_row=last)

chart = BarChart()
chart.add_data(y_axis_value, titles_from_data=False)
chart.set_categories(x_axis_value)

chart.title = "Phone Sales Revenue"
chart.y_axis.title = "Revenue"
chart.x_axis.title = "Phone"
chart.style = 10

ws.add_chart(chart, "K3") 

# saving the adjustments in output file

wb.save('C:\\python projects\\pandas practice\\Phone sales analyzer\\output_folder\\Final_sales_report.xlsx')