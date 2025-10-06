from openpyxl import load_workbook

wb = load_workbook(input('type the name of an Excel file with .xlsx at the end >  '))
ws = wb.active
ws.cell(row=1, column=ws.max_column+1).value = 'Amount'
ws_sum = wb.create_sheet(title='Summary', index=0)
ws_sum.cell(row=1, column=1).value = 'Product'
ws_sum.cell(row=2, column=1).value = 'Apple'
ws_sum.cell(row=3, column=1).value = 'Banana'
ws_sum.cell(row=4, column=1).value = 'Orange'
ws_sum.cell(row=1, column=2).value = 'Total Sales'
apple_total = 0
banana_total = 0
orange_total = 0

for row in range(2, 7):
    Quantity = ws.cell(row=row, column=3).value
    Price = ws.cell(row=row, column=4).value
    ws.cell(row=row, column=5).value = Quantity * Price
    if ws.cell(row=row, column=2).value == 'Apple':
        pre_num_apple = ws.cell(row=row, column=5).value
        apple_total = pre_num_apple + apple_total
    elif ws.cell(row=row, column=2).value == 'Banana':
        pre_num_banana = ws.cell(row=row, column=5).value
        banana_total = pre_num_banana + banana_total
    elif ws.cell(row=row, column=2).value == 'Orange':
        pre_num_orange = ws.cell(row=row, column=5).value
        orange_total = pre_num_orange + orange_total

ws_sum.cell(row=2, column=2).value = apple_total
ws_sum.cell(row=3, column=2).value = banana_total
ws_sum.cell(row=4, column=2).value = orange_total
wb.save('sales_data.xlsx')





