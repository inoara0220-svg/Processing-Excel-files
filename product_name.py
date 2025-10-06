ws_sum.cell(row=1, column=1).value = 'Product'
product_list = []

for row in range(2, ws.max_row+1):
        product_name = ws.cell(row=row, column=2).value
        if product_name not in product_list:
            product_list.append(product_name)

for i, name in enumerate(product_list, start=2):
    ws_sum.cell(row=i, column=1).value = name


