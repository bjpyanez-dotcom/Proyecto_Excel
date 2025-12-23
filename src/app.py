import openpyxl 
from tabulate import tabulate

excel_dataframe = openpyxl.load_workbook('HBO 5887-7 PROFORMA INVOICE-2.xlsx',data_only=True)
dataframe = excel_dataframe.active
data = []

itmen_actual = None

for r in range (8,17):
    current_row = []

    for c in [1,3,4,8,9,10]:
        valor = dataframe.cell (row=r, column=c).value
        current_row.append(valor)

    if not current_row[1]:
       continue

    if current_row [0]:
       itmen_actual = current_row[0]
    else :
       current_row[0] = itmen_actual

    
    items_forzados = [
        "side shift fuction",
        "voltage transformer (110v, 50/6hz)"
    ]

    descripcion = current_row[1]

    if descripcion:
        desc_limpia = str(descripcion).strip().lower() 

        if desc_limpia in items_forzados:
         
         if current_row[3] in (None, "" , 0):
            current_row[3] = 1
              
         if current_row[4] in (None, "" , 0):
            current_row[4] = 1

    if any(current_row):
        data.append(current_row)

print(tabulate(data, tablefmt="fancy_grid"))
