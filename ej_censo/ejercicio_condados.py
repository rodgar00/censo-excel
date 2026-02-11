import openpyxl
from pprint import pprint

workbook_condados = openpyxl.load_workbook("censuspopdata.xlsx")
hoja = workbook_condados.active

datos = {}

for fila in range(2, hoja.max_row + 1):
    census_tract = hoja.cell(row=fila, column=1).value
    state = hoja.cell(row=fila, column=2).value
    county = hoja.cell(row=fila, column=3).value
    pop2010 = hoja.cell(row=fila, column=4).value

    if state not in datos:
        datos[state] = {
            "poblacion_total_estado": 0,
            "condados": {}
        }

    datos[state]["poblacion_total_estado"] += pop2010

    if county not in datos[state]["condados"]:
        datos[state]["condados"][county] = {
            "poblacion_condado": 0,
            "sectores_censales": 0
        }

    datos[state]["condados"][county]["poblacion_condado"] += pop2010
    datos[state]["condados"][county]["sectores_censales"] += 1

num_estados = len(datos)

print(f"Número de Estados: {num_estados}\n")
print("Estados y Condados con población y sectores censales:")
pprint(datos)
