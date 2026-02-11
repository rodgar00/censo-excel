import openpyxl as ox

# workbook -> conjunto de hojas
# sheet -> notas_sheet de cálculo
# cell -> cuadrado de la tabla

workbook = ox.load_workbook("Libro1.xlsx")
print(type(workbook))
hojas = workbook.sheetnames
print(hojas)

notas_sheet = workbook["Notas"]
print(notas_sheet)
hojaEnUso = workbook.active
print(hojaEnUso)
# workbook.active -> notas_sheet activa en uso, on top

alumno = notas_sheet["A2"]
print(notas_sheet["A2"].value)

if alumno.value == "Jesús":
    print("Yes")
    print(alumno.coordinate)

custom_sheet = workbook["NombreCustom"]
cel = custom_sheet.cell(row=1, column=27)
print(cel.value)

print(f"Filas: {notas_sheet.max_row}")
print(f"Filas: {notas_sheet.min_row}")
print(f"Columnas: {notas_sheet.max_column}")
print(f"Columnas: {notas_sheet.min_column}")

for fila in range(2, notas_sheet.max_row + 1):
    ej1 = notas_sheet.cell(row=fila, column=2).value
    ej2 = notas_sheet.cell(row=fila, column=3).value
    ej3 = notas_sheet.cell(row=fila, column=4).value
    examen = notas_sheet.cell(row=fila, column=5).value

    media = (ej1 + ej2 + ej3) * 0.5 / 3 + examen * 0.5
    print(f"{notas_sheet.cell(row=fila, column=1).value} media: {media}")


