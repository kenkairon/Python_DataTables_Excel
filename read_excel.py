import openpyxl
from tabulate import tabulate

# Carga el archivo Excel desde el repositorio
excel_dataframe = openpyxl.load_workbook("data/people.xlsx")

# Selecciona la hoja activa
dataframe = excel_dataframe.active

# Inicializa lista de datos
data = []

# Itera sobre filas (empezando en la segunda, índice 1 porque 0 es encabezado)
for fila in range(1, dataframe.max_row):
    filas = [fila]  # número de fila
    for columnas in dataframe.iter_cols(1, dataframe.max_column):
        filas.append(columnas[fila].value)
    data.append(filas)

# Encabezados
headers = ["#", "id", "nombre", "edad", "Empresa", "Email", "Mac"]
headers_align = (('center',) * len(headers))

# Imprime tabla
print(tabulate(data, headers, tablefmt="fancy_grid", colalign=headers_align))
