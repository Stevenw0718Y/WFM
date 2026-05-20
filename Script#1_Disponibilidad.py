# =========================================================
# IMPORTACIONES
# =========================================================

# load_workbook:
# Permite abrir archivos Excel existentes.
from openpyxl import load_workbook

# PatternFill:
# Permite aplicar colores a las celdas.
from openpyxl.styles import PatternFill


# =========================================================
# RUTAS DE ARCHIVOS
# =========================================================

# Archivo Excel original.
input_path = "/mnt/data/Prueba_python_validada_tabla.xlsx"

# Archivo Excel de salida.
# Aquí se guardará el archivo ya corregido.
output_path = "/mnt/data/Prueba_python_validada_tabla_corregida.xlsx"


# =========================================================
# ABRIR ARCHIVO EXCEL
# =========================================================

# wb = workbook completo.
wb = load_workbook(input_path)

# ws = hoja activa del Excel.
ws = wb.active


# =========================================================
# DEFINICIÓN DE ESTILOS
# =========================================================

# fill_type=None elimina cualquier color de la celda.
# Esto se usa para limpiar colores fuera de la tabla.
sin_color = PatternFill(fill_type=None)


# =========================================================
# CONFIGURACIÓN DE LA TABLA
# =========================================================

# min_col:
# Columna inicial de la tabla.
# 1 = columna A
min_col = 1

# max_col:
# Última columna de la tabla.
# 4 = columna D
max_col = 4

# header_row:
# Fila donde están los encabezados.
header_row = 1


# =========================================================
# DETECTAR ÚLTIMA FILA REAL CON DATOS
# =========================================================

# Inicialmente asumimos que solo existe el encabezado.
ultima_fila_real = header_row


# Recorremos todas las filas DESPUÉS del encabezado.
for fila in range(header_row + 1, ws.max_row + 1):

    # Variable que indica si la fila tiene información.
    tiene_datos = False

    # Revisar columnas de la tabla.
    for col in range(min_col, max_col + 1):

        # Obtener valor de la celda.
        valor = ws.cell(fila, col).value

        # Si la celda NO está vacía:
        if valor not in [None, ""]:

            # La fila tiene información.
            tiene_datos = True

            # Ya no necesitamos revisar más columnas.
            break

    # Si encontramos datos:
    if tiene_datos:

        # Actualizamos la última fila válida.
        ultima_fila_real = fila


# =========================================================
# LIMPIAR COLORES FUERA DE LA TABLA
# =========================================================

# Desde la fila siguiente a la última válida
# hasta el final del Excel.
for fila in range(ultima_fila_real + 1, ws.max_row + 1):

    # Revisar columnas de la tabla.
    for col in range(min_col, max_col + 1):

        # Eliminar color de la celda.
        ws.cell(fila, col).fill = sin_color


# =========================================================
# GUARDAR ARCHIVO
# =========================================================

# Guarda el nuevo archivo corregido.
wb.save(output_path)


# =========================================================
# MENSAJES EN CONSOLA
# =========================================================

# Mostrar última fila detectada.
print("Última fila real detectada:", ultima_fila_real)

# Mostrar ubicación del nuevo archivo.
print(f"Archivo corregido: {output_path}")