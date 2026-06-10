"""
Script de limpieza VacunacionMenor_ACTUALIZADO.xlsx
- Limpia celdas con 0, 1, texto no-fecha en columnas de vacunas (cols pares 30-108)
- Elimina filas donde NO haya ningún datetime en columnas de vacunas
- Guarda el archivo
"""
import os
from openpyxl import load_workbook
from datetime import datetime

ARCHIVO = r'C:\MENSUAL SUBRED\VACUNACION SIGIRES MAYO\VacunacionMenor_ACTUALIZADO.xlsx'

print(f"Cargando archivo: {ARCHIVO}")
print(f"Hora inicio: {datetime.now()}")

wb = load_workbook(ARCHIVO, data_only=True)
ws = wb.active

total_inicial = ws.max_row
max_col = ws.max_column
print(f"Filas iniciales: {total_inicial}")
print(f"Columnas totales: {max_col}")

# Columnas de fechas de vacunas: pares desde 30 hasta 108
# (col 30=BCG, 32=HepB, 34=Polio2m, 36=Pentavalente2m, etc.)
# Columnas impares son Lote - no modificar
PRIMERA_COL_VACUNA = 30
ULTIMA_COL_VACUNA = 109  # hasta col 109 inclusive (monodosis termina ~col 108)

fecha_cols = list(range(PRIMERA_COL_VACUNA, ULTIMA_COL_VACUNA + 1, 2))
print(f"Columnas de fechas a limpiar: {len(fecha_cols)} cols ({fecha_cols[0]}-{fecha_cols[-1]})")

# PASO 1: Limpiar celdas no-datetime en columnas de fechas
celdas_limpiadas = 0
conteo_tipos = {}

print("\nPASO 1: Limpiando celdas no-datetime en columnas de vacunas...")
DATA_START_ROW = 4  # filas 1-3 son cabeceras

for row_num in range(DATA_START_ROW, ws.max_row + 1):
    for col in fecha_cols:
        cell = ws.cell(row_num, col)
        val = cell.value
        if val is not None:
            t = type(val).__name__
            conteo_tipos[t] = conteo_tipos.get(t, 0) + 1
            if t != 'datetime':
                cell.value = None
                celdas_limpiadas += 1

print(f"Tipos encontrados: {conteo_tipos}")
print(f"Celdas limpiadas (no-datetime): {celdas_limpiadas}")

# PASO 2: Identificar filas sin ningún datetime en cols de vacunas
print("\nPASO 2: Identificando filas sin ninguna fecha de vacuna...")
filas_a_eliminar = []

for row_num in range(DATA_START_ROW, ws.max_row + 1):
    tiene_fecha = False
    for col in fecha_cols:
        if ws.cell(row_num, col).value is not None:
            tiene_fecha = True
            break
    if not tiene_fecha:
        filas_a_eliminar.append(row_num)

print(f"Filas sin ninguna fecha (a eliminar): {len(filas_a_eliminar)}")
print(f"Filas que conservar: {ws.max_row - DATA_START_ROW + 1 - len(filas_a_eliminar)}")

# PASO 3: Eliminar filas (de abajo hacia arriba para no desplazar índices)
print("\nPASO 3: Eliminando filas sin fechas...")
for row_num in reversed(filas_a_eliminar):
    ws.delete_rows(row_num)

filas_finales = ws.max_row
print(f"Filas finales (incluye 3 de cabeceras): {filas_finales}")
print(f"Filas de datos finales: {filas_finales - 3}")

# PASO 4: Guardar
print(f"\nPASO 4: Guardando archivo...")
print(f"Hora guardado: {datetime.now()}")
wb.save(ARCHIVO)
wb.close()

print(f"\n=== RESULTADOS FINALES ===")
print(f"Filas iniciales (datos): {total_inicial - 3}")
print(f"Filas eliminadas: {len(filas_a_eliminar)}")
print(f"Filas finales (datos): {filas_finales - 3}")
print(f"Celdas no-fecha limpiadas: {celdas_limpiadas}")
print(f"Tipos de valores limpiados: {conteo_tipos}")
print(f"Archivo guardado: {ARCHIVO}")
print(f"Hora fin: {datetime.now()}")
