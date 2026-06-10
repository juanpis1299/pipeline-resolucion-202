import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ── 1. Leer archivos fuente ──────────────────────────────────────────────────
capita = pd.read_excel(
    r'C:\MENSUAL SUBRED\VACUNACION SEMANAL\CAPITA\CAPITA ACTUAL.xlsx',
    dtype=str
)
capita['NUMERO_ID'] = capita['NUMERO_ID'].str.strip()
capita['ASEGURADOR'] = capita['ASEGURADOR'].str.strip().str.upper()

agenda = pd.read_excel(
    r'C:\MENSUAL SUBRED\VACUNACION SEMANAL\AGENDA\agenda 18 al 25 mayo.xlsx',
    sheet_name='DGDATATABLE',
    dtype=str
)
agenda['DOCUMENTO_PACIENTE'] = agenda['DOCUMENTO_PACIENTE'].str.strip()

# ── 2. JOIN ──────────────────────────────────────────────────────────────────
merged = agenda.merge(
    capita[['NUMERO_ID', 'ASEGURADOR']],
    left_on='DOCUMENTO_PACIENTE',
    right_on='NUMERO_ID',
    how='inner'
)

# Filtrar EPS de interés
mask_eps = merged['ASEGURADOR'].str.contains('CAPITAL|SANITAS|FAMISANAR', case=False, na=False)
merged = merged[mask_eps].copy()
merged['EPS'] = merged['ASEGURADOR']

# ── 3. Calcular edad en meses ────────────────────────────────────────────────
ref_date = pd.Timestamp('2026-05-18')
merged['FECHA_NACIMIENTO_DT'] = pd.to_datetime(merged['FECHA_NACIMIENTO'], errors='coerce')
merged['edad_meses'] = (
    (ref_date.year - merged['FECHA_NACIMIENTO_DT'].dt.year) * 12
    + (ref_date.month - merged['FECHA_NACIMIENTO_DT'].dt.month)
)

# ── 4. Definir subsets por pestaña ───────────────────────────────────────────
act_col = 'NOMBRE ACTIIVIDAD'
em = merged['edad_meses']
eco = merged[act_col].fillna('').str.upper().str.contains('ECOGRAFIA OBSTETRICA')

tabs = {
    '3 PENTA':                  merged[em < 12],
    'TRIPLE VIRAL':              merged[(em >= 12) & (em <= 17)],
    'TRIPLE VIRAL R1 - PENTA R1': merged[(em >= 18) & (em <= 23)],
    '2 A 4 ANOS':               merged[(em >= 24) & (em <= 59)],
    'DPT':                      merged[(em >= 60) & (em <= 71)],
    'VPH':                      merged[(em >= 108) & (em <= 215)],
    'Tdap':                     merged[eco],
    'VSR':                      merged[eco],
    'INFLUENZA':                merged[em >= 720],
}

# TOTAL: deduplicado por DOCUMENTO_PACIENTE
total_df = merged.drop_duplicates(subset='DOCUMENTO_PACIENTE')
tabs['TOTAL'] = total_df

# ── 5. Columnas de salida ────────────────────────────────────────────────────
agenda_cols = list(agenda.columns)
output_cols = ['EPS'] + agenda_cols  # EPS primero, luego todas las originales de agenda

# ── 6. Crear Excel ───────────────────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)  # quitar hoja por defecto

HEADER_FONT = Font(name='Arial', size=10, bold=True, color='FFFFFF')
HEADER_FILL = PatternFill('solid', start_color='1F3864', end_color='1F3864')
HEADER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)
DATA_FONT = Font(name='Arial', size=10)

tab_counts = {}

for tab_name, df_tab in tabs.items():
    ws = wb.create_sheet(title=tab_name)

    # Escribir encabezados
    for col_idx, col_name in enumerate(output_cols, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN

    # Conteo por EPS para reporte
    eps_counts = {}

    if not df_tab.empty:
        # Asegurarse de que df_tab tenga todas las columnas de output
        write_df = df_tab.reindex(columns=output_cols)
        rows_written = 0
        for row_idx, (_, row) in enumerate(write_df.iterrows(), start=2):
            for col_idx, col_name in enumerate(output_cols, start=1):
                val = row[col_name]
                if pd.isna(val):
                    val = None
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = DATA_FONT
            # contar por EPS
            eps_val = row['EPS'] if pd.notna(row['EPS']) else 'N/A'
            eps_counts[eps_val] = eps_counts.get(eps_val, 0) + 1
            rows_written += 1

    tab_counts[tab_name] = eps_counts

    # Ancho automático (máx 50)
    for col_idx, col_name in enumerate(output_cols, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(str(col_name))
        if not df_tab.empty:
            try:
                col_data_max = df_tab.reindex(columns=output_cols)[col_name].astype(str).str.len().max()
                if pd.notna(col_data_max):
                    max_len = max(max_len, int(col_data_max))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 2, 50)

    # Fijar fila de encabezado
    ws.freeze_panes = 'A2'

# ── 7. Guardar ───────────────────────────────────────────────────────────────
out_path = r'C:\MENSUAL SUBRED\VACUNACION SEMANAL\CAPITA\vacunas_CONSOLIDADO_18_25mayo.xlsx'
wb.save(out_path)
print(f'Archivo guardado: {out_path}')

# ── 8. Reporte ───────────────────────────────────────────────────────────────
all_eps = sorted({eps for counts in tab_counts.values() for eps in counts})
header_row = f"{'PESTAÑA':<35}" + ''.join(f"{e:<20}" for e in all_eps) + f"{'TOTAL':<10}"
print()
print(header_row)
print('-' * len(header_row))
for tab_name, counts in tab_counts.items():
    total = sum(counts.values())
    row = f"{tab_name:<35}"
    for e in all_eps:
        row += f"{counts.get(e, 0):<20}"
    row += f"{total:<10}"
    print(row)
