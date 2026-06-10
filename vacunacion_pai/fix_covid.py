import pandas as pd

CSV_PATH = r'C:\JJ\Históricos\202 HISTORICO\BASE_UNIFICADA_VACUNAS_2026.csv'

print("Leyendo CSV...")
df = pd.read_csv(CSV_PATH, dtype=str, encoding='utf-8-sig')

# Corregir COVID- -> COVID-19 en todos los meses
antes = (df['VACUNA'] == 'COVID-').sum()
df.loc[df['VACUNA'] == 'COVID-', 'VACUNA'] = 'COVID-19'
print(f"Filas 'COVID-' corregidas a 'COVID-19': {antes}")

# Resumen vacunas Mayo
mayo = df[df['MES'] == 'MAYO']
print(f"\nVacunas finales en Mayo ({len(mayo):,} filas):")
print(mayo['VACUNA'].value_counts().to_string())

# Guardar
df.to_csv(CSV_PATH, index=False, encoding='utf-8-sig')
print("\nCSV guardado con correccion.")

# Actualizar Excel de resumenes
from openpyxl import Workbook as OWB

XLSX_RESUMEN = r'C:\JJ\Históricos\202 HISTORICO\RESUMEN_VACUNAS_2026.xlsx'
wb = OWB()
ws1 = wb.active
ws1.title = 'RESUMEN POR MES'
ws1.append(['MES', 'TOTAL_DOSIS'])
for mes, cnt in df['MES'].value_counts().sort_index().items():
    ws1.append([mes, int(cnt)])

ws2 = wb.create_sheet('RESUMEN VACUNA')
ws2.append(['VACUNA', 'TOTAL', 'ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO'])
pivot = df.pivot_table(index='VACUNA', columns='MES', aggfunc='size', fill_value=0)
for vac in sorted(pivot.index):
    row_data = [vac, int(pivot.loc[vac].sum())]
    for mes in ['ENERO','FEBRERO','MARZO','ABRIL','MAYO']:
        row_data.append(int(pivot.loc[vac, mes]) if mes in pivot.columns else 0)
    ws2.append(row_data)

ws3 = wb.create_sheet('MAYO DETALLE')
ws3.append(['LOCALIDAD_INST', 'VACUNA', 'TOTAL'])
pivot_m = mayo.groupby(['LOCALIDAD_INST','VACUNA']).size().reset_index(name='TOTAL')
pivot_m = pivot_m.sort_values(['LOCALIDAD_INST','TOTAL'], ascending=[True,False])
for _, row in pivot_m.iterrows():
    ws3.append([str(row['LOCALIDAD_INST']), str(row['VACUNA']), int(row['TOTAL'])])

wb.save(XLSX_RESUMEN)
print(f"Excel de resumenes actualizado.")

print("\n=== RESUMEN FINAL ===")
print(df.groupby('MES').size().sort_index().to_string())
print(f"\nTOTAL REGISTROS EN CSV: {len(df):,}")
