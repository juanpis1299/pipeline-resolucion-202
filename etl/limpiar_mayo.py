import pandas as pd
import re
import unicodedata

def strip_acc(s):
    return ''.join(c for c in unicodedata.normalize('NFD', str(s).upper().strip())
                   if unicodedata.category(c) != 'Mn')

# Ruta del CSV
CSV_PATH = r'C:\JJ\Históricos\202 HISTORICO\BASE_UNIFICADA_VACUNAS_2026.csv'

print("Leyendo CSV base completo...")
df = pd.read_csv(CSV_PATH, dtype=str, encoding='utf-8-sig')
print(f"Total filas: {len(df):,}")
print(f"Meses: {df['MES'].value_counts().sort_index().to_string()}")

# --- Normalizar nombres de vacunas en MAYO ---
mayo_mask = df['MES'] == 'MAYO'
print(f"\nFilas de Mayo: {mayo_mask.sum():,}")
print("Vacunas actuales en Mayo:")
print(df[mayo_mask]['VACUNA'].value_counts().to_string())

def normalize_vac_final(name):
    s = str(name).strip()
    # Limpiar comillas
    s = s.strip('"')
    # Remover numeros al final (HEPATITIS B29 -> HEPATITIS B, VARICELA20 -> VARICELA, etc.)
    s_no_num = re.sub(r'\d+$', '', s).strip()
    # Strip accents para comparar
    n = strip_acc(s_no_num)

    mapping = {
        'HEPATITIS B': 'HEPATITIS B',
        'HEPATITIS A': 'HEPATITIS A',
        'HEPATITIS B 2DO ESQUEMA': 'HEPATITIS B 2DO ESQUEMA',
        'HEPATITIS B SEGUNDO ESQUEMA': 'HEPATITIS B 2DO ESQUEMA',
        'VARICELA': 'VARICELA',
        'TRIPLE VIRAL': 'TRIPLE VIRAL',
        'PENTAVALENTE (DPT,HIB,HB)': 'PENTAVALENTE',
        'PENTAVALENTE': 'PENTAVALENTE',
        'TOXOIDE TETANICO': 'TOXOIDE TETANICO',
        'TOXOIDE TETANICO Y DIFTERICO (TD) ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETANICO DIFTERICO ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETANICO Y DIFTERICO (TD) PEDIATRICO': 'TD PEDIATRICO',
        'TOXOIDE TETANICO DIFTERICO PEDIATRICO': 'TD PEDIATRICO',
        'DPT ACELULAR HB HI B VIP POS': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR HB HIB VIP POS': 'DPT ACELULAR (HB,HIB,VIP)',
        'ROTAVIRUS': 'ROTAVIRUS',
        'NEUMOCOCO CONJUGADO': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO POLISACARIDO': 'NEUMOCOCO POLISACARIDO',
        'POLIO (VPI)': 'POLIO (VPI)',
        'POLIO (VPO)': 'POLIO (VPO)',
        'BCG': 'BCG',
        'FIEBRE AMARILLA': 'FIEBRE AMARILLA',
        'MENINGOCOCO CONJUGADO': 'MENINGOCOCO CONJUGADO',
        'MENINGOCOCO GRUPO B': 'MENINGOCOCO GRUPO B',
        'HERPES ZOSTER': 'HERPES ZOSTER',
        'VPH BIVALENTE': 'VPH BIVALENTE',
        'VPH TETRAVALENTE': 'VPH TETRAVALENTE',
        'VPH NONA VALENTE': 'VPH NONA VALENTE',
        'COVID-19': 'COVID-19',
        'DENGUE': 'DENGUE',
        'ANTIRRABICA HUMANA': 'ANTIRRABICA HUMANA',
        'ANTIRRABICA PROFILACTICA': 'ANTIRRABICA PROFILACTICA',
        'DPT': 'DPT',
        'DPT ACELULAR': 'DPT ACELULAR',
        'DPT ACELULAR PEDIATRICO': 'DPT ACELULAR PEDIATRICO',
        'HEXAVALENTE': 'HEXAVALENTE',
        'TETRAVALENTE': 'TETRAVALENTE',
        'TD ADULTOS': 'TD ADULTOS',
        'TD PEDIATRICO': 'TD PEDIATRICO',
        'SARAMPION Y RUBEOLA': 'SARAMPION Y RUBEOLA',
        'HEPATITIS A+B': 'HEPATITIS A+B',
        'VARICELA + TRIPLE VIRAL': 'VARICELA + TRIPLE VIRAL',
        'FIEBRE TIFOIDEA': 'FIEBRE TIFOIDEA',
        'INMUNOGLOBULINA ANTIHEPATITIS B': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIRRABICA': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBULINA ANTITETANICA': 'INMUNOGLOBULINA ANTITETANICA',
        'ANTITOXINA DIFTERICA': 'ANTITOXINA DIFTERICA',
        'NIRSEVIMAB': 'NIRSEVIMAB',
    }
    result = mapping.get(n, None)
    if result:
        return result
    # Si no hay mapeo, retornar con numero removido en mayusculas
    return s_no_num.upper().strip() if s_no_num else s.upper().strip()

# Aplicar normalizacion solo a Mayo
df.loc[mayo_mask, 'VACUNA'] = df.loc[mayo_mask, 'VACUNA'].apply(normalize_vac_final)

print("\nVacunas de Mayo despues de normalizar:")
print(df[mayo_mask]['VACUNA'].value_counts().to_string())

# Guardar CSV actualizado
print(f"\nGuardando CSV actualizado en {CSV_PATH}...")
df.to_csv(CSV_PATH, index=False, encoding='utf-8-sig')
print("CSV guardado OK.")

# Crear Excel liviano solo con resumenes (la base completa es demasiado grande para el espacio disponible)
print("\nCreando Excel de resumenes...")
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
for vac in pivot.index:
    row_data = [vac, int(pivot.loc[vac].sum())]
    for mes in ['ENERO','FEBRERO','MARZO','ABRIL','MAYO']:
        row_data.append(int(pivot.loc[vac, mes]) if mes in pivot.columns else 0)
    ws2.append(row_data)

ws3 = wb.create_sheet('MAYO DETALLE')
ws3.append(['LOCALIDAD_INST', 'VACUNA', 'TOTAL'])
mayo_df = df[df['MES'] == 'MAYO']
pivot_m = mayo_df.groupby(['LOCALIDAD_INST','VACUNA']).size().reset_index(name='TOTAL')
pivot_m = pivot_m.sort_values(['LOCALIDAD_INST','TOTAL'], ascending=[True,False])
for _, row in pivot_m.iterrows():
    ws3.append([str(row['LOCALIDAD_INST']), str(row['VACUNA']), int(row['TOTAL'])])

wb.save(XLSX_RESUMEN)
print(f"Excel de resumenes guardado en: {XLSX_RESUMEN}")

print("\n=== RESUMEN FINAL ===")
print(df.groupby('MES').size().sort_index().to_string())
print(f"\nTOTAL REGISTROS EN CSV: {len(df):,}")
