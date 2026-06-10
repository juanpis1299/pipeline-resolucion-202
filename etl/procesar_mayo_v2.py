import pyxlsb
import pandas as pd
import unicodedata
import re
import warnings
warnings.filterwarnings('ignore')

def strip_acc(s):
    return ''.join(c for c in unicodedata.normalize('NFD', str(s).upper().strip())
                   if unicodedata.category(c) != 'Mn')

# Columnas que NO son vacunas (demograficas, admin, etc.)
# Indices 0-41: datos demograficos/admin
# Indices 66, 110, 25: Influenza (excluir) y peso (no vacuna)
# Indices 43,46,69,71,72,74,76,78: columnas "CAUSA NO VACUNA" y columnas vacias
# Indices 114-133: campos admin post-vacunas (campana, condicion, responsable, etc.)

INDICES_NO_VAC = set(range(0, 42))  # demo + admin primeros
INDICES_NO_VAC.update([43, 46, 69, 71, 72, 74, 76, 78])  # causas no vacuna / columnas vacias
INDICES_NO_VAC.update([114, 115, 116, 117, 118, 119])  # campana, condicion, responsable, etc.
INDICES_NO_VAC.update([124, 125, 126, 127])  # Nro Frascos
# Influenza
INDICES_NO_VAC.update([66, 110])

# Indices de vacunas reales: 42-68 (excl 43,46,66) + 67,68 + 70 + 73 + 75 + 77 + 79-113 (excl 78) + 120-123 + 128-133
VAC_INDICES = []
for i in range(42, 134):
    if i not in INDICES_NO_VAC:
        VAC_INDICES.append(i)

# Normalizacion de nombre de vacuna (basado en columna tal cual)
def normalize_vac(name):
    # Limpiar saltos de linea y espacios extra
    name_clean = str(name).replace('\n', ' ').strip()
    n = strip_acc(name_clean)

    # Remover numeros al final (ej: ROTAVIRUS16 -> ROTAVIRUS)
    n_no_num = re.sub(r'\d+$', '', n).strip()

    mapping_norm = {
        # Pentavalente
        'PENTAVALENTE (DPT,HIB,HB)': 'PENTAVALENTE',
        'PENTAVALENTE (DPAT,HIB,VPI)': 'PENTAVALENTE',
        # Polio
        'POLIO (VPO)': 'POLIO (VPO)',
        'POLIO (VPI)': 'POLIO (VPI)',
        'POLIO INACTIVADO (VIPF-ID)': 'POLIO (VPI)',
        # Rotavirus
        'ROTAVIRUS': 'ROTAVIRUS',
        # Neumococo
        'NEUMOCOCO CONJUGADA NINOS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO NINOS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO CONJUGADO POS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO CONJUGADO NO POS': 'NEUMOCOCO CONJUGADO',
        'NEUMO POLISACARIDO': 'NEUMOCOCO POLISACARIDO',
        'NEUM0 23 POLISACARIDO': 'NEUMOCOCO POLISACARIDO',
        'NEUMOCOCO ADULTOS': 'NEUMOCOCO POLISACARIDO',
        # Triple viral
        'TRIPLE VIRAL': 'TRIPLE VIRAL',
        # Antiamarilica / Fiebre amarilla
        'ANTIAMARILICA': 'FIEBRE AMARILLA',
        'FIEBRE AMARILLA': 'FIEBRE AMARILLA',
        # Hepatitis
        'HEPATITIS B SEGUNDO ESQUEMA': 'HEPATITIS B 2DO ESQUEMA',
        'HEPATITIS A, HEPATITIS B': 'HEPATITIS A+B',
        # VPH
        'VPH BIVALENTE': 'VPH BIVALENTE',
        'VPH TETRAVALENTE': 'VPH TETRAVALENTE',
        'VPH NONA VALENTE': 'VPH NONA VALENTE',
        # Antirrabica
        'ANTIRRABICA HUMANA': 'ANTIRRABICA HUMANA',
        'ANTI-RABICA': 'ANTIRRABICA HUMANA',
        'ANTIRRABICA PROFILACTICA': 'ANTIRRABICA PROFILACTICA',
        # Inmunoglobulinas
        'INMUNGLOBINA ANTIRRABICA (HUMANO)': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBULINA ANTIRRABICA HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBULINA ANTIRRABICA HOMOLOGA': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBINA ANTIHEPATITIS B (HUMANA)': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNGLOBINA ANTITETANICA (HUMANA)': 'INMUNOGLOBULINA ANTITETANICA',
        'INMUNOGLOBULINA ANTITETANICA HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTITETANICA',
        # Antitoxina
        'ANTITOXINA DIFTERICA (ANIMAL)': 'ANTITOXINA DIFTERICA',
        'ANTITOXINA DIFTERICA ORIGEN HETEROLOGA ANIMAL': 'ANTITOXINA DIFTERICA',
        # Toxoides / TD
        'TOXOIDE TETANICO Y DIFTERICO (TD) ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETANICO DIFTERICO ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETANICO Y DIFTERICO (TD) PEDIATRICO': 'TD PEDIATRICO',
        'TD PEDIATRICO': 'TD PEDIATRICO',
        # DPT
        'DPT ACELULAR': 'DPT ACELULAR',
        'DPT ACELULAR PEDIATRICO': 'DPT ACELULAR PEDIATRICO',
        'DPT ACELULAR HB HIB VIP POS': 'DPT ACELULAR (HB,HIB,VIP)',
        # Hexavalente / Tetravalente
        'HEXAVALENTE (DPAT,HIB,HB,VPI)': 'HEXAVALENTE',
        'TETRAVALENTE (DPAT,VPI)': 'TETRAVALENTE',
        # Meningococo
        'MENINGOCOCO CONJUGADO': 'MENINGOCOCO CONJUGADO',
        'MENINGOCOCO CONJUGADO NINOS': 'MENINGOCOCO CONJUGADO',
        'MENINGOCOCO GRUPO B NO POS': 'MENINGOCOCO GRUPO B',
        # COVID
        'COVID 19 POS': 'COVID-19',
        # Dengue
        'DENGUE NO POS': 'DENGUE',
        # Sarampon
        'SARAMPION Y RUBEOLA': 'SARAMPION Y RUBEOLA',
        # Nirsevimab
        'ANTICUERPO MONOCLONAL NIRSEVIMAB': 'NIRSEVIMAB',
        # Varicela + Triple Viral combinada
        'VARICELA + TRIPLE VIRAL': 'VARICELA + TRIPLE VIRAL',
    }

    # Probar con nombre normalizado
    result = mapping_norm.get(n, None)
    if result:
        return result
    # Probar sin numeros al final
    result = mapping_norm.get(n_no_num, None)
    if result:
        return result

    # Retornar nombre limpio en mayusculas si no hay mapeo
    return name_clean.upper().strip()

def extract_dosis_lote(val):
    s = str(val).strip()
    if ' (' in s:
        dosis = s.split(' (')[0].strip()
        lote_match = re.search(r'Lote:\s*([^\s\-\)]+)', s)
        lote = lote_match.group(1) if lote_match else ''
    else:
        dosis = s
        lote = ''
    return dosis, lote

# ── LEER XLSB ─────────────────────────────────────────────────────────────────
print("Leyendo archivo xlsb...")
filepath = r'C:\MENSUAL SUBRED\Cuadros Pai\DIARIO LOCALIDAD SUBRED NORTE 23 MAYO A 31 MAYO.xlsb'

with pyxlsb.open_workbook(filepath) as wb:
    sheet_name = wb.sheets[0]
    with wb.get_sheet(sheet_name) as sheet:
        all_rows = [[item.v for item in row] for row in sheet.rows()]

print(f"Total filas leidas: {len(all_rows)}")

# Header esta en fila indice 2
header_row_idx = 2
headers = all_rows[header_row_idx]
data_rows = all_rows[header_row_idx + 1:]

# Padding de headers si hay filas con mas columnas
max_cols = max(len(r) for r in data_rows[:100]) if data_rows else len(headers)
while len(headers) < max_cols:
    headers.append(f'COL_EXT_{len(headers)}')

print(f"Headers: {len(headers)} columnas")
print(f"Filas de datos: {len(data_rows)}")

# Indices clave por posicion
# [0]=INSTITUCION, [2]=LOCALIDAD, [5]=FECHA, [8]=REGIMEN, [9]=ASEGURADORA
# [10]=TIPO_IDENT, [11]=NUMERO_IDENT, [16]=NOMBRES_APELLIDOS
# [19]=GRUPO_POBLACIONAL, [24]=FECHA_NAC, [28]=GENERO
# [29]=EDAD_ANOS, [30]=EDAD_MESES, [31]=EDAD_DIAS
# [36]=LOCALIDAD_PACIENTE (LOCALIDAD8), [114]=CAMPANA

IDX = {
    'inst':    0,
    'loc':     2,
    'fecha':   5,
    'reg':     8,
    'aseg':    9,
    'ti':      10,
    'id':      11,
    'nom':     16,
    'gp':      19,
    'fnac':    24,
    'gen':     28,
    'ea':      29,
    'em':      30,
    'ed':      31,
    'loc2':    36,
    'camp':    114,
}

print(f"\nColumnas de vacunas a procesar: {len(VAC_INDICES)}")
print(f"Indices vacunas: {VAC_INDICES[:20]}...")

# Nombres de vacunas por indice
vac_names = {}
for i in VAC_INDICES:
    if i < len(headers) and headers[i] is not None:
        vac_names[i] = headers[i]
print(f"Vacunas con nombre: {len(vac_names)}")

# Procesar filas
SCHEMA_COLS = ['MES','FECHA_VACUNA','INSTITUCION','LOCALIDAD_INST','ASEGURADORA',
               'REGIMEN','TIPO_IDENT','IDENTIFICACION','NOMBRES_APELLIDOS','FECHA_NAC',
               'GENERO','EDAD_ANOS','EDAD_MESES','EDAD_DIAS','LOCALIDAD_PACIENTE',
               'GRUPO_POBLACIONAL','NombreCampana','VACUNA','DOSIS','LOTE']

def safe_get(row, idx):
    if idx < len(row) and row[idx] is not None:
        return str(row[idx]).strip()
    return ''

records = []
gestantes_excluidas = 0
for row in data_rows:
    if not any(v is not None for v in row):
        continue

    # Excluir gestantes
    gp_val = safe_get(row, IDX['gp']).upper()
    if 'GESTANTE' in gp_val or 'EMBARAZADA' in gp_val:
        gestantes_excluidas += 1
        continue

    for idx, vac_col_name in vac_names.items():
        if idx >= len(row):
            continue
        val = row[idx]
        if val is None:
            continue
        val_str = str(val).strip()
        if not val_str or val_str in ('0', 'nan', 'None', 'NaT', ''):
            continue

        dosis, lote = extract_dosis_lote(val_str)
        vac_norm = normalize_vac(vac_col_name)

        # Excluir Influenza (ya excluido por indice, pero por si acaso)
        if 'INFLUENZA' in vac_norm.upper():
            continue

        records.append({
            'MES':               'MAYO',
            'FECHA_VACUNA':      safe_get(row, IDX['fecha']),
            'INSTITUCION':       safe_get(row, IDX['inst']),
            'LOCALIDAD_INST':    safe_get(row, IDX['loc']),
            'ASEGURADORA':       safe_get(row, IDX['aseg']),
            'REGIMEN':           safe_get(row, IDX['reg']),
            'TIPO_IDENT':        safe_get(row, IDX['ti']),
            'IDENTIFICACION':    safe_get(row, IDX['id']),
            'NOMBRES_APELLIDOS': safe_get(row, IDX['nom']),
            'FECHA_NAC':         safe_get(row, IDX['fnac']),
            'GENERO':            safe_get(row, IDX['gen']),
            'EDAD_ANOS':         safe_get(row, IDX['ea']),
            'EDAD_MESES':        safe_get(row, IDX['em']),
            'EDAD_DIAS':         safe_get(row, IDX['ed']),
            'LOCALIDAD_PACIENTE':safe_get(row, IDX['loc2']),
            'GRUPO_POBLACIONAL': gp_val,
            'NombreCampana':     safe_get(row, IDX['camp']),
            'VACUNA':            vac_norm,
            'DOSIS':             dosis,
            'LOTE':              lote,
        })

print(f"\nGestantes excluidas: {gestantes_excluidas}")
df_mayo = pd.DataFrame(records, columns=SCHEMA_COLS)
print(f"Filas de Mayo procesadas: {len(df_mayo)}")
print(f"Vacunas unicas en Mayo: {df_mayo['VACUNA'].nunique()}")
print(f"\nTop 20 vacunas Mayo:")
print(df_mayo['VACUNA'].value_counts().head(20).to_string())

# ── LEER BASE CSV Y CONCATENAR ────────────────────────────────────────────────
print("\nLeyendo base CSV existente...")
df_base = pd.read_csv(
    r'C:\JJ\Históricos\202 HISTORICO\BASE_UNIFICADA_VACUNAS_2026.csv',
    dtype=str, encoding='utf-8-sig')
print(f"Filas base actual: {len(df_base)}")
print(f"Columnas base: {list(df_base.columns)}")
if 'MES' in df_base.columns:
    print(f"Meses en base: {df_base['MES'].unique().tolist()}")

# Normalizar columnas del CSV base para que coincidan con SCHEMA_COLS
col_map = {}
for c in df_base.columns:
    ca = strip_acc(c)
    if ca in ('INSTITUCION', 'INSTITUCI N'):
        col_map[c] = 'INSTITUCION'
    elif ca == 'EDAD_ANOS' or 'EDAD_A' in ca:
        col_map[c] = 'EDAD_ANOS'
    elif 'NOMBRECAMPANA' in ca or 'NOMBRE_CAMPANA' in ca:
        col_map[c] = 'NombreCampana'
if col_map:
    df_base = df_base.rename(columns=col_map)
    print(f"Columnas renombradas: {col_map}")

# Si no existe NombreCampana en base, agregar vacia
if 'NombreCampana' not in df_base.columns:
    df_base['NombreCampana'] = ''
    print("Columna NombreCampana agregada a base (estaba ausente)")

# Quitar Mayo si ya existe
if 'MES' in df_base.columns:
    antes = len(df_base)
    df_base = df_base[df_base['MES'].str.upper().str.strip() != 'MAYO']
    print(f"Filas base sin Mayo: {len(df_base)} (eliminadas: {antes - len(df_base)})")

df_final = pd.concat([df_base, df_mayo], ignore_index=True)
print(f"\nTotal filas final: {len(df_final):,}")

# ── GUARDAR CSV ───────────────────────────────────────────────────────────────
csv_path = r'C:\JJ\Históricos\202 HISTORICO\BASE_UNIFICADA_VACUNAS_2026.csv'
print(f"\nGuardando CSV en {csv_path}...")
df_final.to_csv(csv_path, index=False, encoding='utf-8-sig')
print("CSV guardado OK.")

# ── GUARDAR EXCEL ─────────────────────────────────────────────────────────────
xlsx_path = r'C:\JJ\Históricos\202 HISTORICO\BASE_UNIFICADA_VACUNAS_2026.xlsx'
print(f"Guardando Excel en {xlsx_path} (puede tardar varios minutos)...")
from openpyxl import Workbook as OWB

wb2 = OWB(write_only=True)
ws_d = wb2.create_sheet('BASE UNIFICADA')
ws_d.append(list(df_final.columns))
for row_vals in df_final.itertuples(index=False):
    ws_d.append(list(row_vals))

ws_r = wb2.create_sheet('RESUMEN')
ws_r.append(['MES', 'TOTAL_FILAS'])
for mes, cnt in df_final['MES'].value_counts().sort_index().items():
    ws_r.append([mes, int(cnt)])

ws_v = wb2.create_sheet('RESUMEN VACUNA')
ws_v.append(['VACUNA', 'TOTAL'])
for vac, cnt in df_final['VACUNA'].value_counts().items():
    ws_v.append([vac, int(cnt)])

wb2.save(xlsx_path)
print("Excel guardado OK.")

# ── RESUMEN FINAL ──────────────────────────────────────────────────────────────
print("\n=== RESUMEN FINAL POR MES ===")
print(df_final.groupby('MES')['VACUNA'].count().to_string())
print(f"\nTOTAL REGISTROS: {len(df_final):,}")
