import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings('ignore')

# ── HELPER ──────────────────────────────────────────────────────────────────
DEMO_COLS = {
    'años', 'meses', 'días', 'dias', 'institución', 'institucion',
    'localidad', 'localidad.1', 'localidad campaña', 'localidad campana',
    'regimen', 'régimen', 'aseguradora', 'tipo ident.', 'tipo ident',
    'número identificación', 'numero identificacion',
    'nombres y apellidos', 'fecha de nacimiento', 'género', 'genero',
    'edad años', 'edad meses', 'edad días', 'edad dias',
    'dirección', 'direccion', 'barrio', 'upz', 'teléfono', 'telefono',
    'correo', 'grupo poblacional', 'grupo de riesgo',
    'fecha', 'fecha real', 'pais', 'país', 'funcionario digitador',
    'nro frascos', 'nro. frascos', 'unnamed'
}

def is_demo_col(col_name):
    cn = str(col_name).lower().strip()
    if cn.startswith('unnamed'):
        return True
    # Also exclude columns that are clearly demographic by pattern
    demographic_patterns = [
        'causa no vacuna', 'condici', 'responsable', 'vacunador',
        'nombre del', 'certificado', 'cultura', 'pueblo', 'rasgo',
        'peso', 'hora nac', 'hora de nac', 'factor rh', 'departamento', 'municipio',
        'campa', 'edad gestacional', 'nro frascos', 'nro. frascos',
        'numero de hijo', 'nombre de la madre',
        'tipo ident', 'número', 'numero', 'nombres y', 'fecha de nac',
        'fecha real', 'funcionario', 'pais', 'país',
        'grupo riesgo', 'subgrupo riesgo', 'subtipo riesgo',
        'riesgo de contagio', 'subtipo riesgo de contagio',
        'localidad campa', 'localidad.1',
    ]
    for d in DEMO_COLS:
        if d in cn:
            return True
    for p in demographic_patterns:
        if p in cn:
            return True
    return False

def is_influenza(col_name):
    return 'influenza' in str(col_name).lower()

def normalize_vaccine_name(name):
    """Normalize vaccine name: strip .1/.2 suffixes from column name duplicates,
    handle mojibake, and apply canonical mapping."""
    # First strip pandas duplicate suffixes like .1, .2, .3
    import re
    raw = str(name).strip()
    raw = re.sub(r'\.\d+$', '', raw)  # remove trailing .1 .2 etc.
    raw = raw.strip('"').strip("'").strip()  # strip stray quotes

    # Fix common mojibake patterns in column names
    moji_fixes = {
        'TETÂ NICO': 'TETÁNICO',
        'DIFTÃ©RICO': 'DIFTÉRICO',
        'NEUMO 23': 'NEUMO 23',
        'NEUM0 23': 'NEUMO 23',  # zero instead of O
        'é': 'é', 'ó': 'ó', 'á': 'á', 'í': 'í', 'ú': 'ú',
        'ñ': 'ñ', 'Á': 'Á', 'É': 'É', 'Ó': 'Ó', 'Ú': 'Ú',
        'Ã³': 'ó', 'Ã©': 'é', 'Ã­': 'í',
    }
    for k, v in moji_fixes.items():
        raw = raw.replace(k, v)

    n = raw.upper()

    mapping = {
        # Pentavalente
        'PENTA (DPT, HB, HIB)': 'PENTAVALENTE',
        'PENTAVALENTE (DPT,HIB,HB)': 'PENTAVALENTE',
        '"PENTAVALENTE (DPT,HIB,HB)"': 'PENTAVALENTE',
        'PENTAVALENTE (DPAT,HIB,VPI)': 'PENTAVALENTE ACELULAR',
        # Hexavalente / Tetravalente
        'HEXAVALENTE (DPAT,HIB,HB,VPI)': 'HEXAVALENTE',
        'TETRAVALENTE (DPAT,VPI)': 'TETRAVALENTE',
        # Polio
        'POLIO INYECTABLE (VIP)': 'POLIO (VPI)',
        'POLIO INACTIVADO (VIPF-ID)': 'POLIO (VPI)',
        'POLIO INACTIVADO (VIPF-ID)': 'POLIO (VPI)',
        # Neumococo
        'NEUMOCOCO CONJUGADA NIÑOS': 'NEUMOCOCO CONJUGADO',
        'NEUMO CONJUGADO': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO CONJUGADO POS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO CONJUGADO NO POS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO NIÑOS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO': 'NEUMOCOCO CONJUGADO',
        'NEUMO POLISACARIDO': 'NEUMOCOCO POLISACÁRIDO',
        'NEUMO 23 POLISACARIDO': 'NEUMOCOCO POLISACÁRIDO',
        'NEUM0 23 POLISACARIDO': 'NEUMOCOCO POLISACÁRIDO',
        'NEUMOCOCO ADULTOS': 'NEUMOCOCO POLISACÁRIDO',
        'NEUMO POLISACÁRIDO': 'NEUMOCOCO POLISACÁRIDO',
        # Vacunas No POS (misma vacuna)
        'TRIPLE VIRAL (NO POS)': 'TRIPLE VIRAL',
        'VARICELA (NO POS)': 'VARICELA',
        'HEPATITIS A (NO POS)': 'HEPATITIS A',
        'HEPATITIS B (NO POS)': 'HEPATITIS B',
        'HEPATITIS B SEGUNDO ESQUEMA (NO POS)': 'HEPATITIS B SEGUNDO ESQUEMA',
        'VPH BIVALENTE (NO POS)': 'VPH BIVALENTE',
        'VPH TETRAVALENTE (NO POS)': 'VPH TETRAVALENTE',
        'VPH NONA VALENTE (NO POS)': 'VPH NONA VALENTE',
        'VPH NONA VALENTE': 'VPH NONA VALENTE',
        'ROTAVIRUS (NO POS)': 'ROTAVIRUS',
        'DENGUE NO POS': 'DENGUE',
        'MENINGOCOCO GRUPO B NO POS': 'MENINGOCOCO GRUPO B',
        # Varicela combinada
        'VARICELA + TRIPLE VIRAL': 'VARICELA + TRIPLE VIRAL',
        # DPT / Acelular
        'DPT ACELULAR HB HIB VIP POS': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR HB HI B VIP POS': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR, HB, HIB, VIP': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR HB HIB VIP': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR PEDIATRICO': 'DPT ACELULAR PEDIÁTRICO',
        'DPT ACELULAR PEDIÁTRICA': 'DPT ACELULAR PEDIÁTRICO',
        # TD / Toxoide
        'TOXOIDE TETÁNICO Y DIFTÉRICO (TD) ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETÁNICO DIFTÉRICO ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETÁNICO DIFTÉRICO (TD) ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETÁNICO Y DIFTÉRICO (TD) PEDIÁTRICO': 'TD PEDIÁTRICO',
        'TOXOIDE TETÁNICO Y DIFTERICO (TD) ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETÁNICO DIFTERICO ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETÁNICO DIFTERICO (TD) ADULTOS': 'TD ADULTOS',
        'TD PEDIÁTRICO': 'TD PEDIÁTRICO',
        'TD': 'TD ADULTOS',
        'TOXOIDE TETÁNICO': 'TOXOIDE TETÁNICO',
        # Antirrábica
        'ANTIRRÁBI CA HUMANA': 'ANTIRRÁBICA HUMANA',
        'ANTIRRÁBICA HUMANA': 'ANTIRRÁBICA HUMANA',
        'ANTI-RÁBICA': 'ANTIRRÁBICA HUMANA',
        'ANTI - RÁBICA': 'ANTIRRÁBICA HUMANA',
        'ANTIRRÁBICA PROFILÁCTICA': 'ANTIRRÁBICA PROFILÁCTICA',
        'ANTIRRÁBI CA PROFILÁCTICA': 'ANTIRRÁBICA PROFILÁCTICA',
        # Inmunoglobulinas
        'INMUNGLOBINA ANTIRRÁBI CA (HUMANO)': 'INMUNOGLOBULINA ANTIRRÁBICA',
        'INMUNGLOBINA ANTIRRÁBICA (HUMANO)': 'INMUNOGLOBULINA ANTIRRÁBICA',
        'INMUNOGLOBULINA ANTIRRÁBICA HOMÓLOGA': 'INMUNOGLOBULINA ANTIRRÁBICA',
        'INMUNOGLOBULINA ANTIRRÁBICA HETERÓLOGA': 'INMUNOGLOBULINA ANTIRRÁBICA',
        'INMUNOGLOBULINA ANTIRRÁBICA HOMÓLOGA HUMANO': 'INMUNOGLOBULINA ANTIRRÁBICA',
        'INMUNOGLOBULINA ANTIRRÁBI CA HOMÓLOGA HUMANO': 'INMUNOGLOBULINA ANTIRRÁBICA',
        'INMUNOGLOBINA ANTIHEPATITIS B (HUMANA)': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA (HUMANO)': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBINA ANTITETÁNICA (HUMANA)': 'INMUNOGLOBULINA ANTITETÁNICA',
        'INMUNOGLOBULINA ANTITETÁNICA HOMÓLOGA HUMANO': 'INMUNOGLOBULINA ANTITETÁNICA',
        'ANTITOXINA DIFTÉRICA (ANIMAL)': 'ANTITOXINA DIFTÉRICA',
        'ANTITOXINA DIFTERICA ORIGEN HETERÓLOGA ANIMAL': 'ANTITOXINA DIFTÉRICA',
        'ANTITOXINA DIFTERICA ORIGEN HETERÓLOGA ANIMAL': 'ANTITOXINA DIFTÉRICA',
        # Sarampión
        'SARAMPIÓN Y RUBÉOLA': 'SARAMPIÓN Y RUBÉOLA',
        'SARAMPIÓN Y RUBEOLA': 'SARAMPIÓN Y RUBÉOLA',
        # Meningococo
        'MENINGOCOCO CONJUGADO NIÑOS': 'MENINGOCOCO CONJUGADO',
        'MENINGOCOCO GRUPO B': 'MENINGOCOCO GRUPO B',
        # Fiebre amarilla
        'FIEBRE AMARILLA': 'FIEBRE AMARILLA',
        'ANTIAMARILICA': 'FIEBRE AMARILLA',
        # Herpes zóster
        'HERPES ZOSTER': 'HERPES ZÓSTER',
        'HERPES ZÓSTER': 'HERPES ZÓSTER',
        # COVID
        'COVID 19 POS': 'COVID-19',
        'COVID-19': 'COVID-19',
        'COVID - 19': 'COVID-19',
        # Otros
        'VIRUELA DEL SIMIO': 'VIRUELA DEL SIMIO',
        'ANTICUERPO MONOCLONAL NIRSEVIMAB': 'NIRSEVIMAB',
        'VIRUS SINCITIAL RESPIRATORIO': 'VIRUS SINCITIAL RESPIRATORIO',
    }
    for k, v in mapping.items():
        if n == k:
            return v
    return n

# ── LOCALIDAD ASSIGNER for Marzo ────────────────────────────────────────────
LOCALIDADES_SN = ['USAQUEN', 'CHAPINERO', 'ENGATIVA', 'SUBA', 'BARRIOS UNIDOS', 'TEUSAQUILLO']

def assign_localidad(ips_name):
    n = str(ips_name).upper()
    if 'USAQUEN' in n or 'USAQUÉN' in n:
        return 'USAQUEN'
    if 'CHAPINERO' in n:
        return 'CHAPINERO'
    if 'ENGATIVA' in n or 'ENGATIVÁ' in n:
        return 'ENGATIVA'
    if 'SUBA' in n:
        return 'SUBA'
    if 'BARRIOS UNIDOS' in n or 'BARR.UNIDOS' in n:
        return 'BARRIOS UNIDOS'
    if 'TEUSAQUILLO' in n:
        return 'TEUSAQUILLO'
    return 'OTRA'

# ── DETECT HEADER ROW ────────────────────────────────────────────────────────
def detect_header_row(filepath, sheet_name):
    """Return the row index (0-based) that contains INSTITUCIÓN-like column."""
    df_raw = pd.read_excel(filepath, sheet_name=sheet_name, header=None, nrows=5, dtype=str)
    for idx, row in df_raw.iterrows():
        for val in row:
            v = str(val).lower().strip()
            # Handle mojibake: 'INSTITUCIÓN' → 'INSTITUCI\xd3N' or 'INSTITUCI?N'
            if 'instituci' in v:
                print(f"  Header detectado en fila {idx}")
                return idx
    print("  Header no detectado, usando fila 0")
    return 0

# ── NORMALIZE COLUMN NAMES (fix mojibake) ────────────────────────────────────
def fix_col(name):
    """Normalize column names that have encoding issues."""
    try:
        # Try to fix latin1 bytes interpreted as unicode
        fixed = name.encode('latin1').decode('utf-8')
        return fixed
    except Exception:
        pass
    # Manual replacements for common mojibake patterns
    replacements = {
        'Ã³': 'ó', 'Ã¡': 'á', 'Ã©': 'é', 'Ã­': 'í', 'Ãº': 'ú',
        'Ã±': 'ñ', 'Ã': 'Á', '�': '?',
        '\xa0': ' ',
    }
    for k, v in replacements.items():
        name = name.replace(k, v)
    return name

def normalize_cols(df):
    """Apply fix_col to all column names and strip whitespace/newlines."""
    new_cols = []
    seen = {}
    for c in df.columns:
        nc = fix_col(str(c)).strip().replace('\n', ' ')
        # Handle duplicates
        if nc in seen:
            seen[nc] += 1
            nc = f"{nc}.{seen[nc]}"
        else:
            seen[nc] = 0
        new_cols.append(nc)
    df.columns = new_cols
    return df

# ── PROCESS WIDE FORMAT ──────────────────────────────────────────────────────
def process_wide(filepath, sheet_name, month_name, header_row=None):
    print(f"Leyendo {month_name}...")
    if header_row is None:
        header_row = detect_header_row(filepath, sheet_name)
    df = pd.read_excel(filepath, sheet_name=sheet_name, header=header_row, dtype=str)
    df = normalize_cols(df)

    print(f"  Columnas ({len(df.columns)}): {list(df.columns[:20])}")

    # Find INSTITUCIÓN and LOCALIDAD columns (handle mojibake/variations)
    inst_col = None
    loc_col = None
    gp_col = None
    for c in df.columns:
        cl = str(c).lower().strip()
        # Institution: match any variation of 'institución'
        if inst_col is None and ('instituci' in cl):
            inst_col = c
        # Localidad: first exact match (not LOCALIDAD.1, not LOCALIDAD CAMPAÑA)
        if loc_col is None and cl == 'localidad':
            loc_col = c
        # Grupo poblacional
        if gp_col is None and 'grupo poblacional' in cl:
            gp_col = c

    print(f"  inst_col={inst_col}, loc_col={loc_col}, gp_col={gp_col}")

    # Exclude gestantes
    if gp_col:
        mask = df[gp_col].str.upper().str.contains('GESTANTE|EMBARAZADA', na=False)
        print(f"  Excluyendo {mask.sum()} gestantes")
        df = df[~mask]

    # Keep only Subred Norte localidades
    if loc_col:
        df[loc_col] = df[loc_col].str.upper().str.strip()
        before = len(df)
        df = df[df[loc_col].isin([l.upper() for l in LOCALIDADES_SN])]
        print(f"  Localidades filtradas: {before} -> {len(df)} filas")
        print(f"  Localidades únicas: {df[loc_col].unique().tolist()}")

    # Identify vaccine columns
    vac_cols = [c for c in df.columns
                if not is_demo_col(c) and not is_influenza(c)
                and c not in [inst_col, loc_col, gp_col]]

    print(f"  Columnas de vacunas: {len(vac_cols)}")
    print(f"  Primeras vacunas: {vac_cols[:10]}")

    # Count doses: non-null, non-empty, non-zero
    records = []
    for _, row in df.iterrows():
        inst = str(row[inst_col]).strip() if inst_col and pd.notna(row[inst_col]) else 'DESCONOCIDO'
        loc = str(row[loc_col]).strip() if loc_col and pd.notna(row[loc_col]) else 'DESCONOCIDO'
        for vc in vac_cols:
            val = row[vc]
            if pd.notna(val) and str(val).strip() not in ('', '0', 'nan', 'NaN', 'None'):
                vac_norm = normalize_vaccine_name(vc)
                if 'INFLUENZA' not in vac_norm.upper():
                    records.append({'LOCALIDAD': loc, 'INSTITUCIÓN': inst, 'VACUNA': vac_norm})

    result = pd.DataFrame(records)
    if result.empty:
        print(f"  ADVERTENCIA: No se encontraron registros para {month_name}")
        return pd.DataFrame(columns=['LOCALIDAD', 'INSTITUCIÓN', 'VACUNA', month_name])

    counts = result.groupby(['LOCALIDAD', 'INSTITUCIÓN', 'VACUNA']).size().reset_index(name=month_name)
    print(f"  {len(counts)} combinaciones loc/inst/vacuna procesadas")
    return counts

# ── PROCESS MARZO (LONG FORMAT) ──────────────────────────────────────────────
def process_marzo(filepath):
    print("Leyendo Marzo...")
    df = pd.read_excel(filepath, sheet_name='Hoja2', dtype=str)

    print(f"  Columnas ({len(df.columns)}): {list(df.columns[:20])}")
    print(f"  Filas totales: {len(df)}")

    # Filter Subred Norte
    if 'RedAtencionSalud' in df.columns:
        before = len(df)
        df = df[df['RedAtencionSalud'].astype(str).str.strip() == '1']
        print(f"  RedAtencionSalud==1: {before} -> {len(df)} filas")
    else:
        print("  ADVERTENCIA: columna RedAtencionSalud no encontrada")

    # Exclude gestantes
    if 'GrupoPoblacional' in df.columns:
        mask = df['GrupoPoblacional'].str.upper().str.contains('GESTANTE|EMBARAZADA', na=False)
        print(f"  Excluyendo {mask.sum()} gestantes")
        df = df[~mask]

    # Exclude influenza
    if 'Vacuna' in df.columns:
        mask_inf = df['Vacuna'].str.upper().str.contains('INFLUENZA', na=False)
        print(f"  Excluyendo {mask_inf.sum()} influenza")
        df = df[~mask_inf]
    else:
        print("  ADVERTENCIA: columna Vacuna no encontrada")
        print(f"  Columnas disponibles: {list(df.columns)}")

    df['LOCALIDAD'] = df['IpsVacunadora'].apply(assign_localidad)
    before = len(df)
    df = df[df['LOCALIDAD'] != 'OTRA']
    print(f"  Localidades Subred Norte: {before} -> {len(df)} filas")
    print(f"  Localidades únicas: {df['LOCALIDAD'].unique().tolist()}")

    df['VACUNA'] = df['Vacuna'].apply(normalize_vaccine_name)
    df['INSTITUCIÓN'] = df['IpsVacunadora'].str.strip().str.upper()

    counts = df.groupby(['LOCALIDAD', 'INSTITUCIÓN', 'VACUNA']).size().reset_index(name='MARZO')
    print(f"  {len(counts)} combinaciones loc/inst/vacuna procesadas")
    return counts

# ── MAIN PROCESSING ──────────────────────────────────────────────────────────
df_ene = process_wide(
    r'C:\MENSUAL SUBRED\Cuadros Pai\Diraio Localidad SubredNorte Enero 2026 25022026 (2).xlsx',
    'DIARIO LOCALIDAD', 'ENERO'
)
df_feb = process_wide(
    r'C:\MENSUAL SUBRED\Cuadros Pai\CONSOLIDADO DIARIOS SUB RED NORTE FEB 2026 13032026.xlsx',
    'diario loc', 'FEBRERO'
)
df_mar = process_marzo(
    r'C:\MENSUAL SUBRED\Cuadros Pai\2026_04_08_Vacunados_mens_Mar_2026_SUBRED_NORTE xxxx.xlsx'
)
df_abr = process_wide(
    r'C:\MENSUAL SUBRED\Cuadros Pai\CONSOLIDADO_DIARIO_LOCALIDAD_SUBRED_NORTE_ABRIL_26 (1).xlsx',
    'Hoja1', 'ABRIL'
)

# Merge all months
from functools import reduce
dfs = [df_ene, df_feb, df_mar, df_abr]
merged = reduce(lambda l, r: pd.merge(l, r, on=['LOCALIDAD', 'INSTITUCIÓN', 'VACUNA'], how='outer'), dfs)
for col in ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL']:
    if col in merged.columns:
        merged[col] = merged[col].fillna(0).astype(int)
    else:
        merged[col] = 0

# Re-aggregate in case normalize_vaccine_name merged some names
merged = merged.groupby(['LOCALIDAD', 'INSTITUCIÓN', 'VACUNA'], as_index=False)[['ENERO','FEBRERO','MARZO','ABRIL']].sum()

merged['TOTAL'] = merged['ENERO'] + merged['FEBRERO'] + merged['MARZO'] + merged['ABRIL']
merged = merged[merged['TOTAL'] > 0]

# Order localidades
LOC_ORDER = ['USAQUEN', 'CHAPINERO', 'ENGATIVA', 'SUBA', 'BARRIOS UNIDOS', 'TEUSAQUILLO']
merged['LOC_SORT'] = merged['LOCALIDAD'].apply(lambda x: LOC_ORDER.index(x) if x in LOC_ORDER else 99)
merged = merged.sort_values(['LOC_SORT', 'INSTITUCIÓN', 'VACUNA']).drop('LOC_SORT', axis=1)

# Get all vaccines sorted by total (descending)
vac_totals = merged.groupby('VACUNA')['TOTAL'].sum().sort_values(ascending=False)
ALL_VACCINES = vac_totals.index.tolist()
print(f"\nVacunas únicas (sin influenza): {len(ALL_VACCINES)}")
print("Top 10 vacunas:", ALL_VACCINES[:10])

# ── BUILD PIVOT: rows=INSTITUCIÓN, cols=VACUNA per month ─────────────────────
inst_data = merged.groupby(['LOCALIDAD', 'INSTITUCIÓN', 'VACUNA'])[['ENERO','FEBRERO','MARZO','ABRIL']].sum()

# Get all institutions per localidad
inst_list = merged[['LOCALIDAD', 'INSTITUCIÓN']].drop_duplicates().sort_values(['LOCALIDAD', 'INSTITUCIÓN'])

print(f"\nInstituciones: {len(inst_list)}")
print(inst_list.to_string())

# ── CREATE EXCEL ──────────────────────────────────────────────────────────────
wb = Workbook()

# ─────────────────────────────────────────────────────────────────────────────
# HOJA 1: RESUMEN POR UNIDAD
# ─────────────────────────────────────────────────────────────────────────────
ws = wb.active
ws.title = "RESUMEN POR UNIDAD"

MONTHS = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL']

# Colors
CLR_HEADER_DARK = "1F4E79"
CLR_HEADER_MID  = "2E75B6"
CLR_LOC_HDR     = "404040"
CLR_SUBTOTAL    = "D6DCE4"
CLR_TOTAL       = "1F4E79"
CLR_ALT         = "EBF3FA"

def style_cell(cell, bold=False, bg=None, fg="000000", align="center", wrap=False, border=True, sz=9):
    cell.font = Font(name='Arial', bold=bold, color=fg, size=sz)
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if border:
        thin = Side(style='thin', color='AAAAAA')
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

# Build per-month vaccine lists (sorted by total desc)
vac_per_month = {}
for m in MONTHS:
    month_vacs = merged[merged[m] > 0]['VACUNA'].unique().tolist()
    totals_m = merged[merged[m] > 0].groupby('VACUNA')[m].sum()
    month_vacs_sorted = sorted(month_vacs, key=lambda v: totals_m.get(v, 0), reverse=True)
    vac_per_month[m] = month_vacs_sorted

# Build column index map
col_map = {}
cur_col = 2
month_start_col = {}
month_end_col = {}
for m in MONTHS:
    month_start_col[m] = cur_col
    for v in vac_per_month[m]:
        col_map[(m, v)] = cur_col
        cur_col += 1
    month_end_col[m] = cur_col - 1

total_cols = cur_col - 1
print(f"\nTotal columnas Excel: {total_cols}")

# Row heights
ws.row_dimensions[1].height = 40
ws.row_dimensions[2].height = 80

# A1:A2 merged = institution header
ws.merge_cells('A1:A2')
c = ws['A1']
c.value = "INSTITUCIÓN / UNIDAD"
style_cell(c, bold=True, bg=CLR_HEADER_DARK, fg="FFFFFF", align="center", wrap=True, sz=10)

for m in MONTHS:
    sc = month_start_col[m]
    ec = month_end_col[m]
    if sc <= ec:
        ws.merge_cells(start_row=1, start_column=sc, end_row=1, end_column=ec)
        c = ws.cell(row=1, column=sc, value=f"{m} 2026")
        style_cell(c, bold=True, bg=CLR_HEADER_DARK, fg="FFFFFF", align="center", sz=11)
        for v in vac_per_month[m]:
            vc = col_map[(m, v)]
            c2 = ws.cell(row=2, column=vc, value=v)
            style_cell(c2, bold=True, bg=CLR_HEADER_MID, fg="FFFFFF", align="center", wrap=True, sz=8)

# Column widths
ws.column_dimensions['A'].width = 38
for m in MONTHS:
    for v in vac_per_month[m]:
        cl = get_column_letter(col_map[(m, v)])
        ws.column_dimensions[cl].width = 11

# DATA ROWS
cur_row = 3
alt = False
for loc in LOC_ORDER:
    loc_insts = inst_list[inst_list['LOCALIDAD'] == loc]['INSTITUCIÓN'].tolist()
    if not loc_insts:
        continue

    # Localidad header row
    ws.row_dimensions[cur_row].height = 18
    c = ws.cell(row=cur_row, column=1, value=f"  LOCALIDAD: {loc}")
    style_cell(c, bold=True, bg=CLR_LOC_HDR, fg="FFFFFF", align="left", sz=10)
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=total_cols)
    cur_row += 1

    inst_rows = {}

    for inst in sorted(loc_insts):
        ws.row_dimensions[cur_row].height = 15
        bg = CLR_ALT if alt else None
        c = ws.cell(row=cur_row, column=1, value=inst.title())
        style_cell(c, bg=bg, align="left", sz=9)

        for m in MONTHS:
            for v in vac_per_month[m]:
                vc = col_map[(m, v)]
                try:
                    val = inst_data.loc[(loc, inst, v), m] if (loc, inst, v) in inst_data.index else 0
                except:
                    val = 0
                cell = ws.cell(row=cur_row, column=vc, value=int(val) if val > 0 else 0)
                cell.number_format = '#,##0;-#,##0;-'
                style_cell(cell, bg=bg, sz=9)

        inst_rows[inst] = cur_row
        alt = not alt
        cur_row += 1

    # Subtotal row
    ws.row_dimensions[cur_row].height = 18
    c = ws.cell(row=cur_row, column=1, value=f"  SUBTOTAL {loc}")
    style_cell(c, bold=True, bg=CLR_SUBTOTAL, fg="000000", align="left", sz=9)

    if inst_rows:
        first_r = min(inst_rows.values())
        last_r = max(inst_rows.values())
        for m in MONTHS:
            for v in vac_per_month[m]:
                vc = col_map[(m, v)]
                vcl = get_column_letter(vc)
                cell = ws.cell(row=cur_row, column=vc, value=f'=SUM({vcl}{first_r}:{vcl}{last_r})')
                cell.number_format = '#,##0;-#,##0;-'
                style_cell(cell, bold=True, bg=CLR_SUBTOTAL, sz=9)

    cur_row += 1

# Total general row
ws.row_dimensions[cur_row].height = 20
c = ws.cell(row=cur_row, column=1, value="  TOTAL GENERAL SUBRED NORTE")
style_cell(c, bold=True, bg=CLR_TOTAL, fg="FFFFFF", align="left", sz=10)
for m in MONTHS:
    for v in vac_per_month[m]:
        vc = col_map[(m, v)]
        vcl = get_column_letter(vc)
        cell = ws.cell(row=cur_row, column=vc, value=f'=SUM({vcl}3:{vcl}{cur_row-1})')
        cell.number_format = '#,##0;-#,##0;-'
        style_cell(cell, bold=True, bg=CLR_TOTAL, fg="FFFFFF", sz=10)

ws.freeze_panes = 'B3'

# ─────────────────────────────────────────────────────────────────────────────
# HOJA 2: TOP VACUNAS POR MES
# ─────────────────────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("TOP VACUNAS POR MES")
ws2.row_dimensions[1].height = 30

headers = ['VACUNA', 'ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'TOTAL ACUMULADO']
for ci, h in enumerate(headers, 1):
    c = ws2.cell(row=1, column=ci, value=h)
    style_cell(c, bold=True, bg=CLR_HEADER_DARK, fg="FFFFFF", align="center", sz=10)

ws2.column_dimensions['A'].width = 35
for col_l in ['B', 'C', 'D', 'E', 'F']:
    ws2.column_dimensions[col_l].width = 14

# All vaccines sorted by total
vac_summary = merged.groupby('VACUNA')[['ENERO', 'FEBRERO', 'MARZO', 'ABRIL']].sum()
vac_summary['TOTAL'] = vac_summary.sum(axis=1)
vac_summary = vac_summary.sort_values('TOTAL', ascending=False)

for ri, (vac_name, row_data) in enumerate(vac_summary.iterrows(), 2):
    bg = CLR_ALT if ri % 2 == 0 else None
    ws2.row_dimensions[ri].height = 15
    c = ws2.cell(row=ri, column=1, value=vac_name)
    style_cell(c, bg=bg, align="left", sz=9)
    for ci, m in enumerate(['ENERO', 'FEBRERO', 'MARZO', 'ABRIL'], 2):
        cell = ws2.cell(row=ri, column=ci, value=int(row_data[m]))
        cell.number_format = '#,##0'
        style_cell(cell, bg=bg, sz=9)
    cell_t = ws2.cell(row=ri, column=6, value=f'=SUM(B{ri}:E{ri})')
    cell_t.number_format = '#,##0'
    style_cell(cell_t, bold=True, bg=bg, sz=9)

# Total row
last_r = len(vac_summary) + 1
tr = last_r + 1
ws2.row_dimensions[tr].height = 18
c = ws2.cell(row=tr, column=1, value="TOTAL GENERAL")
style_cell(c, bold=True, bg=CLR_TOTAL, fg="FFFFFF", align="left", sz=10)
for ci in range(2, 7):
    cl = get_column_letter(ci)
    cell = ws2.cell(row=tr, column=ci, value=f'=SUM({cl}2:{cl}{last_r})')
    cell.number_format = '#,##0'
    style_cell(cell, bold=True, bg=CLR_TOTAL, fg="FFFFFF", sz=10)

ws2.freeze_panes = 'B2'

# ── SAVE ─────────────────────────────────────────────────────────────────────
out_path = r'C:\JJ\Históricos\202 HISTORICO\CONSOLIDADO_VACUNAS_POR_UNIDAD_2026.xlsx'
wb.save(out_path)
print(f"\nArchivo guardado: {out_path}")
print("LISTO!")
