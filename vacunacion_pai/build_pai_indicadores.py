import pandas as pd
import numpy as np
import re
import unicodedata
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings('ignore')

def strip_accents(s):
    return ''.join(c for c in unicodedata.normalize('NFD', str(s).upper())
                   if unicodedata.category(c) != 'Mn')

INST_DISPLAY = [
    # Keywords cover both wide-format (e.g. "C.S. VERBENAL") and
    # long-format Marzo (e.g. "UNIDAD DE SERVICIOS DE SALUD VERBENAL")
    # Order matters: more specific keywords first to avoid false matches
    ('USAQUEN',   'CENTRO DE SALUD TIPO II VERBENAL',        ['VERBENAL']),
    ('USAQUEN',   'HOSPITAL FRAY BARTOLOME DE LAS CASAS',    ['FRAY BARTOLOME', 'SIMON BOLIVAR']),
    ('USAQUEN',   'CENTRO DE SALUD TIPO II SAN CRISTOBAL',   ['SAN CRISTOBAL']),
    ('CHAPINERO', 'HOSPITAL CHAPINERO',                      ['CHAPINERO']),
    ('ENGATIVA',  'CENTRO DE SALUD TIPO II BOYACA REAL',     ['BOYACA REAL']),
    ('ENGATIVA',  'HOSPITAL EMAUS',                          ['EMAUS']),
    # "ENGATIVA CALLE 80" must be before plain "ENGATIVA" to avoid cross-match
    ('ENGATIVA',  'HOSPITAL ENGATIVA CALLE 80',              ['ENGATIVA CALLE 80']),
    ('ENGATIVA',  'CENTRO DE SALUD TIPO I ALAMOS',           ['ALAMOS']),
    ('ENGATIVA',  'CENTRO DE SALUD TIPO I ESPANOLA',         ['ESPANOLA']),
    ('ENGATIVA',  'CENTRO DE SALUD TIPO II GARCES NAVAS',    ['GARCES NAVAS']),
    ('ENGATIVA',  'CENTRO DE SALUD TIPO I BELLAVISTA',       ['BELLAVISTA']),
    ('ENGATIVA',  'CENTRO DE SALUD TIPO II BACHUE',          ['BACHUE']),
    ('SUBA',      'CENTRO DE SALUD TIPO II GAITANA',         ['GAITANA']),
    # "UNIDAD DE SERVICIOS SUBA" (without "DE SALUD") = USS Suba
    # "UNIDAD DE SERVICIOS DE SALUD SUBA" = Hospital Suba CSE (full institution)
    # Check USS SUBA first (exact phrase), then fall to LORENCITA for CSE
    # "UNIDAD DE SERVICIOS SUBA" (5 words, no "DE SALUD") → CSS Tipo II Suba
    # "UNIDAD DE SERVICIOS DE SALUD SUBA" / LORENCITA → Hospital Suba CSE
    ('SUBA',      'CENTRO DE SALUD TIPO II SUBA',            ['USS SUBA', 'SERVICIOS SUBA']),
    ('SUBA',      'HOSPITAL SUBA C.S.E.',                    ['DE SALUD SUBA', 'SUBA CENTRO', 'LORENCITA']),
    ('SUBA',      'CENTRO DE SALUD TIPO I BUENA VISTA',      ['BUENAVISTA', 'BUENA VISTA']),
    ('SUBA',      'CENTRO DE SALUD TIPO II PRADO VERANIEGO', ['PRADO VERANIEGO']),
    ('SUBA',      'CENTRO DE SALUD TIPO II RINCON',          ['RINCON']),
    ('SUBA',      'CENTRO DE SALUD TIPO I SANTA CECILIA',    ['SANTA CECILIA']),
]

# Display labels with accents (for output only)
INST_DISPLAY_LABELS = {
    'CENTRO DE SALUD TIPO II VERBENAL':        'CENTRO DE SALUD TIPO II VERBENAL',
    'HOSPITAL FRAY BARTOLOME DE LAS CASAS':    'HOSPITAL FRAY BARTOLOME DE LAS CASAS',
    'CENTRO DE SALUD TIPO II SAN CRISTOBAL':   'CENTRO DE SALUD TIPO II SAN CRISTOBAL',
    'HOSPITAL CHAPINERO':                      'HOSPITAL CHAPINERO',
    'CENTRO DE SALUD TIPO II BOYACA REAL':     'CENTRO DE SALUD TIPO II BOYACA REAL',
    'HOSPITAL EMAUS':                          'HOSPITAL EMAUS',
    'HOSPITAL ENGATIVA CALLE 80':              'HOSPITAL ENGATIVA CALLE 80',
    'CENTRO DE SALUD TIPO I ALAMOS':           'CENTRO DE SALUD TIPO I ALAMOS',
    'CENTRO DE SALUD TIPO I ESPANOLA':         'CENTRO DE SALUD TIPO I ESPANOLA',
    'CENTRO DE SALUD TIPO II GARCES NAVAS':    'CENTRO DE SALUD TIPO II GARCES NAVAS',
    'CENTRO DE SALUD TIPO I BELLAVISTA':       'CENTRO DE SALUD TIPO I BELLAVISTA',
    'CENTRO DE SALUD TIPO II BACHUE':          'CENTRO DE SALUD TIPO II BACHUE',
    'CENTRO DE SALUD TIPO II GAITANA':         'CENTRO DE SALUD TIPO II GAITANA',
    'CENTRO DE SALUD TIPO II SUBA':            'CENTRO DE SALUD TIPO II SUBA',
    'HOSPITAL SUBA C.S.E.':                    'HOSPITAL SUBA C.S.E.',
    'CENTRO DE SALUD TIPO I BUENA VISTA':      'CENTRO DE SALUD TIPO I BUENA VISTA',
    'CENTRO DE SALUD TIPO II PRADO VERANIEGO': 'CENTRO DE SALUD TIPO II PRADO VERANIEGO',
    'CENTRO DE SALUD TIPO II RINCON':          'CENTRO DE SALUD TIPO II RINCON',
    'CENTRO DE SALUD TIPO I SANTA CECILIA':    'CENTRO DE SALUD TIPO I SANTA CECILIA',
}

def match_inst(inst_name, keywords):
    n = strip_accents(str(inst_name))
    for kw in keywords:
        if strip_accents(kw) in n:
            return True
    return False

def find_display_name(inst_raw):
    for loc, display, kws in INST_DISPLAY:
        if match_inst(inst_raw, kws):
            return display, loc
    return None, None

# ─── COLUMN HELPERS ──────────────────────────────────────────────────────────
def get_age_col(df):
    for c in df.columns:
        cs = strip_accents(str(c)).strip()
        if 'EDAD' in cs and 'ANO' in cs:
            return c
    for c in df.columns:
        cs = strip_accents(str(c)).strip()
        if cs in ('ANOS', 'ANO'):
            return c
    return None

def get_col_containing(df, keyword):
    kw = strip_accents(keyword)
    for c in df.columns:
        if kw in strip_accents(str(c)):
            return c
    return None

def get_vph_cols(df):
    cols = [c for c in df.columns if 'VPH' in strip_accents(str(c))]
    # Exclude influenza
    cols = [c for c in cols if 'INFLUENZA' not in strip_accents(str(c))]
    return cols

def get_penta_col(df):
    """Find pentavalente column, prefer DPT+HiB+HB or just PENTAVALENTE"""
    for c in df.columns:
        cs = strip_accents(str(c))
        if 'PENTAVALENTE' in cs or ('PENTA' in cs and 'VALENTE' in cs):
            return c
    return None

def get_tv_col(df):
    for c in df.columns:
        cs = strip_accents(str(c))
        if 'TRIPLE VIRAL' in cs or ('TRIPLE' in cs and 'VIRAL' in cs):
            return c
    return None

def get_dpt_col(df):
    """Get DPT column - must be just DPT, not PENTAVALENTE DPT"""
    # First find standalone DPT columns
    candidates = []
    for c in df.columns:
        cs = strip_accents(str(c))
        if cs.strip() == 'DPT':
            return c
        if 'DPT' in cs and 'PENTAVALENTE' not in cs and 'PENTA' not in cs:
            candidates.append(c)
    if candidates:
        return candidates[0]
    return None

# ─── PROCESS WIDE FORMAT (Enero, Febrero, Abril) ─────────────────────────────
def process_wide_filtered(filepath, sheet_name, skiprows, month_name):
    print(f"\nProcesando {month_name} ({sheet_name})...")
    try:
        df = pd.read_excel(
            filepath,
            sheet_name=sheet_name,
            dtype=str,
            header=0,
            skiprows=skiprows if skiprows and skiprows > 0 else None
        )
    except Exception as e:
        print(f"  ERROR al leer archivo: {e}")
        return {}

    df.columns = [str(c).strip() for c in df.columns]
    print(f"  Columnas disponibles ({len(df.columns)}): {list(df.columns[:15])}...")
    print(f"  Total filas: {len(df)}")

    # Find institution column
    inst_col = None
    for c in df.columns:
        if 'INSTITUCI' in strip_accents(str(c)):
            inst_col = c
            break
    if not inst_col:
        # Try IPS
        for c in df.columns:
            if 'IPS' in strip_accents(str(c)):
                inst_col = c
                break
    if not inst_col:
        print(f"  ERROR: No se encontro columna INSTITUCION. Columnas: {list(df.columns)}")
        return {}
    print(f"  Institucion col: '{inst_col}'")

    # Age column
    age_col = get_age_col(df)
    print(f"  Edad col: '{age_col}'")

    # Vaccine columns
    penta_col = get_penta_col(df)
    tv_col    = get_tv_col(df)
    dpt_col   = get_dpt_col(df)
    vph_cols  = get_vph_cols(df)

    print(f"  Penta: '{penta_col}', TV: '{tv_col}', DPT: '{dpt_col}', VPH: {vph_cols}")

    # Exclude gestantes
    gp_col = get_col_containing(df, 'GRUPO POBLACIONAL')
    if gp_col:
        before = len(df)
        df = df[~df[gp_col].str.upper().str.contains('GESTANTE|EMBARAZADA', na=False)]
        print(f"  Excluidas gestantes: {before - len(df)} filas")

    # Keep only institutions in our list
    mask = df[inst_col].apply(lambda x: find_display_name(str(x))[0] is not None)
    df = df[mask]
    print(f"  Filas despues de filtrar instituciones: {len(df)}")

    if len(df) == 0:
        # Show sample institution names to debug
        all_insts = pd.read_excel(filepath, sheet_name=sheet_name, dtype=str,
                                   header=0, skiprows=skiprows if skiprows else None)
        all_insts.columns = [str(c).strip() for c in all_insts.columns]
        inst_samples = all_insts[inst_col].dropna().unique()[:20]
        print(f"  MUESTRA de instituciones en archivo: {list(inst_samples)}")
        return {}

    results = {}  # {(display_name, loc): {vaccine_key: count}}

    months_data_dict = {}  # For dict(MONTHS_DATA) usage later

    for _, row in df.iterrows():
        raw_inst = str(row[inst_col]).strip()
        display_name, loc = find_display_name(raw_inst)
        if not display_name:
            continue

        key = (display_name, loc)
        if key not in results:
            results[key] = {v: 0 for v in ['PENTA3', 'TV1', 'TV18', 'DPT5', 'VPH9']}

        # Get age in years (as int if possible)
        try:
            age_yr = int(float(str(row[age_col]).strip())) if age_col and str(row[age_col]).strip() not in ('nan', 'NaN', '') else -1
        except:
            age_yr = -1

        # 1. Pentavalente 3ra dosis
        if penta_col:
            val = str(row[penta_col]).strip() if str(row[penta_col]).strip() not in ('nan', 'NaN') else ''
            if 'TERCERA' in strip_accents(val).upper() and 'DOSIS' in strip_accents(val).upper():
                results[key]['PENTA3'] += 1

        # 2 & 3. Triple viral
        if tv_col:
            val = str(row[tv_col]).strip() if str(row[tv_col]).strip() not in ('nan', 'NaN') else ''
            val_up = strip_accents(val).upper()
            if 'PRIMERA DOSIS' in val_up or ('PRIMERA' in val_up and 'DOSIS' in val_up):
                results[key]['TV1'] += 1
            if 'PRIMER REFUERZO' in val_up or 'SEGUNDA DOSIS' in val_up or ('SEGUNDA' in val_up and 'DOSIS' in val_up):
                results[key]['TV18'] += 1

        # 4. DPT 5 anos
        if dpt_col and age_yr == 5:
            val = str(row[dpt_col]).strip() if str(row[dpt_col]).strip() not in ('nan', 'NaN') else ''
            if val and val not in ('', '0'):
                results[key]['DPT5'] += 1

        # 5. VPH 9 anos
        if age_yr == 9 and vph_cols:
            counted = False
            for vc in vph_cols:
                if counted:
                    break
                val = str(row[vc]).strip() if str(row[vc]).strip() not in ('nan', 'NaN') else ''
                if val and val not in ('', '0'):
                    results[key]['VPH9'] += 1
                    counted = True

    print(f"  Instituciones encontradas: {[k[0] for k in results.keys()]}")
    for k, v in results.items():
        if any(x > 0 for x in v.values()):
            print(f"    {k[0]}: {v}")
    return results

# ─── PROCESS MARZO (LONG FORMAT) ─────────────────────────────────────────────
def process_marzo_filtered(filepath):
    print("\nProcesando Marzo (formato largo)...")
    try:
        df = pd.read_excel(filepath, sheet_name='Hoja2', dtype=str)
    except Exception as e:
        print(f"  ERROR al leer archivo: {e}")
        return {}

    df.columns = [str(c).strip() for c in df.columns]
    print(f"  Total filas: {len(df)}")

    # Hardcode known column names for this file format
    ips_col       = 'IpsVacunadora'
    vacuna_col    = 'Vacuna'
    dosis_col     = 'dos_Nombre'
    edad_ano_col  = 'vac_EdadVacunaAnios'
    red_col       = 'RedAtencionSalud'
    grupo_col     = 'GrupoPoblacional'

    # Verify columns exist, fall back to search if not
    for (varname, colname, search_kw) in [
        ('ips_col', ips_col, 'IPSVACUNADORA'),
        ('vacuna_col', vacuna_col, 'VACUNA'),
        ('dosis_col', dosis_col, 'DOS'),
        ('edad_ano_col', edad_ano_col, 'EDAD'),
    ]:
        if colname not in df.columns:
            found = next((c for c in df.columns if search_kw in strip_accents(str(c)).upper()), None)
            print(f"  AVISO: columna '{colname}' no encontrada, usando '{found}'")
            if varname == 'ips_col': ips_col = found
            elif varname == 'vacuna_col': vacuna_col = found
            elif varname == 'dosis_col': dosis_col = found
            elif varname == 'edad_ano_col': edad_ano_col = found

    print(f"  IPS col: '{ips_col}', Vacuna: '{vacuna_col}', Dosis: '{dosis_col}', Edad: '{edad_ano_col}'")

    # Filter Subred Norte
    if red_col in df.columns:
        before = len(df)
        df = df[df[red_col].astype(str).str.strip() == '1']
        print(f"  Filtrado SubredNorte: {before} -> {len(df)} filas")

    # Exclude gestantes
    if grupo_col in df.columns:
        before = len(df)
        df = df[~df[grupo_col].str.upper().str.contains('GESTANTE|EMBARAZADA', na=False)]
        print(f"  Excluidas gestantes: {before - len(df)} filas")

    if not ips_col:
        print(f"  ERROR: No se encontro columna IPS")
        return {}

    # Filter institutions
    mask = df[ips_col].apply(lambda x: find_display_name(str(x))[0] is not None)
    df = df[mask]
    print(f"  Filas despues de filtrar instituciones: {len(df)}")

    if len(df) == 0:
        inst_samples = df[ips_col].dropna().unique()[:20] if ips_col in df.columns else []
        # Re-read to get unfiltered sample
        df_raw = pd.read_excel(filepath, sheet_name='Hoja2', dtype=str)
        if ips_col in df_raw.columns:
            df_raw2 = df_raw[df_raw[red_col].astype(str).str.strip() == '1']
            print(f"  MUESTRA de IPS: {list(df_raw2[ips_col].dropna().unique()[:25])}")
        return {}

    results = {}

    for _, row in df.iterrows():
        raw_ips = str(row[ips_col]).strip()
        display_name, loc = find_display_name(raw_ips)
        if not display_name:
            continue

        key = (display_name, loc)
        if key not in results:
            results[key] = {v: 0 for v in ['PENTA3', 'TV1', 'TV18', 'DPT5', 'VPH9']}

        vacuna = strip_accents(str(row[vacuna_col])).upper() if vacuna_col and vacuna_col in row.index else ''
        dosis  = strip_accents(str(row[dosis_col])).upper() if dosis_col and dosis_col in row.index else ''

        try:
            age_yr = int(float(str(row[edad_ano_col]).strip())) if edad_ano_col and str(row[edad_ano_col]).strip() not in ('nan', 'NaN', '') else -1
        except:
            age_yr = -1

        # 1. Pentavalente 3ra  — vaccine name: "Penta (DPT, HB, Hib)"
        if 'PENTA' in vacuna and 'TERCERA' in dosis:
            results[key]['PENTA3'] += 1

        # 2. Triple viral 1ra — vaccine: "Triple viral"
        if 'TRIPLE VIRAL' in vacuna and 'PRIMERA' in dosis:
            results[key]['TV1'] += 1

        # 3. Triple viral 18m — "Primer refuerzo" or "Segunda dosis"
        if 'TRIPLE VIRAL' in vacuna and ('PRIMER REFUERZO' in dosis or 'SEGUNDA' in dosis):
            results[key]['TV18'] += 1

        # 4. DPT 5 anos — vaccine: "DPT" or "DPT Acelular" (exclude Pentavalente combos)
        if 'DPT' in vacuna and 'PENTA' not in vacuna and 'HB' not in vacuna and 'HIB' not in vacuna and 'VIP' not in vacuna and age_yr == 5:
            results[key]['DPT5'] += 1

        # 5. VPH 9 anos — vaccine: "VPH Tetravalente" etc.
        if 'VPH' in vacuna and age_yr == 9:
            results[key]['VPH9'] += 1

    print(f"  Instituciones encontradas: {[k[0] for k in results.keys()]}")
    for k, v in results.items():
        if any(x > 0 for x in v.values()):
            print(f"    {k[0]}: {v}")
    return results

# ─── RUN ALL MONTHS ──────────────────────────────────────────────────────────
results_ene = process_wide_filtered(
    r'C:\MENSUAL SUBRED\Cuadros Pai\Diraio Localidad SubredNorte Enero 2026 25022026 (2).xlsx',
    'DIARIO LOCALIDAD', 1, 'ENERO'
)
results_feb = process_wide_filtered(
    r'C:\MENSUAL SUBRED\Cuadros Pai\CONSOLIDADO DIARIOS SUB RED NORTE FEB 2026 13032026.xlsx',
    'diario loc', 1, 'FEBRERO'
)
results_mar = process_marzo_filtered(
    r'C:\MENSUAL SUBRED\Cuadros Pai\2026_04_08_Vacunados_mens_Mar_2026_SUBRED_NORTE xxxx.xlsx'
)
results_abr = process_wide_filtered(
    r'C:\MENSUAL SUBRED\Cuadros Pai\CONSOLIDADO_DIARIO_LOCALIDAD_SUBRED_NORTE_ABRIL_26 (1).xlsx',
    'Hoja1', 0, 'ABRIL'
)

MONTHS_DATA = [
    ('ENERO',   results_ene),
    ('FEBRERO', results_feb),
    ('MARZO',   results_mar),
    ('ABRIL',   results_abr),
]
VAC_KEYS   = ['PENTA3', 'TV1', 'TV18', 'DPT5', 'VPH9']
VAC_LABELS = [
    'TERCERAS DE PENTAVALENTE',
    'TRIPLE VIRAL 1RA DOSIS',
    'TRIPLE VIRAL 18 MESES',
    'DPT 5 ANOS',
    'VPH NINOS Y NINAS 9 ANOS',
]
MONTH_LABELS = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL']

def get_val(results, key, vk):
    return results.get(key, {}).get(vk, 0)

# ─── BUILD EXCEL ─────────────────────────────────────────────────────────────
wb = Workbook()
ws = wb.active
ws.title = "PAI SUBRED NORTE 2026"

CLR_DARK  = "1F4E79"
CLR_MID   = "2E75B6"
CLR_LOC   = "404040"
CLR_SUB   = "D6DCE4"
CLR_TOTAL = "1F4E79"
CLR_ALT   = "EBF3FA"

thin_side = Side(style='thin', color='AAAAAA')
def mk_border():
    return Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

def sc(cell, bold=False, bg=None, fg="000000", align="center", wrap=False, sz=9, italic=False):
    cell.font = Font(name='Arial', bold=bold, color=fg, size=sz, italic=italic)
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    cell.border = mk_border()

# Column layout: Col 1 = Institution, then for each vaccine: 4 months + 1 ACUM = 5 cols per vaccine
# Total = 1 + 5*5 = 26 cols

vac_month_map = {}  # (vi, month_label) -> col_idx (1-based)
vac_start_col = {}
vac_end_col   = {}
cur_col = 2
for vi in range(len(VAC_KEYS)):
    vac_start_col[vi] = cur_col
    for ml in MONTH_LABELS:
        vac_month_map[(vi, ml)] = cur_col
        cur_col += 1
    vac_month_map[(vi, 'ACUM')] = cur_col
    vac_end_col[vi] = cur_col
    cur_col += 1

total_cols = cur_col - 1

# --- ROW 1: Top headers ---
ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
c = ws['A1']
c.value = "SEDE / CENTRO DE SALUD"
sc(c, bold=True, bg=CLR_DARK, fg="FFFFFF", align="center", wrap=True, sz=10)

for vi, vl in enumerate(VAC_LABELS):
    sc_col = vac_start_col[vi]
    ec_col = vac_end_col[vi]
    ws.merge_cells(start_row=1, start_column=sc_col, end_row=1, end_column=ec_col)
    c = ws.cell(row=1, column=sc_col, value=vl)
    sc(c, bold=True, bg=CLR_DARK, fg="FFFFFF", align="center", wrap=True, sz=10)

# --- ROW 2: Month sub-headers ---
for vi in range(len(VAC_KEYS)):
    for ml in MONTH_LABELS:
        col = vac_month_map[(vi, ml)]
        c = ws.cell(row=2, column=col, value=ml[:3])
        sc(c, bold=True, bg=CLR_MID, fg="FFFFFF", align="center", sz=9)
    col = vac_month_map[(vi, 'ACUM')]
    c = ws.cell(row=2, column=col, value='ACUM.')
    sc(c, bold=True, bg=CLR_MID, fg="FFFFFF", align="center", sz=9)

ws.row_dimensions[1].height = 35
ws.row_dimensions[2].height = 25

# Column widths
ws.column_dimensions['A'].width = 40
for col_i in range(2, total_cols + 1):
    ws.column_dimensions[get_column_letter(col_i)].width = 9

# --- DATA ROWS ---
LOC_ORDER = ['USAQUEN', 'CHAPINERO', 'ENGATIVA', 'SUBA']

cur_row = 3
alt = False

for loc in LOC_ORDER:
    loc_inst_list = [(dn, kws) for (lc, dn, kws) in INST_DISPLAY if lc == loc]

    # Localidad header row
    ws.row_dimensions[cur_row].height = 18
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=total_cols)
    c = ws.cell(row=cur_row, column=1, value=f"  LOCALIDAD: {loc}")
    sc(c, bold=True, bg=CLR_LOC, fg="FFFFFF", align="left", sz=10)
    cur_row += 1

    inst_data_rows = []

    for dn, kws in loc_inst_list:
        key = (dn, loc)
        ws.row_dimensions[cur_row].height = 15
        bg = CLR_ALT if alt else None

        c = ws.cell(row=cur_row, column=1, value=dn)
        sc(c, bg=bg, align="left", sz=9)

        for vi, vk in enumerate(VAC_KEYS):
            for ml in MONTH_LABELS:
                col = vac_month_map[(vi, ml)]
                # Find results dict for this month
                val = 0
                for mlbl, rd in MONTHS_DATA:
                    if mlbl == ml:
                        val = get_val(rd, key, vk)
                        break
                cell = ws.cell(row=cur_row, column=col, value=int(val))
                cell.number_format = '#,##0;-#,##0;-'
                sc(cell, bg=bg, sz=9)

            # ACUM formula
            acum_col = vac_month_map[(vi, 'ACUM')]
            start_ml_col = vac_month_map[(vi, 'ENERO')]
            end_ml_col   = vac_month_map[(vi, 'ABRIL')]
            acum_cell = ws.cell(
                row=cur_row, column=acum_col,
                value=f'=SUM({get_column_letter(start_ml_col)}{cur_row}:{get_column_letter(end_ml_col)}{cur_row})'
            )
            acum_cell.number_format = '#,##0;-#,##0;-'
            sc(acum_cell, bold=True, bg=bg, sz=9)

        inst_data_rows.append(cur_row)
        alt = not alt
        cur_row += 1

    # Subtotal row
    ws.row_dimensions[cur_row].height = 18
    c = ws.cell(row=cur_row, column=1, value=f"  SUBTOTAL LOCALIDAD {loc}")
    sc(c, bold=True, bg=CLR_SUB, fg="000000", align="left", sz=9)

    if inst_data_rows:
        fr = inst_data_rows[0]
        lr = inst_data_rows[-1]
        for vi in range(len(VAC_KEYS)):
            for ml in MONTH_LABELS:
                col = vac_month_map[(vi, ml)]
                cl = get_column_letter(col)
                cell = ws.cell(row=cur_row, column=col, value=f'=SUM({cl}{fr}:{cl}{lr})')
                cell.number_format = '#,##0;-#,##0;-'
                sc(cell, bold=True, bg=CLR_SUB, sz=9)
            acum_col = vac_month_map[(vi, 'ACUM')]
            acl = get_column_letter(acum_col)
            cell = ws.cell(row=cur_row, column=acum_col, value=f'=SUM({acl}{fr}:{acl}{lr})')
            cell.number_format = '#,##0;-#,##0;-'
            sc(cell, bold=True, bg=CLR_SUB, sz=9)

    cur_row += 1

# --- TOTAL GENERAL ---
ws.row_dimensions[cur_row].height = 22
c = ws.cell(row=cur_row, column=1, value="  TOTAL GENERAL SUBRED NORTE")
sc(c, bold=True, bg=CLR_TOTAL, fg="FFFFFF", align="left", sz=11)

for vi in range(len(VAC_KEYS)):
    for ml in MONTH_LABELS:
        col = vac_month_map[(vi, ml)]
        cl = get_column_letter(col)
        cell = ws.cell(row=cur_row, column=col, value=f'=SUM({cl}3:{cl}{cur_row-1})')
        cell.number_format = '#,##0;-#,##0;-'
        sc(cell, bold=True, bg=CLR_TOTAL, fg="FFFFFF", sz=10)
    acum_col = vac_month_map[(vi, 'ACUM')]
    acl = get_column_letter(acum_col)
    cell = ws.cell(row=cur_row, column=acum_col, value=f'=SUM({acl}3:{acl}{cur_row-1})')
    cell.number_format = '#,##0;-#,##0;-'
    sc(cell, bold=True, bg=CLR_TOTAL, fg="FFFFFF", sz=10)

# Freeze panes
ws.freeze_panes = 'B3'

# Page setup
ws.page_setup.orientation = 'landscape'
ws.page_setup.fitToPage = True
ws.page_setup.fitToWidth = 1

# ─── SAVE ────────────────────────────────────────────────────────────────────
out_path = r'C:\JJ\Históricos\202 HISTORICO\PAI_INDICADORES_SUBRED_NORTE_2026.xlsx'
wb.save(out_path)
print(f"\nArchivo guardado: {out_path}")

# Print summary
print("\n=== RESUMEN FINAL ===")
for loc in LOC_ORDER:
    for lc, dn, kws in INST_DISPLAY:
        if lc != loc:
            continue
        key = (dn, loc)
        totals = {vk: sum(get_val(rd, key, vk) for _, rd in MONTHS_DATA) for vk in VAC_KEYS}
        if any(v > 0 for v in totals.values()):
            print(f"  [{loc}] {dn}: {totals}")
