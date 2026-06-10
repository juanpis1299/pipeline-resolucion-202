import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
import warnings
warnings.filterwarnings('ignore')

print("Cargando base unificada...")
df = pd.read_excel(
    r'C:\JJ\Históricos\202 HISTORICO\BASE_UNIFICADA_VACUNAS_2026.xlsx',
    sheet_name='BASE UNIFICADA', dtype=str)

# Rename columns to safe ASCII names
df.columns = ['MES','FECHA_VACUNA','INSTITUCION','LOCALIDAD_INST','ASEGURADORA','REGIMEN',
              'TIPO_IDENT','IDENTIFICACION','NOMBRES_APELLIDOS','FECHA_NAC','GENERO',
              'EDAD_ANOS','EDAD_MESES','EDAD_DIAS','LOCALIDAD_PACIENTE','GRUPO_POBLACIONAL',
              'NombreCampana','VACUNA','DOSIS','LOTE']

print(f"Total filas: {len(df)}")

# Filter Capital Salud
mask_cap = df['ASEGURADORA'].str.upper().str.contains('CAPITAL SALUD', na=False)
df = df[mask_cap].copy()
print(f"Capital Salud: {len(df)} filas")

# Normalize key fields
df['VACUNA']    = df['VACUNA'].str.strip().str.upper()
df['DOSIS']     = df['DOSIS'].str.strip()
df['GENERO']    = df['GENERO'].str.strip().str.upper()
df['EDAD_ANOS'] = df['EDAD_ANOS'].str.strip()
df['MES']       = df['MES'].str.strip().str.upper()
df['INSTITUCION'] = df['INSTITUCION'].str.strip().str.upper()
df['LOCALIDAD_INST'] = df['LOCALIDAD_INST'].str.strip().str.upper()

# Define vaccine filters
filters = {
    'PENTA3': lambda d: (d['VACUNA'] == 'PENTAVALENTE') & (d['DOSIS'] == 'Tercera dosis'),
    'TV1':    lambda d: (d['VACUNA'] == 'TRIPLE VIRAL')  & (d['DOSIS'] == 'Primera dosis'),
    'TV18':   lambda d: (d['VACUNA'] == 'TRIPLE VIRAL')  & (d['DOSIS'] == 'Primer refuerzo'),
    'DPT2':   lambda d: d['VACUNA'].str.contains('DPT', na=False) & (d['DOSIS'] == 'Segundo refuerzo'),
    'VPH_F':  lambda d: d['VACUNA'].str.contains('VPH', na=False) & (d['GENERO'] == 'M') & (d['EDAD_ANOS'] == '9'),
    'VPH_M':  lambda d: d['VACUNA'].str.contains('VPH', na=False) & (d['GENERO'] == 'H') & (d['EDAD_ANOS'] == '9'),
}

VAC_LABELS = {
    'PENTA3': 'PENTAVALENTE 3RA DOSIS',
    'TV1':    'TRIPLE VIRAL 1RA DOSIS',
    'TV18':   'TRIPLE VIRAL REFUERZO 18 MESES',
    'DPT2':   'DPT 2DO REFUERZO',
    'VPH_F':  'VPH NIÑAS 9 AÑOS',
    'VPH_M':  'VPH NIÑOS 9 AÑOS',
}

VAC_COLORS = {
    'PENTA3': '1F4E79',
    'TV1':    '833C00',
    'TV18':   '375623',
    'DPT2':   '7030A0',
    'VPH_F':  'C00000',
    'VPH_M':  '2E75B6',
}

MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO']
VAC_KEYS = ['PENTA3', 'TV1', 'TV18', 'DPT2', 'VPH_F', 'VPH_M']

# Build institution-locality table
# Keep first occurrence per INSTITUCION (to get the locality)
inst_loc = (df[['INSTITUCION', 'LOCALIDAD_INST']]
            .drop_duplicates(subset='INSTITUCION', keep='first'))
inst_loc = inst_loc[
    inst_loc['INSTITUCION'].notna() &
    (inst_loc['INSTITUCION'] != '') &
    (inst_loc['INSTITUCION'] != 'NAN')
].copy()

# Fill missing localities by matching institution name to known locality
known_locs = (inst_loc[inst_loc['LOCALIDAD_INST'].notna() & (inst_loc['LOCALIDAD_INST'] != '')]
              .set_index('INSTITUCION')['LOCALIDAD_INST'].to_dict())
inst_loc['LOCALIDAD_INST'] = inst_loc.apply(
    lambda r: known_locs.get(r['INSTITUCION'], r['LOCALIDAD_INST']), axis=1)
inst_loc['LOCALIDAD_INST'] = inst_loc['LOCALIDAD_INST'].fillna('SIN LOCALIDAD')

print(f"\nInstituciones encontradas: {len(inst_loc)}")

# Compute counts per institution / month / vaccine
data = {}
for _, row_i in inst_loc.iterrows():
    inst = row_i['INSTITUCION']
    df_inst = df[df['INSTITUCION'] == inst]
    for mes in MESES:
        df_mes = df_inst[df_inst['MES'] == mes]
        for vk in VAC_KEYS:
            flt = filters[vk]
            if len(df_mes) > 0:
                try:
                    data[(inst, mes, vk)] = int(flt(df_mes).sum())
                except Exception:
                    data[(inst, mes, vk)] = 0
            else:
                data[(inst, mes, vk)] = 0

# Print preview of non-zero data
print("\nEjemplo datos no-cero (primeros 15):")
shown = 0
for k, v in data.items():
    if v > 0 and shown < 15:
        print(f"  {k}: {v}")
        shown += 1

# ── CREATE EXCEL ─────────────────────────────────────────────────────────────
wb = Workbook()
ws = wb.active
ws.title = "PAI CAPITAL SALUD"

def make_side(style='thin', color='AAAAAA'):
    return Side(style=style, color=color)

def brd(style='thin'):
    s = make_side(style)
    return Border(left=s, right=s, top=s, bottom=s)

def sc(cell, bold=False, bg=None, fg='000000', align='center',
       wrap=False, sz=9, italic=False):
    cell.font = Font(name='Arial', bold=bold, color=fg, size=sz, italic=italic)
    if bg:
        cell.fill = PatternFill('solid', fgColor=bg)
    cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    cell.border = brd()

# ── SECTION: METAS (rows 1-8) ─────────────────────────────────────────────────
ws.merge_cells('A1:E1')
c = ws['A1']
c.value = 'METAS MENSUALES DE REFERENCIA (editar según lineamiento)'
sc(c, bold=True, bg='DEEAF1', fg='1F4E79', align='left', sz=10, wrap=True)
ws.row_dimensions[1].height = 22

ws['A2'] = 'VACUNA'
sc(ws['A2'], bold=True, bg='BDD7EE', sz=9)
ws['B2'] = 'META MENSUAL'
sc(ws['B2'], bold=True, bg='BDD7EE', sz=9, wrap=True)
ws['C2'] = 'META ANUAL (=B×12)'
sc(ws['C2'], bold=True, bg='BDD7EE', sz=9, wrap=True)
ws.row_dimensions[2].height = 25

meta_rows = {}
meta_labels_short = {
    'PENTA3': 'PENTAVALENTE 3RA DOSIS',
    'TV1':    'TRIPLE VIRAL 1RA DOSIS',
    'TV18':   'TRIPLE VIRAL REFUERZO 18 MESES',
    'DPT2':   'DPT 2DO REFUERZO',
    'VPH_F':  'VPH NIÑAS 9 AÑOS',
    'VPH_M':  'VPH NIÑOS 9 AÑOS',
}

for i, vk in enumerate(VAC_KEYS):
    r = 3 + i
    ws[f'A{r}'] = meta_labels_short[vk]
    sc(ws[f'A{r}'], bg='DEEAF1', align='left', sz=9)
    ws[f'B{r}'] = 0
    sc(ws[f'B{r}'], bold=True, bg='FFF2CC', fg='7F6000', sz=10)
    ws[f'C{r}'] = f'=B{r}*12'
    sc(ws[f'C{r}'], bg='DEEAF1', sz=9)
    ws.row_dimensions[r].height = 16
    meta_rows[vk] = r

ws.row_dimensions[9].height = 8

# ── TABLE HEADERS (rows 10-11) ─────────────────────────────────────────────────
HDR_ROW1   = 10
HDR_ROW2   = 11
DATA_START = 12

ws.row_dimensions[HDR_ROW1].height = 40
ws.row_dimensions[HDR_ROW2].height = 22
ws.column_dimensions['A'].width = 40

FIELDS = ['META', 'ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'ACUM', 'PCT']
FIELD_WIDTHS = {'META': 10, 'ENE': 8, 'FEB': 8, 'MAR': 8, 'ABR': 8, 'MAY': 8, 'ACUM': 9, 'PCT': 8}

col_map = {}
cur_col = 2
vac_start = {}
vac_end = {}
for vk in VAC_KEYS:
    vac_start[vk] = cur_col
    for f in FIELDS:
        col_map[(vk, f)] = cur_col
        ws.column_dimensions[get_column_letter(cur_col)].width = FIELD_WIDTHS[f]
        cur_col += 1
    vac_end[vk] = cur_col - 1

TOTAL_COLS = cur_col - 1

# Institution header merged across rows 10-11
ws.merge_cells(start_row=HDR_ROW1, start_column=1,
               end_row=HDR_ROW2, end_column=1)
c = ws.cell(HDR_ROW1, 1, 'INSTITUCIÓN / USS')
sc(c, bold=True, bg='1F4E79', fg='FFFFFF', sz=10, wrap=True)

FIELD_LABELS = {
    'META': 'META\nMENS.', 'ENE': 'ENE', 'FEB': 'FEB',
    'MAR': 'MAR', 'ABR': 'ABR', 'MAY': 'MAY', 'ACUM': 'ACUM.', 'PCT': '%\nACUM'
}
FIELD_BG = {
    'META': 'FFF2CC', 'ENE': 'D9E2F3', 'FEB': 'D9E2F3',
    'MAR': 'D9E2F3', 'ABR': 'D9E2F3', 'MAY': 'D9E2F3', 'ACUM': 'C6EFCE', 'PCT': 'E2EFDA'
}

for vk in VAC_KEYS:
    sc_col = vac_start[vk]
    ec_col = vac_end[vk]
    ws.merge_cells(start_row=HDR_ROW1, start_column=sc_col,
                   end_row=HDR_ROW1, end_column=ec_col)
    c = ws.cell(HDR_ROW1, sc_col, VAC_LABELS[vk])
    sc(c, bold=True, bg=VAC_COLORS[vk], fg='FFFFFF', sz=10, wrap=True)
    for f in FIELDS:
        col = col_map[(vk, f)]
        c2 = ws.cell(HDR_ROW2, col, FIELD_LABELS[f])
        sc(c2, bold=True, bg=FIELD_BG[f], sz=8, wrap=True)

# ── DATA ROWS ─────────────────────────────────────────────────────────────────
LOC_ORDER = ['USAQUEN', 'CHAPINERO', 'ENGATIVA', 'SUBA', 'BARRIOS UNIDOS', 'TEUSAQUILLO']

def loc_sort_key(loc):
    loc_u = str(loc).upper()
    try:
        return LOC_ORDER.index(loc_u)
    except ValueError:
        return 99

inst_loc = inst_loc.copy()
inst_loc['LOC_SORT'] = inst_loc['LOCALIDAD_INST'].apply(loc_sort_key)
inst_loc_sorted = inst_loc.sort_values(['LOC_SORT', 'INSTITUCION']).reset_index(drop=True)

cur_row = DATA_START
alt = False

# Group by locality
for loc, grp in inst_loc_sorted.groupby('LOCALIDAD_INST', sort=False):
    # Locality header
    ws.row_dimensions[cur_row].height = 18
    ws.merge_cells(start_row=cur_row, start_column=1,
                   end_row=cur_row, end_column=TOTAL_COLS)
    c = ws.cell(cur_row, 1, f'  LOCALIDAD: {loc}')
    sc(c, bold=True, bg='404040', fg='FFFFFF', align='left', sz=10)
    cur_row += 1

    inst_rows = []
    for _, row_i in grp.iterrows():
        inst = row_i['INSTITUCION']
        ws.row_dimensions[cur_row].height = 15
        bg = 'EBF3FA' if alt else None

        c = ws.cell(cur_row, 1, inst.title())
        sc(c, bg=bg, align='left', sz=9)

        for vk in VAC_KEYS:
            meta_col = col_map[(vk, 'META')]
            acum_col = col_map[(vk, 'ACUM')]
            pct_col  = col_map[(vk, 'PCT')]
            meta_r   = meta_rows[vk]

            # META cell references the global meta
            c_meta = ws.cell(cur_row, meta_col)
            c_meta.value = f'=$B${meta_r}'
            c_meta.number_format = '#,##0'
            sc(c_meta, bg='FFF2CC' if not bg else 'FFF9E6', sz=9)

            # Monthly counts
            for mes, field in zip(MESES, ['ENE', 'FEB', 'MAR', 'ABR', 'MAY']):
                col = col_map[(vk, field)]
                val = data.get((inst, mes, vk), 0)
                c_v = ws.cell(cur_row, col, int(val))
                c_v.number_format = '#,##0'
                sc(c_v, bg=bg, sz=9)

            # ACUM = SUM(ENE:MAY)
            ene_cl = get_column_letter(col_map[(vk, 'ENE')])
            abr_cl = get_column_letter(col_map[(vk, 'MAY')])
            c_ac = ws.cell(cur_row, acum_col)
            c_ac.value = f'=SUM({ene_cl}{cur_row}:{abr_cl}{cur_row})'
            c_ac.number_format = '#,##0'
            sc(c_ac, bold=True, bg=bg, sz=9)

            # PCT = ACUM*100/(META*12)
            meta_cl = get_column_letter(meta_col)
            acum_cl = get_column_letter(acum_col)
            c_p = ws.cell(cur_row, pct_col)
            c_p.value = f'=IF({meta_cl}{cur_row}=0,"",{acum_cl}{cur_row}*100/({meta_cl}{cur_row}*12))'
            c_p.number_format = '0.0"%"'
            sc(c_p, bold=True, bg=bg, sz=9)

        inst_rows.append(cur_row)
        alt = not alt
        cur_row += 1

    # Subtotal locality
    ws.row_dimensions[cur_row].height = 18
    c = ws.cell(cur_row, 1, f'  SUBTOTAL {loc}')
    sc(c, bold=True, bg='D6DCE4', align='left', sz=9)

    if inst_rows:
        fr = inst_rows[0]
        lr = inst_rows[-1]
        for vk in VAC_KEYS:
            for field in ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'ACUM']:
                col = col_map[(vk, field)]
                cl  = get_column_letter(col)
                c_s = ws.cell(cur_row, col)
                c_s.value = f'=SUM({cl}{fr}:{cl}{lr})'
                c_s.number_format = '#,##0'
                sc(c_s, bold=True, bg='D6DCE4', sz=9)
            # META subtotal
            meta_col = col_map[(vk, 'META')]
            acum_col = col_map[(vk, 'ACUM')]
            meta_cl  = get_column_letter(meta_col)
            acum_cl  = get_column_letter(acum_col)
            c_s_meta = ws.cell(cur_row, meta_col)
            c_s_meta.value = f'=SUM({meta_cl}{fr}:{meta_cl}{lr})'
            c_s_meta.number_format = '#,##0'
            sc(c_s_meta, bold=True, bg='D6DCE4', sz=9)
            # PCT subtotal
            c_p = ws.cell(cur_row, col_map[(vk, 'PCT')])
            c_p.value = (f'=IF(SUM({meta_cl}{fr}:{meta_cl}{lr})=0,"",'
                         f'SUM({acum_cl}{fr}:{acum_cl}{lr})*100/'
                         f'(SUM({meta_cl}{fr}:{meta_cl}{lr})*12))')
            c_p.number_format = '0.0"%"'
            sc(c_p, bold=True, bg='D6DCE4', sz=9)
    cur_row += 1

# TOTAL GENERAL
ws.row_dimensions[cur_row].height = 22
c = ws.cell(cur_row, 1, '  TOTAL GENERAL CAPITAL SALUD')
sc(c, bold=True, bg='1F4E79', fg='FFFFFF', align='left', sz=11)
for vk in VAC_KEYS:
    for field in ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'ACUM']:
        col = col_map[(vk, field)]
        cl  = get_column_letter(col)
        c_t = ws.cell(cur_row, col)
        c_t.value = f'=SUM({cl}{DATA_START}:{cl}{cur_row - 1})'
        c_t.number_format = '#,##0'
        sc(c_t, bold=True, bg='1F4E79', fg='FFFFFF', sz=10)
    meta_col = col_map[(vk, 'META')]
    acum_col = col_map[(vk, 'ACUM')]
    meta_cl  = get_column_letter(meta_col)
    acum_cl  = get_column_letter(acum_col)
    c_t_meta = ws.cell(cur_row, meta_col)
    c_t_meta.value = f'=SUM({meta_cl}{DATA_START}:{meta_cl}{cur_row - 1})'
    c_t_meta.number_format = '#,##0'
    sc(c_t_meta, bold=True, bg='1F4E79', fg='FFFFFF', sz=10)
    c_p = ws.cell(cur_row, col_map[(vk, 'PCT')])
    c_p.value = (f'=IF(SUM({meta_cl}{DATA_START}:{meta_cl}{cur_row - 1})=0,"",'
                 f'SUM({acum_cl}{DATA_START}:{acum_cl}{cur_row - 1})*100/'
                 f'(SUM({meta_cl}{DATA_START}:{meta_cl}{cur_row - 1})*12))')
    c_p.number_format = '0.0"%"'
    sc(c_p, bold=True, bg='1F4E79', fg='FFFFFF', sz=10)

LAST_DATA_ROW = cur_row

# ── SEMAFORO (Conditional Formatting on PCT columns) ───────────────────────────
for vk in VAC_KEYS:
    pct_col = col_map[(vk, 'PCT')]
    pct_cl  = get_column_letter(pct_col)
    rng = f'{pct_cl}{DATA_START}:{pct_cl}{LAST_DATA_ROW}'

    ws.conditional_formatting.add(rng,
        CellIsRule(operator='greaterThanOrEqual', formula=['95'],
                   fill=PatternFill('solid', fgColor='00B050'),
                   font=Font(bold=True, color='FFFFFF', name='Arial', size=9)))
    ws.conditional_formatting.add(rng,
        CellIsRule(operator='between', formula=['90', '94.99'],
                   fill=PatternFill('solid', fgColor='FFFF00'),
                   font=Font(bold=True, color='7F6000', name='Arial', size=9)))
    ws.conditional_formatting.add(rng,
        CellIsRule(operator='lessThan', formula=['90'],
                   fill=PatternFill('solid', fgColor='FF0000'),
                   font=Font(bold=True, color='FFFFFF', name='Arial', size=9)))

ws.freeze_panes = f'B{DATA_START}'
ws.page_setup.orientation = 'landscape'
ws.page_setup.fitToPage = True
ws.page_setup.fitToWidth = 1

# ── HOJA 2: RESUMEN MENSUAL ───────────────────────────────────────────────────
ws2 = wb.create_sheet('RESUMEN MENSUAL')
ws2.merge_cells('A1:G1')
c = ws2['A1']
c.value = 'RESUMEN CAPITAL SALUD — Vacunados por mes y vacuna'
sc(c, bold=True, bg='1F4E79', fg='FFFFFF', sz=11, align='left')
ws2.row_dimensions[1].height = 22

hdrs2 = ['VACUNA', 'ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'TOTAL', '% AVANCE*']
for ci, h in enumerate(hdrs2, 1):
    c2 = ws2.cell(2, ci, h)
    sc(c2, bold=True, bg='2E75B6', fg='FFFFFF', sz=10)
ws2.row_dimensions[2].height = 20
ws2.column_dimensions['A'].width = 35
for cl in ['B', 'C', 'D', 'E', 'F', 'G', 'H']:
    ws2.column_dimensions[cl].width = 12

all_insts = inst_loc['INSTITUCION'].unique()

for ri, vk in enumerate(VAC_KEYS, 3):
    bg_r = 'EBF3FA' if ri % 2 == 0 else None
    ws2.row_dimensions[ri].height = 16
    c2 = ws2.cell(ri, 1, VAC_LABELS[vk])
    sc(c2, bg=bg_r, align='left', sz=9)

    for mi, mes in enumerate(MESES, 2):
        total_mes = sum(data.get((inst, mes, vk), 0) for inst in all_insts)
        c2 = ws2.cell(ri, mi, int(total_mes))
        c2.number_format = '#,##0'
        sc(c2, bg=bg_r, sz=9)

    c2 = ws2.cell(ri, 7)
    c2.value = f'=SUM(B{ri}:F{ri})'
    c2.number_format = '#,##0'
    sc(c2, bold=True, bg=bg_r, sz=9)

    meta_r = meta_rows[vk]
    c2 = ws2.cell(ri, 8)
    c2.value = f"=IF('PAI CAPITAL SALUD'!$B${meta_r}=0,\"\",G{ri}*100/('PAI CAPITAL SALUD'!$B${meta_r}*12))"
    c2.number_format = '0.0"%"'
    sc(c2, bold=True, bg=bg_r, sz=9)

# Semaforo resumen
for ri in range(3, 3 + len(VAC_KEYS)):
    rng = f'H{ri}:H{ri}'
    ws2.conditional_formatting.add(rng,
        CellIsRule(operator='greaterThanOrEqual', formula=['95'],
                   fill=PatternFill('solid', fgColor='00B050'),
                   font=Font(bold=True, color='FFFFFF', name='Arial', size=9)))
    ws2.conditional_formatting.add(rng,
        CellIsRule(operator='between', formula=['90', '94.99'],
                   fill=PatternFill('solid', fgColor='FFFF00'),
                   font=Font(bold=True, color='7F6000', name='Arial', size=9)))
    ws2.conditional_formatting.add(rng,
        CellIsRule(operator='lessThan', formula=['90'],
                   fill=PatternFill('solid', fgColor='FF0000'),
                   font=Font(bold=True, color='FFFFFF', name='Arial', size=9)))

note = ws2.cell(10, 1)
note.value = '* % avance = Total vacunados acumulados x 100 / (Meta mensual x 12). Actualiza automaticamente al editar metas en hoja "PAI CAPITAL SALUD"'
note.font = Font(name='Arial', size=8, italic=True, color='595959')

# ── SAVE ────────────────────────────────────────────────────────────────────────
out = r'C:\JJ\Históricos\202 HISTORICO\PAI_CAPITAL_SALUD_2026.xlsx'
wb.save(out)
print(f"\nGuardado: {out}")

import os
size_kb = os.path.getsize(out) / 1024
print(f"  Tamaño: {size_kb:.1f} KB")

# Summary
print("\n=== TOTALES CAPITAL SALUD (4 meses) ===")
for vk in VAC_KEYS:
    total = sum(data.get((inst, mes, vk), 0)
                for inst in all_insts
                for mes in MESES)
    print(f"  {VAC_LABELS[vk]}: {total:,}")

print("\n=== INSTITUCIONES POR LOCALIDAD ===")
for loc in inst_loc_sorted['LOCALIDAD_INST'].unique():
    insts = inst_loc_sorted[inst_loc_sorted['LOCALIDAD_INST'] == loc]['INSTITUCION'].tolist()
    print(f"\n  {loc} ({len(insts)} instituciones):")
    for i in insts:
        print(f"    - {i.title()}")
