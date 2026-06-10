# -*- coding: utf-8 -*-
"""
Script para agregar datos de Mayo 2026 (23-31 mayo) a la base unificada.
Fuente: DIARIO LOCALIDAD SUBRED NORTE 23 MAYO A 31 MAYO.xlsb
"""
import pandas as pd
import pyxlsb
import unicodedata
import re
import os
import sys

BASE_DIR = r'C:\JJ\Históricos\202 HISTORICO'
OUTPUT_XLSX = os.path.join(BASE_DIR, 'BASE_UNIFICADA_VACUNAS_2026.xlsx')
OUTPUT_CSV = os.path.join(BASE_DIR, 'BASE_UNIFICADA_VACUNAS_2026.csv')
XLSB_PATH = r'C:\MENSUAL SUBRED\Cuadros Pai\DIARIO LOCALIDAD SUBRED NORTE 23 MAYO A 31 MAYO.xlsb'

SCHEMA = [
    'MES', 'FECHA_VACUNA', 'INSTITUCIÓN', 'LOCALIDAD_INST', 'ASEGURADORA', 'REGIMEN',
    'TIPO_IDENT', 'IDENTIFICACION', 'NOMBRES_APELLIDOS', 'FECHA_NAC', 'GENERO',
    'EDAD_AÑOS', 'EDAD_MESES', 'EDAD_DIAS', 'LOCALIDAD_PACIENTE', 'GRUPO_POBLACIONAL',
    'NombreCampaña', 'VACUNA', 'DOSIS', 'LOTE'
]

DEMO_KEYWORDS = [
    'INSTITUCI', 'LOCALIDAD', 'REGIMEN', 'ASEGURADOR', 'TIPO IDENT',
    'NUMERO IDENT', 'NÚMERO IDENT', 'NUMERO IDENTIFICACI', 'NOMBRES', 'APELLIDOS',
    'FECHA', 'GENERO', 'GÉNERO',
    'EDAD', 'DIRECCION', 'BARRIO', 'UPZ', 'TELEFONO',
    'CORREO', 'GRUPO POBL', 'GRUPO RIESG', 'CAMPANA', 'FUNCIONARIO', 'NRO FRASCO',
    'UNNAMED', 'PAIS', 'MUNICIPIO', 'DEPARTAMENTO', 'PESO', 'HORA', 'FACTOR RH',
    'CERTIFICADO', 'CULTURA', 'NOMBRE DE LA', 'NUMERO DE HIJO', 'CONDICION',
    'RESPONSABLE', 'VACUNADOR', 'GESTACIONAL', 'SUBTIPO', 'SUBGRUPO',
    'CAUSA NO', 'GRUPO DE RIESGO',
    'COLUMNA',  # Skip Columna1, Columna2, etc.
    'NUMERO FRASCO', 'NRO FRASCO', 'DESCRIPCION VARIABLE',
]

DEMO_EXACT_OR_STARTSWITH = [
    'ANOS', 'MESES', 'DIAS',
]


def strip_accents(s):
    return ''.join(
        c for c in unicodedata.normalize('NFD', str(s))
        if unicodedata.category(c) != 'Mn'
    )


def norm_col(name):
    n = str(name).strip().replace('\n', ' ').replace('\r', ' ').replace('\xa0', ' ')
    n = re.sub(r'\s+', ' ', n)
    return strip_accents(n).upper()


def is_demo(col_name):
    nc = norm_col(col_name)
    nc_stripped = re.sub(r'[\s\.]', '', nc)
    for kw in DEMO_EXACT_OR_STARTSWITH:
        if nc_stripped == kw or nc.rstrip(' .') == kw:
            return True
    for kw in DEMO_KEYWORDS:
        kw_n = strip_accents(kw.upper())
        if kw_n in nc:
            return True
    return False


def normalize_vaccine_name(name):
    n = str(name).strip()
    n = n.strip('"').strip("'").strip()
    n_clean = re.sub(r'\.\d+$', '', n).strip()
    n_clean = re.sub(r'[\n\r]+', ' ', n_clean)
    n_clean = re.sub(r'\s+', ' ', n_clean).strip()
    nu = strip_accents(n_clean.upper())
    nu = re.sub(r'\s+', ' ', nu).strip()

    mapping = {
        'PENTAVALENTE (DPT,HIB,HB)': 'PENTAVALENTE',
        'PENTA (DPT, HB, HIB)': 'PENTAVALENTE',
        'PENTAVALENTE (DPAT,HIB,VPI)': 'PENTAVALENTE ACELULAR',
        'TRIPLE VIRAL (NO POS)': 'TRIPLE VIRAL',
        'VARICELA (NO POS)': 'VARICELA',
        'HEPATITIS A (NO POS)': 'HEPATITIS A',
        'HEPATITIS B (NO POS)': 'HEPATITIS B',
        'HEPATITIS B SEGUNDO ESQUEMA (NO POS)': 'HEPATITIS B 2DO ESQUEMA',
        'HEPATITIS B SEGUNDO ESQUEMA': 'HEPATITIS B 2DO ESQUEMA',
        'VPH BIVALENTE (NO POS)': 'VPH BIVALENTE',
        'VPH TETRAVALENTE (NO POS)': 'VPH TETRAVALENTE',
        'VPH NONA VALENTE (NO POS)': 'VPH NONA VALENTE',
        'DPT ACELULAR HB HIB VIP POS': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR HB HI B VIP POS': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR (HB, HIB, VIP)': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR, HB, HIB, VIP': 'DPT ACELULAR (HB,HIB,VIP)',
        'DPT ACELULAR, HIB, VIP': 'DPT ACELULAR (HIB,VIP)',
        'DPT ACELULAR, VIP': 'DPT ACELULAR (VIP)',
        'DPT ACELULAR PEDIATRICO': 'DPT ACELULAR PEDIATRICO',
        'DPT ACELULAR PEDIATRICA': 'DPT ACELULAR PEDIATRICO',
        'NEUMO 23 POLISACARIDO': 'NEUMOCOCO POLISACARIDO',
        'NEUM0 23 POLISACARIDO': 'NEUMOCOCO POLISACARIDO',
        'NEUMO POLISACARIDO': 'NEUMOCOCO POLISACARIDO',
        'NEUMOCOCO ADULTOS': 'NEUMOCOCO POLISACARIDO',
        'NEUMOCOCO CONJUGADA NINOS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO NINOS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO CONJUGADO POS': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO CONJUGADO NO POS': 'NEUMOCOCO CONJUGADO',
        'NEUMO CONJUGADO': 'NEUMOCOCO CONJUGADO',
        'NEUMOCOCO': 'NEUMOCOCO CONJUGADO',
        'ANTIAMARILICA': 'FIEBRE AMARILLA',
        'FIEBRE AMARILLA': 'FIEBRE AMARILLA',
        'ANTIRRABICA HUMANA': 'ANTIRRABICA HUMANA',
        'ANTIRRABICA PROFILACTICA': 'ANTIRRABICA PROFILACTICA',
        'ANTI-RABICA': 'ANTIRRABICA HUMANA',
        'INMUNGLOBINA ANTIRRABICA (HUMANO)': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBULINA ANTIRRABICA HOMOLOGA': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBULINA ANTIRRABICA HETEROLOGA': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBULINA ANTIRRABICA HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBINA ANTIHEPATITIS B (HUMANA)': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBINA ANTITETANICA (HUMANA)': 'INMUNOGLOBULINA ANTITETANICA',
        'INMUNOGLOBULINA ANTITETANICA HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTITETANICA',
        'TOXOIDE TETANICO Y DIFTERICO (TD) ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETANICO DIFTERICO ADULTOS': 'TD ADULTOS',
        'TOXOIDE TETANICO Y DIFTERICO (TD) PEDIATRICO': 'TD PEDIATRICO',
        'TOXOIDE TETANICO': 'TOXOIDE TETANICO',
        'TD PEDIATRICO': 'TD PEDIATRICO',
        'MENINGOCOCO CONJUGADO NINOS': 'MENINGOCOCO CONJUGADO',
        'MENINGOCOCO GRUPO B NO POS': 'MENINGOCOCO GRUPO B',
        'COVID 19 POS': 'COVID-19',
        'COVID-19': 'COVID-19',
        'HERPES ZOSTER': 'HERPES ZOSTER',
        'HEXAVALENTE (DPAT,HIB,HB,VPI)': 'HEXAVALENTE',
        'TETRAVALENTE (DPAT,VPI)': 'TETRAVALENTE',
        'POLIO INACTIVADO (VIPF-ID)': 'POLIO (VPI)',
        'POLIO INYECTABLE (VIP)': 'POLIO (VPI)',
        'VARICELA + TRIPLE VIRAL': 'VARICELA + TRIPLE VIRAL',
        'SARAMPON Y RUBEOLA': 'SARAMPION Y RUBEOLA',
        'SARAMPION Y RUBEOLA': 'SARAMPION Y RUBEOLA',
        'DENGUE NO POS': 'DENGUE',
        'ANTICUERPO MONOCLONAL NIRSEVIMAB': 'NIRSEVIMAB',
        'ROTAVIRUS (NO POS)': 'ROTAVIRUS',
        'ANTITOXINA DIFTERICA (ANIMAL)': 'ANTITOXINA DIFTERICA',
        'ANTITOXINA DIFTERICA ORIGEN HETEROLOGA ANIMAL': 'ANTITOXINA DIFTERICA',
        'HEPATITIS A, HEPATITIS B': 'HEPATITIS A + B',
        'MENINGOCOCO CONJUGADO NINOS': 'MENINGOCOCO CONJUGADO',
        'MENINGOCOCO POLISACARIDO': 'MENINGOCOCO POLISACARIDO',
    }
    return mapping.get(nu, n_clean.upper().strip())


def parse_dosis_lote(val):
    s = str(val).strip()
    m_dosis = re.match(r'^(.*?)\s*\(', s)
    dosis = m_dosis.group(1).strip() if m_dosis else s
    m_lote = re.search(r'Lote:\s*([^\s\-\(][^\-\)]*?)(?:\s+-|\s*[\)\s]*$)', s)
    if not m_lote:
        m_lote = re.search(r'Lote:\s*(\S+)', s)
    lote = m_lote.group(1).strip().rstrip(')').strip() if m_lote else ''
    return dosis, lote


def read_xlsb_as_dataframe(xlsb_path, sheet_name=1):
    """Read xlsb file and return DataFrame with proper headers."""
    print(f"Leyendo archivo .xlsb: {xlsb_path}")
    with pyxlsb.open_workbook(xlsb_path) as wb:
        print(f"  Hojas disponibles: {wb.sheets}")
        with wb.get_sheet(sheet_name) as sheet:
            rows = []
            for row in sheet.rows():
                rows.append([item.v for item in row])

    print(f"  Total filas raw leidas: {len(rows)}")

    # The structure: rows[0-1] are merge/group headers, rows[2] is the actual column header
    # rows[3:] are data rows
    header_row = rows[2]
    data_rows = rows[3:]

    # Clean header - replace None with empty string for now
    header = [str(h) if h is not None else '' for h in header_row]

    # Build DataFrame
    df = pd.DataFrame(data_rows, columns=header)

    # Remove rows where INSTITUCIÓN column is empty (first non-empty col)
    inst_col = header[0]  # Should be 'INSTITUCIÓN'
    df = df[df[inst_col].notna() & (df[inst_col].astype(str).str.strip() != '') &
            (df[inst_col].astype(str).str.strip() != 'None')]

    print(f"  Filas de datos validas: {len(df)}")
    return df


def process_mayo_xlsb(xlsb_path):
    """Process the Mayo .xlsb file using the same wide-format logic."""
    print('\n=== PROCESANDO MAYO 2026 (23-31 mayo) ===')

    df = read_xlsb_as_dataframe(xlsb_path, sheet_name=1)

    # Normalize column names for processing
    print(f"  Total columnas: {len(df.columns)}")

    # Build col_norms mapping
    col_norms = {c: re.sub(r'\s+', ' ', strip_accents(
        str(c).strip().replace('\n', ' ').replace('\xa0', ' ').upper()
    )) for c in df.columns}

    # Identify demo vs vaccine columns
    demo_cols = [c for c in df.columns if is_demo(c)]
    vac_cols_raw = [c for c in df.columns if not is_demo(c)]

    # Filter out empty-name columns
    vac_cols = [c for c in vac_cols_raw if c.strip() not in ('', 'None', 'nan')]

    print(f"  Demo cols: {len(demo_cols)}, Vaccine cols: {len(vac_cols)}")
    print(f"  Primeras vacunas: {vac_cols[:10]}")

    # Debug: show some demo cols
    print(f"  Primeros demo cols: {demo_cols[:15]}")

    def find_col(keywords):
        for kw in keywords:
            kw_n = re.sub(r'\s+', ' ', strip_accents(kw.upper()))
            for orig in df.columns:
                if kw_n in col_norms[orig]:
                    return orig
        return None

    # Find LOCALIDAD_INST (first LOCALIDAD col) and LOCALIDAD_PACIENTE (second)
    loc_inst_col = None
    loc_pat_col = None
    for c in df.columns:
        nc = col_norms[c]
        if nc == 'LOCALIDAD' and loc_inst_col is None:
            loc_inst_col = c
        elif nc == 'LOCALIDAD' and loc_inst_col is not None and loc_pat_col is None:
            loc_pat_col = c
        if 'LOCALIDAD.1' in nc or nc == 'LOCALIDAD .1':
            loc_pat_col = c

    # Also check column index 36 which seems to be LOCALIDAD8 (patient localidad)
    # From the sample data, col 36 is 'LOCALIDAD8'
    if loc_pat_col is None:
        for c in df.columns:
            nc = col_norms[c]
            if 'LOCALIDAD' in nc and nc != 'LOCALIDAD' and loc_inst_col is not None:
                loc_pat_col = c
                break

    print(f"  LOCALIDAD_INST col: {loc_inst_col}")
    print(f"  LOCALIDAD_PACIENTE col: {loc_pat_col}")

    # Find FECHA col
    fecha_col = None
    for c in df.columns:
        nc = col_norms[c]
        if nc == 'FECHA':
            fecha_col = c
            break

    # Find EDAD_AÑOS
    edad_anos_col = None
    for c in df.columns:
        nc = col_norms[c]
        if 'EDAD A' in nc:
            edad_anos_col = c
            break

    # Find CAMPAÑA col
    campana_col = None
    for c in df.columns:
        nc = col_norms[c]
        if nc in ('CAMPANA', 'CAMPANA '):
            campana_col = c
            break
    if not campana_col:
        for c in df.columns:
            nc = col_norms[c]
            if 'CAMPANA' in nc and 'LOCALIDAD' not in nc:
                campana_col = c
                break
    print(f"  NombreCampaña col: {campana_col}")
    print(f"  FECHA col: {fecha_col}")
    print(f"  EDAD_AÑOS col: {edad_anos_col}")

    # Map to standard columns
    col_map = {
        'INSTITUCIÓN': find_col(['INSTITUCI']),
        'LOCALIDAD_INST': loc_inst_col,
        'ASEGURADORA': find_col(['ASEGURADOR']),
        'REGIMEN': find_col(['REGIMEN']),
        'TIPO_IDENT': find_col(['TIPO IDENT']),
        'IDENTIFICACION': find_col(['NUMERO IDENTIFICACI', 'NÚMERO IDENTIFICACI']),
        'NOMBRES_APELLIDOS': find_col(['NOMBRES Y APELLIDOS']),
        'FECHA_NAC': find_col(['FECHA DE NACIMIENTO', 'FECHA NAC']),
        'GENERO': find_col(['GENERO', 'GÉNERO']),
        'EDAD_AÑOS': edad_anos_col,
        'EDAD_MESES': find_col(['EDAD MESES', 'EDAD MES']),
        'EDAD_DIAS': find_col(['EDAD DIAS', 'EDAD DÍAS']),
        'LOCALIDAD_PACIENTE': loc_pat_col,
        'GRUPO_POBLACIONAL': find_col(['GRUPO POBL']),
        'FECHA_VACUNA': fecha_col,
        'NombreCampaña': campana_col,
    }

    print("\n  Mapeo de columnas:")
    for k, v in col_map.items():
        print(f"    {k} -> {v}")

    # Convert all to string
    df = df.astype(str)

    # Deduplicate column names
    seen = {}
    new_cols = []
    for c in df.columns:
        if c in seen:
            seen[c] += 1
            new_cols.append(f'{c}__DUP{seen[c]}')
        else:
            seen[c] = 0
            new_cols.append(c)
    df.columns = new_cols

    # Update vac_cols to remove DUPs
    vac_cols = [c for c in new_cols if not is_demo(c) and '__DUP' not in c and
                c.strip() not in ('', 'None', 'nan')]

    print(f"\n  Columnas de vacunas a procesar: {len(vac_cols)}")
    print(f"  Vacunas: {vac_cols}")

    # Build demo dataframe
    demo_df = pd.DataFrame(index=df.index)
    for std_col, src_col in col_map.items():
        if src_col and src_col in df.columns:
            demo_df[std_col] = df[src_col].values
        else:
            demo_df[std_col] = None

    # Melt vaccine columns
    all_rows = []
    for vc in vac_cols:
        col_data = df[vc]
        str_data = col_data.astype(str)
        mask = (col_data.notna() &
                str_data.str.strip().ne('') &
                str_data.str.strip().ne('0') &
                str_data.str.strip().ne('nan') &
                str_data.str.strip().ne('None'))
        sub = demo_df[mask].copy()
        if sub.empty:
            continue
        vals = col_data[mask].values
        dosis_lote = [parse_dosis_lote(v) for v in vals]
        sub['VACUNA'] = normalize_vaccine_name(vc)
        sub['DOSIS'] = [d for d, l in dosis_lote]
        sub['LOTE'] = [l for d, l in dosis_lote]
        all_rows.append(sub)

    if not all_rows:
        print("  ADVERTENCIA: Sin filas de vacunas!")
        return pd.DataFrame(columns=SCHEMA)

    result = pd.concat(all_rows, ignore_index=True)
    result.insert(0, 'MES', 'MAYO')

    for col in SCHEMA:
        if col not in result.columns:
            result[col] = None
    result = result[SCHEMA]

    print(f"\n  === Filas procesadas MAYO: {len(result):,} ===")
    print(f"  Vacunas encontradas: {result['VACUNA'].value_counts().to_dict()}")
    return result


def main():
    print("=" * 60)
    print("AGREGANDO MAYO 2026 A BASE UNIFICADA")
    print("NOTA: Solo cubre 23-31 de mayo (9 días, no mes completo)")
    print("=" * 60)

    # Step 1: Process Mayo xlsb
    df_mayo = process_mayo_xlsb(XLSB_PATH)
    print(f"\nFilas de Mayo procesadas: {len(df_mayo):,}")

    if len(df_mayo) == 0:
        print("ERROR: No se procesaron filas de Mayo. Abortando.")
        sys.exit(1)

    # Step 2: Read existing base
    # The XLSX was zeroed out by a previous failed write (disk full).
    # Read from CSV instead which is the reliable source.
    xlsx_size = os.path.getsize(OUTPUT_XLSX) if os.path.exists(OUTPUT_XLSX) else 0
    if xlsx_size < 1000:
        print(f"\nADVERTENCIA: {OUTPUT_XLSX} parece corrupto ({xlsx_size} bytes). Leyendo desde CSV.")
        df_base = pd.read_csv(OUTPUT_CSV, dtype=str, encoding='utf-8-sig')
        print(f"Leido desde CSV: {len(df_base):,} filas")
    else:
        print(f"\nLeyendo base existente: {OUTPUT_XLSX}")
        df_base = pd.read_excel(OUTPUT_XLSX, sheet_name='BASE UNIFICADA', dtype=str)
        print(f"Filas actuales en base: {len(df_base):,}")
    print(f"Meses actuales: {df_base['MES'].value_counts().to_dict()}")

    # Step 3: Remove MAYO if already exists
    if 'MAYO' in df_base['MES'].str.upper().values:
        n_mayo_old = (df_base['MES'].str.upper() == 'MAYO').sum()
        print(f"\nADVERTENCIA: Ya hay {n_mayo_old:,} filas de MAYO. Eliminando antes de agregar.")
        df_base = df_base[df_base['MES'].str.upper() != 'MAYO']
        print(f"Filas después de eliminar MAYO anterior: {len(df_base):,}")

    # Step 4: Concatenate
    df_final = pd.concat([df_base, df_mayo], ignore_index=True)
    print(f"\nTotal filas en base final: {len(df_final):,}")
    print(f"Distribución por mes:")
    for mes, count in df_final['MES'].value_counts().items():
        print(f"  {mes}: {count:,}")

    # Step 5: Save CSV first (lightweight, fits on disk)
    print(f"\nGuardando CSV actualizado: {OUTPUT_CSV}")
    df_final.to_csv(OUTPUT_CSV, index=False, encoding='utf-8-sig')
    print(f"CSV guardado OK.")

    # Step 6: Save Excel — only summary sheets (full data is too large for available disk)
    # The full BASE UNIFICADA sheet would exceed available disk space.
    # Saving summary + RESUMEN sheets only; use CSV as the data source.
    print(f"\nGuardando Excel con hojas de RESUMEN (sin datos completos por espacio en disco): {OUTPUT_XLSX}")
    resumen_mes = df_final.groupby('MES').size().reset_index(name='REGISTROS')
    resumen_vac = df_final.groupby('VACUNA').size().reset_index(name='REGISTROS').sort_values('REGISTROS', ascending=False)

    with pd.ExcelWriter(OUTPUT_XLSX, engine='openpyxl') as writer:
        resumen_mes.to_excel(writer, sheet_name='RESUMEN', index=False)
        resumen_vac.to_excel(writer, sheet_name='RESUMEN VACUNA', index=False)
    print(f"Excel RESUMEN guardado OK.")
    print(f"NOTA: La hoja 'BASE UNIFICADA' NO se incluye en el Excel por espacio insuficiente en disco.")
    print(f"      Los datos completos están en el CSV: {OUTPUT_CSV}")

    print("\n" + "=" * 60)
    print("RESUMEN FINAL")
    print("=" * 60)
    print(f"  Archivo fuente: {os.path.basename(XLSB_PATH)}")
    print(f"  Periodo cubierto: 23-31 de Mayo 2026 (9 dias - NO mes completo)")
    print(f"  Filas de Mayo agregadas: {len(df_mayo):,}")
    print(f"  Total filas base unificada: {len(df_final):,}")
    print("=" * 60)


if __name__ == '__main__':
    main()
