import pandas as pd
import unicodedata
import re
import os

OUTPUT_DIR = r'C:\JJ\Históricos\202 HISTORICO'
OUTPUT_XLSX = os.path.join(OUTPUT_DIR, 'BASE_UNIFICADA_VACUNAS_2026.xlsx')
OUTPUT_CSV = os.path.join(OUTPUT_DIR, 'BASE_UNIFICADA_VACUNAS_2026.csv')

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
]

# Columns whose normalized name starts with or exactly matches these (non-vaccine)
DEMO_EXACT_OR_STARTSWITH = [
    'ANOS', 'MESES', 'DIAS',  # standalone age columns at cols 0-2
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
    # Check exact/startswith for standalone age-calc helper cols (Años, Meses, Días at top)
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
    # Remove leading/trailing quotes (some Febrero cols have "col name")
    n = n.strip('"').strip("'").strip()
    # Remove pandas .1, .2 etc suffix from duplicate column names
    n_clean = re.sub(r'\.\d+$', '', n).strip()
    # Remove newlines/extra spaces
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
        'INMUNOGLOBULINA ANTIRRABICA HOMOLOGA HUMANO ': 'INMUNOGLOBULINA ANTIRRABICA',
        'INMUNOGLOBINA ANTIHEPATITIS B (HUMANA)': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA HUMANO ': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBULINA ANTIHEPATITIS B HOMOLOGA HUMANO .1': 'INMUNOGLOBULINA ANTIHEPATITIS B',
        'INMUNOGLOBINA ANTITETANICA (HUMANA)': 'INMUNOGLOBULINA ANTITETANICA',
        'INMUNOGLOBULINA ANTITETANICA HOMOLOGA HUMANO': 'INMUNOGLOBULINA ANTITETANICA',
        'INMUNOGLOBULINA ANTITETANICA HOMOLOGA HUMANO ': 'INMUNOGLOBULINA ANTITETANICA',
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
        'ANTITOXINA DIFTERICA ORIGEN HETEROLOGA ANIMAL ': 'ANTITOXINA DIFTERICA',
        'HEPATITIS A, HEPATITIS B': 'HEPATITIS A + B',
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


def find_col(df_cols, col_norms, keywords):
    for kw in keywords:
        kw_norm = re.sub(r'\s+', ' ', strip_accents(kw.upper()))
        for orig in df_cols:
            if kw_norm in col_norms[orig]:
                return orig
    return None


def process_wide(path, sheet, skiprows, mes):
    print(f'\nLeyendo {mes}...')
    df = pd.read_excel(path, sheet_name=sheet, skiprows=skiprows, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    print(f'  Filas originales: {len(df)}, Columnas: {len(df.columns)}')

    col_norms = {c: re.sub(r'\s+', ' ', strip_accents(
        str(c).strip().replace('\n', ' ').replace('\xa0', ' ').upper()
    )) for c in df.columns}

    demo_cols = [c for c in df.columns if is_demo(c)]
    vac_cols = [c for c in df.columns if not is_demo(c)]
    print(f'  Demo cols: {len(demo_cols)}, Vaccine cols: {len(vac_cols)}')

    def fc(keywords):
        return find_col(df.columns.tolist(), col_norms, keywords)

    # LOCALIDAD_INST = first LOCALIDAD col (no suffix)
    # LOCALIDAD_PACIENTE = LOCALIDAD.1 col
    loc_inst_col = None
    loc_pat_col = None
    for c in df.columns:
        nc = col_norms[c]
        if nc == 'LOCALIDAD' and loc_inst_col is None:
            loc_inst_col = c
        if 'LOCALIDAD.1' in nc or nc == 'LOCALIDAD .1':
            loc_pat_col = c

    # FECHA_VACUNA: prefer col named exactly 'FECHA', fallback to 'FECHA REAL'
    fecha_col = None
    for c in df.columns:
        nc = col_norms[c]
        if nc == 'FECHA':
            fecha_col = c
            break
    if not fecha_col:
        for c in df.columns:
            nc = col_norms[c]
            if nc == 'FECHA REAL':
                fecha_col = c
                break

    # EDAD_AÑOS: look for 'EDAD A' but prefer the one that is a standalone col not row 0/1/2
    edad_anos_col = None
    for c in df.columns:
        nc = col_norms[c]
        if 'EDAD A' in nc:
            edad_anos_col = c
            break

    # Columna NombreCampaña: buscar col exacta "CAMPAÑA" (sin "LOCALIDAD")
    campana_col = None
    for c in df.columns:
        nc = col_norms[c]
        if nc == 'CAMPANA' or nc == 'CAMPANA ':
            campana_col = c
            break
    # Fallback: primera col que contenga CAMPANA pero NO LOCALIDAD
    if not campana_col:
        for c in df.columns:
            nc = col_norms[c]
            if 'CAMPANA' in nc and 'LOCALIDAD' not in nc:
                campana_col = c
                break
    print(f'  Columna NombreCampaña wide: {campana_col}')

    col_map = {
        'INSTITUCIÓN': fc(['INSTITUCI']),
        'LOCALIDAD_INST': loc_inst_col,
        'ASEGURADORA': fc(['ASEGURADOR']),
        'REGIMEN': fc(['REGIMEN']),
        'TIPO_IDENT': fc(['TIPO IDENT']),
        'IDENTIFICACION': fc(['NUMERO IDENTIFICACI', 'NÚMERO IDENTIFICACI']),
        'NOMBRES_APELLIDOS': fc(['NOMBRES Y APELLIDOS']),
        'FECHA_NAC': fc(['FECHA DE NACIMIENTO', 'FECHA NAC']),
        'GENERO': fc(['GENERO', 'GÉNERO']),
        'EDAD_AÑOS': edad_anos_col,
        'EDAD_MESES': fc(['EDAD MESES', 'EDAD MES']),
        'EDAD_DIAS': fc(['EDAD DIAS', 'EDAD DÍAS']),
        'LOCALIDAD_PACIENTE': loc_pat_col,
        'GRUPO_POBLACIONAL': fc(['GRUPO POBL']),
        'FECHA_VACUNA': fecha_col,
        'NombreCampaña': campana_col,
    }

    # Deduplicate column names by making them unique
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
    # Update vac_cols to drop any __DUP versions (they are duplicates of already-tracked cols)
    vac_cols = [c for c in new_cols if not is_demo(c) and '__DUP' not in c]

    # Build output rows using vectorized approach
    # First build demo dataframe
    demo_df = pd.DataFrame(index=df.index)
    for std_col, src_col in col_map.items():
        if src_col and src_col in df.columns:
            val = df[src_col]
            # Handle case where src_col still returns DataFrame (shouldn't happen after dedup)
            if isinstance(val, pd.DataFrame):
                val = val.iloc[:, 0]
            demo_df[std_col] = val.values
        else:
            demo_df[std_col] = None

    # Melt vaccine cols
    all_rows = []
    for vc in vac_cols:
        col_data = df[vc]
        if isinstance(col_data, pd.DataFrame):
            col_data = col_data.iloc[:, 0]
        str_data = col_data.astype(str)
        mask = col_data.notna() & str_data.str.strip().ne('') & str_data.str.strip().ne('0') & str_data.str.strip().ne('nan') & str_data.str.strip().ne('None')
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
        print(f'  ADVERTENCIA: Sin filas de vacunas para {mes}')
        return pd.DataFrame(columns=SCHEMA)

    result = pd.concat(all_rows, ignore_index=True)
    result.insert(0, 'MES', mes)
    # Ensure correct column order
    for col in SCHEMA:
        if col not in result.columns:
            result[col] = None
    result = result[SCHEMA]
    print(f'  Filas resultado {mes}: {len(result)}')
    return result


def process_marzo(path, sheet):
    print('\nLeyendo MARZO...')
    df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    print(f'  Filas originales: {len(df)}')

    def safe_join(*col_names):
        parts = []
        for cn in col_names:
            if cn in df.columns:
                parts.append(df[cn].fillna(''))
            else:
                parts.append(pd.Series([''] * len(df)))
        combined = parts[0]
        for p in parts[1:]:
            combined = combined + ' ' + p
        return combined.str.strip().str.replace(r'\s+', ' ', regex=True)

    def loc_from_ips(ips_series):
        keywords = {
            'USAQUEN': 'USAQUEN',
            'CHAPINERO': 'CHAPINERO',
            'ENGATIVA': 'ENGATIVA',
            'SUBA': 'SUBA',
            'BARRIOS UNIDOS': 'BARRIOS UNIDOS',
            'TEUSAQUILLO': 'TEUSAQUILLO',
        }
        def derive(val):
            v = strip_accents(str(val).upper())
            for kw, name in keywords.items():
                if kw in v:
                    return name
            return None
        return ips_series.apply(derive)

    def gcol(col_name):
        return df[col_name].values if col_name in df.columns else [None] * len(df)

    # Detectar columna NombreCampaña en Marzo (puede llamarse NombreCampaña o NombreCampana)
    campana_mar_col = None
    for c in df.columns:
        nc = re.sub(r'\s+', ' ', unicodedata.normalize('NFD', str(c)).encode('ascii', 'ignore').decode('ascii').upper().strip())
        if nc == 'NOMBRECAMPANA' or nc == 'NOMBRE CAMPANA':
            campana_mar_col = c
            break
    if not campana_mar_col:
        for c in df.columns:
            if 'CAMPANA' in re.sub(r'\s+', '', unicodedata.normalize('NFD', str(c)).encode('ascii', 'ignore').decode('ascii').upper()) and 'LOCALIDAD' not in str(c).upper():
                campana_mar_col = c
                break
    print(f'  Columna NombreCampaña Marzo: {campana_mar_col}')

    result = pd.DataFrame({
        'MES': ['MARZO'] * len(df),
        'FECHA_VACUNA': gcol('vac_FechaVacuna'),
        'INSTITUCIÓN': gcol('IpsVacunadora'),
        'LOCALIDAD_INST': loc_from_ips(df['IpsVacunadora']).values if 'IpsVacunadora' in df.columns else [None] * len(df),
        'ASEGURADORA': gcol('Asegurador'),
        'REGIMEN': gcol('Regimen'),
        'TIPO_IDENT': gcol('TipoIdentificacionVacunado'),
        'IDENTIFICACION': gcol('IdentificacionVacunado'),
        'NOMBRES_APELLIDOS': safe_join('per_Nombre1', 'per_Nombre2', 'per_Apellido1', 'per_Apellido2').values,
        'FECHA_NAC': gcol('per_FechaNac'),
        'GENERO': gcol('IdSexo'),
        'EDAD_AÑOS': gcol('vac_EdadVacunaAnios'),
        'EDAD_MESES': gcol('vac_EdadVacunaMeses'),
        'EDAD_DIAS': gcol('vac_EdadVacunaDias'),
        'LOCALIDAD_PACIENTE': gcol('Localidad'),
        'GRUPO_POBLACIONAL': gcol('GrupoPoblacional'),
        'NombreCampaña': gcol(campana_mar_col) if campana_mar_col else [None] * len(df),
        'VACUNA': df['Vacuna'].apply(normalize_vaccine_name).values if 'Vacuna' in df.columns else [None] * len(df),
        'DOSIS': gcol('dos_Nombre'),
        'LOTE': gcol('vac_Lote'),
    })

    result = result[SCHEMA]
    print(f'  Filas resultado MARZO: {len(result)}')
    return result


def main():
    dfs = []

    dfs.append(process_wide(
        r'C:\MENSUAL SUBRED\Cuadros Pai\Diraio Localidad SubredNorte Enero 2026 25022026 (2).xlsx',
        'DIARIO LOCALIDAD', 1, 'ENERO'
    ))

    dfs.append(process_wide(
        r'C:\MENSUAL SUBRED\Cuadros Pai\CONSOLIDADO DIARIOS SUB RED NORTE FEB 2026 13032026.xlsx',
        'diario loc', 1, 'FEBRERO'
    ))

    dfs.append(process_marzo(
        r'C:\MENSUAL SUBRED\Cuadros Pai\2026_04_08_Vacunados_mens_Mar_2026_SUBRED_NORTE xxxx.xlsx',
        'Hoja2'
    ))

    dfs.append(process_wide(
        r'C:\MENSUAL SUBRED\Cuadros Pai\CONSOLIDADO_DIARIO_LOCALIDAD_SUBRED_NORTE_ABRIL_26 (1).xlsx',
        'Hoja1', 0, 'ABRIL'
    ))

    print('\nUnificando...')
    base = pd.concat(dfs, ignore_index=True)
    total = len(base)
    print(f'\n=== TOTALES ===')
    for mes in ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL']:
        n = (base['MES'] == mes).sum()
        print(f'  {mes}: {n:,} filas')
    print(f'  TOTAL: {total:,} filas')

    resumen_mes = base.groupby('MES').size().reset_index(name='REGISTROS')
    resumen_vac = base.groupby('VACUNA').size().reset_index(name='REGISTROS').sort_values('REGISTROS', ascending=False)

    if total > 800000:
        print(f'\nTotal {total:,} > 800,000: Guardando como CSV...')
        base.to_csv(OUTPUT_CSV, index=False, encoding='utf-8-sig')
        print(f'CSV guardado: {OUTPUT_CSV}')
        with pd.ExcelWriter(OUTPUT_XLSX, engine='openpyxl') as writer:
            resumen_mes.to_excel(writer, sheet_name='RESUMEN', index=False)
            resumen_vac.to_excel(writer, sheet_name='RESUMEN VACUNA', index=False)
        print(f'Resumen XLSX guardado: {OUTPUT_XLSX}')
    else:
        print(f'\nGuardando como XLSX ({total:,} filas)...')
        with pd.ExcelWriter(OUTPUT_XLSX, engine='openpyxl') as writer:
            base.to_excel(writer, sheet_name='BASE UNIFICADA', index=False)
            resumen_mes.to_excel(writer, sheet_name='RESUMEN', index=False)
            resumen_vac.to_excel(writer, sheet_name='RESUMEN VACUNA', index=False)
        print(f'XLSX guardado: {OUTPUT_XLSX}')

    print('\nProceso completado.')


if __name__ == '__main__':
    main()
