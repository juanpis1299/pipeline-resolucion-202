import pandas as pd
import numpy as np
import warnings
warnings.filterwarnings('ignore')

BASE = "C:/JJ/Históricos/202 HISTORICO"
OUTPUT = f"{BASE}/PowerBI_202_Historico.xlsx"

INVALID_DATES = {'1800-01-01', '1845-01-01'}

def is_valid_date(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return False
    s = str(val)[:10]
    return s not in INVALID_DATES and s not in ('NaT', 'nan', 'None') and len(s) >= 8

def date_or_none(val):
    if is_valid_date(val):
        return str(val)[:10]
    return None

def period_from_processing(ts):
    if pd.isna(ts):
        return None
    dt = pd.Timestamp(ts)
    first_of_month = dt.replace(day=1)
    last_of_prev = first_of_month - pd.Timedelta(days=1)
    return last_of_prev.strftime('%Y-%m-%d')

def process_coosalud():
    df = pd.read_excel(f"{BASE}/COOSALUD/202 COOSALUD HISTORICO.xlsx", sheet_name="Archivo", header=0)
    data_rows = []
    period_list = []
    current_period = None
    for _, row in df.iterrows():
        tipo = row.iloc[0]
        if tipo == 1:
            raw = row.iloc[3]
            current_period = str(raw)[:10] if not pd.isna(raw) else None
        elif tipo == 2 and current_period:
            data_rows.append(row.values[:119])
            period_list.append(current_period)
    if not data_rows:
        return pd.DataFrame()
    out = pd.DataFrame(data_rows)  # positions 0-118 = fields 0-118
    out['_period'] = period_list   # appended at end, not inserted at front
    out['EPS'] = 'COOSALUD'
    return out

def process_famisanar():
    df = pd.read_excel(f"{BASE}/FAMISANAR/202 FAMISANAR HISTORICO.xlsx", sheet_name="Hoja2", header=0)
    edad_col = df.columns[119] if len(df.columns) > 119 else None
    df['_period'] = df[edad_col].apply(period_from_processing) if edad_col else None
    df['EPS'] = 'FAMISANAR'
    return df

def process_sanitas():
    df = pd.read_excel(f"{BASE}/SANITAS/202 SANITAS HISTORICO.xlsx", sheet_name="Archivo ", header=0)
    src_col = df.columns[-1]
    df['_period'] = df[src_col].apply(period_from_processing)
    df['EPS'] = 'SANITAS'
    return df

def process_mallamas():
    df = pd.read_excel(f"{BASE}/MALLAMAS/202 MALLAMAS HISTORICO.xlsx", sheet_name="HISTORICO", header=0)
    eapb_col = df.columns[120] if len(df.columns) > 120 else df.columns[-1]
    df['_period'] = df[eapb_col].apply(lambda x: str(x)[:10] if not pd.isna(x) else None)
    df['EPS'] = 'MALLAMAS'
    return df

F = {
    'tipo_id':        3,
    'num_id':         4,
    'apellido1':      5,
    'apellido2':      6,
    'nombre1':        7,
    'nombre2':        8,
    'f_nacimiento':   9,
    'sexo':          10,
    'gestante':      14,
    'dpt':           39,
    'neumococo':     41,
    'parto':         49,
    'vi':            52,
    'plan_asesoria': 53,
    'plan_metodo_f': 55,
    'prenatal_1ra':  56,
    'prenatal_ult':  58,
    'salud_bucal':   76,
    'sifilis':       80,
    'vih':           82,
    'citologia':     87,
    'mamografia':    96,
    'hemoglobina':  103,
    'glicemia_f':   105,
}

GESTANTE_INVALID = {'0', '21', '99', '999', 'nan', '0.0', 'None'}

def build_row(data_vals, eps, period):
    def v(pos):
        try:
            return data_vals[pos]
        except Exception:
            return None

    def flag(val):
        return 1 if is_valid_date(val) else 0

    def vac(val):
        return 1 if (val is not None and not (isinstance(val, float) and np.isnan(val)) and str(val) not in {'0', '0.0', 'nan', 'None'}) else 0

    periodo_ts = pd.Timestamp(period) if period else None
    num_id_raw = v(F['num_id'])
    try:
        num_id = str(int(float(num_id_raw))) if num_id_raw is not None and str(num_id_raw) not in ('nan', 'None') else None
    except Exception:
        num_id = str(num_id_raw) if num_id_raw else None

    gestante_val = v(F['gestante'])
    gestante_flag = 1 if (gestante_val is not None and str(gestante_val) not in GESTANTE_INVALID) else 0

    return {
        'EPS':                    eps,
        'Periodo':                period,
        'Año':                    periodo_ts.year if periodo_ts else None,
        'Mes':                    periodo_ts.month if periodo_ts else None,
        'TipoID':                 v(F['tipo_id']),
        'NumeroID':               num_id,
        'PrimerApellido':         str(v(F['apellido1'])) if v(F['apellido1']) and str(v(F['apellido1'])) != 'nan' else None,
        'SegundoApellido':        str(v(F['apellido2'])) if v(F['apellido2']) and str(v(F['apellido2'])) != 'nan' else None,
        'PrimerNombre':           str(v(F['nombre1'])) if v(F['nombre1']) and str(v(F['nombre1'])) != 'nan' else None,
        'SegundoNombre':          str(v(F['nombre2'])) if v(F['nombre2']) and str(v(F['nombre2'])) != 'nan' else None,
        'FechaNacimiento':        date_or_none(v(F['f_nacimiento'])),
        'Sexo':                   str(v(F['sexo'])) if v(F['sexo']) else None,
        'Gestante':               gestante_flag,
        'VI_Realizada':           flag(v(F['vi'])),
        'VI_Fecha':               date_or_none(v(F['vi'])),
        'Plan_Asesoria':          flag(v(F['plan_asesoria'])),
        'Plan_Asesoria_Fecha':    date_or_none(v(F['plan_asesoria'])),
        'Plan_Metodo':            flag(v(F['plan_metodo_f'])),
        'Plan_Metodo_Fecha':      date_or_none(v(F['plan_metodo_f'])),
        'Prenatal_Primera':       flag(v(F['prenatal_1ra'])),
        'Prenatal_Primera_Fecha': date_or_none(v(F['prenatal_1ra'])),
        'Prenatal_Ultimo':        flag(v(F['prenatal_ult'])),
        'Prenatal_Ultimo_Fecha':  date_or_none(v(F['prenatal_ult'])),
        'Parto':                  flag(v(F['parto'])),
        'Parto_Fecha':            date_or_none(v(F['parto'])),
        'SaludBucal':             flag(v(F['salud_bucal'])),
        'SaludBucal_Fecha':       date_or_none(v(F['salud_bucal'])),
        'VIH':                    flag(v(F['vih'])),
        'VIH_Fecha':              date_or_none(v(F['vih'])),
        'Sifilis':                flag(v(F['sifilis'])),
        'Sifilis_Fecha':          date_or_none(v(F['sifilis'])),
        'Citologia':              flag(v(F['citologia'])),
        'Citologia_Fecha':        date_or_none(v(F['citologia'])),
        'Mamografia':             flag(v(F['mamografia'])),
        'Mamografia_Fecha':       date_or_none(v(F['mamografia'])),
        'DPT':                    vac(v(F['dpt'])),
        'Neumococo':              vac(v(F['neumococo'])),
        'Hemoglobina':            flag(v(F['hemoglobina'])),
        'Hemoglobina_Fecha':      date_or_none(v(F['hemoglobina'])),
        'Glicemia':               flag(v(F['glicemia_f'])),
        'Glicemia_Fecha':         date_or_none(v(F['glicemia_f'])),
    }

print("Procesando COOSALUD...")
df_c = process_coosalud()
print(f"  {len(df_c)} filas")

print("Procesando FAMISANAR...")
df_f = process_famisanar()
print(f"  {len(df_f)} filas")

print("Procesando SANITAS...")
df_s = process_sanitas()
print(f"  {len(df_s)} filas")

print("Procesando MALLAMAS...")
df_m = process_mallamas()
print(f"  {len(df_m)} filas")

all_rows = []

def append_eps(df, eps):
    for _, row in df.iterrows():
        period = row['_period'] if '_period' in df.columns else None
        data_vals = row.values
        try:
            all_rows.append(build_row(data_vals, eps, period))
        except Exception:
            pass

print("\nConstruyendo tabla plana...")
append_eps(df_c, 'COOSALUD')
append_eps(df_f, 'FAMISANAR')
append_eps(df_s, 'SANITAS')
append_eps(df_m, 'MALLAMAS')

result = pd.DataFrame(all_rows)
result = result[result['TipoID'].notna() & result['NumeroID'].notna()].copy()

print(f"\nTotal filas: {len(result)}")
print(f"\nPor EPS:\n{result['EPS'].value_counts().to_string()}")
print(f"\nPor EPS y Periodo:\n{result.groupby(['EPS','Periodo']).size().to_string()}")

indicator_cols = ['VI_Realizada','Plan_Asesoria','Plan_Metodo','Prenatal_Primera','Prenatal_Ultimo',
                  'Parto','SaludBucal','VIH','Sifilis','Citologia','Mamografia','DPT','Neumococo',
                  'Hemoglobina','Glicemia','Gestante']
print("\nResumen indicadores (total registros con actividad realizada):")
for c in indicator_cols:
    if c in result.columns:
        print(f"  {c}: {result[c].sum()}")

print(f"\nGuardando en: {OUTPUT}")
with pd.ExcelWriter(OUTPUT, engine='openpyxl') as writer:
    result.to_excel(writer, sheet_name='Datos_202', index=False)

print("Completado.")
