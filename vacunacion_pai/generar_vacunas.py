import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import date

FECHA_CORTE = date(2026, 5, 16)
HEADER_FONT = Font(name='Arial', size=10, bold=True, color='FFFFFF')
HEADER_FILL = PatternFill('solid', start_color='1F3864')
HEADER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)
DATA_FONT = Font(name='Arial', size=10)

PESTANAS = [
    '3 PENTA',
    'TRIPLE VIRAL',
    'TRIPLE VIRAL R1 - PENTA R1',
    '2 A 4 ANOS',
    'DPT',
    'VPH',
    'Tdap',
    'VSR',
    'INFLUENZA',
]

EPS_MAP = {
    'FAMISANAR': 'vacunas_FAMISANAR_18_25mayo.xlsx',
    'SANITAS':   'vacunas_SANITAS_18_25mayo.xlsx',
    'COOSALUD':  'vacunas_COOSALUD_18_25mayo.xlsx',
}

OUTPUT_DIR = r'C:\MENSUAL SUBRED\VACUNACION SEMANAL\CAPITA'


def calcular_meses(fecha_nac):
    if pd.isna(fecha_nac):
        return None
    fn = fecha_nac.date() if hasattr(fecha_nac, 'date') else fecha_nac
    meses = (FECHA_CORTE.year - fn.year) * 12 + (FECHA_CORTE.month - fn.month)
    if FECHA_CORTE.day < fn.day:
        meses -= 1
    return meses


def filtrar_pestaña(df, pestaña):
    if pestaña == '3 PENTA':
        return df[df['EDAD_MESES'] < 12]
    elif pestaña == 'TRIPLE VIRAL':
        return df[(df['EDAD_MESES'] >= 12) & (df['EDAD_MESES'] <= 17)]
    elif pestaña == 'TRIPLE VIRAL R1 - PENTA R1':
        return df[(df['EDAD_MESES'] >= 18) & (df['EDAD_MESES'] <= 23)]
    elif pestaña == '2 A 4 ANOS':
        return df[(df['EDAD_MESES'] >= 24) & (df['EDAD_MESES'] <= 59)]
    elif pestaña == 'DPT':
        return df[(df['EDAD_MESES'] >= 60) & (df['EDAD_MESES'] <= 71)]
    elif pestaña == 'VPH':
        return df[(df['EDAD_MESES'] >= 108) & (df['EDAD_MESES'] <= 215)]
    elif pestaña in ('Tdap', 'VSR'):
        return df[df['NOMBRE ACTIIVIDAD'].str.contains('ECOGRAFIA OBSTETRICA', case=False, na=False)]
    elif pestaña == 'INFLUENZA':
        return df[df['EDAD_MESES'] >= 720]
    return df.iloc[0:0]


def escribir_hoja(ws, df, columnas):
    for col_idx, col_name in enumerate(columnas, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN

    for row_idx, row in enumerate(df[columnas].itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = DATA_FONT

    for col_idx, col_name in enumerate(columnas, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(str(col_name))
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
            for cell in row:
                try:
                    cell_len = len(str(cell.value)) if cell.value is not None else 0
                    max_len = max(max_len, cell_len)
                except Exception:
                    pass
        ws.column_dimensions[col_letter].width = min(max_len + 2, 50)


def main():
    capita = pd.read_excel(
        r'C:\MENSUAL SUBRED\VACUNACION SEMANAL\CAPITA\CAPITA ACTUAL.xlsx',
        dtype={'NUMERO_ID': str}
    )
    agenda = pd.read_excel(
        r'C:\MENSUAL SUBRED\VACUNACION SEMANAL\AGENDA\agenda 18 al 25 mayo.xlsx',
        sheet_name='DGDATATABLE',
        dtype={'DOCUMENTO_PACIENTE': str}
    )

    agenda['DOCUMENTO_PACIENTE'] = agenda['DOCUMENTO_PACIENTE'].str.strip()
    capita['NUMERO_ID'] = capita['NUMERO_ID'].str.strip()

    merged = agenda.merge(capita, left_on='DOCUMENTO_PACIENTE', right_on='NUMERO_ID', how='inner')

    merged['EDAD_MESES'] = merged['FECHA_NACIMIENTO'].apply(calcular_meses)

    columnas_agenda = agenda.columns.tolist()
    columnas_salida = columnas_agenda  # todas las columnas originales de agenda

    reporte = {}

    for eps, archivo in EPS_MAP.items():
        df_eps = merged[merged['ASEGURADOR'] == eps].copy()

        wb = Workbook()
        wb.remove(wb.active)

        conteos = {}
        for pestaña in PESTANAS:
            ws = wb.create_sheet(title=pestaña)
            df_tab = filtrar_pestaña(df_eps, pestaña)
            escribir_hoja(ws, df_tab, columnas_salida)
            conteos[pestaña] = len(df_tab)

        ruta = f'{OUTPUT_DIR}\\{archivo}'
        wb.save(ruta)
        print(f'Guardado: {ruta}')
        reporte[eps] = conteos

    # Reporte
    print('\n=== REPORTE DE CONTEOS ===')
    print(f'{"Pestaña":<35}', end='')
    for eps in EPS_MAP:
        print(f'{eps:>12}', end='')
    print()
    print('-' * (35 + 12 * len(EPS_MAP)))
    for pestaña in PESTANAS:
        print(f'{pestaña:<35}', end='')
        for eps in EPS_MAP:
            print(f'{reporte[eps][pestaña]:>12}', end='')
        print()

    # Total gestantes ECOGRAFIA OBSTETRICA
    print('\n=== GESTANTES (ECOGRAFIA OBSTETRICA) por EPS ===')
    for eps in EPS_MAP:
        df_eps = merged[merged['ASEGURADOR'] == eps]
        gestantes = df_eps[df_eps['NOMBRE ACTIIVIDAD'].str.contains('ECOGRAFIA OBSTETRICA', case=False, na=False)]
        print(f'  {eps}: {len(gestantes)} gestantes')


if __name__ == '__main__':
    main()
