# -*- coding: utf-8 -*-
"""
Generador de datos SINTETICOS para la demo del validador Resolucion 202.

Crea EJEMPLO_202.xlsx con pacientes 100% ficticios (nombres, documentos y
fechas generados al azar) en la estructura de 119 variables del reporte.
Inyecta ademas algunos errores a proposito para que el validador tenga
algo que encontrar.

Uso:
    python generar_datos_sinteticos.py                  # 200 registros, 10 con errores
    python generar_datos_sinteticos.py --registros 500 --errores 25

Luego ejecuta el validador sobre el archivo generado:
    python VALIDACION.py
"""
import argparse
import os
import random
from datetime import date, timedelta

from openpyxl import Workbook

AQUI         = os.path.dirname(os.path.abspath(__file__))
RUTA_REGLAS  = os.path.join(AQUI, 'hoja_anexo.txt')
RUTA_SALIDA  = os.path.join(AQUI, 'EJEMPLO_202.xlsx')

COD_HABILITACION_FICTICIO = '110010000001'

NOMBRES_M = ['JUAN', 'CARLOS', 'ANDRES', 'LUIS', 'PEDRO', 'DAVID', 'JORGE']
NOMBRES_F = ['MARIA', 'ANA', 'LAURA', 'SOFIA', 'CAMILA', 'VALENTINA', 'PAULA']
APELLIDOS = ['GOMEZ', 'RODRIGUEZ', 'MARTINEZ', 'LOPEZ', 'GARCIA', 'TORRES',
             'RAMIREZ', 'VARGAS', 'CASTRO', 'ROJAS', 'MORENO', 'JIMENEZ']


def cargar_reglas(ruta):
    """Carga num -> {nombre, longitud, tipo, valores} desde hoja_anexo.txt
    (mismo parser que VALIDACION.py)."""
    reglas = {}
    with open(ruta, encoding='utf-8-sig') as f:
        for linea in f:
            linea = linea.strip()
            if not linea or '|' not in linea or linea.startswith('No.') or linea.startswith('---'):
                continue
            partes = linea.split('|')
            if len(partes) >= 5:
                try:
                    num = int(partes[0].strip())
                except ValueError:
                    continue
                reglas[num] = {
                    'nombre': partes[1].strip(),
                    'longitud': int(partes[2].strip()),
                    'tipo': partes[3].strip(),
                    'valores_permitidos': partes[4].strip(),
                }
    return reglas


def comodin(regla):
    """Valor 'no aplica' que define la norma para cada variable
    (misma logica que VALIDACION.py)."""
    vp = regla['valores_permitidos'].lower()
    tipo = regla['tipo']
    if 'registrar none' in vp:
        return 'NONE'
    if '1845-01-01' in vp:
        return '1845-01-01'
    if '1800-01-01' in vp:
        return '1800-01-01'
    if '9999' in vp:
        return '9999'
    if '999' in vp:
        return '999'
    if '0-no aplica' in vp or '0- no aplica' in vp or 'no aplica: 0' in vp:
        return '0'
    if '21-riesgo no evaluado' in vp or '21-registro no evaluado' in vp:
        return '21'
    if tipo == 'F':
        return '1800-01-01'
    return ''


def generar_registro(consecutivo, reglas, hoy):
    """Un paciente ficticio: identificacion realista + comodines en el resto."""
    campos = {n: comodin(r) for n, r in reglas.items()}

    edad = random.randint(0, 90)
    nacimiento = hoy - timedelta(days=edad * 365 + random.randint(0, 364))
    if edad < 7:
        tipo_id = 'RC'
    elif edad < 18:
        tipo_id = 'TI'
    else:
        tipo_id = 'CC'

    sexo = random.choice(['F', 'M'])

    campos[0] = '2'
    campos[1] = str(consecutivo)
    campos[2] = COD_HABILITACION_FICTICIO
    campos[3] = tipo_id
    campos[4] = str(random.randint(10_000_000, 9_999_999_999))
    nombres = NOMBRES_F if sexo == 'F' else NOMBRES_M
    campos[5] = random.choice(APELLIDOS)
    campos[6] = random.choice(APELLIDOS) if random.random() < 0.8 else 'NONE'
    campos[7] = random.choice(nombres)
    campos[8] = random.choice(nombres) if random.random() < 0.5 else 'NONE'
    campos[9] = nacimiento.isoformat()
    campos[10] = sexo

    # ── Coherencia entre campos (reglas avanzadas del instructivo) ──────────
    # Gestante (v14): solo mujeres de 10-59; '2' = no gestante. Resto '0'.
    if sexo == 'F' and 10 <= edad < 60:
        campos[14] = '2'
    else:
        campos[14] = '0'
    # No gestante => variables prenatales en 'no aplica'
    for n in (23, 35, 59, 60, 61):
        campos[n] = '0'
    for n in (33, 56, 58):
        campos[n] = '1845-01-01'
    # Mini-mental (v16): solo aplica a >=60 años
    campos[16] = '21' if edad >= 60 else '0'
    # Sintomatico respiratorio (v18) '2' = No => baciloscopia '4' y fecha 1845
    campos[18] = '2'
    campos[113] = '4'
    campos[112] = '1845-01-01'
    # Anticoncepcion (v53): <10 años no aplica (1845); >=10 sin dato (1800)
    campos[53] = '1845-01-01' if edad < 10 else '1800-01-01'
    # Citologia (v88-90): '0' = no aplica (evita reglas que exigen sexo F)
    campos[88] = '0'
    campos[89] = '0'
    campos[90] = '0'

    # Edad en meses (misma formula que el motor de reglas)
    meses = (hoy.year - nacimiento.year) * 12 + hoy.month - nacimiento.month
    if hoy.day < nacimiento.day:
        meses -= 1

    # Tabaco (v19): <12 años debe ser 98
    if edad < 12:
        campos[19] = '98'
    # Escalas de desarrollo (v43-46): <8 años no pueden ser 0; >=8 deben ser 0
    for n in (43, 44, 45, 46):
        campos[n] = '21' if edad < 8 else '0'
    # Micronutrientes por edad en meses: dentro del rango no pueden ser 0
    campos[70] = '21' if 6 <= meses <= 27 else '0'    # fortificacion 6-27m
    campos[71] = '21' if 24 <= meses <= 63 else '0'   # vitamina A 24-63m
    campos[77] = '21' if 24 <= meses <= 63 else '0'   # hierro 24-63m
    # Mamografia (v96): solo mujeres >=35; mujer >=50 no puede ser 1845.
    # Con fecha comodin 'no realizada' (1800) el resultado (v97) debe ser 21.
    if sexo == 'F' and edad >= 50:
        campos[96] = '1800-01-01'
        campos[97] = '21'
    else:
        campos[96] = '1845-01-01'
    # Hemoglobina (v103): mujer 10-17 no puede ser 1845.
    # Con fecha comodin el resultado (v104) debe ser 998.
    if sexo == 'F' and 10 <= edad <= 17:
        campos[103] = '1800-01-01'
        campos[104] = '998'

    return [campos.get(n, '') for n in range(119)]


def inyectar_errores(filas, cantidad):
    """Danha registros al azar para que el validador los detecte."""
    danhados = random.sample(range(len(filas)), min(cantidad, len(filas)))
    for idx in danhados:
        fila = filas[idx]
        tipo_error = random.choice(['nombre', 'fecha', 'longitud_id', 'numerico'])
        if tipo_error == 'nombre':
            fila[5] = 'pérez'                      # minuscula + tilde
        elif tipo_error == 'fecha':
            fila[9] = '31/12/2020'                 # formato invalido
        elif tipo_error == 'longitud_id':
            fila[3] = 'CC'
            fila[4] = '9' * 14                     # CC no admite mas de 10 digitos
        elif tipo_error == 'numerico':
            fila[0] = 'X'                          # var numerica con letra
    return len(danhados)


def main():
    parser = argparse.ArgumentParser(description='Genera datos sinteticos para la demo del validador 202.')
    parser.add_argument('--registros', type=int, default=200, help='cantidad de pacientes ficticios')
    parser.add_argument('--errores', type=int, default=10, help='cuantos registros danhar a proposito')
    parser.add_argument('--semilla', type=int, default=202, help='semilla aleatoria (reproducible)')
    args = parser.parse_args()

    random.seed(args.semilla)
    reglas = cargar_reglas(RUTA_REGLAS)
    print(f'Reglas cargadas: {len(reglas)} variables')

    hoy = date.today()
    filas = [generar_registro(i + 1, reglas, hoy) for i in range(args.registros)]
    n_err = inyectar_errores(filas, args.errores)

    wb = Workbook()
    ws = wb.active
    ws.title = 'DATOS'
    # Fila 1: numero de variable / Fila 2: nombre (VALIDACION.py las salta con skiprows=2)
    ws.append(list(range(119)))
    ws.append([reglas.get(n, {}).get('nombre', '') for n in range(119)])
    for fila in filas:
        ws.append(fila)
    wb.save(RUTA_SALIDA)

    print(f'[OK] {args.registros} registros sinteticos ({n_err} con errores inyectados)')
    print(f'[OK] Archivo generado: {RUTA_SALIDA}')
    print('\nSiguiente paso:  python VALIDACION.py')


if __name__ == '__main__':
    main()
