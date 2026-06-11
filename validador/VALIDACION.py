import pandas as pd
import csv
import os
import re
from datetime import datetime
from validacion_reglas_avanzadas import validar_reglas_avanzadas

# ==========================================
# FASE 1: EXPORTACIÓN DE EXCEL A TXT
# ==========================================
def generar_txt_res202(ruta_excel, ruta_txt):
    print("\n[1/3] Leyendo el archivo Excel consolidado...")
    try:
        # skiprows=2 salta la fila de números y la fila de nombres. Solo toma hasta la columna 119.
        df = pd.read_excel(ruta_excel, dtype=str, skiprows=2, header=None)
        df = df.iloc[:, :119] 
        df.fillna('', inplace=True)
        
        print(f"[2/3] Generando el archivo oficial TXT ({ruta_txt})...")
        df.to_csv(ruta_txt, sep='|', index=False, header=False, encoding='utf-8-sig')
        return True
    except Exception as e:
        print(f"Error crítico al leer el Excel: {e}")
        return False

# ==========================================
# FASE 2: CARGA DE REGLAS DEL INSTRUCTIVO
# ==========================================
def cargar_reglas_rped(ruta_txt_controles):
    reglas = {}
    print("[3/3] Cargando reglas de validación del Ministerio desde TXT...")
    try:
        with open(ruta_txt_controles, mode='r', encoding='utf-8-sig') as file:
            for linea in file:
                linea = linea.strip()
                if not linea or '|' not in linea or linea.startswith('No.') or linea.startswith('---'):
                    continue
                
                partes = linea.split('|')
                if len(partes) >= 5:
                    try:
                        num_variable = int(partes[0].strip())
                        reglas[num_variable] = {
                            'nombre': partes[1].strip(),
                            'longitud': int(partes[2].strip()),
                            'tipo': partes[3].strip(),
                            'valores_permitidos': partes[4].strip()
                        }
                    except ValueError:
                        continue
        return reglas
    except FileNotFoundError:
        print(f"No se encontró el archivo de reglas: {ruta_txt_controles}")
        return None

# ==========================================
# FASE 2.5: IMPUTACIÓN AUTOMÁTICA DE COMODINES
# ==========================================
def obtener_comodin(regla):
    vp = regla['valores_permitidos'].lower()
    tipo = regla['tipo']
    
    if 'registrar none' in vp: return 'NONE'
    elif '1845-01-01' in vp and ('registrar 1845' in vp or 'aplica registrar 1845' in vp or 'registrar 1845-01-01' in vp): return '1845-01-01'
    elif '1800-01-01' in vp: return '1800-01-01'
    elif '9999' in vp: return '9999'
    elif '999' in vp: return '999'
    elif '0-no aplica' in vp or '0- no aplica' in vp or 'no aplica: 0' in vp: return '0'
    elif '21-riesgo no evaluado' in vp or '21-registro no evaluado' in vp: return '21'
    
    # Comodín genérico para fechas si no especifica otro
    if tipo == 'F': return '1800-01-01'
    
    return ''

def normalizar_nombre(nombre):
    if not nombre: return nombre
    nombre = nombre.upper()
    reemplazos = {'Á': 'A', 'É': 'E', 'Í': 'I', 'Ó': 'O', 'Ú': 'U', 'Ñ': 'N'}
    for orig, dest in reemplazos.items():
        nombre = nombre.replace(orig, dest)
    # Eliminar cualquier caracter que no sea letra A-Z o espacio
    nombre = re.sub(r'[^A-Z\s]', '', nombre)
    return nombre.strip()

def imputar_comodines(ruta_txt_entrada, ruta_txt_salida, reglas):
    print("\nIniciando limpieza e imputación de comodines...")
    lineas_modificadas = 0
    nombres_corregidos = 0
    with open(ruta_txt_entrada, 'r', encoding='utf-8-sig') as f_in, \
         open(ruta_txt_salida, 'w', encoding='utf-8') as f_out:
        
        for linea in f_in:
            campos = linea.strip('\n').split('|')
            if len(campos) == 119:
                for i in range(119):
                    # Normalización de Nombres (Var 5, 6, 7, 8)
                    if i in [5, 6, 7, 8] and campos[i] != '':
                        nombre_limpio = normalizar_nombre(campos[i])
                        if campos[i] != nombre_limpio:
                            campos[i] = nombre_limpio
                            nombres_corregidos += 1
                            
                    # Imputación de comodines
                    if campos[i] == '' and i in reglas:
                        comodin = obtener_comodin(reglas[i])
                        if comodin != '':
                            campos[i] = comodin
                            lineas_modificadas += 1
            f_out.write('|'.join(campos) + '\n')
            
    print(f"[OK] Se imputaron {lineas_modificadas} campos vacíos con comodines en todas las variables.")
    print(f"[OK] Se auto-corrigieron {nombres_corregidos} nombres/apellidos (mayúsculas, sin tildes, Ñ->N).")
    return True

# ==========================================
# FASE 3: AUDITORÍA DEL ARCHIVO TXT
# ==========================================
def auditar_archivo_txt(ruta_txt, reglas, ruta_log_salida):
    errores_encontrados = []
    patron_fecha = re.compile(r'^\d{4}-\d{2}-\d{2}$') # Formato AAAA-MM-DD
    patron_alfanumerico = re.compile(r'^[A-Z0-9]+$')
    fecha_corte = datetime.now().strftime('%Y-%m-%d')
    
    print("\nIniciando auditoría de calidad de datos...")
    
    with open(ruta_txt, 'r', encoding='utf-8-sig') as file:
        for num_linea, linea in enumerate(file, start=1):
            campos = linea.strip('\n').split('|')
            
            # Extraer datos de identificación del paciente para enriquecer errores
            def id_paciente():
                tipo  = campos[3].strip() if len(campos) > 3 else '?'
                nro   = campos[4].strip() if len(campos) > 4 else '?'
                ap1   = campos[5].strip() if len(campos) > 5 else ''
                ap2   = campos[6].strip() if len(campos) > 6 else ''
                nom1  = campos[7].strip() if len(campos) > 7 else ''
                nom2  = campos[8].strip() if len(campos) > 8 else ''
                nombre = ' '.join(x for x in [ap1, ap2, nom1, nom2] if x and x != 'NONE')
                return f"{tipo} {nro} ({nombre})"

            # Validación de estructura básica (119 campos por línea)
            if len(campos) != 119:
                errores_encontrados.append(f"Línea {num_linea} | ESTRUCTURA | {id_paciente()} | Tiene {len(campos)} campos, deberían ser 119.")
                continue

            # Validación campo por campo
            for indice, valor in enumerate(campos):
                if indice not in reglas: continue
                
                regla = reglas[indice]
                nombre = regla['nombre']
                
                # A. Validación de Longitud
                if len(valor) > regla['longitud']:
                    errores_encontrados.append(f"Línea {num_linea} | Var {indice} ({nombre}) | ERROR: Excede longitud ({len(valor)} > {regla['longitud']}). Valor: '{valor}'")
                
                # B. Validación de Tipo Numérico (N)
                if regla['tipo'] == 'N' and valor != '':
                    if not valor.isdigit():
                         errores_encontrados.append(f"Línea {num_linea} | Var {indice} ({nombre}) | ERROR: Debe ser Numérico (N). Se encontró: '{valor}'")
                
                # C. Validación de Tipo Fecha (F)
                if regla['tipo'] == 'F' and valor != '':
                    if not patron_fecha.match(valor):
                         errores_encontrados.append(f"Línea {num_linea} | Var {indice} ({nombre}) | ERROR421: Formato de fecha inválido. Debe ser AAAA-MM-DD. Se encontró: '{valor}'")

                # REGLAS COMPLEJAS ESPECÍFICAS DE IDENTIFICACIÓN
                if indice == 2:
                    if valor == '':
                        errores_encontrados.append(f"Línea {num_linea} | Error021 | Var 2 | La IPS primaria es requerida.")
                elif indice == 4:
                    if valor != '':
                        if not patron_alfanumerico.match(valor):
                            errores_encontrados.append(f"Línea {num_linea} | Error220 | Var 4 | Número de identificación con caracteres no permitidos. Encontrado: '{valor}'")
                        
                        tipo_id = campos[3]
                        long_id = len(valor)
                        error676 = False
                        if tipo_id == 'CC' and long_id > 10: error676 = True
                        elif tipo_id == 'TI' and long_id > 11: error676 = True
                        elif tipo_id == 'CE' and (long_id < 4 or long_id > 15): error676 = True
                        elif tipo_id == 'CD' and long_id > 11: error676 = True
                        elif tipo_id == 'PA' and (long_id < 3 or long_id > 16): error676 = True
                        elif tipo_id == 'SC' and long_id > 9: error676 = True
                        elif tipo_id == 'PE' and (long_id < 3 or long_id > 15): error676 = True
                        
                        if error676:
                            errores_encontrados.append(f"Línea {num_linea} | Error676 | Var 3, 4 | La longitud del número de identificación no corresponde con el tipo '{tipo_id}'. Longitud: {long_id}")
                elif indice in [5, 6, 7, 8]:
                    if valor != '' and valor != 'NONE':
                        # Solo letras mayúsculas de la A a la Z, sin tildes ni eñes, pero permitiendo espacios
                        if not re.match(r'^[A-Z\s]+$', valor):
                            errores_encontrados.append(f"Línea {num_linea} | NOMBRES | Var {indice} | Debe estar en MAYÚSCULAS sin caracteres especiales ni tildes. Encontrado: '{valor}'")
                elif indice == 9:
                    if valor == '':
                        errores_encontrados.append(f"Línea {num_linea} | Error020 | {id_paciente()} | La fecha de nacimiento es requerida.")
                    elif patron_fecha.match(valor):
                        if valor < '1900-01-01':
                            errores_encontrados.append(f"Línea {num_linea} | Error677 | {id_paciente()} | No se permite el registro de estos comodines o fechas tan antiguas. Encontrado: '{valor}'")
                        if valor > fecha_corte:
                            errores_encontrados.append(f"Línea {num_linea} | Error120 | {id_paciente()} | Fecha Nacimiento es mayor a la fecha de corte. Encontrado: '{valor}'")
            
            # --- Inyección del Motor de Reglas Avanzadas ---
            errores_avanzados = validar_reglas_avanzadas(campos, num_linea, fecha_corte, id_paciente())
            if errores_avanzados:
                errores_encontrados.extend(errores_avanzados)

    # Generación de reporte final
    print("\n================ RESULTADOS ================")
    if errores_encontrados:
        with open(ruta_log_salida, 'w', encoding='utf-8') as log:
            log.write(f"REPORTE DE ERRORES - RESOLUCIÓN 202\n")
            log.write("="*50 + "\n\n")
            for error in errores_encontrados:
                log.write(error + '\n')
        print(f"[ERROR] La auditoría falló. Se encontraron {len(errores_encontrados)} errores.")
        print(f"Revisa el archivo de detalles: {ruta_log_salida}")
    else:
        print("[OK] ÉXITO! El archivo es estructuralmente perfecto. Listo para reportar.")
        
        if os.path.exists(ruta_log_salida):
            os.remove(ruta_log_salida)

# ==========================================
# PUNTO DE EJECUCIÓN PRINCIPAL
# ==========================================
if __name__ == "__main__":
    # Obtener el directorio actual donde se encuentra el script
    DIRECTORIO_ACTUAL = os.path.dirname(os.path.abspath(__file__))

    # --- CONFIGURA TUS ARCHIVOS AQUÍ ---
    # Por defecto valida el archivo de DEMO generado por generar_datos_sinteticos.py.
    # Para uso real, apunta ARCHIVO_EXCEL a tu consolidado del mes.
    ARCHIVO_EXCEL = os.path.join(DIRECTORIO_ACTUAL, 'EJEMPLO_202.xlsx')
    ARCHIVO_REGLAS = os.path.join(DIRECTORIO_ACTUAL, 'hoja_anexo.txt')           # El archivo TXT con las reglas de longitud y tipo
    
    ARCHIVO_TXT_CRUDO = os.path.join(DIRECTORIO_ACTUAL, 'RPED_Crudo_Mes.txt')               # Archivo intermedio sin comodines
    ARCHIVO_TXT_OFICIAL = os.path.join(DIRECTORIO_ACTUAL, 'RPED_Oficial_Mes.txt')           # Archivo final limpio que subirás al ministerio
    LOG_ERRORES = os.path.join(DIRECTORIO_ACTUAL, 'Reporte_Errores_Validacion.txt')         # Archivo donde verás en qué línea te equivocaste
    # -----------------------------------
    
    # 1. Generar TXT Crudo
    if generar_txt_res202(ARCHIVO_EXCEL, ARCHIVO_TXT_CRUDO):
        # 2. Cargar reglas y valores permitidos
        reglas_diccionario = cargar_reglas_rped(ARCHIVO_REGLAS)
        
        if reglas_diccionario:
            # 3. Imputar comodines en vacíos
            if imputar_comodines(ARCHIVO_TXT_CRUDO, ARCHIVO_TXT_OFICIAL, reglas_diccionario):
                # 4. Auditar el TXT oficial (ya limpio)
                auditar_archivo_txt(ARCHIVO_TXT_OFICIAL, reglas_diccionario, LOG_ERRORES)
                
                # Limpiar archivo crudo intermedio
                if os.path.exists(ARCHIVO_TXT_CRUDO):
                    os.remove(ARCHIVO_TXT_CRUDO)