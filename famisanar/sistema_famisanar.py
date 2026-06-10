import pandas as pd
import numpy as np
from datetime import datetime
import warnings
import os
import shutil
warnings.filterwarnings('ignore')

class HistoricoFamisanar:
    def __init__(self, ruta_maestra='HISTORICO_FAMISANAR.xlsx'):
        """Inicializar sistema de histórico"""
        self.ruta_maestra = ruta_maestra
        self.cargar_maestra()
        
    def cargar_maestra(self):
        """Cargar o crear base maestra"""
        try:
            self.maestra = pd.read_excel(self.ruta_maestra, sheet_name='MAESTRA_USUARIOS')
            self.control = pd.read_excel(self.ruta_maestra, sheet_name='CONTROL_SEMANAL')
            print(f"✅ Base maestra cargada: {len(self.maestra)} usuarios")
        except Exception as e:
            print(f"⚠️  Creando nueva base maestra...")
            self.crear_base_nueva()
    
    def crear_base_nueva(self):
        """Crear estructura inicial si no existe"""
        self.maestra = pd.DataFrame(columns=[
            'ID_UNICO', 'TIPO_ID_AFILIADO', 'ID_AFILIADO', 'NOMBRE_COMPLETO',
            'ESTADO_ACTUAL', 'FECHA_INGRESO', 'ULTIMA_SEMANA_ACTIVO',
            'TOTAL_SEMANAS', 'FECHA_BAJA', 'RAZON_BAJA', 'HISTORIAL_ESTADOS'
        ])
        
        self.control = pd.DataFrame(columns=[
            'SEMANA', 'FECHA_PROCESO', 'TOTAL_ACTIVOS', 'NUEVOS',
            'BAJAS', 'MANTENIDOS', 'TASA_RETENCION'
        ])
        
        print("✅ Nueva base maestra creada")
    
    def leer_archivo_excel(self, ruta_archivo):
        """Leer archivo Excel con soporte para .xls y .xlsx"""
        extension = os.path.splitext(ruta_archivo)[1].lower()
        
        print(f"   🔍 Leyendo {extension}...")
        
        # MÉTODO 1: Para .xls - usar xlrd
        if extension == '.xls':
            try:
                df = pd.read_excel(ruta_archivo, engine='xlrd')
                print(f"   ✅ .xls leído con xlrd")
                return df
            except Exception as e1:
                print(f"   ⚠️  xlrd falló: {str(e1)[:80]}")
                
                # MÉTODO 2: Sin engine específico
                try:
                    df = pd.read_excel(ruta_archivo)
                    print(f"   ✅ Leído sin engine")
                    return df
                except Exception as e2:
                    print(f"   ❌ Todos los métodos fallaron")
                    raise
        
        # MÉTODO 3: Para .xlsx - usar openpyxl
        elif extension == '.xlsx':
            try:
                df = pd.read_excel(ruta_archivo, engine='openpyxl')
                print(f"   ✅ .xlsx leído con openpyxl")
                return df
            except Exception as e:
                print(f"   ⚠️  openpyxl falló, intentando sin engine...")
                df = pd.read_excel(ruta_archivo)
                return df
        
        # MÉTODO 4: Para cualquier otra extensión
        else:
            return pd.read_excel(ruta_archivo)
    
    def procesar_semana(self, ruta_base_semanal, numero_semana=None):
        """Procesar nueva base semanal"""
        print(f"   📂 Procesando: {os.path.basename(ruta_base_semanal)}")
        
        # Verificar que el archivo existe
        if not os.path.exists(ruta_base_semanal):
            print(f"   ❌ Archivo no encontrado: {ruta_base_semanal}")
            raise FileNotFoundError(f"Archivo no existe: {ruta_base_semanal}")
        
        # Leer el archivo
        try:
            df_semana = self.leer_archivo_excel(ruta_base_semanal)
            print(f"   ✓ Registros leídos: {len(df_semana):,}")
            
            # MOSTRAR INFORMACIÓN DEL ARCHIVO
            print(f"\n   📋 INFORMACIÓN DEL ARCHIVO:")
            print(f"      Columnas encontradas: {len(df_semana.columns)}")
            print(f"      Primeras 5 columnas: {list(df_semana.columns[:5])}")
            
            # Mostrar algunos datos de ejemplo
            if len(df_semana) > 0:
                print(f"\n   👤 EJEMPLO DE DATOS (primera fila):")
                primera_fila = df_semana.iloc[0]
                for col in df_semana.columns[:5]:
                    print(f"      {col}: {primera_fila[col]}")
                    
        except Exception as e:
            print(f"   ❌ Error leyendo archivo: {e}")
            raise
        
        # Normalizar datos - USAR LA NUEVA VERSIÓN
        df_semana = self.normalizar_datos_famisanar(df_semana)
        
        # Extraer fecha del nombre o usar actual
        fecha_proceso = self.extraer_fecha_del_nombre(ruta_base_semanal)
        
        # Crear identificador único (TIPO ID AFILIADO + ID AFILIADO)
        df_semana['ID_UNICO'] = df_semana['TIPO_ID_AFILIADO'].astype(str) + '_' + df_semana['ID_AFILIADO'].astype(str)
        
        # IDs de la semana actual
        ids_actuales = set(df_semana['ID_UNICO'])
        print(f"   ✓ IDs únicos en archivo: {len(ids_actuales):,}")
        
        # Si es primera vez, cargar todos como nuevos
        if len(self.maestra) == 0:
            print("   ⭐ Primera carga - todos son nuevos")
            return self.cargar_base_inicial(df_semana, fecha_proceso, numero_semana)
        
        # IDs existentes en maestra
        ids_existentes = set(self.maestra['ID_UNICO'])
        
        # Análisis comparativo
        mantenidos = ids_existentes.intersection(ids_actuales)
        nuevos = ids_actuales - ids_existentes
        bajas = ids_existentes - ids_actuales
        
        print(f"   📊 ANÁLISIS COMPARATIVO:")
        print(f"      ➕ Nuevos esta semana: {len(nuevos):,}")
        print(f"      ➖ Bajas esta semana: {len(bajas):,}")
        print(f"      🔄 Mantenidos: {len(mantenidos):,}")
        
        # Procesar actualizaciones
        self.actualizar_mantenidos(mantenidos, df_semana, fecha_proceso)
        self.agregar_nuevos(nuevos, df_semana, fecha_proceso)
        self.marcar_bajas(bajas, fecha_proceso, df_semana)
        
        # Actualizar control semanal
        self.actualizar_control(len(ids_actuales), len(nuevos), len(bajas), 
                               len(mantenidos), fecha_proceso, numero_semana)
        
        # Guardar cambios
        self.guardar_base()
        
        return self.generar_reporte(len(nuevos), len(bajas), len(mantenidos), fecha_proceso)
    
    def normalizar_datos_famisanar(self, df):
        """
        NUEVA FUNCIÓN ESPECÍFICA PARA FORMATO FAMISANAR
        Basada en las columnas exactas que me mostraste
        """
        print(f"   🔧 Normalizando datos Famisanar...")
        
        # 1. Mostrar todas las columnas disponibles
        print(f"   📋 Columnas en el archivo ({len(df.columns)}):")
        for i, col in enumerate(df.columns, 1):
            print(f"      {i:2d}. {col}")
        
        # 2. Buscar las columnas EXACTAS que necesitamos
        columnas_mapeo = {}
        
        # Mapeo de columnas específicas de Famisanar
        columnas_famisanar = {
            'TIPO ID AFILIADO': None,
            'ID AFILIADO': None,
            'NOMBRES': None,
            'PRIMER APELLIDO': None,
            'SEGUNDO APELLIDO': None,
            'DESCRIPCION ESTADO': None,
            'FECHA NACIMIENTO': None,
            'FECHA AFILIACION': None,
            'CODIGO ESTADO': None
        }
        
        # Buscar coincidencias exactas o similares
        for col_original in df.columns:
            col_limpio = str(col_original).strip().upper()
            
            # Buscar coincidencias exactas primero
            for col_buscada in columnas_famisanar.keys():
                if col_buscada.upper() in col_limpio:
                    columnas_famisanar[col_buscada] = col_original
                    print(f"   ✅ Encontrada '{col_buscada}' como: '{col_original}'")
                    break
        
        # 3. Verificar que tenemos las columnas esenciales
        columnas_esenciales = ['TIPO ID AFILIADO', 'ID AFILIADO']
        for col in columnas_esenciales:
            if columnas_famisanar[col] is None:
                print(f"   ❌ COLUMNA ESENCIAL NO ENCONTRADA: {col}")
                print(f"   🔍 Buscando alternativas...")
                
                # Buscar columnas similares
                posibles = []
                for col_original in df.columns:
                    if 'afiliado' in str(col_original).lower() or 'documento' in str(col_original).lower():
                        posibles.append(col_original)
                
                if posibles:
                    print(f"   💡 Posibles alternativas: {posibles}")
                    # Usar la primera alternativa
                    columnas_famisanar[col] = posibles[0]
                    print(f"   ✅ Usando alternativa: '{posibles[0]}'")
                else:
                    # Si no encontramos, crear columna dummy
                    print(f"   ⚠️  Creando columna dummy para {col}")
                    df[col] = 'NO_ENCONTRADO'
                    columnas_famisanar[col] = col
        
        # 4. Crear las columnas normalizadas que necesitamos
        print(f"\n   🛠️  Creando columnas normalizadas...")
        
        # a) TIPO_ID_AFILIADO
        if columnas_famisanar['TIPO ID AFILIADO']:
            df['TIPO_ID_AFILIADO'] = df[columnas_famisanar['TIPO ID AFILIADO']].astype(str).str.strip()
            print(f"      ✓ TIPO_ID_AFILIADO: Usando '{columnas_famisanar['TIPO ID AFILIADO']}'")
        else:
            df['TIPO_ID_AFILIADO'] = 'CC'
            print(f"      ⚠️  TIPO_ID_AFILIADO: Valor por defecto 'CC'")
        
        # b) ID_AFILIADO
        if columnas_famisanar['ID AFILIADO']:
            df['ID_AFILIADO'] = df[columnas_famisanar['ID AFILIADO']].astype(str).str.strip()
            print(f"      ✓ ID_AFILIADO: Usando '{columnas_famisanar['ID AFILIADO']}'")
        else:
            df['ID_AFILIADO'] = df.index.astype(str)
            print(f"      ⚠️  ID_AFILIADO: Usando índice")
        
        # c) NOMBRE_COMPLETO
        if all(col in columnas_famisanar for col in ['NOMBRES', 'PRIMER APELLIDO', 'SEGUNDO APELLIDO']):
            if all(columnas_famisanar[col] is not None for col in ['NOMBRES', 'PRIMER APELLIDO']):
                nombres = df[columnas_famisanar['NOMBRES']].fillna('')
                primer_apellido = df[columnas_famisanar['PRIMER APELLIDO']].fillna('')
                segundo_apellido = df[columnas_famisanar['SEGUNDO APELLIDO']].fillna('')
                
                df['NOMBRE_COMPLETO'] = nombres + ' ' + primer_apellido + ' ' + segundo_apellido
                df['NOMBRE_COMPLETO'] = df['NOMBRE_COMPLETO'].str.strip()
                print(f"      ✓ NOMBRE_COMPLETO: Combinado de 3 columnas")
            else:
                df['NOMBRE_COMPLETO'] = 'NO DISPONIBLE'
                print(f"      ⚠️  NOMBRE_COMPLETO: No disponible")
        else:
            # Buscar cualquier columna que contenga nombre
            for col in df.columns:
                if 'nombre' in str(col).lower() or 'nombres' in str(col).lower():
                    df['NOMBRE_COMPLETO'] = df[col].astype(str)
                    print(f"      ✓ NOMBRE_COMPLETO: Usando '{col}'")
                    break
            else:
                df['NOMBRE_COMPLETO'] = 'NO DISPONIBLE'
                print(f"      ⚠️  NOMBRE_COMPLETO: No disponible")
        
        # d) ESTADO_NORMALIZADO
        if columnas_famisanar['DESCRIPCION ESTADO']:
            df['ESTADO_NORMALIZADO'] = df[columnas_famisanar['DESCRIPCION ESTADO']].astype(str).str.upper().str.strip()
            print(f"      ✓ ESTADO_NORMALIZADO: Usando '{columnas_famisanar['DESCRIPCION ESTADO']}'")
        elif columnas_famisanar['CODIGO ESTADO']:
            df['ESTADO_NORMALIZADO'] = df[columnas_famisanar['CODIGO ESTADO']].astype(str)
            print(f"      ✓ ESTADO_NORMALIZADO: Usando código estado")
        else:
            df['ESTADO_NORMALIZADO'] = 'ACTIVO'
            print(f"      ⚠️  ESTADO_NORMALIZADO: Valor por defecto 'ACTIVO'")
        
        # 5. Mostrar ejemplo de datos normalizados
        print(f"\n   📊 EJEMPLO DE DATOS NORMALIZADOS:")
        if len(df) > 0:
            ejemplo = df.iloc[0]
            print(f"      TIPO_ID_AFILIADO: {ejemplo['TIPO_ID_AFILIADO']}")
            print(f"      ID_AFILIADO: {ejemplo['ID_AFILIADO']}")
            print(f"      NOMBRE_COMPLETO: {ejemplo['NOMBRE_COMPLETO'][:30]}...")
            print(f"      ESTADO_NORMALIZADO: {ejemplo['ESTADO_NORMALIZADO']}")
        
        print(f"\n   ✅ Normalización completada")
        return df
    
    def extraer_fecha_del_nombre(self, ruta_archivo):
        """Intentar extraer fecha del nombre del archivo"""
        nombre = os.path.basename(ruta_archivo)
        fecha_actual = datetime.now().strftime('%Y-%m-%d')
        
        # Buscar patrones de fecha en el nombre
        import re
        
        patrones = [
            r'(\d{4})[-_](\d{2})[-_](\d{2})',  # 2026-01-23 o 2026_01_23
            r'(\d{2})[-_](\d{2})[-_](\d{4})',  # 23-01-2026
        ]
        
        for patron in patrones:
            match = re.search(patron, nombre)
            if match:
                grupos = match.groups()
                if len(grupos[0]) == 4:  # Año primero
                    año, mes, dia = grupos[0], grupos[1], grupos[2]
                else:  # Día primero
                    dia, mes, año = grupos[0], grupos[1], grupos[2]
                
                try:
                    fecha = f"{año}-{mes}-{dia}"
                    print(f"   📅 Fecha extraída del nombre: {fecha}")
                    return fecha
                except:
                    pass
        
        print(f"   📅 Usando fecha actual: {fecha_actual}")
        return fecha_actual
    
    def cargar_base_inicial(self, df, fecha, numero_semana):
        """Cargar primera base como inicial"""
        print(f"   📥 Cargando base inicial...")
        
        self.maestra = pd.DataFrame({
            'ID_UNICO': df['ID_UNICO'],
            'TIPO_ID_AFILIADO': df['TIPO_ID_AFILIADO'],
            'ID_AFILIADO': df['ID_AFILIADO'],
            'NOMBRE_COMPLETO': df['NOMBRE_COMPLETO'],
            'ESTADO_ACTUAL': df['ESTADO_NORMALIZADO'],
            'FECHA_INGRESO': fecha,
            'ULTIMA_SEMANA_ACTIVO': fecha,
            'TOTAL_SEMANAS': 1,
            'FECHA_BAJA': None,
            'RAZON_BAJA': None,
            'HISTORIAL_ESTADOS': fecha + ': ' + df['ESTADO_NORMALIZADO']
        })
        
        # Crear primer registro de control
        self.actualizar_control(len(df), len(df), 0, 0, fecha, numero_semana)
        
        # Guardar
        self.guardar_base()
        
        print(f"   ✅ Base inicial creada con {len(df):,} registros")
        
        return self.generar_reporte_inicial(df, fecha)
    
    def actualizar_mantenidos(self, mantenidos, df_semana, fecha):
        """Actualizar usuarios que continúan"""
        if not mantenidos:
            return
            
        mask = self.maestra['ID_UNICO'].isin(mantenidos)
        
        # Actualizar semana activa y total
        self.maestra.loc[mask, 'ULTIMA_SEMANA_ACTIVO'] = fecha
        self.maestra.loc[mask, 'TOTAL_SEMANAS'] += 1
        
        # Actualizar estado actual si cambió
        estados_semana = df_semana.set_index('ID_UNICO')['ESTADO_NORMALIZADO'].to_dict()
        
        cambios = 0
        for idx in self.maestra[mask].index:
            id_unico = self.maestra.loc[idx, 'ID_UNICO']
            nuevo_estado = estados_semana.get(id_unico, self.maestra.loc[idx, 'ESTADO_ACTUAL'])
            estado_actual = self.maestra.loc[idx, 'ESTADO_ACTUAL']
            
            if nuevo_estado != estado_actual:
                self.maestra.loc[idx, 'ESTADO_ACTUAL'] = nuevo_estado
                hist_actual = self.maestra.loc[idx, 'HISTORIAL_ESTADOS']
                self.maestra.loc[idx, 'HISTORIAL_ESTADOS'] = f"{hist_actual} | {fecha}: {nuevo_estado}"
                cambios += 1
        
        if cambios > 0:
            print(f"   ✓ {cambios} usuarios actualizaron estado")
    
    def agregar_nuevos(self, nuevos, df_semana, fecha):
        """Agregar nuevos usuarios"""
        if not nuevos:
            return
            
        df_nuevos = df_semana[df_semana['ID_UNICO'].isin(nuevos)].copy()
        
        nuevos_registros = pd.DataFrame({
            'ID_UNICO': df_nuevos['ID_UNICO'],
            'TIPO_ID_AFILIADO': df_nuevos['TIPO_ID_AFILIADO'],
            'ID_AFILIADO': df_nuevos['ID_AFILIADO'],
            'NOMBRE_COMPLETO': df_nuevos['NOMBRE_COMPLETO'],
            'ESTADO_ACTUAL': df_nuevos['ESTADO_NORMALIZADO'],
            'FECHA_INGRESO': fecha,
            'ULTIMA_SEMANA_ACTIVO': fecha,
            'TOTAL_SEMANAS': 1,
            'FECHA_BAJA': None,
            'RAZON_BAJA': None,
            'HISTORIAL_ESTADOS': f"{fecha}: {df_nuevos['ESTADO_NORMALIZADO'].iloc[0] if len(df_nuevos) > 0 else 'ACTIVO'}"
        })
        
        self.maestra = pd.concat([self.maestra, nuevos_registros], ignore_index=True)
        print(f"   ✓ {len(nuevos)} nuevos usuarios agregados")
    
    def marcar_bajas(self, bajas, fecha, df_semana=None):
        """Marcar usuarios que salieron"""
        if not bajas:
            return
            
        mask = self.maestra['ID_UNICO'].isin(bajas)
        mask_activos = mask & (self.maestra['FECHA_BAJA'].isna())
        
        if mask_activos.any():
            count_bajas = mask_activos.sum()
            self.maestra.loc[mask_activos, 'FECHA_BAJA'] = fecha
            self.maestra.loc[mask_activos, 'ESTADO_ACTUAL'] = 'BAJA'
            self.maestra.loc[mask_activos, 'RAZON_BAJA'] = 'NO REPORTADO EN BASE SEMANAL'
            print(f"   ✓ {count_bajas} usuarios marcados como BAJA")
    
    def actualizar_control(self, total_activos, nuevos, bajas, mantenidos, fecha, numero_semana):
        """Actualizar hoja de control semanal"""
        if (mantenidos + bajas) > 0:
            tasa_retencion = (mantenidos / (mantenidos + bajas)) * 100
        else:
            tasa_retencion = 100
        
        nuevo_control = pd.DataFrame([{
            'SEMANA': numero_semana or f"Semana {len(self.control) + 1}",
            'FECHA_PROCESO': fecha,
            'TOTAL_ACTIVOS': total_activos,
            'NUEVOS': nuevos,
            'BAJAS': bajas,
            'MANTENIDOS': mantenidos,
            'TASA_RETENCION': round(tasa_retencion, 2)
        }])
        
        self.control = pd.concat([self.control, nuevo_control], ignore_index=True)
    
    def guardar_base(self):
        """Guardar base maestra actualizada"""
        try:
            # Crear directorio si no existe
            os.makedirs(os.path.dirname(self.ruta_maestra), exist_ok=True)
            
            with pd.ExcelWriter(self.ruta_maestra, engine='openpyxl') as writer:
                self.maestra.to_excel(writer, sheet_name='MAESTRA_USUARIOS', index=False)
                self.control.to_excel(writer, sheet_name='CONTROL_SEMANAL', index=False)
            print(f"   💾 Base guardada: {os.path.basename(self.ruta_maestra)}")
        except Exception as e:
            print(f"   ❌ Error guardando base: {e}")
            raise
    
    def generar_reporte(self, nuevos, bajas, mantenidos, fecha):
        """Generar reporte de cambios"""
        return {
            'fecha_proceso': fecha,
            'total_usuarios': len(self.maestra),
            'activos': len(self.maestra[self.maestra['FECHA_BAJA'].isna()]),
            'inactivos': len(self.maestra[self.maestra['FECHA_BAJA'].notna()]),
            'nuevos_semana': nuevos,
            'bajas_semana': bajas,
            'mantenidos_semana': mantenidos,
            'tasa_retencion': round((mantenidos / (mantenidos + bajas)) * 100, 2) if (mantenidos + bajas) > 0 else 100
        }
    
    def generar_reporte_inicial(self, df, fecha):
        """Reporte para carga inicial"""
        return {
            'fecha_proceso': fecha,
            'total_usuarios': len(df),
            'nuevos_semana': len(df),
            'bajas_semana': 0,
            'mantenidos_semana': 0,
            'tasa_retencion': 100,
            'mensaje': 'CARGA INICIAL COMPLETADA'
        }
    
    def generar_dashboard(self):
        """Crear dashboard resumen"""
        # Resumen general
        activos = len(self.maestra[self.maestra['FECHA_BAJA'].isna()])
        inactivos = len(self.maestra[self.maestra['FECHA_BAJA'].notna()])
        
        resumen = {
            'Total Usuarios Históricos': f"{len(self.maestra):,}",
            'Activos Actuales': f"{activos:,}",
            'Inactivos (Bajas)': f"{inactivos:,}",
            'Tiempo Promedio Permanencia': f"{round(self.maestra['TOTAL_SEMANAS'].mean(), 1) if len(self.maestra) > 0 else 0} semanas",
            'Semanas Monitoreadas': len(self.control)
        }
        
        # Top estados
        top_estados = self.maestra['ESTADO_ACTUAL'].value_counts().head(5)
        
        # Evolución semanal
        evolucion = self.control.tail(12) if len(self.control) > 0 else pd.DataFrame()
        
        return resumen, top_estados, evolucion