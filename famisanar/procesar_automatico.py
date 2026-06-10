from sistema_famisanar import HistoricoFamisanar
import os
import glob
import time

# Configurar rutas
CARPETA_BASES = r"C:\JJ\FAMISANAR_HISTORICO\01_BASES_SEMANALES"
CARPETA_PROCESADAS = r"C:\JJ\FAMISANAR_HISTORICO\02_BASES_PROCESADAS"
RUTA_MAESTRA = r"C:\JJ\FAMISANAR_HISTORICO\03_BASE_MAESTRA\HISTORICO_FAMISANAR.xlsx"

def crear_directorios():
    """Crear directorios si no existen"""
    for carpeta in [CARPETA_BASES, CARPETA_PROCESADAS, os.path.dirname(RUTA_MAESTRA)]:
        os.makedirs(carpeta, exist_ok=True)
        print(f"   ✓ Carpeta verificada: {carpeta}")

def main():
    print("=" * 70)
    print("SISTEMA DE HISTÓRICO FAMISANAR - PROCESADOR AUTOMÁTICO")
    print("=" * 70)
    print("✅ Soporta archivos: .xlsx (Excel moderno) y .xls (Excel antiguo)")
    print("=" * 70)
    
    # Crear directorios necesarios
    print("\n📁 Verificando estructura de carpetas...")
    crear_directorios()
    
    # Inicializar sistema
    print("\n📊 Inicializando sistema histórico...")
    historico = HistoricoFamisanar(RUTA_MAESTRA)
    
    # Buscar archivos Excel en la carpeta (xlsx y xls)
    print(f"\n🔍 Buscando archivos en: {CARPETA_BASES}")
    archivos_xlsx = glob.glob(os.path.join(CARPETA_BASES, "*.xlsx"))
    archivos_xls = glob.glob(os.path.join(CARPETA_BASES, "*.xls"))
    archivos = archivos_xlsx + archivos_xls
    
    # Ordenar por fecha de modificación (más antiguo primero)
    archivos.sort(key=os.path.getmtime)
    
    if not archivos:
        print("❌ No hay archivos para procesar")
        print(f"   Coloca archivos Excel (.xls o .xlsx) en:")
        print(f"   {CARPETA_BASES}")
        print("\n📝 Puedes arrastrar y soltar archivos en esa carpeta")
        return
    
    print(f"✅ Encontrados {len(archivos)} archivos para procesar")
    print(f"   📄 .xlsx: {len(archivos_xlsx)} archivos")
    print(f"   📄 .xls: {len(archivos_xls)} archivos")
    print("-" * 50)
    
    # Mostrar lista de archivos
    for i, archivo in enumerate(archivos, 1):
        nombre = os.path.basename(archivo)
        extension = os.path.splitext(archivo)[1].lower()
        tamaño = os.path.getsize(archivo) / 1024  # KB
        print(f"   {i:2d}. {nombre[:50]:50} [{extension}] {tamaño:7.1f} KB")
    
    print("-" * 50)
    
    # Preguntar confirmación
    respuesta = input(f"\n⚠️  ¿Procesar {len(archivos)} archivos? (s/n): ").lower()
    if respuesta != 's':
        print("\n⏹️  Proceso cancelado por el usuario")
        return
    
    # Contadores
    procesados = 0
    errores = 0
    
    # Procesar cada archivo
    for i, archivo in enumerate(archivos, 1):
        nombre_archivo = os.path.basename(archivo)
        extension = os.path.splitext(archivo)[1].lower()
        
        print(f"\n{'='*60}")
        print(f"📦 PROCESANDO ARCHIVO {i}/{len(archivos)}")
        print(f"{'='*60}")
        print(f"📄 Archivo: {nombre_archivo}")
        print(f"📁 Tipo: {extension}")
        print(f"📏 Tamaño: {os.path.getsize(archivo) / 1024:.1f} KB")
        
        try:
            # Iniciar temporizador
            inicio = time.time()
            
            # Procesar la base
            reporte = historico.procesar_semana(archivo, numero_semana=nombre_archivo)
            
            # Calcular tiempo
            tiempo = time.time() - inicio
            
            # Mostrar resultados
            print(f"\n✅ PROCESADO EXITOSAMENTE")
            print(f"   ⏱️  Tiempo: {tiempo:.2f} segundos")
            print(f"   👥 Nuevos: {reporte['nuevos_semana']:,}")
            print(f"   👥 Bajas: {reporte['bajas_semana']:,}")
            print(f"   👥 Mantenidos: {reporte['mantenidos_semana']:,}")
            print(f"   📊 Tasa retención: {reporte['tasa_retencion']}%")
            
            # Mover archivo procesado
            try:
                nuevo_nombre = os.path.join(CARPETA_PROCESADAS, nombre_archivo)
                os.rename(archivo, nuevo_nombre)
                print(f"   📦 Movido a procesados: {CARPETA_PROCESADAS}")
            except Exception as e_move:
                print(f"   ⚠️  No se pudo mover el archivo: {e_move}")
                # Intentar copiar en lugar de mover
                try:
                    import shutil
                    shutil.copy2(archivo, os.path.join(CARPETA_PROCESADAS, nombre_archivo))
                    os.remove(archivo)
                    print(f"   📦 Copiado y eliminado original")
                except:
                    print(f"   ❌ No se pudo copiar/eliminar, dejar en lugar original")
            
            procesados += 1
            
        except Exception as e:
            print(f"\n❌ ERROR PROCESANDO ARCHIVO")
            print(f"   Mensaje: {str(e)[:200]}")
            print(f"   ⚠️  Este archivo NO se moverá a procesados")
            print(f"   📌 Se salta este archivo, continuando con los demás...")
            errores += 1
    
    # Mostrar resumen final
    print("\n" + "="*70)
    print("📊 RESUMEN FINAL DEL PROCESO")
    print("="*70)
    
    print(f"\n📈 ESTADÍSTICAS DE PROCESAMIENTO:")
    print(f"   ✅ Archivos procesados exitosamente: {procesados}")
    print(f"   ❌ Archivos con errores: {errores}")
    print(f"   📁 Total archivos encontrados: {len(archivos)}")
    
    if procesados > 0:
        print(f"\n📊 RESUMEN DEL HISTÓRICO ACTUAL:")
        resumen, estados, evolucion = historico.generar_dashboard()
        
        for key, value in resumen.items():
            print(f"   {key}: {value}")
        
        # Mostrar últimos movimientos
        if not evolucion.empty and len(evolucion) > 0:
            print(f"\n📅 ÚLTIMOS MOVIMIENTOS:")
            ultimas = evolucion.tail(3)
            for _, fila in ultimas.iterrows():
                print(f"   📆 {fila['SEMANA'][:20]:20} | +{fila['NUEVOS']:4} | -{fila['BAJAS']:4} | 📊 {fila['TASA_RETENCION']}%")
    
    print("\n" + "="*70)
    print("🎯 PROCESO COMPLETADO")
    print("="*70)
    
    if errores > 0:
        print(f"\n⚠️  ALERTA: {errores} archivos tuvieron errores")
        print(f"   Revisa los mensajes de error arriba")
        print(f"   Los archivos con errores quedaron en: {CARPETA_BASES}")
    
    print(f"\n📁 Base maestra actualizada en:")
    print(f"   {RUTA_MAESTRA}")
    print(f"\n📁 Archivos procesados movidos a:")
    print(f"   {CARPETA_PROCESADAS}")
    
    print(f"\n✅ ¡Listo! Presiona Enter para salir...")
    input()

if __name__ == "__main__":
    main()
    