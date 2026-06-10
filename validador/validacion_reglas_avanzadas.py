"""
Motor completo de validación RPED - Resolución 202
Implementa las 406 reglas del Excel GS-SW-0002_GUIA (hoja Controles RPED).
Dividido en dos módulos para mantenimiento: reglas_parte1.py y reglas_parte2.py
"""
from reglas_parte1 import reglas_parte1
from reglas_parte2 import reglas_parte2

def validar_reglas_avanzadas(campos, num_linea, fecha_corte, id_paciente=''):
    """Ejecuta TODAS las reglas de negocio sobre una línea del reporte."""
    errores = []
    errores.extend(reglas_parte1(campos, num_linea, fecha_corte, id_paciente))
    errores.extend(reglas_parte2(campos, num_linea, fecha_corte, id_paciente))
    return errores
