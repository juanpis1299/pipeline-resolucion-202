# Pipeline Resolución 202 — ETL y Analítica de Salud Pública

> **EN:** End-to-end ETL pipeline for Colombia's Resolution 202 health reporting: multi-payer (EPS) data consolidation, ministry-rule validation engine, vaccination (PAI) indicators, and Power BI dashboards. Built with Python (pandas/openpyxl).

Pipeline completo de datos para el reporte de la **Resolución 202 de 2021** (Ministerio de Salud, Colombia) en una IPS pública: desde la recolección de archivos crudos de múltiples EPS hasta los tableros de Power BI con indicadores de Protección Específica y Detección Temprana.

## ¿Qué problema resuelve?

Cada mes la institución debe consolidar, validar y reportar miles de registros de actividades en salud provenientes de 4 EPS (Sanitas, Famisanar, Coosalud, Mallamas), cada una con formatos, encabezados y codificaciones distintas. Hacerlo a mano tomaba días y generaba rechazos por errores de formato. Este pipeline lo automatiza por completo.

## Arquitectura

```
Archivos crudos EPS (.xlsx)          Reglas del Ministerio (instructivo RPED)
        │                                        │
        ▼                                        ▼
  [etl/] limpieza y                    [validador/] motor de reglas:
  consolidación multi-EPS              longitudes, tipos, valores permitidos,
        │                              imputación de comodines
        ▼                                        │
  Histórico consolidado ──────────────► TXT oficial pipe-delimited + reporte de errores
        │
        ├──► [vacunacion_pai/] indicadores del Programa Ampliado de Inmunizaciones
        │
        └──► Modelo para Power BI (dashboards .pbix)
```

## Módulos

| Módulo | Descripción |
|---|---|
| `etl/` | Consolidación del histórico 202 por EPS: normalización de encabezados (mojibake, tildes, duplicados `.1/.2` de pandas), clasificación de columnas demográficas vs. actividades, agregación mensual |
| `validador/` | Motor de reglas que valida el archivo plano contra el instructivo oficial del Ministerio y genera reporte de errores campo a campo |
| `vacunacion_pai/` | Unificación de bases de vacunación 2026, indicadores PAI por unidad y por contrato cápita |
| `famisanar/` | Sistema de histórico de afiliados con base maestra, control semanal y tasas de retención (clase `HistoricoFamisanar`) |
| `docs/` | Diagramas del flujo del proceso |

## Detalles técnicos destacados

- **Normalización robusta de encabezados:** corrección de mojibake (doble codificación UTF-8/Latin-1), eliminación de sufijos de columnas duplicadas y mapeo canónico de nombres de vacunas.
- **Motor de reglas data-driven:** las reglas de validación se cargan desde el instructivo oficial (no están quemadas en el código), de modo que un cambio normativo solo requiere actualizar el archivo de reglas.
- **Imputación de comodines:** cuando un campo obligatorio viene vacío, se imputa el valor comodín que define la norma según el tipo de variable.
- **Salida oficial:** archivo TXT pipe-delimited con codificación `utf-8-sig`, listo para el prevalidador del Ministerio.

## 🚀 Demo ejecutable (datos 100% sintéticos)

Puedes probar el validador completo sin datos reales:

```bash
pip install -r requirements.txt
cd validador
python generar_datos_sinteticos.py   # crea EJEMPLO_202.xlsx: 200 pacientes ficticios, 10 con errores inyectados
python VALIDACION.py                 # exporta a TXT oficial, imputa comodines y audita
```

Salida esperada: el validador genera el archivo plano oficial, **auto-corrige** lo corregible (nombres con tildes/minúsculas) y reporta en `Reporte_Errores_Validacion.txt` exactamente los errores inyectados — formato de fecha inválido, longitudes de documento incoherentes con el tipo, campos numéricos con letras — citando línea, variable y regla del Ministerio que se incumple.

El generador (`validador/generar_datos_sinteticos.py`) produce registros coherentes con las **406 reglas cruzadas** del instructivo (gestación por edad/sexo, escalas de desarrollo por edad, micronutrientes por edad en meses, tamizajes por sexo), por lo que también sirve como documentación ejecutable de la norma.

## Datos

Este repositorio contiene **solo código** y el anexo técnico público de la norma (`validador/hoja_anexo.txt`). Los datos reales son información personal de pacientes protegida por la Ley 1581 de 2012 (habeas data) y nunca se versionan. El `.gitignore` excluye todos los formatos de datos.

## Stack

Python 3.10+ · pandas · numpy · openpyxl · Power BI

```bash
pip install -r requirements.txt
```

Cada script documenta su uso en el encabezado; las rutas de entrada se configuran en la sección `CONFIGURACION` de cada uno.
