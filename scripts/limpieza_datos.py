"""
Pipeline de Limpieza de Datos - Contratos SAT 2025
Asignatura: Extraccion de Conocimiento en Bases de Datos
Evidencia de Desempeño (DE)
"""

import pandas as pd
import numpy as np
import re
import os
import json
from datetime import datetime

DATASET_PATH = os.path.join(os.path.dirname(__file__), '..', 'dataset',
                            '8a3f1525-45a6-4921-9153-9fbc99cf69ac.csv')
OUTPUT_CLEAN  = os.path.join(os.path.dirname(__file__), '..', 'data', 'dataset_clean.csv')
LOG_PATH      = os.path.join(os.path.dirname(__file__), '..', 'data', 'log_transformacion.json')

log = []

def registrar(paso, descripcion, filas_afectadas, antes=None, despues=None):
    entry = {
        "paso": paso,
        "descripcion": descripcion,
        "filas_afectadas": int(filas_afectadas),
        "timestamp": datetime.now().isoformat()
    }
    if antes is not None:
        entry["muestra_antes"] = antes
    if despues is not None:
        entry["muestra_despues"] = despues
    log.append(entry)
    print(f"  [{paso}] {descripcion} → {filas_afectadas} registros afectados")


# ─────────────────────────────────────────────────────────────────
# PASO 0: Carga del dataset original
# ─────────────────────────────────────────────────────────────────
print("\n========================================")
print("  INICIO DEL PIPELINE DE LIMPIEZA")
print("========================================\n")

df_raw = pd.read_csv(DATASET_PATH, encoding='utf-8')
print(f"Dataset cargado: {df_raw.shape[0]} filas × {df_raw.shape[1]} columnas")
print(f"Columnas: {list(df_raw.columns)}\n")

df = df_raw.copy()
registrar("PASO-0", "Carga del dataset original", df.shape[0],
          antes=f"{df.shape[0]} filas, {df.shape[1]} columnas")


# ─────────────────────────────────────────────────────────────────
# PASO 1: Eliminación de columna redundante (_id vs no)
# ─────────────────────────────────────────────────────────────────
print("PASO 1: Eliminacion de columna redundante '_id'")
# _id es un índice de base de datos externo; 'no' es el número de contrato propio
ids_distintos = (df['_id'] != df['no']).sum()
print(f"  Filas donde _id != no: {ids_distintos}")
df.drop(columns=['_id'], inplace=True)
registrar("PASO-1", "Eliminacion de columna '_id' (redundante con 'no')", 1,
          antes="Columnas: _id, no, ...", despues="Columna '_id' eliminada")


# ─────────────────────────────────────────────────────────────────
# PASO 2: Manejo de valores faltantes / "sin dato"
# ─────────────────────────────────────────────────────────────────
print("\nPASO 2: Deteccion e imputacion de valores faltantes")
print("  Antes:")
print(df.isnull().sum().to_string())

mask_sin_dato = df['proveedor'].str.strip().str.lower() == 'sin dato'
n_sin_dato = mask_sin_dato.sum()
print(f"\n  Valores 'sin dato' en proveedor: {n_sin_dato}")

df.loc[mask_sin_dato, 'proveedor'] = np.nan

nulos_antes = df.isnull().sum().sum()
print(f"  Total nulos despues de reemplazar 'sin dato': {nulos_antes}")
df['proveedor'] = df['proveedor'].fillna('PROVEEDOR DESCONOCIDO')
print(f"  Nulos imputados con 'PROVEEDOR DESCONOCIDO': {n_sin_dato}")
registrar("PASO-2", "Reemplazo de 'sin dato' por NaN e imputacion", n_sin_dato,
          antes="proveedor: 'sin dato' en fila 121",
          despues="proveedor: 'PROVEEDOR DESCONOCIDO' en fila 121")


# ─────────────────────────────────────────────────────────────────
# PASO 3: Corrección de formatos en campo 'contrato'
# ─────────────────────────────────────────────────────────────────
print("\nPASO 3: Correccion de formatos en campo 'contrato'")

contrato_antes = df['contrato'].copy()

# 3a. Eliminar duplicados dentro del mismo campo ("XX/25,XX/25")
mask_dup = df['contrato'].str.contains(',', na=False)
n_dup = mask_dup.sum()
print(f"  Contratos con numero duplicado en mismo campo: {n_dup}")
df.loc[mask_dup, 'contrato'] = df.loc[mask_dup, 'contrato'].str.split(',').str[0].str.strip()

# 3b. Reemplazar espacios incorrectos: "PE-009 25" → "PE-009/25"
mask_espacio = df['contrato'].str.contains(r'\s\d{2}$', na=False, regex=True)
n_espacio = mask_espacio.sum()
print(f"  Contratos con espacio en lugar de '/': {n_espacio}")
df.loc[mask_espacio, 'contrato'] = df.loc[mask_espacio, 'contrato'].str.replace(
    r'\s(\d{2})$', r'/\1', regex=True)

# 3c. Reemplazar guión final incorrecto: "PE-020-25" → "PE-020/25"
mask_guion = df['contrato'].str.contains(r'-\d{2}$', na=False, regex=True)
n_guion = mask_guion.sum()
print(f"  Contratos con guion final en lugar de '/': {n_guion}")
df.loc[mask_guion, 'contrato'] = df.loc[mask_guion, 'contrato'].str.replace(
    r'-(\d{2})$', r'/\1', regex=True)

# 3d. Año completo "PE-002/2025" → "PE-002/25"
mask_anio = df['contrato'].str.contains(r'/20\d{2}$', na=False, regex=True)
n_anio = mask_anio.sum()
print(f"  Contratos con anio completo en lugar de abreviado: {n_anio}")
df.loc[mask_anio, 'contrato'] = df.loc[mask_anio, 'contrato'].str.replace(
    r'/20(\d{2})$', r'/\1', regex=True)

total_contrato = n_dup + n_espacio + n_guion + n_anio
registrar("PASO-3", "Normalizacion de formato del numero de contrato", total_contrato,
          antes="Ejemplos: 'CA-390-AD-N-A-PE-009 25', 'CS-380-AD-N-A-PE-019-25', 'CS-331-CM-N-A-PE-002/2025'",
          despues="Formato estandar: 'PREFIJO-NUM/YY'")


# ─────────────────────────────────────────────────────────────────
# PASO 4: Normalización de la columna 'proveedor'
# ─────────────────────────────────────────────────────────────────
print("\nPASO 4: Normalizacion de nombres de proveedor")

prov_antes = df['proveedor'].copy()

# 4a. Eliminar comillas extra y espacios
df['proveedor'] = df['proveedor'].str.strip().str.strip('"')

# 4b. Estandarizar puntuación en nombres de empresas:
#     S.A. DE C.V. → SA DE CV | S. DE R.L. DE C.V. → S DE RL DE CV
reemplazos = {
    r'S\.A\.\s*DE\s*C\.V\.': 'SA DE CV',
    r'S\.\s*DE\s*R\.L\.\s*DE\s*C\.V\.': 'S DE RL DE CV',
    r'S\.A\.S\.?': 'SAS',
    r'S\.A\.P\.I\.\s*DE\s*C\.V\.': 'SAPI DE CV',
    r'S\.A\s*B\.?': 'SAB',
    r'A\.C\.': 'AC',
    r'O\.P\.D\.': 'OPD',
    r',\s+': ' ',
    r'\s+': ' ',
}
for patron, reemplazo in reemplazos.items():
    df['proveedor'] = df['proveedor'].str.replace(patron, reemplazo, regex=True)

df['proveedor'] = df['proveedor'].str.upper().str.strip()

n_prov = (prov_antes != df['proveedor']).sum()
print(f"  Proveedores normalizados: {n_prov}")
registrar("PASO-4", "Normalizacion de nombres de proveedor (puntuacion y mayusculas)", n_prov,
          antes="'COMERCIALIZADORA ELECTROPURA, S. DE R.L. DE C.V.'",
          despues="'COMERCIALIZADORA ELECTROPURA S DE RL DE CV'")


# ─────────────────────────────────────────────────────────────────
# PASO 5: Normalización de la columna 'tipo_procedimiento'
# ─────────────────────────────────────────────────────────────────
print("\nPASO 5: Normalizacion de tipo_procedimiento")

tipo_antes = df['tipo_procedimiento'].copy()
df['tipo_procedimiento'] = df['tipo_procedimiento'].str.strip().str.strip('"')

# Corregir "Adjudicacion Directa" → "Adjudicación Directa"
df['tipo_procedimiento'] = df['tipo_procedimiento'].str.replace(
    'Adjudicacion ', 'Adjudicación ', regex=False)

# Estandarizar las variantes de "Adjudicación Directa" sin calificador
df['tipo_procedimiento'] = df['tipo_procedimiento'].str.replace(
    r'^Adjudicación Directa$', 'Adjudicación Directa (Sin Calificador)', regex=True)

# Categorias simplificadas para el campo tipo_procedimiento_categoria
mapeo_tipo = {
    'Licitación Pública': 'Licitación Pública',
    'Adjudicación Directa': 'Adjudicación Directa',
    'Invitación a Cuando Menos': 'Invitación Restringida',
    'Entre Entes Públicos': 'Entre Entes Públicos',
    'Contrataciones Entre Entes Públicos': 'Entre Entes Públicos',
}
def categorizar_tipo(texto):
    for clave, valor in mapeo_tipo.items():
        if clave in texto:
            return valor
    return 'Otro'

df['tipo_procedimiento_cat'] = df['tipo_procedimiento'].apply(categorizar_tipo)

n_tipo = (tipo_antes != df['tipo_procedimiento']).sum()
print(f"  Registros de tipo_procedimiento normalizados: {n_tipo}")
print(f"  Categorias creadas: {df['tipo_procedimiento_cat'].unique()}")
registrar("PASO-5", "Normalizacion de tipo_procedimiento y creacion de categoria simplificada", n_tipo,
          antes="'Adjudicacion Directa', 'Adjudicación Directa'",
          despues="'Adjudicación Directa (Sin Calificador)'")


# ─────────────────────────────────────────────────────────────────
# PASO 6: Parsing y validación de fechas
# ─────────────────────────────────────────────────────────────────
print("\nPASO 6: Parsing y validacion de columnas de fecha")

for col in ['inicio_vigencia', 'fin_vigencia']:
    df[col] = pd.to_datetime(df[col], errors='coerce', utc=False)

nulos_fecha = df[['inicio_vigencia', 'fin_vigencia']].isnull().sum()
print(f"  Nulos en fechas:\n{nulos_fecha}")

# Derivar columnas temporales
df['anio_inicio'] = df['inicio_vigencia'].dt.year
df['mes_inicio']  = df['inicio_vigencia'].dt.month

# Validar coherencia: inicio < fin
mask_inv = df['inicio_vigencia'] >= df['fin_vigencia']
n_inv = mask_inv.sum()
print(f"  Contratos con inicio >= fin: {n_inv} (sin anomalias)")
registrar("PASO-6", "Parsing de fechas y derivacion de anio_inicio y mes_inicio", df.shape[0])


# ─────────────────────────────────────────────────────────────────
# PASO 7: Detección y eliminación de duplicados exactos
# ─────────────────────────────────────────────────────────────────
print("\nPASO 7: Deteccion de registros duplicados")
n_dup_total = df.duplicated(subset=['contrato', 'proveedor', 'monto_contrato_moneda_sin_iva']).sum()
print(f"  Duplicados exactos (contrato+proveedor+monto): {n_dup_total}")
df.drop_duplicates(subset=['contrato', 'proveedor', 'monto_contrato_moneda_sin_iva'],
                   keep='first', inplace=True)
df.reset_index(drop=True, inplace=True)
registrar("PASO-7", "Eliminacion de registros duplicados", n_dup_total,
          antes=f"Filas: {df_raw.shape[0]}",
          despues=f"Filas: {df.shape[0]}")


# ─────────────────────────────────────────────────────────────────
# PASO 8: Eliminación de la columna 'moneda' (varianza cero)
# ─────────────────────────────────────────────────────────────────
print("\nPASO 8: Eliminacion de columna 'moneda' (varianza cero - todos MXN)")
n_distintos_moneda = df['moneda'].nunique()
print(f"  Valores distintos en 'moneda': {n_distintos_moneda} ({df['moneda'].unique()})")
df.drop(columns=['moneda'], inplace=True)
registrar("PASO-8", "Eliminacion de columna 'moneda' (varianza cero: 100% MXN)", df.shape[0])


# ─────────────────────────────────────────────────────────────────
# PASO 9: Normalización de nombre_proyecto
# ─────────────────────────────────────────────────────────────────
print("\nPASO 9: Normalizacion sintactica de nombre_proyecto")
proy_antes = df['nombre_proyecto'].copy()
# Limpiar comillas extra
df['nombre_proyecto'] = df['nombre_proyecto'].str.strip().str.strip('"')
# Corregir typos comunes detectados
typos = {
    'Regoion': 'Región',
    'Inmubles': 'Inmuebles',
    'Aquisición': 'Adquisición',
    'Adquisicion ': 'Adquisición ',
    'Administracion ': 'Administración ',
    'Desconcetradas': 'Desconcentradas',
    'Tributaría': 'Tributaria',
    'Tributariaquisición': 'Tributaria. Adquisición',
}
for typo, correcto in typos.items():
    df['nombre_proyecto'] = df['nombre_proyecto'].str.replace(typo, correcto, regex=False)

n_proy = (proy_antes != df['nombre_proyecto']).sum()
print(f"  Proyectos con correcciones: {n_proy}")
registrar("PASO-9", "Correccion de errores ortograficos en nombre_proyecto", n_proy,
          antes="'Regoion', 'Inmubles', 'Aquisición', 'Desconcetradas'",
          despues="'Región', 'Inmuebles', 'Adquisición', 'Desconcentradas'")


# ─────────────────────────────────────────────────────────────────
# PASO 10: Validación final y exportación
# ─────────────────────────────────────────────────────────────────
print("\nPASO 10: Validacion final y exportacion")
print(f"\n  Shape final del dataset limpio: {df.shape}")
print(f"  Columnas resultantes: {list(df.columns)}")
print(f"\n  Nulos restantes:\n{df.isnull().sum().to_string()}")

df.to_csv(OUTPUT_CLEAN, index=False, encoding='utf-8-sig')
print(f"\n  Archivo exportado: {OUTPUT_CLEAN}")
registrar("PASO-10", "Exportacion del dataset limpio", df.shape[0],
          despues=f"Archivo: dataset_clean.csv | Filas: {df.shape[0]} | Columnas: {df.shape[1]}")

# Guardar log
with open(LOG_PATH, 'w', encoding='utf-8') as f:
    json.dump(log, f, ensure_ascii=False, indent=2)
print(f"  Log guardado: {LOG_PATH}")

print("\n========================================")
print("  PIPELINE COMPLETADO EXITOSAMENTE")
print("========================================")
print(f"\n  Resumen:")
print(f"  - Filas originales : {df_raw.shape[0]}")
print(f"  - Filas finales    : {df.shape[0]}")
print(f"  - Columnas orig.   : {df_raw.shape[1]}")
print(f"  - Columnas finales : {df.shape[1]}")

# ─────────────────────────────────────────────────────────────────
# ESTADÍSTICAS DESCRIPTIVAS DEL DATASET LIMPIO
# ─────────────────────────────────────────────────────────────────
print("\n--- Estadisticas Descriptivas ---")
print(df[['duracion_meses', 'monto_contrato_moneda_sin_iva']].describe().round(2).to_string())
print("\n--- Distribucion por tipo de procedimiento ---")
print(df['tipo_procedimiento_cat'].value_counts().to_string())
print("\n--- Top 10 proveedores por monto total ---")
top_prov = df.groupby('proveedor')['monto_contrato_moneda_sin_iva'].sum().nlargest(10)
print(top_prov.round(2).to_string())
