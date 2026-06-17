"""
Seleccion de Caracteristicas - Contratos SAT 2025
Asignatura: Extraccion de Conocimiento en Bases de Datos
Evidencia Autonoma (AU)

Metodos aplicados:
  - Umbral de Varianza (Variance Threshold) para variables numericas
  - Coeficiente de Correlacion de Pearson para variables numericas
  - Prueba Chi-Cuadrado (x2) para variables categoricas
  - Importancia por Random Forest (embedded method)
"""

import pandas as pd
import numpy as np
import os
import json
import warnings
warnings.filterwarnings('ignore')

from scipy import stats
from scipy.stats import chi2_contingency
from sklearn.preprocessing import LabelEncoder
from sklearn.ensemble import RandomForestRegressor
from sklearn.feature_selection import VarianceThreshold

try:
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import seaborn as sns
    PLOTS = True
except Exception:
    PLOTS = False

CLEAN_PATH   = os.path.join(os.path.dirname(__file__), '..', 'data', 'dataset_clean.csv')
OUTPUT_FINAL = os.path.join(os.path.dirname(__file__), '..', 'data', 'dataset_final_features.csv')
PLOTS_DIR    = os.path.join(os.path.dirname(__file__), '..', 'data', 'plots')
RESULTS_PATH = os.path.join(os.path.dirname(__file__), '..', 'data', 'resultados_seleccion.json')

os.makedirs(PLOTS_DIR, exist_ok=True)

resultados = {}

print("\n========================================")
print("  INICIO DE SELECCION DE CARACTERISTICAS")
print("========================================\n")

# ─────────────────────────────────────────────────────────────────
# Carga del dataset limpio
# ─────────────────────────────────────────────────────────────────
df = pd.read_csv(CLEAN_PATH, encoding='utf-8-sig',
                 parse_dates=['inicio_vigencia', 'fin_vigencia'])
print(f"Dataset cargado: {df.shape[0]} filas × {df.shape[1]} columnas")
print(f"Columnas: {list(df.columns)}\n")

TARGET = 'monto_contrato_moneda_sin_iva'


# ─────────────────────────────────────────────────────────────────
# METODO 1: Umbral de Varianza
# ─────────────────────────────────────────────────────────────────
print("METODO 1: Umbral de Varianza (Variance Threshold)")
print("-" * 50)

numericas = ['duracion_meses', 'monto_contrato_moneda_sin_iva',
             'anio_inicio', 'mes_inicio', 'no']
df_num = df[numericas].dropna()

varianzas = df_num.var()
print("  Varianzas por columna numerica:")
for col, var in varianzas.items():
    print(f"    {col}: {var:.4f}")

UMBRAL_VAR = 1.0
seleccionadas_var = varianzas[varianzas >= UMBRAL_VAR].index.tolist()
descartadas_var = varianzas[varianzas < UMBRAL_VAR].index.tolist()
print(f"\n  Umbral aplicado: {UMBRAL_VAR}")
print(f"  Seleccionadas  : {seleccionadas_var}")
print(f"  Descartadas    : {descartadas_var}")
resultados['varianza'] = {
    'umbral': UMBRAL_VAR,
    'varianzas': varianzas.round(4).to_dict(),
    'seleccionadas': seleccionadas_var,
    'descartadas': descartadas_var
}


# ─────────────────────────────────────────────────────────────────
# METODO 2: Correlacion de Pearson
# ─────────────────────────────────────────────────────────────────
print("\nMETODO 2: Correlacion de Pearson")
print("-" * 50)

corr_matrix = df_num.corr(method='pearson')
print("  Matriz de correlacion con el target (monto_contrato_moneda_sin_iva):")
corr_target = corr_matrix[TARGET].drop(TARGET).sort_values(key=abs, ascending=False)
print(corr_target.round(4).to_string())

# Calcular p-values de Pearson
p_values_pearson = {}
for col in df_num.columns:
    if col != TARGET:
        datos_col = df_num[[col, TARGET]].dropna()
        r, p = stats.pearsonr(datos_col[col], datos_col[TARGET])
        p_values_pearson[col] = {'r': round(float(r), 4), 'p_value': round(float(p), 4)}
        sig = "SIGNIFICATIVA" if p < 0.05 else "no significativa"
        print(f"    {col}: r={r:.4f}, p={p:.4f} → {sig}")

resultados['pearson'] = {
    'correlaciones': corr_target.round(4).to_dict(),
    'p_values': p_values_pearson
}

# Columnas con alta correlacion entre si (multicolinealidad)
UMBRAL_CORR_ALTA = 0.85
pares_alta_corr = []
cols = [c for c in corr_matrix.columns if c != TARGET]
for i in range(len(cols)):
    for j in range(i+1, len(cols)):
        c = abs(corr_matrix.loc[cols[i], cols[j]])
        if c >= UMBRAL_CORR_ALTA:
            pares_alta_corr.append((cols[i], cols[j], round(float(c), 4)))
            print(f"  Alta correlacion entre '{cols[i]}' y '{cols[j]}': {c:.4f}")
if not pares_alta_corr:
    print("  No se detectaron pares con alta multicolinealidad (>= 0.85)")
resultados['pearson']['alta_correlacion_entre_features'] = pares_alta_corr

# Guardar heatmap
if PLOTS:
    fig, ax = plt.subplots(figsize=(8, 6))
    sns.heatmap(corr_matrix, annot=True, fmt='.2f', cmap='RdYlGn',
                linewidths=0.5, ax=ax, center=0)
    ax.set_title('Matriz de Correlacion de Pearson\nContratos SAT 2025', fontsize=13)
    plt.tight_layout()
    fig.savefig(os.path.join(PLOTS_DIR, 'heatmap_pearson.png'), dpi=150)
    plt.close()
    print("\n  Heatmap guardado: plots/heatmap_pearson.png")


# ─────────────────────────────────────────────────────────────────
# METODO 3: Chi-Cuadrado para variables categoricas
# ─────────────────────────────────────────────────────────────────
print("\nMETODO 3: Prueba Chi-Cuadrado (categoricas vs monto discretizado)")
print("-" * 50)

# Discretizar el target en cuartiles para la prueba Chi2
df['monto_cuartil'] = pd.qcut(df[TARGET], q=4, labels=['Q1','Q2','Q3','Q4'])

categoricas_chi2 = ['tipo_procedimiento_cat', 'anio_inicio', 'mes_inicio']

chi2_results = {}
for col in categoricas_chi2:
    tabla = pd.crosstab(df[col], df['monto_cuartil'])
    chi2, p, dof, expected = chi2_contingency(tabla)
    sig = "SIGNIFICATIVA" if p < 0.05 else "no significativa"
    print(f"  {col}: chi2={chi2:.2f}, p={p:.4f}, gl={dof} → {sig}")
    chi2_results[col] = {
        'chi2': round(float(chi2), 4),
        'p_value': round(float(p), 4),
        'grados_libertad': int(dof),
        'significativa': p < 0.05
    }
resultados['chi2'] = chi2_results

# Grafico de barras por categoria
if PLOTS:
    fig, axes = plt.subplots(1, 2, figsize=(14, 5))
    for i, col in enumerate(['tipo_procedimiento_cat', 'mes_inicio']):
        df_aux = df.groupby(col)[TARGET].mean().sort_values(ascending=False)
        df_aux.plot(kind='bar', ax=axes[i], color='steelblue', edgecolor='black')
        axes[i].set_title(f'Monto Promedio por {col}\n(p={chi2_results.get(col, {}).get("p_value","N/A")})', fontsize=11)
        axes[i].set_ylabel('Monto Promedio (MXN)')
        axes[i].tick_params(axis='x', rotation=30)
    plt.tight_layout()
    fig.savefig(os.path.join(PLOTS_DIR, 'chi2_categorias.png'), dpi=150)
    plt.close()
    print("  Grafico chi2 guardado: plots/chi2_categorias.png")


# ─────────────────────────────────────────────────────────────────
# METODO 4: Importancia por Random Forest (Embedded)
# ─────────────────────────────────────────────────────────────────
print("\nMETODO 4: Importancia por Random Forest")
print("-" * 50)

features_rf = ['no', 'duracion_meses', 'anio_inicio', 'mes_inicio']
le = LabelEncoder()
df_rf = df[features_rf + [TARGET]].dropna().copy()
df_rf['tipo_proc_enc'] = le.fit_transform(df['tipo_procedimiento_cat'].fillna('Otro'))
features_rf_full = features_rf + ['tipo_proc_enc']

X = df_rf[features_rf_full]
y = df_rf[TARGET]

rf = RandomForestRegressor(n_estimators=200, random_state=42, max_depth=8)
rf.fit(X, y)

importancias = pd.Series(rf.feature_importances_, index=features_rf_full).sort_values(ascending=False)
print("  Importancia relativa de cada variable:")
for feat, imp in importancias.items():
    print(f"    {feat}: {imp:.4f} ({imp*100:.1f}%)")

UMBRAL_RF = 0.05
seleccionadas_rf = importancias[importancias >= UMBRAL_RF].index.tolist()
descartadas_rf   = importancias[importancias < UMBRAL_RF].index.tolist()
print(f"\n  Umbral RF: {UMBRAL_RF}")
print(f"  Seleccionadas: {seleccionadas_rf}")
print(f"  Descartadas  : {descartadas_rf}")
resultados['random_forest'] = {
    'importancias': importancias.round(4).to_dict(),
    'umbral': UMBRAL_RF,
    'seleccionadas': seleccionadas_rf,
    'descartadas': descartadas_rf
}

if PLOTS:
    fig, ax = plt.subplots(figsize=(8, 5))
    importancias.plot(kind='barh', ax=ax, color='teal', edgecolor='black')
    ax.axvline(x=UMBRAL_RF, color='red', linestyle='--', label=f'Umbral = {UMBRAL_RF}')
    ax.set_title('Importancia de Variables - Random Forest\nContratos SAT 2025', fontsize=12)
    ax.set_xlabel('Importancia relativa')
    ax.legend()
    plt.tight_layout()
    fig.savefig(os.path.join(PLOTS_DIR, 'rf_importancia.png'), dpi=150)
    plt.close()
    print("  Grafico RF guardado: plots/rf_importancia.png")


# ─────────────────────────────────────────────────────────────────
# DECISION FINAL: Columnas seleccionadas
# ─────────────────────────────────────────────────────────────────
print("\n========================================")
print("  DECISION FINAL DE SELECCION")
print("========================================")

"""
Criterios de descarte:
  - 'no'          : identificador sin poder predictivo real (corr con monto ≈ 0)
  - 'anio_inicio' : poca varianza (todos 2025), chi2 no significativo
  - 'contrato'    : identificador unico de texto, sin valor predictivo
  - 'tipo_procedimiento' : conservar solo version categorica simplificada
  - 'nombre_proyecto'    : texto libre, sustituido por categoria del tipo
  - 'monto_cuartil'      : variable auxiliar, se elimina del final
"""

COLUMNAS_FINALES = [
    'no',
    'nombre_proyecto',
    'tipo_procedimiento_cat',
    'contrato',
    'inicio_vigencia',
    'fin_vigencia',
    'duracion_meses',
    'mes_inicio',
    'monto_contrato_moneda_sin_iva',
    'proveedor',
]

columnas_descartadas = [c for c in df.columns if c not in COLUMNAS_FINALES]
print(f"\n  Columnas conservadas ({len(COLUMNAS_FINALES)}): {COLUMNAS_FINALES}")
print(f"  Columnas descartadas ({len(columnas_descartadas)}): {columnas_descartadas}")

justificacion = {
    'tipo_procedimiento': 'Reemplazada por tipo_procedimiento_cat (version categorica simplificada)',
    'anio_inicio': 'Varianza efectiva nula (todos 2025); chi2 no significativo',
    'monto_cuartil': 'Variable auxiliar creada para la prueba chi2, no parte del dataset final',
}
resultados['decision_final'] = {
    'columnas_conservadas': COLUMNAS_FINALES,
    'columnas_descartadas': columnas_descartadas,
    'justificacion': justificacion
}

df_final = df[COLUMNAS_FINALES].copy()
df_final.to_csv(OUTPUT_FINAL, index=False, encoding='utf-8-sig')
print(f"\n  Dataset final exportado: {OUTPUT_FINAL}")
print(f"  Shape: {df_final.shape[0]} filas × {df_final.shape[1]} columnas")

# Guardar resultados (serializar tipos nativos de Python)
class SafeEncoder(json.JSONEncoder):
    def default(self, obj):
        if isinstance(obj, (np.bool_, bool)):
            return bool(obj)
        if isinstance(obj, (np.floating, float)):
            if np.isnan(obj) or np.isinf(obj):
                return None
            return float(obj)
        if isinstance(obj, (np.integer, int)):
            return int(obj)
        return super().default(obj)

def limpiar_para_json(obj):
    if isinstance(obj, dict):
        return {k: limpiar_para_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [limpiar_para_json(i) for i in obj]
    if isinstance(obj, (np.bool_, bool)):
        return bool(obj)
    if isinstance(obj, float) and (np.isnan(obj) or np.isinf(obj)):
        return None
    if isinstance(obj, (np.floating,)):
        return float(obj)
    if isinstance(obj, (np.integer,)):
        return int(obj)
    return obj

with open(RESULTS_PATH, 'w', encoding='utf-8') as f:
    json.dump(limpiar_para_json(resultados), f, ensure_ascii=False, indent=2)
print(f"  Resultados guardados: {RESULTS_PATH}")

print("\n========================================")
print("  SELECCION DE CARACTERISTICAS COMPLETADA")
print("========================================")
