"""
CI-0115 Probabilidad y Estadística - Proyecto
Equipo 04

Cálculo de los estadísticos descriptivos del ingreso bruto por hora
(muestra analítica de 4 000 personas, IV trimestre 2025, ECE del INEC).

Entrada:  muestra_analitica_4000.xlsx  (hoja "Muestra_4000", generada por
          01_generar_muestra.py). Se busca en la carpeta "resultados" y, si
          no está ahí, en la misma carpeta del script.
Salida:   resultados/estadisticos_descriptivos.xlsx  y tablas en pantalla.

Los estadísticos se calculan sobre la muestra analítica, sin aplicar el
factor de ponderación; describen la muestra y no la población.
"""

from pathlib import Path
import sys

import pandas as pd

# ---------------------------------------------------------------------------
# 1. Configuración
# ---------------------------------------------------------------------------
CARPETA = Path(__file__).resolve().parent
NOMBRE_ENTRADA = "muestra_analitica_4000.xlsx"
CANDIDATOS_ENTRADA = [CARPETA / "resultados" / NOMBRE_ENTRADA,
                      CARPETA / NOMBRE_ENTRADA]
ARCHIVO_SALIDA = CARPETA / "resultados" / "estadisticos_descriptivos.xlsx"

COLUMNA_INGRESO = "Ingreso_bruto_principal_hora"
COLUMNA_SEXO = "Sexo"
COLUMNA_FORMALIDAD = "Formalidad"   # 1 = empleo formal, 0 = empleo informal

# En la muestra analítica el sexo viene codificado como M (hombre) y F (mujer).
MAPEO_SEXO = {"M": "Hombre", "F": "Mujer"}


# ---------------------------------------------------------------------------
# 2. Lectura y preparación
# ---------------------------------------------------------------------------
def etiquetar_sexo(valor):
    """Convierte el valor de Sexo a 'Hombre' o 'Mujer'."""
    if valor in MAPEO_SEXO:
        return MAPEO_SEXO[valor]
    texto = str(valor).strip().lower()
    if texto in {"hombre", "hombres", "masculino"}:
        return "Hombre"
    if texto in {"mujer", "mujeres", "femenino"}:
        return "Mujer"
    return None


ARCHIVO_ENTRADA = next((ruta for ruta in CANDIDATOS_ENTRADA if ruta.exists()), None)
if ARCHIVO_ENTRADA is None:
    sys.exit(f"ERROR: no se encontró {NOMBRE_ENTRADA}. Colocarlo junto a este "
             "script o en la carpeta 'resultados' (ver 01_generar_muestra.py).")

df = pd.read_excel(ARCHIVO_ENTRADA, sheet_name="Muestra_4000")
print(f"Archivo leído: {ARCHIVO_ENTRADA}")
df["Sexo_etiqueta"] = df[COLUMNA_SEXO].apply(etiquetar_sexo)
if df["Sexo_etiqueta"].isna().any():
    sys.exit("ERROR: hay valores de Sexo sin identificar; completar MAPEO_SEXO.")

df["Formalidad_etiqueta"] = (
    pd.to_numeric(df[COLUMNA_FORMALIDAD]).map({1: "Formal", 0: "Informal"})
)
df[COLUMNA_INGRESO] = pd.to_numeric(df[COLUMNA_INGRESO], errors="coerce")
df = df.dropna(subset=[COLUMNA_INGRESO])
print(f"Registros utilizados: {len(df):,}")


# ---------------------------------------------------------------------------
# 3. Función que resume un grupo
# ---------------------------------------------------------------------------
def resumir(ingresos):
    """Estadísticos descriptivos del ingreso por hora de un grupo."""
    q1 = ingresos.quantile(0.25)
    q3 = ingresos.quantile(0.75)
    rango_intercuartil = q3 - q1
    # Regla de 1.5 veces el rango intercuartílico (la misma que usan los
    # diagramas de caja) para contar los valores atípicos.
    atipicos = ((ingresos < q1 - 1.5 * rango_intercuartil)
                | (ingresos > q3 + 1.5 * rango_intercuartil)).sum()
    return pd.Series({
        "n": len(ingresos),
        "media": ingresos.mean(),
        "mediana": ingresos.median(),
        "desv_estandar": ingresos.std(),
        "coef_variacion_%": 100 * ingresos.std() / ingresos.mean(),
        "Q1": q1,
        "Q3": q3,
        "minimo": ingresos.min(),
        "maximo": ingresos.max(),
        "asimetria": ingresos.skew(),
        "n_atipicos": atipicos,
        "atipicos_%": 100 * atipicos / len(ingresos),
    })


def tabla_por(columnas, orden):
    """Resumen por grupo, en el orden indicado."""
    filas = {}
    for clave, grupo in df.groupby(columnas):
        nombre = clave if isinstance(clave, str) else " - ".join(clave)
        filas[nombre] = resumir(grupo[COLUMNA_INGRESO])
    return pd.DataFrame(filas).T.loc[orden]


# ---------------------------------------------------------------------------
# 4. Tablas de resultados
# ---------------------------------------------------------------------------
general = resumir(df[COLUMNA_INGRESO]).to_frame("Muestra completa").T
por_sexo = tabla_por("Sexo_etiqueta", ["Hombre", "Mujer"])
por_formalidad = tabla_por("Formalidad_etiqueta", ["Formal", "Informal"])
por_sexo_formalidad = tabla_por(
    ["Sexo_etiqueta", "Formalidad_etiqueta"],
    ["Hombre - Formal", "Mujer - Formal", "Hombre - Informal", "Mujer - Informal"],
)

# Composición de la muestra (cantidad y porcentaje de cada grupo)
composicion = pd.crosstab(df["Sexo_etiqueta"], df["Formalidad_etiqueta"],
                          margins=True, margins_name="Total")
porcentaje_fila = (pd.crosstab(df["Sexo_etiqueta"], df["Formalidad_etiqueta"],
                               normalize="index") * 100).round(1)

pd.set_option("display.width", 200)
pd.set_option("display.max_columns", 20)
for titulo, tabla in [
    ("MUESTRA COMPLETA", general),
    ("POR SEXO", por_sexo),
    ("POR FORMALIDAD LABORAL", por_formalidad),
    ("POR SEXO Y FORMALIDAD", por_sexo_formalidad),
    ("COMPOSICIÓN DE LA MUESTRA (n)", composicion),
    ("PORCENTAJE DE CADA FORMALIDAD DENTRO DE CADA SEXO", porcentaje_fila),
]:
    print()
    print("=" * 70)
    print(titulo)
    print("=" * 70)
    print(tabla.round(1).to_string())


# ---------------------------------------------------------------------------
# 5. Guardar en Excel
# ---------------------------------------------------------------------------
ARCHIVO_SALIDA.parent.mkdir(parents=True, exist_ok=True)
with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as escritor:
    general.round(2).to_excel(escritor, sheet_name="Muestra_completa")
    por_sexo.round(2).to_excel(escritor, sheet_name="Por_sexo")
    por_formalidad.round(2).to_excel(escritor, sheet_name="Por_formalidad")
    por_sexo_formalidad.round(2).to_excel(escritor, sheet_name="Sexo_y_formalidad")
    composicion.to_excel(escritor, sheet_name="Composicion")

print()
print(f"Tablas guardadas en: {ARCHIVO_SALIDA}")