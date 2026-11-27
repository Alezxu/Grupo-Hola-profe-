
from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import unicodedata
import re
import sys

# --------------------------------------------------
# 1. CONFIGURACIÓN
# --------------------------------------------------

CARPETA = Path(__file__).resolve().parent

ARCHIVO_ENTRADA = (
    CARPETA / "resultados" / "muestra_analitica_4000.xlsx"
)

CARPETA_GRAFICOS = CARPETA / "graficos"

COLUMNA_INGRESO = "Ingreso_bruto_principal_hora"
COLUMNA_SEXO = "Sexo"
COLUMNA_FORMALIDAD = "Formalidad"

# Si Sexo está codificado numéricamente, completar este
# diccionario después de verificar los códigos en el Excel.
#
# Ejemplo SOLAMENTE si se confirma que:
# 1 = Hombre y 2 = Mujer:
#
# MAPEO_SEXO = {1: "Hombre", 2: "Mujer"}

MAPEO_SEXO = {}

ORDEN_SEXO = ["Hombre", "Mujer"]
ORDEN_FORMALIDAD = ["Formal", "Informal"]

sns.set_theme(style="whitegrid", font_scale=1.0)


# --------------------------------------------------
# 2. FUNCIONES AUXILIARES
# --------------------------------------------------

def normalizar_texto(valor):
    """Normaliza texto para reconocer categorías de sexo."""

    texto = str(valor).strip().lower()

    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(
        caracter
        for caracter in texto
        if not unicodedata.combining(caracter)
    )

    return texto


def identificar_sexo(valor):
    """Convierte etiquetas conocidas a Hombre o Mujer."""

    # Primero revisar si existe un mapeo manual.
    if valor in MAPEO_SEXO:
        return MAPEO_SEXO[valor]

    texto = normalizar_texto(valor)

    hombres = {
        "hombre", "hombres", "masculino",
        "masculina", "male", "man", "m"
    }

    mujeres = {
        "mujer", "mujeres", "femenino",
        "femenina", "female", "woman", "f"
    }

    if texto in hombres:
        return "Hombre"

    if texto in mujeres:
        return "Mujer"

    return None


def guardar_grafico(figura, nombre_carpeta, nombre_archivo):
    """Guarda cada gráfico en su propia carpeta."""

    carpeta = CARPETA_GRAFICOS / nombre_carpeta
    carpeta.mkdir(parents=True, exist_ok=True)

    ruta = carpeta / nombre_archivo

    figura.savefig(
        ruta,
        dpi=300,
        bbox_inches="tight"
    )

    plt.close(figura)

    print(f"Gráfico guardado: {ruta}")


# --------------------------------------------------
# 3. LEER Y VALIDAR LA MUESTRA
# --------------------------------------------------

if not ARCHIVO_ENTRADA.exists():
    sys.exit(
        f"ERROR: No se encontró el archivo:\n{ARCHIVO_ENTRADA}"
    )

print("Leyendo muestra analítica...")

df = pd.read_excel(
    ARCHIVO_ENTRADA,
    sheet_name="Muestra_4000"
)

columnas_requeridas = [
    COLUMNA_INGRESO,
    COLUMNA_SEXO,
    COLUMNA_FORMALIDAD
]

faltantes = [
    columna
    for columna in columnas_requeridas
    if columna not in df.columns
]

if faltantes:
    sys.exit(f"ERROR: Faltan columnas: {faltantes}")

print(f"Registros leídos: {len(df):,}")

# Mostrar los valores originales de sexo.
print("\nValores encontrados en la columna Sexo:")
print(df[COLUMNA_SEXO].value_counts(dropna=False))

# Identificar sexo.
df["Sexo_etiqueta"] = df[COLUMNA_SEXO].apply(
    identificar_sexo
)

if df["Sexo_etiqueta"].isna().any():
    desconocidos = (
        df.loc[
            df["Sexo_etiqueta"].isna(),
            COLUMNA_SEXO
        ]
        .unique()
        .tolist()
    )

    sys.exit(
        "\nERROR: No se pudieron identificar todos los valores "
        "de Sexo.\n"
        f"Valores sin identificar: {desconocidos}\n"
        "Revisa los códigos y completa MAPEO_SEXO al inicio "
        "del script."
    )

# Validar formalidad.
formalidad = pd.to_numeric(
    df[COLUMNA_FORMALIDAD],
    errors="coerce"
)

if formalidad.isna().any() or not set(formalidad.unique()).issubset({0, 1}):
    sys.exit(
        "ERROR: Formalidad debe contener únicamente 0 y 1."
    )

df["Formalidad_etiqueta"] = formalidad.map({
    1: "Formal",
    0: "Informal"
})

# Convertir ingreso a formato numérico.
df[COLUMNA_INGRESO] = pd.to_numeric(
    df[COLUMNA_INGRESO],
    errors="coerce"
)

# Se excluyen únicamente ingresos faltantes o no numéricos.
# No se eliminan valores atípicos ni se transforman los ingresos.

cantidad_sin_ingreso = df[COLUMNA_INGRESO].isna().sum()

df = df.dropna(
    subset=[COLUMNA_INGRESO]
).copy()

if df.empty:
    sys.exit("ERROR: No hay ingresos válidos para graficar.")

print(f"\nRegistros sin ingreso válido excluidos: {cantidad_sin_ingreso}")
print(f"Registros utilizados en gráficos: {len(df):,}")

# Crear carpeta principal.
CARPETA_GRAFICOS.mkdir(
    parents=True,
    exist_ok=True
)


# --------------------------------------------------
# 4. GRÁFICO 1: HISTOGRAMA GENERAL POR SEXO
# --------------------------------------------------

fig, ax = plt.subplots(figsize=(10, 6))

sns.histplot(
    data=df,
    x=COLUMNA_INGRESO,
    hue="Sexo_etiqueta",
    hue_order=ORDEN_SEXO,
    bins=40,
    element="step",
    stat="density",
    common_norm=False,
    alpha=0.25,
    ax=ax
)

ax.set_title(
    "Distribución del ingreso por hora según sexo",
    fontsize=14
)

ax.set_xlabel("Ingreso bruto por hora (colones)")
ax.set_ylabel("Densidad")

guardar_grafico(
    fig,
    "01_histograma_general_por_sexo",
    "histograma_general_hombres_vs_mujeres.png"
)


# --------------------------------------------------
# 5. GRÁFICO 2: HISTOGRAMA EN EMPLEO FORMAL
# --------------------------------------------------

datos_formales = df[
    df["Formalidad_etiqueta"] == "Formal"
]

fig, ax = plt.subplots(figsize=(10, 6))

sns.histplot(
    data=datos_formales,
    x=COLUMNA_INGRESO,
    hue="Sexo_etiqueta",
    hue_order=ORDEN_SEXO,
    bins=40,
    element="step",
    stat="density",
    common_norm=False,
    alpha=0.25,
    ax=ax
)

ax.set_title(
    "Distribución del ingreso por hora en empleo formal",
    fontsize=14
)

ax.set_xlabel("Ingreso bruto por hora (colones)")
ax.set_ylabel("Densidad")

guardar_grafico(
    fig,
    "02_histograma_empleo_formal",
    "histograma_hombres_vs_mujeres_formales.png"
)


# --------------------------------------------------
# 6. GRÁFICO 3: HISTOGRAMA EN EMPLEO INFORMAL
# --------------------------------------------------

datos_informales = df[
    df["Formalidad_etiqueta"] == "Informal"
]

fig, ax = plt.subplots(figsize=(10, 6))

sns.histplot(
    data=datos_informales,
    x=COLUMNA_INGRESO,
    hue="Sexo_etiqueta",
    hue_order=ORDEN_SEXO,
    bins=40,
    element="step",
    stat="density",
    common_norm=False,
    alpha=0.25,
    ax=ax
)

ax.set_title(
    "Distribución del ingreso por hora en empleo informal",
    fontsize=14
)

ax.set_xlabel("Ingreso bruto por hora (colones)")
ax.set_ylabel("Densidad")

guardar_grafico(
    fig,
    "03_histograma_empleo_informal",
    "histograma_hombres_vs_mujeres_informales.png"
)


# --------------------------------------------------
# 7. GRÁFICO 4: BOXPLOT GENERAL POR SEXO
# --------------------------------------------------

fig, ax = plt.subplots(figsize=(9, 6))

sns.boxplot(
    data=df,
    x="Sexo_etiqueta",
    y=COLUMNA_INGRESO,
    order=ORDEN_SEXO,
    showfliers=True,
    ax=ax
)

ax.set_title(
    "Comparación del ingreso por hora entre hombres y mujeres",
    fontsize=14
)

ax.set_xlabel("Sexo")
ax.set_ylabel("Ingreso bruto por hora (colones)")

guardar_grafico(
    fig,
    "04_boxplot_general_por_sexo",
    "boxplot_general_hombres_vs_mujeres.png"
)


# --------------------------------------------------
# 8. GRÁFICO 5: BOXPLOT EN EMPLEO FORMAL
# --------------------------------------------------

fig, ax = plt.subplots(figsize=(9, 6))

sns.boxplot(
    data=datos_formales,
    x="Sexo_etiqueta",
    y=COLUMNA_INGRESO,
    order=ORDEN_SEXO,
    showfliers=True,
    ax=ax
)

ax.set_title(
    "Ingreso por hora según sexo en empleo formal",
    fontsize=14
)

ax.set_xlabel("Sexo")
ax.set_ylabel("Ingreso bruto por hora (colones)")

guardar_grafico(
    fig,
    "05_boxplot_empleo_formal",
    "boxplot_hombres_vs_mujeres_formales.png"
)


# --------------------------------------------------
# 9. GRÁFICO 6: BOXPLOT EN EMPLEO INFORMAL
# --------------------------------------------------

fig, ax = plt.subplots(figsize=(9, 6))

sns.boxplot(
    data=datos_informales,
    x="Sexo_etiqueta",
    y=COLUMNA_INGRESO,
    order=ORDEN_SEXO,
    showfliers=True,
    ax=ax
)

ax.set_title(
    "Ingreso por hora según sexo en empleo informal",
    fontsize=14
)

ax.set_xlabel("Sexo")
ax.set_ylabel("Ingreso bruto por hora (colones)")

guardar_grafico(
    fig,
    "06_boxplot_empleo_informal",
    "boxplot_hombres_vs_mujeres_informales.png"
)


# --------------------------------------------------
# 10. GRÁFICO 7: BOXPLOT DE LOS CUATRO SUBGRUPOS
# --------------------------------------------------

df["Grupo_comparacion"] = (
    df["Sexo_etiqueta"] + " - " +
    df["Formalidad_etiqueta"]
)

ORDEN_GRUPOS = [
    "Hombre - Formal",
    "Mujer - Formal",
    "Hombre - Informal",
    "Mujer - Informal"
]

fig, ax = plt.subplots(figsize=(11, 6))

sns.boxplot(
    data=df,
    x="Grupo_comparacion",
    y=COLUMNA_INGRESO,
    order=ORDEN_GRUPOS,
    showfliers=True,
    ax=ax
)

ax.set_title(
    "Comparación del ingreso por hora en los cuatro grupos",
    fontsize=14
)

ax.set_xlabel("Grupo de comparación")
ax.set_ylabel("Ingreso bruto por hora (colones)")

ax.tick_params(
    axis="x",
    rotation=15
)

guardar_grafico(
    fig,
    "07_boxplot_cuatro_subgrupos",
    "boxplot_hombres_mujeres_formales_informales.png"
)


# --------------------------------------------------
# 11. RESUMEN DE CANTIDADES POR GRUPO
# --------------------------------------------------

resumen = (
    df.groupby(
        ["Formalidad_etiqueta", "Sexo_etiqueta"],
        observed=True
    )
    .agg(
        Cantidad_registros=(COLUMNA_INGRESO, "count"),
        Ingreso_promedio=(COLUMNA_INGRESO, "mean"),
        Ingreso_mediano=(COLUMNA_INGRESO, "median")
    )
    .reset_index()
)

print("\nRESUMEN DE LOS GRUPOS")
print(resumen.to_string(index=False))

print("\nPROCESO COMPLETADO")
print("------------------------------")
print(f"Gráficos guardados en: {CARPETA_GRAFICOS}")
print("Total de gráficos generados: 7")
print("------------------------------")
