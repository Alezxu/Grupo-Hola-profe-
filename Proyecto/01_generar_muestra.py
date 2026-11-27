
from pathlib import Path
import pandas as pd
import sys

# --------------------------------------------------
# 1. CONFIGURACIÓN
# --------------------------------------------------

CARPETA = Path(__file__).resolve().parent

ARCHIVO_ENTRADA = CARPETA / "datos_limpios.xlsx"

CARPETA_SALIDA = CARPETA / "resultados"
ARCHIVO_SALIDA = CARPETA_SALIDA / "muestra_analitica_4000.xlsx"

TAMANO_FORMAL = 2000
TAMANO_INFORMAL = 2000

SEMILLA = 2025

COLUMNA_FORMALIDAD = "Formalidad"
COLUMNA_SEXO = "Sexo"


# --------------------------------------------------
# 2. VERIFICAR ARCHIVO DE ENTRADA
# --------------------------------------------------

if not ARCHIVO_ENTRADA.exists():
    sys.exit(
        f"ERROR: No se encontró el archivo: {ARCHIVO_ENTRADA}"
    )

print("Leyendo base de datos...")

df = pd.read_excel(ARCHIVO_ENTRADA)

print(f"Registros originales: {len(df):,}")


# --------------------------------------------------
# 3. VALIDAR COLUMNAS Y CODIFICACIÓN
# --------------------------------------------------

columnas_requeridas = [
    COLUMNA_FORMALIDAD,
    COLUMNA_SEXO
]

columnas_faltantes = [
    columna
    for columna in columnas_requeridas
    if columna not in df.columns
]

if columnas_faltantes:
    sys.exit(
        f"ERROR: Faltan estas columnas: {columnas_faltantes}\n"
        f"Columnas disponibles: {list(df.columns)}"
    )

# Crear una versión numérica para validar formalidad.
# No modifica la columna original de la base.

formalidad_numerica = pd.to_numeric(
    df[COLUMNA_FORMALIDAD],
    errors="coerce"
)

if formalidad_numerica.isna().any():
    sys.exit(
        "ERROR: La columna Formalidad contiene valores "
        "vacíos o no numéricos."
    )

valores_formalidad = set(formalidad_numerica.unique())

if not valores_formalidad.issubset({0, 1}):
    sys.exit(
        "ERROR: Se encontraron códigos de formalidad "
        f"distintos de 0 y 1: {valores_formalidad}"
    )

# Verificar cantidad disponible en cada grupo.

cantidad_formal = (formalidad_numerica == 1).sum()
cantidad_informal = (formalidad_numerica == 0).sum()

print(f"Empleo formal disponible: {cantidad_formal:,}")
print(f"Empleo informal disponible: {cantidad_informal:,}")

if cantidad_formal < TAMANO_FORMAL:
    sys.exit("ERROR: No hay suficientes registros formales.")

if cantidad_informal < TAMANO_INFORMAL:
    sys.exit("ERROR: No hay suficientes registros informales.")


# --------------------------------------------------
# 4. SEPARAR LOS GRUPOS DE FORMALIDAD
# --------------------------------------------------

# Se conserva la base original y se agrega una columna
# para identificar la fila de procedencia en Excel.

df_trabajo = df.copy()
df_trabajo["Fila_origen_excel"] = df.index + 2

grupo_formal = df_trabajo.loc[
    formalidad_numerica == 1
].copy()

grupo_informal = df_trabajo.loc[
    formalidad_numerica == 0
].copy()


# --------------------------------------------------
# 5. SELECCIONAR LAS MUESTRAS ALEATORIAS
# --------------------------------------------------

muestra_formal = grupo_formal.sample(
    n=TAMANO_FORMAL,
    replace=False,
    random_state=SEMILLA
)

muestra_informal = grupo_informal.sample(
    n=TAMANO_INFORMAL,
    replace=False,
    random_state=SEMILLA + 1
)

# Unir ambas muestras y mezclar el orden de las filas.

muestra = pd.concat(
    [muestra_formal, muestra_informal],
    ignore_index=True
)

muestra = muestra.sample(
    frac=1,
    random_state=SEMILLA + 2
).reset_index(drop=True)


# --------------------------------------------------
# 6. VERIFICAR LA MUESTRA OBTENIDA
# --------------------------------------------------

conteo_formalidad = (
    pd.to_numeric(muestra[COLUMNA_FORMALIDAD])
    .value_counts()
    .reindex([1, 0], fill_value=0)
)

if len(muestra) != 4000:
    sys.exit("ERROR: El tamaño de la muestra no es 4.000.")

if conteo_formalidad.loc[1] != TAMANO_FORMAL:
    sys.exit("ERROR: La cantidad de registros formales no coincide.")

if conteo_formalidad.loc[0] != TAMANO_INFORMAL:
    sys.exit("ERROR: La cantidad de registros informales no coincide.")

if muestra["Fila_origen_excel"].duplicated().any():
    sys.exit("ERROR: Se encontraron filas repetidas en la muestra.")


# --------------------------------------------------
# 7. GENERAR TABLAS DE CONTROL
# --------------------------------------------------

resumen_formalidad = pd.DataFrame({
    "Condicion": ["Formal", "Informal", "Total"],
    "Codigo": [1, 0, "Total"],
    "Cantidad": [
        int(conteo_formalidad.loc[1]),
        int(conteo_formalidad.loc[0]),
        len(muestra)
    ]
})

# Distribución de hombres y mujeres según formalidad.
# Se conservan los valores originales de la columna Sexo.

resumen_sexo = pd.crosstab(
    muestra[COLUMNA_FORMALIDAD],
    muestra[COLUMNA_SEXO],
    dropna=False
).reset_index()

resumen_sexo = resumen_sexo.rename(
    columns={COLUMNA_FORMALIDAD: "Formalidad"}
)

control = pd.DataFrame({
    "Indicador": [
        "Registros de la base original",
        "Muestra de empleo formal",
        "Muestra de empleo informal",
        "Total de la muestra",
        "Semilla aleatoria"
    ],
    "Valor": [
        len(df),
        len(muestra_formal),
        len(muestra_informal),
        len(muestra),
        SEMILLA
    ]
})


# --------------------------------------------------
# 8. EXPORTAR ARCHIVO EXCEL
# --------------------------------------------------

CARPETA_SALIDA.mkdir(
    parents=True,
    exist_ok=True
)

with pd.ExcelWriter(
    ARCHIVO_SALIDA,
    engine="openpyxl"
) as writer:

    muestra.to_excel(
        writer,
        sheet_name="Muestra_4000",
        index=False
    )

    resumen_formalidad.to_excel(
        writer,
        sheet_name="Resumen_formalidad",
        index=False
    )

    resumen_sexo.to_excel(
        writer,
        sheet_name="Resumen_sexo",
        index=False
    )

    control.to_excel(
        writer,
        sheet_name="Control",
        index=False
    )


# --------------------------------------------------
# 9. MOSTRAR RESULTADOS
# --------------------------------------------------

print("\nPROCESO COMPLETADO")
print("------------------------------")
print(f"Total de registros: {len(muestra):,}")
print(f"Empleo formal: {len(muestra_formal):,}")
print(f"Empleo informal: {len(muestra_informal):,}")
print(f"Semilla utilizada: {SEMILLA}")
print(f"\nArchivo generado en:\n{ARCHIVO_SALIDA}")
print("------------------------------")
