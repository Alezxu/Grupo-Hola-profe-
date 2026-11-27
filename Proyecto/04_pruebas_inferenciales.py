"""
CI-0115 Probabilidad y Estadística - Proyecto, Etapa 3
Equipo 04

Pruebas de hipótesis sobre el ingreso bruto por hora según sexo y formalidad
laboral (muestra analítica de 4 000 personas, IV trimestre 2025, ECE del INEC).

Qué hace este script:
  1. Evalúa los supuestos de las pruebas (normalidad y homogeneidad de
     varianzas) con pruebas formales y gráficos QQ.
  2. Compara dos grupos con la prueba t de Welch (medias) y con la prueba de
     Mann-Whitney (alternativa no paramétrica): sexo en la muestra completa,
     sexo dentro del empleo formal, sexo dentro del empleo informal y empleo
     formal contra informal.
  3. Compara los cuatro grupos (sexo x formalidad) con Kruskal-Wallis y con
     comparaciones por pares (Mann-Whitney con corrección de Holm).
  4. Contrasta si la diferencia entre mujeres y hombres es distinta en el empleo
     formal y en el informal (diferencia entre las dos diferencias de medias).
  5. Guarda las tablas en Excel y los gráficos en PNG.

Nivel de significancia: 0,05 en todas las pruebas.
Los resultados describen la muestra analítica sin aplicar el factor de
ponderación.

Entrada:  muestra_analitica_4000.xlsx (hoja "Muestra_4000"), en la carpeta
          "resultados" o junto al script.
Salida:   resultados/pruebas_inferenciales.xlsx y graficos/08_*, 09_*.
Paquetes: pandas, numpy, scipy, matplotlib, openpyxl.
"""

from itertools import combinations
from pathlib import Path
import sys

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats

# ---------------------------------------------------------------------------
# 1. Configuración
# ---------------------------------------------------------------------------
CARPETA = Path(__file__).resolve().parent
NOMBRE_ENTRADA = "muestra_analitica_4000.xlsx"
CANDIDATOS_ENTRADA = [CARPETA / "resultados" / NOMBRE_ENTRADA,
                      CARPETA / NOMBRE_ENTRADA]
ARCHIVO_SALIDA = CARPETA / "resultados" / "pruebas_inferenciales.xlsx"
CARPETA_GRAFICOS = CARPETA / "graficos"

COLUMNA_INGRESO = "Ingreso_bruto_principal_hora"
COLUMNA_SEXO = "Sexo"
COLUMNA_FORMALIDAD = "Formalidad"     # 1 = empleo formal, 0 = empleo informal
MAPEO_SEXO = {"M": "Hombre", "F": "Mujer"}

ALFA = 0.05                            # nivel de significancia
ORDEN_GRUPOS = ["Hombre - Formal", "Mujer - Formal",
                "Hombre - Informal", "Mujer - Informal"]
COLORES_SEXO = {"Hombre": "#0072B2", "Mujer": "#D55E00"}
COLORES_GRUPOS = {"Hombre - Formal": "#0072B2", "Mujer - Formal": "#D55E00",
                  "Hombre - Informal": "#56B4E9", "Mujer - Informal": "#E69F00"}


# ---------------------------------------------------------------------------
# 2. Lectura y preparación de los datos
# ---------------------------------------------------------------------------
archivo = next((r for r in CANDIDATOS_ENTRADA if r.exists()), None)
if archivo is None:
    sys.exit(f"ERROR: no se encontró {NOMBRE_ENTRADA}. Colocarlo junto a este "
             "script o en la carpeta 'resultados'.")

df = pd.read_excel(archivo, sheet_name="Muestra_4000")
df["Sexo_etiqueta"] = df[COLUMNA_SEXO].map(MAPEO_SEXO)
df["Formalidad_etiqueta"] = (
    pd.to_numeric(df[COLUMNA_FORMALIDAD]).map({1: "Formal", 0: "Informal"})
)
df[COLUMNA_INGRESO] = pd.to_numeric(df[COLUMNA_INGRESO], errors="coerce")
df = df.dropna(subset=["Sexo_etiqueta", "Formalidad_etiqueta",
                       COLUMNA_INGRESO]).copy()
df["Grupo"] = df["Sexo_etiqueta"] + " - " + df["Formalidad_etiqueta"]

ingreso = COLUMNA_INGRESO
print(f"Archivo leído: {archivo}")
print(f"Registros utilizados: {len(df):,}")


def valores(mascara, columna=ingreso):
    """Valores de una columna para los registros que cumplen la condición."""
    return df.loc[mascara, columna].to_numpy()


hombres = df["Sexo_etiqueta"] == "Hombre"
mujeres = df["Sexo_etiqueta"] == "Mujer"
formales = df["Formalidad_etiqueta"] == "Formal"
informales = df["Formalidad_etiqueta"] == "Informal"

# ---------------------------------------------------------------------------
# 3. SUPUESTOS: normalidad (Shapiro-Wilk) y varianzas (Levene)
# ---------------------------------------------------------------------------
grupos_normalidad = {
    "Hombre": hombres, "Mujer": mujeres,
    "Formal": formales, "Informal": informales,
    "Hombre - Formal": hombres & formales,
    "Mujer - Formal": mujeres & formales,
    "Hombre - Informal": hombres & informales,
    "Mujer - Informal": mujeres & informales,
}
filas = []
for nombre, mascara in grupos_normalidad.items():
    w, p = stats.shapiro(valores(mascara))
    filas.append({"Grupo": nombre, "n": int(mascara.sum()),
                  "W": w, "Valor p": p})
tabla_normalidad = pd.DataFrame(filas)

# Levene con la mediana (variante de Brown-Forsythe), robusta a la asimetría
comparaciones_levene = {
    "Sexo (Hombre vs Mujer)": [valores(hombres), valores(mujeres)],
    "Formalidad (Formal vs Informal)": [valores(formales), valores(informales)],
    "Cuatro grupos": [valores(df["Grupo"] == g) for g in ORDEN_GRUPOS],
}
filas = []
for nombre in comparaciones_levene:
    f, p = stats.levene(*comparaciones_levene[nombre], center="median")
    filas.append({"Comparación": nombre, "F": f, "Valor p": p})
tabla_levene = pd.DataFrame(filas)


# ---------------------------------------------------------------------------
# 4. COMPARACIÓN DE DOS GRUPOS: Welch y Mann-Whitney
# ---------------------------------------------------------------------------
def comparar_dos_grupos(x, y, etiqueta):
    """Compara x contra y con Welch y Mann-Whitney (bilateral)."""
    n1, n2 = len(x), len(y)
    m1, m2 = x.mean(), y.mean()
    v1, v2 = x.var(ddof=1), y.var(ddof=1)

    # Prueba t de Welch (varianzas distintas)
    error = np.sqrt(v1 / n1 + v2 / n2)
    t = (m1 - m2) / error
    gl = error ** 4 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1))
    p_welch = 2 * stats.t.sf(abs(t), gl)
    margen = stats.t.ppf(1 - ALFA / 2, gl) * error

    # Tamaño del efecto: d de Cohen con desviación estándar combinada
    sd_comb = np.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2))
    d = (m1 - m2) / sd_comb

    # Mann-Whitney y tamaño del efecto (correlación biserial por rangos)
    u, p_mw = stats.mannwhitneyu(x, y, alternative="two-sided",
                                 method="asymptotic")
    prob_sup = u / (n1 * n2)          # P(X > Y) + 0,5 P(X = Y)
    r_biserial = 2 * prob_sup - 1

    return {
        "Comparación": etiqueta, "n1": n1, "n2": n2,
        "Media 1": m1, "Media 2": m2, "Dif. de medias": m1 - m2,
        "IC95% inf.": m1 - m2 - margen, "IC95% sup.": m1 - m2 + margen,
        "t de Welch": t, "gl": gl, "p (Welch)": p_welch, "d de Cohen": d,
        "Mediana 1": np.median(x), "Mediana 2": np.median(y),
        "Dif. de medianas": np.median(x) - np.median(y),
        "U de Mann-Whitney": u, "p (Mann-Whitney)": p_mw,
        "Prob. de superioridad": prob_sup, "r biserial": r_biserial,
    }


filas = [
    comparar_dos_grupos(valores(mujeres), valores(hombres),
                        "Sexo, muestra completa (Mujer - Hombre)"),
    comparar_dos_grupos(valores(mujeres & formales), valores(hombres & formales),
                        "Sexo en empleo formal (Mujer - Hombre)"),
    comparar_dos_grupos(valores(mujeres & informales),
                        valores(hombres & informales),
                        "Sexo en empleo informal (Mujer - Hombre)"),
    comparar_dos_grupos(valores(formales), valores(informales),
                        "Formalidad, muestra completa (Formal - Informal)"),
]
tabla_dos_grupos = pd.DataFrame(filas)

# Corrección de Holm: las cuatro comparaciones forman una misma familia
def ajuste_holm(p_valores):
    """Valores p ajustados por el método de Holm."""
    p_valores = np.asarray(p_valores)
    orden = np.argsort(p_valores)
    m = len(p_valores)
    ajustados = np.empty(m)
    maximo = 0.0
    for posicion, indice in enumerate(orden):
        maximo = max(maximo, (m - posicion) * p_valores[indice])
        ajustados[indice] = min(1.0, maximo)
    return ajustados


tabla_dos_grupos["p ajustada Holm (Welch)"] = ajuste_holm(
    tabla_dos_grupos["p (Welch)"])
tabla_dos_grupos["p ajustada Holm (Mann-Whitney)"] = ajuste_holm(
    tabla_dos_grupos["p (Mann-Whitney)"])

# ---------------------------------------------------------------------------
# 5. CUATRO GRUPOS: Kruskal-Wallis y comparaciones por pares
# ---------------------------------------------------------------------------
muestras_grupos = {g: valores(df["Grupo"] == g) for g in ORDEN_GRUPOS}
h, p_kw = stats.kruskal(*muestras_grupos.values())
k = len(ORDEN_GRUPOS)
epsilon_cuadrado = (h - k + 1) / (len(df) - k)    # tamaño del efecto
tabla_kruskal = pd.DataFrame([{
    "H": h, "gl": k - 1, "p": p_kw, "n": len(df),
    "Epsilon cuadrado": epsilon_cuadrado,
}])

filas = []
for g1, g2 in combinations(ORDEN_GRUPOS, 2):
    x, y = muestras_grupos[g1], muestras_grupos[g2]
    u, p = stats.mannwhitneyu(x, y, alternative="two-sided",
                              method="asymptotic")
    filas.append({
        "Comparación": f"{g1} vs {g2}", "n1": len(x), "n2": len(y),
        "Mediana 1": np.median(x), "Mediana 2": np.median(y),
        "Dif. de medianas": np.median(x) - np.median(y),
        "U": u, "p": p, "r biserial": 2 * u / (len(x) * len(y)) - 1,
    })
tabla_pares = pd.DataFrame(filas)
tabla_pares["p ajustada Holm"] = ajuste_holm(tabla_pares["p"])
tabla_pares["Significativa (0,05)"] = np.where(
    tabla_pares["p ajustada Holm"] < ALFA, "Sí", "No")


# ---------------------------------------------------------------------------
# 6. INTERACCIÓN: ¿es distinta la diferencia entre mujeres y hombres en el
#    empleo formal y en el informal?
# ---------------------------------------------------------------------------
# Se calcula la diferencia mujer - hombre dentro de cada condición y luego la
# diferencia entre esas dos diferencias:
#     D = (media MF - media HF) - (media MI - media HI)
# H0: D = 0 (la diferencia entre sexos es la misma en ambas condiciones).
# Los cuatro grupos son independientes entre sí, por lo que la varianza de D
# es la suma de las varianzas de las cuatro medias (varianza / n). Se usa una
# prueba t con los grados de libertad de Welch-Satterthwaite, que no supone
# varianzas iguales.
def contraste_interaccion(mf, hf, mi, hi):
    """Prueba de D = (MF - HF) - (MI - HI) con intervalo de confianza."""
    grupos = [mf, hf, mi, hi]
    n = np.array([len(g) for g in grupos], dtype=float)
    medias = np.array([g.mean() for g in grupos])
    varianzas = np.array([g.var(ddof=1) for g in grupos])

    dif_formal = medias[0] - medias[1]
    dif_informal = medias[2] - medias[3]
    d = dif_formal - dif_informal

    terminos = varianzas / n                       # varianza de cada media
    error = np.sqrt(terminos.sum())
    gl = error ** 4 / np.sum(terminos ** 2 / (n - 1))
    t = d / error
    p = 2 * stats.t.sf(abs(t), gl)
    margen = stats.t.ppf(1 - ALFA / 2, gl) * error
    return {
        "Dif. mujer - hombre en empleo formal": dif_formal,
        "Dif. mujer - hombre en empleo informal": dif_informal,
        "Diferencia entre las dos diferencias (D)": d,
        "IC95% inf.": d - margen, "IC95% sup.": d + margen,
        "Error estándar": error, "t": t, "gl": gl, "Valor p": p,
    }


tabla_interaccion = pd.DataFrame([contraste_interaccion(
    valores(mujeres & formales), valores(hombres & formales),
    valores(mujeres & informales), valores(hombres & informales))])

# ---------------------------------------------------------------------------
# 7. Impresión de resultados
# ---------------------------------------------------------------------------
pd.set_option("display.width", 220)
pd.set_option("display.max_columns", 30)


def mostrar(titulo, tabla, decimales=4):
    print()
    print("=" * 78)
    print(titulo)
    print("=" * 78)
    print(tabla.round(decimales).to_string(index=False))


mostrar("SUPUESTO DE NORMALIDAD (Shapiro-Wilk)", tabla_normalidad)
mostrar("SUPUESTO DE HOMOGENEIDAD DE VARIANZAS (Levene, centro = mediana)",
        tabla_levene)
mostrar("COMPARACIÓN DE DOS GRUPOS (Welch y Mann-Whitney)", tabla_dos_grupos)
mostrar("KRUSKAL-WALLIS (cuatro grupos)", tabla_kruskal)
mostrar("COMPARACIONES POR PARES (Mann-Whitney con Holm)", tabla_pares)
mostrar("INTERACCIÓN: DIFERENCIA ENTRE LAS DOS DIFERENCIAS DE MEDIAS",
        tabla_interaccion)


# ---------------------------------------------------------------------------
# 8. Gráficos
# ---------------------------------------------------------------------------
def guardar(figura, carpeta, archivo_png):
    destino = CARPETA_GRAFICOS / carpeta
    destino.mkdir(parents=True, exist_ok=True)
    figura.savefig(destino / archivo_png, dpi=300, bbox_inches="tight")
    plt.close(figura)
    print(f"Gráfico guardado: {destino / archivo_png}")


def graficos_qq(columna, titulo, carpeta, archivo_png):
    """Gráficos QQ (cuantiles observados contra cuantiles normales)."""
    fig, ejes = plt.subplots(2, 2, figsize=(10, 8))
    for eje, grupo in zip(ejes.ravel(), ORDEN_GRUPOS):
        datos = valores(df["Grupo"] == grupo, columna)
        (teoricos, observados), (pendiente, intercepto, _) = stats.probplot(
            datos, dist="norm")
        eje.scatter(teoricos, observados, s=8, color=COLORES_GRUPOS[grupo])
        eje.plot(teoricos, intercepto + pendiente * teoricos, color="black",
                 linewidth=1.2)
        eje.set_title(grupo)
        eje.set_xlabel("Cuantiles teóricos (normal)")
        eje.set_ylabel("Cuantiles observados")
    fig.suptitle(titulo, fontsize=14)
    fig.tight_layout()
    guardar(fig, carpeta, archivo_png)


graficos_qq(ingreso, "Gráficos QQ del ingreso bruto por hora (colones)",
            "08_qq_ingreso", "qq_ingreso_cuatro_grupos.png")

# Gráfico de la interacción: media del ingreso por hora (colones) con su
# intervalo de confianza del 95 %, para cada sexo y condición de formalidad.
# Si las líneas de hombres y mujeres se cruzan o no son paralelas, la
# diferencia entre sexos no es la misma en ambas condiciones.
fig, eje = plt.subplots(figsize=(8, 6))
posiciones = {"Formal": 0, "Informal": 1}
for sexo, color in COLORES_SEXO.items():
    x_pos, medias, inferiores, superiores = [], [], [], []
    for condicion in ["Formal", "Informal"]:
        datos = df.loc[(df["Sexo_etiqueta"] == sexo)
                       & (df["Formalidad_etiqueta"] == condicion), ingreso]
        media = datos.mean()
        gl = len(datos) - 1
        margen = stats.t.ppf(1 - ALFA / 2, gl) * datos.std(ddof=1) / np.sqrt(len(datos))
        x_pos.append(posiciones[condicion])
        medias.append(media)
        inferiores.append(media - margen)
        superiores.append(media + margen)
    eje.errorbar(x_pos, medias,
                 yerr=[np.array(medias) - np.array(inferiores),
                       np.array(superiores) - np.array(medias)],
                 marker="o", markersize=8, linewidth=2, capsize=5,
                 color=color, label=sexo)
eje.set_xticks([0, 1])
eje.set_xticklabels(["Empleo formal", "Empleo informal"])
eje.set_xlim(-0.3, 1.3)
eje.set_ylabel("Media del ingreso bruto por hora (colones)")
eje.set_title("Media del ingreso por hora según sexo y formalidad laboral\n"
              "(con intervalo de confianza del 95 %)")
eje.legend(title="Sexo")
eje.grid(True, alpha=0.4)
fig.tight_layout()
guardar(fig, "09_grafico_interaccion", "medias_sexo_formalidad.png")


# ---------------------------------------------------------------------------
# 9. Guardar en Excel
# ---------------------------------------------------------------------------
ARCHIVO_SALIDA.parent.mkdir(parents=True, exist_ok=True)
with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as escritor:
    tabla_normalidad.to_excel(escritor, sheet_name="Normalidad", index=False)
    tabla_levene.to_excel(escritor, sheet_name="Varianzas", index=False)
    tabla_dos_grupos.to_excel(escritor, sheet_name="Dos_grupos", index=False)
    tabla_kruskal.to_excel(escritor, sheet_name="Kruskal_Wallis", index=False)
    tabla_pares.to_excel(escritor, sheet_name="Pares", index=False)
    tabla_interaccion.to_excel(escritor, sheet_name="Interaccion", index=False)

print()
print(f"Tablas guardadas en: {ARCHIVO_SALIDA}")