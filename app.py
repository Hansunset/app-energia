# ==========================================================
# ANÁLISIS DE MATRICES ENERGÉTICAS - Aplicación web (Streamlit)
# ----------------------------------------------------------
# Versión web del cuaderno de Google Colab.
# La lógica de cálculo (limpieza, diccionario de tiendas,
# equivalencias, Reactiva penalizada, tablas dinámicas y hojas
# de Excel) es la misma del código original.
#
# Para abrirla:  uv run streamlit run app.py
# ==========================================================

import io
from datetime import datetime, timedelta, timezone

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties


# ==========================================================
# CONSTANTES (iguales al código original)
# ==========================================================

COLUMNAS_OBLIGATORIAS = [
    "Cons.", "Fecha", "Id Cliente", "Serial No.", "Sic", "Funcionalidad", "Id Var",
    "Total",
    "0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12",
    "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23",
]

COLUMNAS_HORAS = [f"H{i}" for i in range(1, 25)]

# El diccionario de tiendas (código Sic -> nombre) NO está en el código,
# por seguridad. Se carga desde un archivo .txt confidencial que el usuario
# sube en la barra lateral. Formato: una línea por tienda "Código;Nombre"
# (el código es el Sic en el modo A y el ID en el modo B).

# Equivalencias de los tipos de energía
EQUIVALENCIAS_ENERGIA = {
    "kWhD": "Activa importada",
    "kVarhR": "Reactiva capacitiva",
    "kVarhD": "Reactiva inductiva",
    "kWhR": "Activa exportada",
}

# ----------------------------------------------------------
# MODOS A y B: solo cambia la matriz que se recibe.
# La del modo B se convierte a la estructura de la A al leerla,
# así que todo lo demás es igual para las dos.
# ----------------------------------------------------------
MODO_A, MODO_B = "Modo A", "Modo B"

COLUMNAS_MATRIZ_B = ["FECHA", "Id de Cliente", "Tipo de Energia"] + [f"Hora: {i}" for i in range(1, 25)] + ["TOTAL"]

EQUIVALENCIAS_ENERGIA_B = {
    "Activa": "Activa importada",
    "Exportada": "Activa exportada",
    "Reactiva": "Reactiva inductiva",
    "Capacitiva": "Reactiva capacitiva",
    "Penalizada": "Reactiva penalizada",  # ya viene calculada
}

# Textos y columnas que cambian según el modo
MATRICES = {
    MODO_A: {"archivo": "CSV", "extension": "csv", "codigo": "Sic", "linea": "CódigoSic;Nombre de la tienda",
             "ejemplo": "Frt00000;1234", "fecha": "dd-mm-aaaa", "columnas": COLUMNAS_OBLIGATORIAS},
    MODO_B: {"archivo": "Excel", "extension": "xlsx", "codigo": "ID", "linea": "ID;Nombre de la tienda",
             "ejemplo": "1000000;1234", "fecha": "aaaa-mm-dd", "columnas": COLUMNAS_MATRIZ_B},
}

# Tipos de energía que necesita la fórmula de la Reactiva penalizada
TIPOS_FORMULA = ["Activa importada", "Reactiva capacitiva", "Reactiva inductiva"]

# Colores fijos por tipo de energía (cada tipo siempre tiene el mismo color,
# aunque cambie la tienda o falte algún tipo)
COLORES_ENERGIA = {
    "Activa importada": "#257de0",     # azul
    "Activa exportada": "#00b894",     # verde agua
    "Reactiva capacitiva": "#f2a600",  # amarillo (bien distinto del rojo de la penalizada)
    "Reactiva inductiva": "#6a4ce2",   # violeta
    "Reactiva penalizada": "#ec4647",  # rojo
}
COLORES_EXTRA = ["#ee7fac", "#008a17", "#7f7f7f"]  # para tipos no previstos

# Orden en que se muestran los 5 tipos de energía en el Resumen global
ORDEN_ENERGIAS = [
    "Activa importada", "Activa exportada", "Reactiva capacitiva",
    "Reactiva inductiva", "Reactiva penalizada",
]

# ----------------------------------------------------------
# UMBRALES DEL MODO "ANÁLISIS" (valores por defecto; se cambian en la página)
# ----------------------------------------------------------
MIN_DIAS_ANALISIS = 6        # días mínimos de una tienda en el rango para analizarla
UMBRAL_AUMENTO_PCT = 20.0    # % mínimo de aumento (2ª mitad vs 1ª mitad) para alertar
UMBRAL_PICO_Z = 3.5          # qué tan lejos de lo normal debe estar un día para ser pico
UMBRAL_PICO_VECES = 1.5      # además, el pico debe ser al menos 1,5 veces lo normal
PCT_SIN_CAMBIO = 5           # al comparar períodos, un cambio menor a este % no se considera importante
PCT_CAUSA_CLARA = 70         # % desde el que la causa es "Inductiva" o "Capacitiva"; si no, "Mixta"


class ErrorArchivo(Exception):
    """Error que se muestra al usuario cuando el archivo no sirve."""


# ==========================================================
# BLOQUE 3 - LEER Y VALIDAR LOS ARCHIVOS
# ==========================================================

def leer_csv(contenido: bytes) -> pd.DataFrame:
    """
    Lee el CSV (separado por ';') a partir de sus bytes.
    Primero intenta con UTF-8 y, si falla, con latin-1.
    La columna 'Fecha' se lee como texto, igual que en Colab.
    """
    try:
        texto = contenido.decode("utf-8-sig")  # utf-8-sig también quita la marca BOM de Excel
    except UnicodeDecodeError:
        texto = contenido.decode("latin-1")

    try:
        df = pd.read_csv(io.StringIO(texto), sep=";", dtype={"Fecha": str})
    except Exception as e:
        raise ErrorArchivo(f"No se pudo leer el archivo como CSV separado por ';'. Detalle: {e}")

    # Quitar espacios accidentales alrededor de los nombres de columna
    df.columns = [str(c).strip() for c in df.columns]
    return df


def leer_excel(contenido: bytes) -> pd.DataFrame:
    """Lee la primera hoja del Excel del modo B. El ID se lee como texto, para buscarlo en el diccionario."""
    try:
        df = pd.read_excel(io.BytesIO(contenido), dtype={"Id de Cliente": str}, engine="openpyxl")
    except Exception as e:
        raise ErrorArchivo(f"No se pudo leer el archivo como Excel (.xlsx). Detalle: {e}")
    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how="all")


def leer_matriz(contenido: bytes, matriz: str) -> pd.DataFrame:
    """Lee el archivo tal como viene, según el modo (A = CSV, B = Excel)."""
    return leer_excel(contenido) if matriz == MODO_B else leer_csv(contenido)


def convertir_matriz_b(df: pd.DataFrame) -> pd.DataFrame:
    """
    Pasa la matriz del modo B a la estructura de la del modo A: mismos nombres
    y orden de columnas, y fechas dd-mm-aaaa. Descarta la "Potencia".
    """
    horas = [str(i) for i in range(24)]
    df = df[COLUMNAS_MATRIZ_B].set_axis(["Fecha", "Sic", "Id Var"] + horas + ["Total"], axis=1)
    df["Id Var"] = df["Id Var"].astype(str).str.strip()
    df = df[df["Id Var"] != "Potencia"].copy()
    df["Id Var"] = df["Id Var"].replace(EQUIVALENCIAS_ENERGIA_B)
    if "Reactiva penalizada" not in set(df["Id Var"]):
        raise ErrorArchivo('El archivo no trae filas de "Penalizada" en la columna "Tipo de Energia".')
    df["Fecha"] = pd.to_datetime(df["Fecha"], format="%Y-%m-%d", errors="coerce").dt.strftime("%d-%m-%Y")
    return df[["Fecha", "Sic", "Id Var", "Total"] + horas]


def leer_diccionario(contenido: bytes, matriz: str = MODO_A) -> tuple:
    """
    Lee el diccionario de tiendas (.txt) a partir de sus bytes.
    Formato: una línea por tienda  ->  Código;Nombre de la tienda
    Se ignoran las líneas vacías, las que empiezan con # y el encabezado ("Sic;Nombre" o "ID;Nombre").
    Primero intenta con UTF-8 y, si falla, con latin-1.
    Devuelve (diccionario, avisos).
    """
    try:
        texto = contenido.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = contenido.decode("latin-1")

    mapa, malas, repetidos = {}, [], []
    for numero, linea in enumerate(texto.splitlines(), start=1):
        linea = linea.strip()
        if not linea or linea.startswith("#"):
            continue
        partes = linea.split(";", 1)
        if len(partes) != 2 or not partes[0].strip() or not partes[1].strip():
            malas.append(numero)
            continue
        sic, nombre = partes[0].strip(), partes[1].strip()
        if sic.lower() in ("sic", "id") and nombre.lower() == "nombre":
            continue  # encabezado
        if sic in mapa and mapa[sic] != nombre:
            repetidos.append(sic)
        mapa[sic] = nombre

    if not mapa:
        raise ErrorArchivo(
            "El diccionario de tiendas está vacío o no tiene el formato correcto. "
            f"Cada línea debe ser: {MATRICES[matriz]['linea']} (por ejemplo: {MATRICES[matriz]['ejemplo']})."
        )
    avisos = []
    if malas:
        lista = ", ".join(map(str, malas[:20])) + ("…" if len(malas) > 20 else "")
        avisos.append(f"En el diccionario se ignoraron {len(malas)} línea(s) sin el formato {MATRICES[matriz]['linea']} (líneas {lista}).")
    if repetidos:
        avisos.append(f"En el diccionario hay códigos repetidos con nombres distintos; se usó el último: {', '.join(sorted(set(repetidos)))}")
    return mapa, avisos


def validar_columnas(df: pd.DataFrame, columnas=COLUMNAS_OBLIGATORIAS) -> None:
    """Revisa que estén todas las columnas obligatorias; si falta alguna, avisa cuáles."""
    faltantes = [col for col in columnas if col not in df.columns]
    if faltantes:
        raise ErrorArchivo(
            "Al archivo le faltan estas columnas obligatorias: " + ", ".join(faltantes)
        )


# ==========================================================
# BLOQUE 4 - PREPARAR DATOS
# ==========================================================

def limpiar_numero(val):
    """Convierte un texto con coma decimal (ej. '12,5') en número. Si no se puede, devuelve 0."""
    if pd.isna(val):
        return 0.0
    if isinstance(val, str):
        val = val.strip()
        val = val.replace(',', '.')
    try:
        return float(val)
    except Exception:
        return 0.0


def preparar_datos(df: pd.DataFrame, avisos: list, mapa_tiendas: dict, matriz: str = MODO_A) -> pd.DataFrame:
    """
    Igual que en Colab:
    - Renombra 'Id Var' a 'tipo_energia'.
    - Borra columnas que no se usan.
    - Crea 'Nombre' a partir de 'Sic'.
    - Renombra las horas 0-23 a H1-H24.
    - Limpia los números (comas decimales).
    - Reemplaza los códigos de energía por su nombre.
    - Convierte 'Fecha' a fecha y ordena.
    Único cambio: los Sic que no están en el diccionario conservan su código
    como nombre (en vez de juntarse todos en 'Desconocido').
    """
    df = df.copy()

    if 'Id Var' in df.columns:
        df = df.rename(columns={'Id Var': 'tipo_energia'})

    # 1. Borrar columnas
    columnas_borrar = ["Cons.", "Id Cliente", "Serial No.", "Funcionalidad"]
    existentes = [col for col in columnas_borrar if col in df.columns]
    if existentes:
        df = df.drop(columns=existentes)

    # 2. Crear la columna 'Nombre' a partir de 'Sic'
    if 'Sic' in df.columns:
        sic_texto = df['Sic'].astype(str).str.strip()
        nombres = sic_texto.map(mapa_tiendas)

        # Sic que no están en el diccionario: se usa el propio código
        no_encontrados = nombres.isna()
        if no_encontrados.any():
            codigos = sorted(sic_texto[no_encontrados].unique())
            nombres = nombres.fillna(sic_texto + " (sin nombre)")
            avisos.append(
                f"Hay {len(codigos)} código(s) {MATRICES[matriz]['codigo']} que no están en el diccionario de tiendas. "
                f"Se muestran con su código: {', '.join(codigos)}"
            )

        posicion = df.columns.get_loc('Sic')
        df.insert(posicion + 1, 'Nombre', nombres)
        df = df.drop(columns=['Sic'])

    # 3. Renombrar horas 0-23 a H1-H24
    renombrar_horas = {str(i): f"H{i+1}" for i in range(24)}
    renombrar_horas = {viejo: nuevo for viejo, nuevo in renombrar_horas.items() if viejo in df.columns}
    if renombrar_horas:
        df = df.rename(columns=renombrar_horas)

    # 3.1 Limpiar números de las horas y del Total
    for col in [c for c in COLUMNAS_HORAS if c in df.columns]:
        df[col] = df[col].apply(limpiar_numero)
    if 'Total' in df.columns:
        df['Total'] = df['Total'].apply(limpiar_numero)

    # 4. Reemplazar nombres de energía
    if "tipo_energia" in df.columns:
        df["tipo_energia"] = df["tipo_energia"].replace(EQUIVALENCIAS_ENERGIA)

    # Convertir Fecha (formato dd-mm-aaaa) y ordenar
    if "Fecha" in df.columns:
        filas_antes = len(df)
        df["Fecha"] = pd.to_datetime(df["Fecha"], format='%d-%m-%Y', errors='coerce')
        df = df.dropna(subset=['Fecha'])
        descartadas = filas_antes - len(df)
        if descartadas:
            avisos.append(
                f"Se descartaron {descartadas} fila(s) porque la fecha no tenía el formato {MATRICES[matriz]['fecha']}."
            )

    columnas_orden = ["Nombre", "Fecha", "tipo_energia"]
    if all(col in df.columns for col in columnas_orden):
        df = df.sort_values(by=columnas_orden).reset_index(drop=True)

    return df


# ==========================================================
# BLOQUE 5 - CALCULAR REACTIVA PENALIZADA
# ==========================================================

def calcular_reactiva_penalizada(df: pd.DataFrame, avisos: list) -> pd.DataFrame:
    """
    Reactiva penalizada = (Reactiva capacitiva + Reactiva inductiva) - Activa importada / 2
    Si el resultado es negativo, se reemplaza por 0. Se calcula hora por hora.
    Mejora: si falta alguno de los tres tipos de energía, ese valor se toma como 0.
    """
    tabla = df.pivot_table(
        index=["Nombre", "Fecha"],
        columns="tipo_energia",
        values=COLUMNAS_HORAS,
        aggfunc="sum",
    )

    # Avisar qué tiendas no tienen alguno de los tipos que usa la fórmula
    tipos_por_tienda = df.groupby("Nombre")["tipo_energia"].apply(set)
    for tipo in TIPOS_FORMULA:
        sin_tipo = sorted(t for t, tipos in tipos_por_tienda.items() if tipo not in tipos)
        if sin_tipo:
            avisos.append(
                f"Para la Reactiva penalizada se tomó '{tipo}' como 0 en estas tiendas, "
                f"porque no tienen ese dato: {', '.join(map(str, sin_tipo))}"
            )

    def valor(hora, tipo):
        """Devuelve la columna (hora, tipo) o ceros si no existe / está vacía."""
        if (hora, tipo) in tabla.columns:
            return tabla[(hora, tipo)].fillna(0)
        return pd.Series(0.0, index=tabla.index)

    reactiva = pd.DataFrame(index=tabla.index)
    for hora in COLUMNAS_HORAS:
        activa = valor(hora, "Activa importada")
        capacitiva = valor(hora, "Reactiva capacitiva")
        inductiva = valor(hora, "Reactiva inductiva")
        penalizada = (capacitiva + inductiva) - (activa / 2)
        reactiva[hora] = penalizada.clip(lower=0)

    reactiva["Total"] = reactiva[COLUMNAS_HORAS].sum(axis=1)
    reactiva = reactiva.reset_index()
    reactiva["tipo_energia"] = "Reactiva penalizada"

    columnas_finales = ["Nombre", "Fecha", "tipo_energia"] + COLUMNAS_HORAS + ["Total"]
    reactiva = reactiva[columnas_finales]

    df = pd.concat([df, reactiva], ignore_index=True)
    df = df.sort_values(by=["Nombre", "Fecha", "tipo_energia"]).reset_index(drop=True)
    return df


# ==========================================================
# BLOQUE 6 - TABLAS RESUMEN (tablas dinámicas)
# ==========================================================

def crear_tabla_consumo(df: pd.DataFrame) -> pd.DataFrame:
    """Consumo diario: una fila por tienda y fecha, una columna por tipo de energía (suma de 'Total')."""
    tabla = pd.pivot_table(
        df,
        index=["Nombre", "Fecha"],
        columns="tipo_energia",
        values="Total",
        aggfunc="sum",
    )
    return tabla.reset_index()


def crear_tabla_perfil(df: pd.DataFrame) -> pd.DataFrame:
    """Perfil horario: una fila por tienda, fecha y hora (H1-H24), una columna por tipo de energía."""
    perfil = df.melt(
        id_vars=["Nombre", "Fecha", "tipo_energia"],
        value_vars=COLUMNAS_HORAS,
        var_name="Hora",
        value_name="Valor",
    )
    tabla = pd.pivot_table(
        perfil,
        index=["Nombre", "Fecha", "Hora"],
        columns="tipo_energia",
        values="Valor",
        aggfunc="sum",
    )
    return tabla.reset_index()


# ==========================================================
# PROCESAMIENTO COMPLETO (se guarda en caché)
# ==========================================================

# La memoria (caché) es de cada usuario: guarda solo el último archivo
# y se borra cuando cierra la página. Nadie más puede usar esos datos.
MEMORIA = {"scope": "session", "max_entries": 1}


def procesar(contenido: bytes, contenido_dic: bytes, matriz: str = MODO_A):
    """
    Hace todo el proceso a partir de la matriz (CSV o Excel) y del diccionario de tiendas (.txt).
    En el modo B la Reactiva penalizada ya viene en el archivo: no se calcula.
    Devuelve: datos originales, datos procesados, tabla de consumo,
    tabla de perfil y la lista de avisos.
    """
    mapa_tiendas, avisos = leer_diccionario(contenido_dic, matriz)
    df_original = leer_matriz(contenido, matriz)
    validar_columnas(df_original, MATRICES[matriz]["columnas"])
    entrada = convertir_matriz_b(df_original) if matriz == MODO_B else df_original
    df = preparar_datos(entrada, avisos, mapa_tiendas, matriz)
    if df.empty:
        raise ErrorArchivo(f"El archivo no tiene filas con fechas válidas (formato {MATRICES[matriz]['fecha']}).")
    if matriz == MODO_A:
        df = calcular_reactiva_penalizada(df, avisos)
    tabla_consumo = crear_tabla_consumo(df)
    tabla_perfil = crear_tabla_perfil(df)
    return df_original, df, tabla_consumo, tabla_perfil, avisos


@st.cache_data(show_spinner="Procesando el archivo...", **MEMORIA)
def procesar_en_cache(contenido: bytes, contenido_dic: bytes, matriz: str):
    """Igual que procesar(), pero Streamlit recuerda el resultado para no repetirlo."""
    return procesar(contenido, contenido_dic, matriz)


# ==========================================================
# BLOQUES 8 y 9 - EXCEL EN MEMORIA
# Se crean solo al hacer clic en su botón de descarga (data=lambda: ...).
# ==========================================================

def generar_informe_tienda(df, tabla_consumo, tabla_perfil, tienda) -> bytes:
    """Crea en memoria el Excel 'Informe_<tienda>.xlsx' con sus tres hojas (fechas sin hora)."""
    matriz = df[df["Nombre"] == tienda].copy()
    consumo = tabla_consumo[tabla_consumo["Nombre"] == tienda].copy()
    perfil = tabla_perfil[tabla_perfil["Nombre"] == tienda].copy()

    for tabla in (matriz, consumo, perfil):
        tabla["Fecha"] = tabla["Fecha"].dt.date

    salida = io.BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        matriz.to_excel(writer, sheet_name="Matriz Energética", index=False)
        consumo.to_excel(writer, sheet_name="Consumo Diario", index=False)
        perfil.to_excel(writer, sheet_name="Perfil Horario", index=False)
    return salida.getvalue()


def generar_matriz_completa(df) -> bytes:
    """Crea en memoria el Excel con todo el DataFrame procesado."""
    salida = io.BytesIO()
    df.to_excel(salida, index=False, engine="openpyxl")
    return salida.getvalue()


# ==========================================================
# RESUMEN GLOBAL Y ANÁLISIS (cálculos nuevos)
# Usan la tabla de consumo diario, que ya trae la Reactiva
# penalizada de cada tienda y día. No cambian los cálculos
# anteriores: solo los filtran y resumen.
# ==========================================================

def filtrar_rango(tabla: pd.DataFrame, inicio, fin) -> pd.DataFrame:
    """Deja solo las filas con Fecha entre inicio y fin (ambas incluidas)."""
    inicio, fin = pd.Timestamp(inicio), pd.Timestamp(fin)
    return tabla[(tabla["Fecha"] >= inicio) & (tabla["Fecha"] <= fin)]


def consumo_diario_global(consumo_rango: pd.DataFrame) -> pd.DataFrame:
    """Suma todas las tiendas: una fila por fecha, una columna por tipo de energía."""
    return consumo_rango.drop(columns="Nombre").groupby("Fecha").sum().reset_index()


def totales_por_energia(consumo_rango: pd.DataFrame) -> dict:
    """Suma de todas las tiendas y días del rango para cada tipo de energía."""
    tipos = [c for c in consumo_rango.columns if c not in ["Nombre", "Fecha"]]
    ordenados = [t for t in ORDEN_ENERGIAS if t in tipos] + [t for t in tipos if t not in ORDEN_ENERGIAS]
    return {t: float(consumo_rango[t].sum()) for t in ordenados}


def serie_penalizada(consumo_rango: pd.DataFrame, tienda: str) -> pd.DataFrame:
    """Reactiva penalizada diaria de una tienda, ordenada por fecha."""
    datos = consumo_rango[consumo_rango["Nombre"] == tienda][["Fecha", "Reactiva penalizada"]]
    return datos.fillna(0).sort_values("Fecha").reset_index(drop=True)


def detectar_aumentos(consumo_rango: pd.DataFrame, umbral_pct=UMBRAL_AUMENTO_PCT) -> pd.DataFrame:
    """
    Tiendas cuya Reactiva penalizada sube con el tiempo.
    - Compara el promedio diario de la 2ª mitad del rango contra la 1ª mitad.
    - Alerta si la tendencia (línea recta) sube y el aumento es >= umbral_pct
      (o si antes era 0 y ahora aparece).
    - Clasifica: "Abrupto" si los datos se parecen más a un salto (escalón)
      que a una subida constante; si no, "Gradual".
    """
    filas = []
    for tienda, grupo in consumo_rango.groupby("Nombre"):
        serie = serie_penalizada(grupo, tienda)
        valores = serie["Reactiva penalizada"].to_numpy(dtype=float)
        n = len(valores)
        if n < MIN_DIAS_ANALISIS:
            continue

        mitad = n // 2
        prom_inicio = valores[:mitad].mean()
        prom_final = valores[n - mitad:].mean()
        x = np.arange(n)
        pendiente, intercepto = np.polyfit(x, valores, 1)
        if pendiente <= 0 or prom_final <= prom_inicio:
            continue

        if prom_inicio > 0:
            aumento_pct = (prom_final - prom_inicio) / prom_inicio * 100
            if aumento_pct < umbral_pct:
                continue
        else:
            aumento_pct = np.nan  # antes era 0: no se puede calcular el %

        # ¿Subida constante o salto? Se compara el error de cada modelo.
        error_recta = ((valores - (pendiente * x + intercepto)) ** 2).sum()
        mejor_error_salto, dia_salto = np.inf, None
        for k in range(1, n):
            antes, despues = valores[:k], valores[k:]
            if despues.mean() <= antes.mean():
                continue
            error = ((antes - antes.mean()) ** 2).sum() + ((despues - despues.mean()) ** 2).sum()
            if error < mejor_error_salto:
                mejor_error_salto, dia_salto = error, k
        abrupto = dia_salto is not None and mejor_error_salto < 0.5 * error_recta

        filas.append({
            "Tienda": tienda,
            "Tipo de aumento": "Abrupto" if abrupto else "Gradual",
            "Desde": fecha_corta(serie["Fecha"].iloc[dia_salto]) if abrupto else "—",
            "Promedio diario al inicio": prom_inicio,
            "Promedio diario al final": prom_final,
            "Aumento (%)": aumento_pct,
            "_aumento": prom_final - prom_inicio,
        })

    columnas = ["Tienda", "Tipo de aumento", "Desde", "Promedio diario al inicio",
                "Promedio diario al final", "Aumento (%)"]
    if not filas:
        return pd.DataFrame(columns=columnas)
    # Primero las tiendas con mayor aumento (en valor, no en %)
    return pd.DataFrame(filas).sort_values("_aumento", ascending=False)[columnas].reset_index(drop=True)


def detectar_picos(consumo_rango: pd.DataFrame, umbral_z=UMBRAL_PICO_Z,
                   umbral_veces=UMBRAL_PICO_VECES) -> pd.DataFrame:
    """
    Días con Reactiva penalizada muy por encima de lo normal en esa tienda.
    "Normal" = la mediana de la tienda en el rango. Un día es pico si se aleja
    de lo normal más de umbral_z veces la variación típica (MAD) y además
    es al menos umbral_veces veces lo normal.
    """
    filas = []
    for tienda, grupo in consumo_rango.groupby("Nombre"):
        serie = serie_penalizada(grupo, tienda)
        valores = serie["Reactiva penalizada"].to_numpy(dtype=float)
        if len(valores) < MIN_DIAS_ANALISIS:
            continue

        normal = np.median(valores)
        variacion = 1.4826 * np.median(np.abs(valores - normal))
        if variacion > 0:
            es_pico = (valores - normal) / variacion > umbral_z
        else:
            # Casi todos los días son iguales: cualquier día por encima es raro
            es_pico = valores > normal
        es_pico &= valores >= umbral_veces * normal
        es_pico &= valores > 0

        for i in np.flatnonzero(es_pico):
            filas.append({
                "Tienda": tienda,
                "Fecha": serie["Fecha"].iloc[i],
                "Reactiva penalizada del día": valores[i],
                "Valor normal (mediana)": normal,
                "Veces sobre lo normal": valores[i] / normal if normal > 0 else np.nan,
                "_exceso": valores[i] - normal,
            })

    columnas = ["Tienda", "Fecha", "Reactiva penalizada del día",
                "Valor normal (mediana)", "Veces sobre lo normal"]
    if not filas:
        return pd.DataFrame(columns=columnas)
    return pd.DataFrame(filas).sort_values("_exceso", ascending=False)[columnas].reset_index(drop=True)


def solo_pico_mas_alto(picos: pd.DataFrame) -> pd.DataFrame:
    """Deja un solo pico por tienda: el más alto (la tabla ya viene ordenada de mayor a menor)."""
    return picos.drop_duplicates("Tienda").reset_index(drop=True)


def ranking_penalizada(consumo_rango: pd.DataFrame) -> pd.DataFrame:
    """Tiendas ordenadas de mayor a menor Reactiva penalizada total en el rango."""
    datos = consumo_rango.copy()
    datos["Reactiva penalizada"] = datos["Reactiva penalizada"].fillna(0)
    tabla = datos.groupby("Nombre")["Reactiva penalizada"].agg(["sum", "mean", "count"]).reset_index()
    tabla.columns = ["Tienda", "Total", "Promedio diario", "Días"]
    total_general = tabla["Total"].sum()
    tabla["% del total"] = tabla["Total"] / total_general * 100 if total_general > 0 else 0.0
    tabla = tabla.sort_values("Total", ascending=False).reset_index(drop=True)
    tabla.insert(0, "Puesto", range(1, len(tabla) + 1))
    return tabla


# ==========================================================
# CAUSA DE LA PENALIZACIÓN (capacitiva o inductiva)
# No cambia la fórmula: reparte la Reactiva penalizada ya calculada.
# ==========================================================

def repartir_penalizada(tabla_perfil: pd.DataFrame, matriz: str = MODO_A) -> pd.DataFrame:
    """
    Reparte la Reactiva penalizada de cada hora entre capacitiva e inductiva,
    en proporción a cuánto hubo de cada una en esa hora. Las dos partes
    siempre suman la penalizada. Ejemplo: penalizada 10, con 3 de capacitiva
    y 9 de inductiva -> 2,5 por capacitiva y 7,5 por inductiva.
    En el modo B la penalizada del archivo no cuenta la capacitiva
    (es la inductiva menos la mitad de la activa): toda es por inductiva.
    """
    def columna(tipo):
        if tipo in tabla_perfil.columns:
            return tabla_perfil[tipo].fillna(0)
        return pd.Series(0.0, index=tabla_perfil.index)

    penalizada, capacitiva = columna("Reactiva penalizada"), columna("Reactiva capacitiva")
    suma = capacitiva + columna("Reactiva inductiva")
    reparto = tabla_perfil[["Nombre", "Fecha", "Hora"]].copy()
    reparto.columns.name = None
    reparto["Penalizada"] = penalizada
    reparto["Por capacitiva"] = (
        0.0 if matriz == MODO_B else (penalizada * capacitiva / suma.where(suma > 0)).fillna(0))
    reparto["Por inductiva"] = penalizada - reparto["Por capacitiva"]
    return reparto


COLUMNAS_CAUSA = ["Por capacitiva", "Por inductiva"]


def texto_causa(capacitiva, inductiva) -> str:
    """Ejemplos: 'Inductiva (85%)', 'Capacitiva (92%)', 'Mixta (55% inductiva)'."""
    total = capacitiva + inductiva
    if not total > 0:
        return "—"
    pct = inductiva / total * 100
    if pct >= PCT_CAUSA_CLARA:
        return f"Inductiva ({pct:.0f}%)"
    if 100 - pct >= PCT_CAUSA_CLARA:
        return f"Capacitiva ({100 - pct:.0f}%)"
    return f"Mixta ({pct:.0f}% inductiva)"


def agregar_causa(tabla: pd.DataFrame, causas: pd.DataFrame, por_dia=False) -> pd.DataFrame:
    """Agrega la columna 'Causa': la de cada tienda en el rango o, con por_dia, la de ese día."""
    claves = ["Nombre", "Fecha"] if por_dia else ["Nombre"]
    sumas = causas.groupby(claves)[COLUMNAS_CAUSA].sum()
    textos = {clave: texto_causa(*valores) for clave, valores in zip(sumas.index, sumas.to_numpy())}
    filas = zip(tabla["Tienda"], tabla["Fecha"]) if por_dia else tabla["Tienda"]
    tabla = tabla.copy()
    tabla["Causa"] = [textos.get(clave, "—") for clave in filas]
    return tabla


@st.cache_data(show_spinner=False, **MEMORIA)
def causas_diarias_en_cache(contenido: bytes, contenido_dic: bytes, matriz: str) -> pd.DataFrame:
    """Penalizada por capacitiva y por inductiva de cada tienda y día."""
    tabla_perfil = procesar_en_cache(contenido, contenido_dic, matriz)[3]
    reparto = repartir_penalizada(tabla_perfil, matriz)
    return reparto.groupby(["Nombre", "Fecha"], as_index=False)[COLUMNAS_CAUSA].sum()


# ==========================================================
# COMPARAR DOS PERÍODOS
# Usa promedios diarios, para que sea justo aunque los
# períodos tengan distinta cantidad de días.
# ==========================================================

def promedios_por_tienda(consumo: pd.DataFrame, periodo) -> pd.DataFrame:
    """Promedio diario de cada tienda (filas) y tipo de energía (columnas) en un período."""
    datos = filtrar_rango(consumo, *periodo).drop(columns="Fecha")
    return datos.fillna(0).groupby("Nombre").mean()


def comparar_totales(prom_a: pd.DataFrame, prom_b: pd.DataFrame) -> pd.DataFrame:
    """Suma de los promedios diarios de las tiendas, por tipo de energía, en cada período."""
    tipos = [t for t in ORDEN_ENERGIAS if t in prom_a.columns] + [t for t in prom_a.columns if t not in ORDEN_ENERGIAS]
    a, b = prom_a[tipos].sum(), prom_b[tipos].sum()
    return pd.DataFrame({
        "Tipo de energía": tipos, "Período A": a.to_numpy(), "Período B": b.to_numpy(),
        "Cambio": (b - a).to_numpy(), "Cambio (%)": ((b - a) / a.where(a > 0) * 100).to_numpy(),
    })


def comparar_tiendas(prom_a: pd.DataFrame, prom_b: pd.DataFrame, energia: str) -> pd.DataFrame:
    """Compara cada tienda en un tipo de energía; primero las que más subieron."""
    sube, baja = (("🔴 Empeoró", "🟢 Mejoró") if energia == "Reactiva penalizada" else ("🔺 Subió", "🔻 Bajó"))
    tabla = pd.DataFrame({"Período A": prom_a[energia], "Período B": prom_b[energia]})
    tabla["Cambio"] = tabla["Período B"] - tabla["Período A"]
    tabla["Cambio (%)"] = tabla["Cambio"] / tabla["Período A"].where(tabla["Período A"] > 0) * 100
    importante = (tabla["Cambio"] != 0) & ~(tabla["Cambio (%)"].abs() < PCT_SIN_CAMBIO)
    tabla["Resultado"] = np.select(
        [importante & (tabla["Cambio"] > 0), importante & (tabla["Cambio"] < 0)], [sube, baja], "⚪ Sin cambio importante")
    tabla = tabla.rename_axis("Tienda").reset_index().sort_values("Cambio", ascending=False)
    return tabla.reset_index(drop=True)


# ==========================================================
# DATOS FALTANTES
# Al limpiar los números, un dato vacío queda en 0. Por eso se
# buscan días que no están y horas en las que la tienda no
# consumió ni entregó energía activa.
# ==========================================================

def calidad_diaria(tabla_perfil: pd.DataFrame) -> pd.DataFrame:
    """Cuántas horas en cero (sin activa importada ni exportada) tiene cada tienda en cada día."""
    activa = pd.Series(0.0, index=tabla_perfil.index)
    for tipo in ("Activa importada", "Activa exportada"):
        if tipo in tabla_perfil.columns:
            activa = activa + tabla_perfil[tipo].fillna(0).abs()
    datos = pd.DataFrame({"Nombre": tabla_perfil["Nombre"], "Fecha": tabla_perfil["Fecha"], "Horas en cero": activa == 0})
    return datos.groupby(["Nombre", "Fecha"], as_index=False)["Horas en cero"].sum()


@st.cache_data(show_spinner=False, **MEMORIA)
def calidad_diaria_en_cache(contenido: bytes, contenido_dic: bytes, matriz: str) -> pd.DataFrame:
    return calidad_diaria(procesar_en_cache(contenido, contenido_dic, matriz)[3])


def fechas_resumidas(fechas) -> str:
    """Une los días seguidos. Ejemplo: '5/10/2026, 8/10/2026 al 12/10/2026'."""
    tramos = []
    for fecha in sorted(fechas):
        if tramos and fecha - tramos[-1][1] == pd.Timedelta(days=1):
            tramos[-1][1] = fecha
        else:
            tramos.append([fecha, fecha])
    return ", ".join(fecha_corta(a) if a == b else f"{fecha_corta(a)} al {fecha_corta(b)}" for a, b in tramos)


def detectar_faltantes(calidad: pd.DataFrame, inicio, fin, tiendas) -> tuple:
    """
    Busca en cada tienda días sin datos, días completos en cero y horas sueltas en cero.
    Los días que no tiene NINGUNA tienda no cuentan como falla de cada una: se devuelven aparte.
    Devuelve (tabla con las tiendas que tienen faltantes, fechas que no están en todo el archivo).
    """
    calidad = filtrar_rango(calidad, inicio, fin)
    fechas = set(calidad["Fecha"])
    sin_nadie = [f for f in pd.date_range(inicio, fin) if f not in fechas]
    por_tienda = dict(list(calidad.groupby("Nombre")))
    filas = []
    for tienda in tiendas:
        datos = por_tienda.get(tienda, calidad.iloc[:0])
        faltan = fechas - set(datos["Fecha"])
        en_cero = datos.loc[datos["Horas en cero"] == 24, "Fecha"]
        horas = int(datos.loc[datos["Horas en cero"] < 24, "Horas en cero"].sum())
        if not (faltan or len(en_cero) or horas):
            continue
        detalle = [f"Sin datos: {fechas_resumidas(faltan)}"] if faltan else []
        if len(en_cero):
            detalle.append(f"En cero: {fechas_resumidas(en_cero)}")
        if horas:
            detalle.append("Horas sueltas en cero: "
                           + fechas_resumidas(datos.loc[datos["Horas en cero"].between(1, 23), "Fecha"]))
        horas_malas = 24 * (len(faltan) + len(en_cero)) + horas
        filas.append({
            "Tienda": tienda, "Días sin datos": len(faltan), "Días en cero": len(en_cero),
            "Horas sueltas en cero": horas, "Datos completos (%)": 100 - horas_malas / (24 * len(fechas)) * 100,
            "Detalle": ". ".join(detalle),
        })
    columnas = ["Tienda", "Días sin datos", "Días en cero", "Horas sueltas en cero", "Datos completos (%)", "Detalle"]
    tabla = pd.DataFrame(filas, columns=columnas).sort_values("Datos completos (%)", kind="stable")
    return tabla.reset_index(drop=True), sin_nadie


# ==========================================================
# INFORME DE ALERTAS EN EXCEL (modo Análisis)
# Recibe los resultados que se ven en pantalla, así que respeta
# el rango, las tiendas excluidas, los umbrales y los apartados.
# ==========================================================

TOP_GRAFICAS = 10            # cuántas tiendas llevan gráfica en cada apartado
AZUL_INFORME = "0B3D91"
ROJO_INFORME = "EC4647"
GRIS_TEXTO = "5B6472"
NUM_2 = "#,##0.00"
NUM_PCT = '0.0"%"'


def _escribir(hoja, fila, columna, valor, formato=None, **estilo):
    """Escribe una celda. Los textos siempre quedan como texto (nunca como fórmula)."""
    if isinstance(valor, (float, np.floating)) and np.isnan(valor):
        valor = None
    if isinstance(valor, np.generic):
        valor = valor.item()
    if isinstance(valor, pd.Timestamp):
        valor = valor.to_pydatetime()
    if isinstance(valor, str) and valor.isdecimal() and str(int(valor)) == valor:
        valor = int(valor)  # tiendas como "1234": evita el triángulo verde de Excel
    celda = hoja.cell(fila, columna, valor)
    if isinstance(valor, str):
        celda.data_type = "s"
    if formato:
        celda.number_format = formato
    for propiedad, dato in estilo.items():
        setattr(celda, propiedad, dato)
    return celda


def _titulo_hoja(hoja, titulo, subtitulo, ultima_columna):
    """Franja azul con el título y, debajo, una explicación corta."""
    hoja.sheet_view.showGridLines = False
    hoja.column_dimensions["A"].width = 2
    for columna in range(1, ultima_columna + 1):
        hoja.cell(1, columna).fill = PatternFill("solid", fgColor=AZUL_INFORME)
    _escribir(hoja, 1, 2, titulo, font=Font(size=18, bold=True, color="FFFFFF"),
              alignment=Alignment(vertical="center"))
    hoja.row_dimensions[1].height = 38
    hoja.merge_cells(start_row=2, start_column=2, end_row=2, end_column=ultima_columna)
    _escribir(hoja, 2, 2, subtitulo, font=Font(size=10, italic=True, color=GRIS_TEXTO),
              alignment=Alignment(vertical="center", wrap_text=True))
    hoja.row_dimensions[2].height = 46
    # Al imprimir: horizontal y todo el ancho en una página
    hoja.page_setup.orientation = "landscape"
    hoja.page_setup.fitToWidth = 1
    hoja.page_setup.fitToHeight = 0
    hoja.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def _escribir_tabla(hoja, tabla, fila, formatos, barra=None):
    """Tabla con encabezado azul, filas alternas y filtros. 'barra' = columna con barras de color."""
    borde = Border(bottom=Side(style="thin", color="DDE3EC"))
    for j, nombre in enumerate(tabla.columns, start=2):
        _escribir(hoja, fila, j, nombre, font=Font(bold=True, color="FFFFFF"),
                  fill=PatternFill("solid", fgColor=AZUL_INFORME),
                  alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
    hoja.row_dimensions[fila].height = 34
    for i, valores in enumerate(tabla.itertuples(index=False), start=fila + 1):
        for j, (nombre, valor) in enumerate(zip(tabla.columns, valores), start=2):
            es_numero = nombre in formatos and nombre != "Puesto"
            celda = _escribir(
                hoja, i, j, valor, formatos.get(nombre), border=borde,
                alignment=Alignment(
                    horizontal="left" if nombre == "Tienda" else ("right" if es_numero else "center")),
            )
            if nombre == "Tienda":
                celda.font = Font(bold=True)
            if (i - fila) % 2 == 0:
                celda.fill = PatternFill("solid", fgColor="F4F7FB")
    ultima = fila + len(tabla)
    letra_fin = get_column_letter(len(tabla.columns) + 1)
    hoja.auto_filter.ref = f"B{fila}:{letra_fin}{ultima}"
    if barra and len(tabla):
        letra = get_column_letter(list(tabla.columns).index(barra) + 2)
        hoja.conditional_formatting.add(
            f"{letra}{fila + 1}:{letra}{ultima}",
            DataBarRule(start_type="num", start_value=0, end_type="max", color="F5A3A3"),
        )


def _anchos(hoja, anchos):
    """Ancho de las columnas, empezando en la B."""
    for j, ancho in enumerate(anchos, start=2):
        hoja.column_dimensions[get_column_letter(j)].width = ancho


def _graficas_tiendas(libro, datos, nombre_hoja, titulo, subtitulo, consumo_rango, tiendas, fechas_pico=None):
    """
    Hoja con una gráfica por tienda (2 por fila). Son gráficas propias de Excel.
    Sin 'fechas_pico' dibuja la línea de tendencia; con 'fechas_pico' marca los picos.
    """
    hoja = libro.create_sheet(nombre_hoja)
    _titulo_hoja(hoja, titulo, subtitulo, 22)
    for n, tienda in enumerate(tiendas):
        serie = serie_penalizada(consumo_rango, tienda)
        valores = serie["Reactiva penalizada"].to_numpy(dtype=float)
        if fechas_pico is None:
            x = np.arange(len(valores))
            pendiente, intercepto = np.polyfit(x, valores, 1)
            extra, nombre_extra = pendiente * x + intercepto, "Tendencia"
        else:
            es_pico = serie["Fecha"].isin(fechas_pico[tienda]).to_numpy()
            extra, nombre_extra = np.where(es_pico, valores, np.nan), "Pico"

        # Datos de la gráfica: 3 columnas en la hoja "Datos de gráficas"
        col = 1 if datos.max_column == 1 and datos.cell(1, 1).value is None else datos.max_column + 2
        _escribir(datos, 1, col, f"{nombre_extra}: {tienda}", font=Font(bold=True))
        for k, encabezado in enumerate(["Fecha", "Reactiva penalizada", nombre_extra]):
            _escribir(datos, 2, col + k, encabezado, font=Font(bold=True))
            datos.column_dimensions[get_column_letter(col + k)].width = 20 if k else 24
        for i, (fecha, valor, otro) in enumerate(zip(serie["Fecha"], valores, extra), start=3):
            _escribir(datos, i, col, fecha, "dd/mm/yyyy")
            _escribir(datos, i, col + 1, valor, NUM_2)
            _escribir(datos, i, col + 2, otro, NUM_2)
        ultima = len(serie) + 2

        grafica = LineChart()
        grafica.title = f"{n + 1}. {tienda}"
        grafica.height, grafica.width = 7.5, 17
        grafica.add_data(Reference(datos, min_col=col + 1, max_col=col + 2, min_row=2, max_row=ultima),
                         titles_from_data=True)
        grafica.set_categories(Reference(datos, min_col=col, min_row=3, max_row=ultima))
        linea, segunda = grafica.series
        linea.graphicalProperties.line.solidFill = ROJO_INFORME
        linea.graphicalProperties.line.width = 22000
        linea.marker.symbol = "none"
        linea.smooth = segunda.smooth = False
        if fechas_pico is None:
            segunda.graphicalProperties.line.solidFill = "5B5B5B"
            segunda.graphicalProperties.line.dashStyle = "dash"
            segunda.marker.symbol = "none"
        else:
            segunda.graphicalProperties.line.noFill = True
            segunda.marker.symbol = "diamond"
            segunda.marker.size = 10
            segunda.marker.graphicalProperties.solidFill = AZUL_INFORME
            segunda.marker.graphicalProperties.line.solidFill = "FFFFFF"
        grafica.x_axis.number_format = "dd/mm"
        grafica.y_axis.number_format = "#,##0"
        grafica.y_axis.scaling.min = 0
        grafica.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E3E7ED"))
        grafica.x_axis.delete = grafica.y_axis.delete = False
        grafica.x_axis.tickLblSkip = max(1, -(-len(serie) // 12))  # unas 12 fechas, para que se lean
        grafica.legend.position = "b"
        grafica.title.overlay = grafica.legend.overlay = False  # que no tapen el dibujo
        hoja.add_chart(grafica, f"{'B' if n % 2 == 0 else 'L'}{4 + (n // 2) * 16}")
        if n and n % 4 == 0:  # al imprimir: 4 gráficas por página, sin cortarlas
            hoja.row_breaks.append(Break(id=2 + (n // 2) * 16))


def tabla_alertas_por_tienda(aumentos, picos, ranking) -> pd.DataFrame:
    """Una fila por tienda con alerta de aumento o de picos, primero las que tienen más alertas."""
    filas = []
    en_aumento = {} if aumentos is None else aumentos.set_index("Tienda")["Aumento (%)"].to_dict()
    por_tienda = {} if picos is None else dict(list(picos.groupby("Tienda")["Reactiva penalizada del día"]))
    for _, r in ranking.iterrows():
        tienda = r["Tienda"]
        if tienda not in en_aumento and tienda not in por_tienda:
            continue
        alertas = (["Aumento"] if tienda in en_aumento else []) + (["Picos"] if tienda in por_tienda else [])
        fila = {"Tienda": tienda, "Alertas": " + ".join(alertas)}
        if aumentos is not None:
            pct = en_aumento.get(tienda, "—")
            fila["Aumento (%)"] = "Nuevo" if not isinstance(pct, str) and np.isnan(pct) else pct
        if picos is not None:
            fila["Picos"] = len(por_tienda.get(tienda, []))
            fila["Pico más alto"] = por_tienda[tienda].max() if tienda in por_tienda else "—"
        fila["Total penalizada"] = r["Total"]
        fila["% del total"] = r["% del total"]
        fila["Causa"] = r["Causa"]
        fila["_n"] = len(alertas)
        filas.append(fila)
    if not filas:
        return pd.DataFrame()
    return (pd.DataFrame(filas).sort_values(["_n", "Total penalizada"], ascending=False)
            .drop(columns="_n").reset_index(drop=True))


def generar_informe_analisis(consumo_rango, aumentos, picos, ranking, ver_ranking, contexto, faltantes=None) -> bytes:
    """
    Crea en memoria el Excel con el resumen de alertas.
    'aumentos', 'picos' y 'faltantes' son None si ese apartado está oculto en pantalla.
    """
    libro = Workbook()
    resumen = libro.active
    resumen.title = "Resumen"
    datos = libro.create_sheet("Datos de gráficas")
    periodo = f"{fecha_corta(contexto['inicio'])} al {fecha_corta(contexto['fin'])}"

    # ---------- Hoja 1: Resumen ----------
    _titulo_hoja(resumen, "⚡ Informe de alertas de Reactiva penalizada",
                 f"Período analizado: {periodo}   ·   Generado el {contexto['generado']}", 9)
    resumen.row_dimensions[2].height = 24
    _anchos(resumen, [30, 18, 16, 16, 16, 18, 14, 24])

    tarjetas = [("Tiendas analizadas", len(ranking), "#,##0", AZUL_INFORME),
                ("Reactiva penalizada total", ranking["Total"].sum(), "#,##0", AZUL_INFORME)]
    if aumentos is not None:
        tarjetas.append(("Tiendas en aumento", len(aumentos), "#,##0", ROJO_INFORME if len(aumentos) else "0F7B3A"))
    if picos is not None:
        tarjetas.append(("Tiendas con picos", picos["Tienda"].nunique(), "#,##0",
                         ROJO_INFORME if len(picos) else "0F7B3A"))
    for (c1, c2), (nombre, valor, formato, color) in zip([(2, 2), (3, 4), (5, 6), (7, 9)], tarjetas):
        for fila, dato, fuente in [(4, nombre, Font(size=10, color=GRIS_TEXTO)),
                                   (5, valor, Font(size=20, bold=True, color=color))]:
            for c in range(c1, c2 + 1):
                resumen.cell(fila, c).fill = PatternFill("solid", fgColor="F4F7FB")
                if fila == 4:
                    resumen.cell(fila, c).border = Border(top=Side(style="thick", color=color))
            if c2 > c1:
                resumen.merge_cells(start_row=fila, start_column=c1, end_row=fila, end_column=c2)
            _escribir(resumen, fila, c1, dato, formato if fila == 5 else None, font=fuente,
                      alignment=Alignment(horizontal="center", vertical="center"))
    resumen.row_dimensions[4].height = 22
    resumen.row_dimensions[5].height = 36

    fila = 7

    def seccion(texto):
        nonlocal fila
        _escribir(resumen, fila, 2, texto, font=Font(size=13, bold=True, color=AZUL_INFORME))
        fila += 1

    def parrafo(texto, etiqueta=None):
        nonlocal fila
        inicio_col = 3 if etiqueta else 2
        if etiqueta:
            _escribir(resumen, fila, 2, etiqueta, font=Font(bold=True, color=GRIS_TEXTO),
                      alignment=Alignment(vertical="top"))
        resumen.merge_cells(start_row=fila, start_column=inicio_col, end_row=fila, end_column=9)
        _escribir(resumen, fila, inicio_col, texto, alignment=Alignment(wrap_text=True, vertical="top"))
        lineas = -(-len(texto) // (90 if etiqueta else 115))
        resumen.row_dimensions[fila].height = min(409, 16 * max(1, lineas))
        fila += 1

    seccion("Lo más importante")
    if aumentos is not None:
        if aumentos.empty:
            parrafo("• Aumento: ninguna tienda muestra un aumento con el umbral elegido.")
        else:
            a = aumentos.iloc[0]
            cambio = ("antes era 0" if np.isnan(a["Aumento (%)"])
                      else f"+{formato_numero(a['Aumento (%)'], 1)} %")
            desde = f", de golpe desde el {a['Desde']}" if a["Tipo de aumento"] == "Abrupto" else ", de forma gradual"
            parrafo(f"• Mayor aumento: {a['Tienda']} pasó de {formato_numero(a['Promedio diario al inicio'])} a "
                    f"{formato_numero(a['Promedio diario al final'])} en promedio diario ({cambio}){desde}.")
    if picos is not None:
        if picos.empty:
            parrafo("• Picos: no se encontraron picos con los umbrales elegidos.")
        else:
            p = picos.iloc[0]
            parrafo(f"• Mayor pico: {p['Tienda']} llegó a {formato_numero(p['Reactiva penalizada del día'])} el "
                    f"{fecha_corta(p['Fecha'])}; su valor normal es {formato_numero(p['Valor normal (mediana)'])}.")
    if ver_ranking and ranking["Total"].sum() > 0:
        r = ranking.iloc[0]
        parrafo(f"• Mayor Reactiva penalizada: {r['Tienda']} suma {formato_numero(r['Total'])}, "
                f"el {formato_numero(r['% del total'], 1)} % del total.")
        if len(ranking) > TOP_GRAFICAS:
            parrafo(f"• Las {TOP_GRAFICAS} tiendas con más Reactiva penalizada concentran el "
                    f"{formato_numero(ranking['% del total'].head(TOP_GRAFICAS).sum(), 1)} % del total.")
    if contexto["causa"] != "—":
        parrafo(f"• Causa de la penalización, sumando todas las tiendas: {contexto['causa']}.")
    pocos_dias = int((ranking["Días"] < MIN_DIAS_ANALISIS).sum())
    if pocos_dias and (aumentos is not None or picos is not None):
        parrafo(f"• {pocos_dias} tienda(s) tienen menos de {MIN_DIAS_ANALISIS} días de datos en el período, "
                "así que no se evaluaron aumentos ni picos en ellas.")
    if faltantes is not None:
        parrafo("• Datos faltantes: no se encontraron." if faltantes.empty else
                f"• Datos faltantes: {len(faltantes)} tienda(s) tienen días u horas sin datos o en cero, "
                "que pueden alterar las alertas.")
    fila += 1

    seccion("Qué incluye este informe")
    apartados = [n for n, incluido in [("Reactiva en aumento", aumentos is not None),
                                       ("Picos", picos is not None), ("Mayor Reactiva", ver_ranking),
                                       ("Datos faltantes", faltantes is not None)] if incluido]
    parrafo(", ".join(apartados), "Apartados")
    excluidas = contexto["excluidas"]
    parrafo(f"{len(excluidas)}: {', '.join(excluidas)}" if excluidas else "Ninguna", "Tiendas excluidas")
    if aumentos is not None:
        parrafo(f"{formato_numero(contexto['umbral_aumento'], 1)} % o más", "Umbral de aumento")
    if picos is not None:
        parrafo(f"Al menos {formato_numero(contexto['umbral_veces'], 1)} veces lo normal y sensibilidad "
                f"{formato_numero(contexto['umbral_z'], 1)}", "Umbrales de picos")
        parrafo("Solo el más alto de cada tienda" if contexto["solo_mayor"] else "Todos", "Picos mostrados")
    parrafo(contexto["explicacion_causa"], "Columna Causa")
    fila += 1

    if aumentos is not None or picos is not None:
        seccion("Tiendas con alertas")
        alertas = tabla_alertas_por_tienda(aumentos, picos, ranking)
        if alertas.empty:
            parrafo("✅ Ninguna tienda tiene alertas de aumento o picos.")
        else:
            _escribir_tabla(resumen, alertas, fila, {
                "Aumento (%)": NUM_PCT, "Picos": "0", "Pico más alto": NUM_2,
                "Total penalizada": NUM_2, "% del total": NUM_PCT}, barra="Total penalizada")

    # ---------- Reactiva en aumento ----------
    if aumentos is not None and not aumentos.empty:
        tabla = aumentos.copy()
        tabla["Aumento diario"] = tabla["Promedio diario al final"] - tabla["Promedio diario al inicio"]
        tabla["Aumento (%)"] = tabla["Aumento (%)"].astype(object).where(tabla["Aumento (%)"].notna(), "Nuevo")
        hoja = libro.create_sheet("Aumento")
        _titulo_hoja(hoja, "📈 Tiendas con Reactiva penalizada en aumento",
                     "Compara el promedio diario de la segunda mitad del período con el de la primera. "
                     "Abrupto = subió de golpe desde la fecha indicada. Gradual = subió poco a poco. "
                     "Nuevo = al inicio era 0.", 9)
        _anchos(hoja, [30, 16, 14, 19, 19, 14, 24, 18])
        _escribir_tabla(hoja, tabla, 4, {
            "Promedio diario al inicio": NUM_2, "Promedio diario al final": NUM_2,
            "Aumento (%)": NUM_PCT, "Aumento diario": NUM_2}, barra="Aumento diario")
        hoja.freeze_panes = "C5"
        _graficas_tiendas(
            libro, datos, "Gráficas aumento", f"📈 Top {min(TOP_GRAFICAS, len(aumentos))} de aumentos",
            "Tiendas con el mayor aumento diario. Línea roja = Reactiva penalizada de cada día; "
            "línea gris = tendencia.", consumo_rango, aumentos["Tienda"].head(TOP_GRAFICAS).tolist())

    # ---------- Picos ----------
    if picos is not None and not picos.empty:
        tabla = picos.copy()
        tabla["Exceso sobre lo normal"] = tabla["Reactiva penalizada del día"] - tabla["Valor normal (mediana)"]
        hoja = libro.create_sheet("Picos")
        _titulo_hoja(hoja, "⚡ Picos de Reactiva penalizada",
                     "Días muy por encima del valor normal (mediana) de la tienda en el período. "
                     "\"Veces sobre lo normal\" queda vacío cuando el valor normal es 0.", 8)
        _anchos(hoja, [30, 14, 20, 18, 18, 24, 20])
        _escribir_tabla(hoja, tabla, 4, {
            "Fecha": "dd/mm/yyyy", "Reactiva penalizada del día": NUM_2, "Valor normal (mediana)": NUM_2,
            "Veces sobre lo normal": "0.0", "Exceso sobre lo normal": NUM_2}, barra="Exceso sobre lo normal")
        hoja.freeze_panes = "C5"
        tiendas = picos["Tienda"].drop_duplicates().head(TOP_GRAFICAS).tolist()
        _graficas_tiendas(
            libro, datos, "Gráficas picos", f"⚡ Top {len(tiendas)} de picos",
            "Tiendas con los picos más grandes. Línea roja = Reactiva penalizada de cada día; "
            "rombo azul = pico.", consumo_rango, tiendas,
            fechas_pico={t: picos.loc[picos["Tienda"] == t, "Fecha"] for t in tiendas})

    # ---------- Mayor Reactiva ----------
    con_reactiva = ranking[ranking["Total"] > 0]
    if ver_ranking and not con_reactiva.empty:
        hoja = libro.create_sheet("Mayor Reactiva")
        _titulo_hoja(hoja, "🏆 Tiendas con mayor Reactiva penalizada",
                     f"Total del período, de mayor a menor. La gráfica muestra las {TOP_GRAFICAS} mayores; "
                     "la tabla, todas las que tienen Reactiva penalizada.", 18)
        _anchos(hoja, [10, 30, 18, 18, 10, 14, 24])
        _escribir_tabla(hoja, con_reactiva, 4, {
            "Puesto": "0", "Total": NUM_2, "Promedio diario": NUM_2, "Días": "0", "% del total": NUM_PCT},
            barra="Total")
        hoja.freeze_panes = "A5"
        cantidad = min(TOP_GRAFICAS, len(con_reactiva))
        barras = BarChart()
        barras.type = "bar"
        barras.title = f"Top {cantidad} del período"
        barras.height, barras.width = 11, 18
        barras.gapWidth = 45
        barras.add_data(Reference(hoja, min_col=4, min_row=5, max_row=4 + cantidad))
        barras.set_categories(Reference(hoja, min_col=3, min_row=5, max_row=4 + cantidad))
        barras.series[0].graphicalProperties.solidFill = ROJO_INFORME
        barras.dataLabels = DataLabelList()
        barras.dataLabels.showVal = True
        barras.dataLabels.showSerName = barras.dataLabels.showCatName = barras.dataLabels.showLegendKey = False
        barras.dataLabels.numFmt = "#,##0"
        barras.x_axis.scaling.orientation = "maxMin"  # la mayor arriba
        barras.x_axis.delete = False
        barras.y_axis.delete = True
        barras.y_axis.scaling.min = 0
        barras.y_axis.majorGridlines = None
        barras.legend = None
        barras.title.overlay = False
        hoja.add_chart(barras, "J4")

    # ---------- Datos faltantes ----------
    if faltantes is not None and not faltantes.empty:
        hoja = libro.create_sheet("Datos faltantes")
        _titulo_hoja(hoja, "🕳️ Datos faltantes",
                     "Días sin datos y horas en las que la tienda no consumió ni entregó energía activa. "
                     "Pueden ser fallas del medidor o de la comunicación. Primero, las menos completas.", 7)
        _anchos(hoja, [30, 12, 12, 14, 14, 90])
        _escribir_tabla(hoja, faltantes, 4, {
            "Días sin datos": "0", "Días en cero": "0", "Horas sueltas en cero": "0",
            "Datos completos (%)": NUM_PCT})
        for i in range(5, 5 + len(faltantes)):
            texto = hoja.cell(i, 7)
            texto.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            hoja.row_dimensions[i].height = min(409, 15 * -(-len(str(texto.value)) // 90))
        hoja.freeze_panes = "C5"

    # La hoja con los datos de las gráficas va al final (o se quita si no hay gráficas)
    if datos.cell(1, 1).value is None:
        libro.remove(datos)
    else:
        libro.move_sheet(datos, offset=len(libro.sheetnames))

    salida = io.BytesIO()
    libro.save(salida)
    return salida.getvalue()


# ==========================================================
# GRÁFICAS (Plotly)
# ==========================================================

def colores_para(tipos):
    """Asigna a cada tipo de energía su color fijo."""
    colores = {}
    extra = iter(COLORES_EXTRA)
    for tipo in tipos:
        colores[tipo] = COLORES_ENERGIA.get(tipo) or next(extra, "#7f7f7f")
    return colores


def estilo_grafica(fig, titulo_y):
    """Aplica un estilo limpio y común a las gráficas."""
    fig.update_traces(line=dict(width=2), marker=dict(size=7))
    fig.update_layout(
        hovermode="x unified",
        legend=dict(title="Tipo de energía", orientation="h", y=-0.25, x=0),
        margin=dict(l=10, r=10, t=30, b=10),
        yaxis_title=titulo_y,
        height=460,
    )
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(gridcolor="rgba(128,128,128,0.2)", rangemode="tozero")
    return fig


def grafica_consumo_diario(consumo_tienda: pd.DataFrame):
    """Gráfica 1: consumo diario por tipo de energía (eje Y empieza en 0)."""
    datos = consumo_tienda.sort_values("Fecha")
    tipos = [c for c in datos.columns if c not in ["Nombre", "Fecha"]]
    largo = datos.melt(id_vars="Fecha", value_vars=tipos, var_name="Tipo de energía", value_name="Total diario")
    fig = px.line(
        largo, x="Fecha", y="Total diario", color="Tipo de energía",
        markers=True, color_discrete_map=colores_para(tipos),
    )
    fig.update_xaxes(title="Fecha", tickformat="%d/%m/%Y")
    fig.update_traces(hovertemplate="%{y:,.2f}")
    return estilo_grafica(fig, "Total diario")


def grafica_perfil_horario(perfil_dia: pd.DataFrame):
    """Gráfica 2: perfil horario de un día (H1 a H24 en orden)."""
    datos = perfil_dia.copy()
    datos["Hora"] = pd.Categorical(datos["Hora"], categories=COLUMNAS_HORAS, ordered=True)
    datos = datos.sort_values("Hora")
    tipos = [c for c in datos.columns if c not in ["Nombre", "Fecha", "Hora"]]
    largo = datos.melt(id_vars="Hora", value_vars=tipos, var_name="Tipo de energía", value_name="Consumo")
    fig = px.line(
        largo, x="Hora", y="Consumo", color="Tipo de energía",
        markers=True, color_discrete_map=colores_para(tipos),
        category_orders={"Hora": COLUMNAS_HORAS},
    )
    fig.update_xaxes(title="Hora")
    fig.update_traces(hovertemplate="%{y:,.2f}")
    return estilo_grafica(fig, "Consumo")


DIAS_SEMANA = ["lun", "mar", "mié", "jue", "vie", "sáb", "dom"]


def grafica_mapa_calor(reparto_tienda: pd.DataFrame):
    """Mapa de calor: una fila por día y una columna por hora. Azul = baja, amarillo = media, rojo = alta."""
    dias = pd.date_range(reparto_tienda["Fecha"].min(), reparto_tienda["Fecha"].max())

    def cuadricula(columna):
        tabla = reparto_tienda.pivot(index="Fecha", columns="Hora", values=columna)
        return tabla.reindex(index=dias, columns=COLUMNAS_HORAS)  # días sin datos: fila vacía

    valores = cuadricula("Penalizada")
    capacitiva, inductiva = (cuadricula(c).fillna(0).to_numpy() for c in COLUMNAS_CAUSA)
    causas = [[texto_causa(c, i) for c, i in zip(fila_c, fila_i)] for fila_c, fila_i in zip(capacitiva, inductiva)]
    fig = go.Figure(go.Heatmap(
        z=valores.to_numpy(), x=COLUMNAS_HORAS,
        y=[f"{DIAS_SEMANA[d.weekday()]} {d:%d/%m/%Y}" for d in dias],
        customdata=causas, zmin=0, hoverongaps=False,
        # Azul -> amarillo -> rojo (se distinguen también con daltonismo rojo-verde)
        colorscale=[[0, "#2166ac"], [0.5, "#ffe066"], [1, "#d7191c"]],
        colorbar=dict(title="Penalizada", thickness=14),
        xgap=1, ygap=1 if len(dias) <= 120 else 0,
        hovertemplate="%{y} · %{x}<br>Penalizada: %{z:,.2f}<br>Causa: %{customdata}<extra></extra>",
    ))
    fig.update_layout(height=min(1000, max(260, 18 * len(dias) + 90)), margin=dict(l=10, r=10, t=30, b=10))
    fig.update_xaxes(side="top", type="category", showgrid=False)
    fig.update_yaxes(type="category", autorange="reversed", showgrid=False)  # el primer día arriba
    return fig


def grafica_penalizada_tienda(serie: pd.DataFrame, tendencia=False, fechas_pico=None):
    """Reactiva penalizada diaria de una tienda, con línea de tendencia o picos marcados."""
    color = COLORES_ENERGIA["Reactiva penalizada"]
    fig = go.Figure()
    fig.add_scatter(
        x=serie["Fecha"], y=serie["Reactiva penalizada"], mode="lines+markers",
        name="Reactiva penalizada", line=dict(color=color, width=2), marker=dict(size=7),
        hovertemplate="%{y:,.2f}<extra></extra>",
    )
    if tendencia and len(serie) >= 2:
        x = np.arange(len(serie))
        pendiente, intercepto = np.polyfit(x, serie["Reactiva penalizada"].to_numpy(dtype=float), 1)
        fig.add_scatter(
            x=serie["Fecha"], y=pendiente * x + intercepto, mode="lines", name="Tendencia",
            line=dict(color="#5b5b5b", width=2, dash="dash"), hoverinfo="skip",
        )
    if fechas_pico is not None and len(fechas_pico):
        picos = serie[serie["Fecha"].isin(fechas_pico)]
        fig.add_scatter(
            x=picos["Fecha"], y=picos["Reactiva penalizada"], mode="markers", name="Pico",
            marker=dict(size=14, symbol="diamond", color=color, line=dict(color="#ffffff", width=2)),
            hovertemplate="Pico: %{y:,.2f}<extra></extra>",
        )
    fig.update_layout(
        hovermode="x unified", height=380, margin=dict(l=10, r=10, t=30, b=10),
        legend=dict(orientation="h", y=-0.25, x=0), yaxis_title="Reactiva penalizada diaria",
    )
    fig.update_xaxes(title="Fecha", tickformat="%d/%m/%Y", showgrid=False)
    fig.update_yaxes(gridcolor="rgba(128,128,128,0.2)", rangemode="tozero")
    return fig


def grafica_cambios(comparacion: pd.DataFrame, cantidad=10):
    """Barras con las tiendas que más subieron (rojo) y las que más bajaron (verde agua)."""
    suben = comparacion[comparacion["Cambio"] > 0].head(cantidad)
    bajan = comparacion[comparacion["Cambio"] < 0].tail(cantidad)
    datos = pd.concat([suben, bajan]).iloc[::-1]  # la que más subió, arriba
    fig = go.Figure(go.Bar(
        x=datos["Cambio"], y=datos["Tienda"].astype(str), orientation="h",
        marker=dict(color=np.where(datos["Cambio"] > 0, "#ec4647", "#00b894"), cornerradius=4),
        customdata=datos[["Período A", "Período B"]],
        hovertemplate="%{y}<br>A: %{customdata[0]:,.2f}<br>B: %{customdata[1]:,.2f}<br>Cambio: %{x:+,.2f}<extra></extra>",
    ))
    fig.update_layout(
        height=max(240, 26 * len(datos) + 80), margin=dict(l=10, r=10, t=10, b=10),
        xaxis_title="Cambio en el promedio diario (B - A)",
    )
    fig.update_xaxes(gridcolor="rgba(128,128,128,0.2)", zeroline=True, zerolinecolor="rgba(128,128,128,0.6)")
    fig.update_yaxes(type="category")
    return fig


def grafica_dos_periodos(consumo: pd.DataFrame, energia: str, periodo_a, periodo_b):
    """Los dos períodos uno encima del otro: día 1 con día 1, día 2 con día 2..."""
    por_dia = consumo.groupby("Fecha")[energia].sum()
    fig = go.Figure()
    for nombre, periodo, linea in [
        ("Período A", periodo_a, dict(color="#8a8f98", width=2, dash="dot")),
        ("Período B", periodo_b, dict(color=colores_para([energia])[energia], width=2)),
    ]:
        dias = pd.date_range(*periodo)
        fig.add_scatter(
            x=list(range(1, len(dias) + 1)), y=por_dia.reindex(dias), name=nombre, line=linea,
            mode="lines+markers", marker=dict(size=6), customdata=[fecha_corta(d) for d in dias],
            hovertemplate="%{customdata}: %{y:,.2f}",
        )
    fig.update_layout(
        hovermode="x unified", height=400, margin=dict(l=10, r=10, t=30, b=10),
        legend=dict(orientation="h", y=-0.25, x=0), yaxis_title=f"{energia} diaria",
    )
    fig.update_xaxes(title="Día del período", showgrid=False, tickprefix="Día ")
    fig.update_yaxes(gridcolor="rgba(128,128,128,0.2)", rangemode="tozero")
    return fig


def grafica_ranking(ranking: pd.DataFrame, cantidad: int):
    """Barras horizontales con las tiendas de mayor Reactiva penalizada (la mayor arriba)."""
    datos = ranking.head(cantidad).iloc[::-1]
    fig = go.Figure(go.Bar(
        x=datos["Total"], y=datos["Tienda"].astype(str), orientation="h",
        marker=dict(color=COLORES_ENERGIA["Reactiva penalizada"], cornerradius=4),
        text=datos["% del total"].map(lambda p: f"{p:.1f}%"), textposition="outside",
        hovertemplate="%{y}<br>Total: %{x:,.2f}<extra></extra>",
    ))
    fig.update_layout(
        height=max(300, 28 * len(datos) + 80), margin=dict(l=10, r=40, t=10, b=10),
        xaxis_title="Reactiva penalizada total en el rango",
    )
    fig.update_xaxes(gridcolor="rgba(128,128,128,0.2)", rangemode="tozero")
    fig.update_yaxes(type="category")
    return fig


# ==========================================================
# INTERFAZ
# ==========================================================

ESTILOS = """
<style>
.encabezado {
    padding: 1.4rem 1.6rem; border-radius: 14px; margin-bottom: 1.2rem;
    background: linear-gradient(120deg, #0b3d91 0%, #257de0 60%, #00b894 100%);
    color: #ffffff;
}
.encabezado h1 { color: #ffffff; margin: 0; font-size: 2rem; }
.encabezado p  { color: #e8f1ff; margin: .3rem 0 0 0; font-size: 1rem; }
div[data-testid="stMetric"] {
    border: 1px solid rgba(128,128,128,0.25); border-radius: 12px; padding: .8rem 1rem;
}
/* Tarjetas del Resumen global: se acomodan solas según el ancho de la ventana */
.tarjetas {
    display: grid; gap: .8rem; margin-bottom: .6rem;
    grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
}
.tarjeta {
    border: 1px solid rgba(128,128,128,0.25); border-radius: 12px;
    padding: .8rem 1rem; border-top: 4px solid var(--color-tarjeta);
    min-width: 0;
}
.tarjeta .nombre { font-size: .9rem; opacity: .8; margin-bottom: .2rem; }
.tarjeta .valor {
    font-size: clamp(1.15rem, 1.6vw, 1.7rem); font-weight: 600; line-height: 1.25;
    overflow-wrap: anywhere; font-variant-numeric: tabular-nums;
}
/* Controles del Análisis: el texto pasa a otra línea en vez de recortarse con "…" */
[class*="st-key-botones_mostrar"] label, .st-key-umbrales label, .st-key-solo_pico_mayor label { height: auto; }
[class*="st-key-botones_mostrar"] label *, .st-key-umbrales label *, .st-key-solo_pico_mayor label * {
    white-space: normal; overflow: visible; text-overflow: clip;
}
/* Botón "Información del archivo": verde = todo bien, amarillo = avisos, rojo = error */
.st-key-info_ok button    { background: #0f7b3a; border-color: #0f7b3a; color: #ffffff; }
.st-key-info_aviso button { background: #f2b705; border-color: #f2b705; color: #1f1f1f; }
.st-key-info_error button { background: #c62828; border-color: #c62828; color: #ffffff; }
.st-key-info_ok button:hover, .st-key-info_error button:hover { color: #ffffff; filter: brightness(1.12); }
.st-key-info_aviso button:hover { color: #1f1f1f; filter: brightness(1.06); }
</style>
"""


def mostrar_encabezado():
    st.markdown(ESTILOS, unsafe_allow_html=True)
    st.markdown(
        '<div class="encabezado"><h1>⚡ Análisis de matrices energéticas</h1>'
        '<p>By HanSunset</p></div>',
        unsafe_allow_html=True,
    )


def mostrar_bienvenida(matriz, diccionario_cargado=False):
    if matriz is None:
        st.info("👈 Para empezar, elige el **modo** en la barra lateral.")
        return
    datos = MATRICES[matriz]
    if not diccionario_cargado:
        st.info("👈 Ahora carga el **diccionario de tiendas** (archivo TXT) en la barra lateral.")
        st.markdown(
            "**El diccionario** es un archivo de texto confidencial con una tienda por línea, "
            f"con el formato `{datos['linea']}`. Pídeselo al responsable de la aplicación."
        )
        return
    st.success("✅ Diccionario de tiendas cargado.")
    st.info(f"👈 Ahora carga la matriz energética (archivo {datos['archivo']}) en la barra lateral.")
    if matriz == MODO_A:
        st.markdown(
            "**El archivo debe:** estar separado por punto y coma (`;`), tener las fechas como "
            "`dd-mm-aaaa`, usar coma decimal y traer estas columnas:"
        )
    else:
        st.markdown(
            "**El archivo debe:** tener los datos en la primera hoja, las fechas como "
            "`aaaa-mm-dd` y traer estas columnas:"
        )
    st.code(", ".join(datos["columnas"]), language=None)


def hora_colombia() -> datetime:
    """Fecha y hora de Colombia, aunque el servidor esté en otro país."""
    return datetime.now(timezone(timedelta(hours=-5)))


def fecha_corta(fecha) -> str:
    """Escribe una fecha como 1/10/2026 (día/mes/año, sin ceros a la izquierda)."""
    fecha = pd.Timestamp(fecha)
    return f"{fecha.day}/{fecha.month}/{fecha.year}"


def mostrar_resumen(df_original, df):
    st.subheader("📋 Resumen del archivo")
    c1, c2, c3 = st.columns(3)
    c1.metric("Filas", f"{len(df_original):,}".replace(",", "."))
    c2.metric("Tiendas", df_original["Sic" if "Sic" in df_original else "Id de Cliente"].nunique())
    c3.metric("Fechas", df_original["Fecha" if "Fecha" in df_original else "FECHA"].nunique())
    # Rango de fechas en letra pequeña debajo del número de fechas
    c3.caption(f"{fecha_corta(df['Fecha'].min())} - {fecha_corta(df['Fecha'].max())}")


@st.dialog("Información del archivo", width="large")
def ventana_informacion(nombre, avisos, error=None, df_original=None, df=None):
    """Ventana con el estado de la carga, el resumen y la vista previa."""
    if error:
        st.error(f"❌ **{nombre}**: {error}")
    else:
        st.success(f"✅ Archivo cargado: **{nombre}**")
        for aviso in avisos:
            st.warning(f"⚠️ {aviso}")
        mostrar_resumen(df_original, df)
    if df_original is not None:
        st.subheader("👀 Vista previa (primeras 20 filas)")
        st.dataframe(df_original.head(20), width="stretch", hide_index=True)


def boton_informacion(nombre, avisos=(), error=None, df_original=None, df=None):
    """Botón de color según el estado: verde (bien), amarillo (con avisos) o rojo (error)."""
    if error:
        estado, texto = "error", "❌ Información del archivo · Error"
    elif avisos:
        cuantos = "1 aviso" if len(avisos) == 1 else f"{len(avisos)} avisos"
        estado, texto = "aviso", f"⚠️ Información del archivo · Cargado con {cuantos}"
    else:
        estado, texto = "ok", "✅ Información del archivo · Cargado correctamente"
    with st.container(key=f"info_{estado}"):
        if st.button(texto, key="boton_info", help="Haz clic para ver el resumen y la vista previa."):
            ventana_informacion(nombre, avisos, error, df_original, df)


def mostrar_error_archivo(archivo, mensaje, matriz):
    """Error al procesar la matriz: botón rojo, mensaje y (si se puede leer) la vista previa en la ventana."""
    try:
        df_original = leer_matriz(archivo.getvalue(), matriz)
    except ErrorArchivo:
        df_original = None
    boton_informacion(archivo.name, error=mensaje, df_original=df_original)
    st.error(f"❌ {mensaje}")


# ==========================================================
# RECORDAR FILTROS
# Streamlit olvida el valor de un control cuando deja de verse.
# Al volver a guardarlo en cada actualización, no se pierde.
# ==========================================================

def recordar(clave, valor_inicial):
    """Conserva el valor de un control; la primera vez usa el valor inicial."""
    st.session_state[clave] = st.session_state.get(clave, valor_inicial)


def recordar_opcion(clave, opciones):
    """Para listas desplegables: conserva lo elegido si sigue en la lista; si no, elige la primera."""
    if st.session_state.get(clave) not in opciones:
        st.session_state[clave] = opciones[0]


def recordar_filtros(contenido, contenido_dic, tabla_consumo):
    """Conserva los filtros al cambiar de modo. Con otro archivo, fechas y exclusiones empiezan de cero."""
    archivo_actual = hash((contenido, contenido_dic))
    if st.session_state.get("archivo_actual") != archivo_actual:
        for clave in list(st.session_state):
            if str(clave).startswith(("rango_", "excluir_", "fecha_")):
                del st.session_state[clave]
        st.session_state["archivo_actual"] = archivo_actual

    rango_completo = (tabla_consumo["Fecha"].min().date(), tabla_consumo["Fecha"].max().date())
    for modo in ("tienda", "global", "analisis"):
        recordar(f"rango_{modo}", rango_completo)
    for modo in ("global", "analisis", "comparar"):
        recordar(f"excluir_{modo}", [])
    # Para comparar: al inicio, la primera mitad del archivo contra la segunda (igual de largas)
    primero, ultimo = rango_completo
    mitad = timedelta(days=max(0, ((ultimo - primero).days + 1) // 2 - 1))
    recordar("rango_comparar_a", (primero, primero + mitad))
    recordar("rango_comparar_b", (ultimo - mitad, ultimo))
    for clave in ("ver_aumentos", "ver_picos", "ver_ranking", "ver_faltantes",
                  "ver_tienda_consumo", "ver_tienda_perfil", "ver_tienda_mapa", "ver_tienda_tabla"):
        recordar(clave, True)
    recordar("umbral_aumento", UMBRAL_AUMENTO_PCT)
    recordar("umbral_veces", UMBRAL_PICO_VECES)
    recordar("umbral_z", UMBRAL_PICO_Z)
    recordar("solo_pico_mayor", False)
    for clave in list(st.session_state):  # tienda elegida, fecha del perfil y tiendas de las gráficas
        if str(clave).startswith(("tienda_elegida", "fecha_", "grafica_", "comparar_")):
            st.session_state[clave] = st.session_state[clave]


def main():
    st.set_page_config(page_title="Análisis de matrices energéticas", page_icon="⚡", layout="wide")
    mostrar_encabezado()

    # ---------- Barra lateral: elegir modo A o B (primero) ----------
    with st.sidebar:
        st.header("1. Elegir modo")
        matriz = st.radio("Modo", [MODO_A, MODO_B], index=None, horizontal=True,
                          key="matriz", label_visibility="collapsed")

    if matriz is None:
        mostrar_bienvenida(matriz)
        return
    datos = MATRICES[matriz]

    # ---------- Barra lateral: cargar diccionario de tiendas ----------
    with st.sidebar:
        st.header("2. Cargar diccionario de tiendas")
        archivo_dic = st.file_uploader(
            "Diccionario de tiendas (TXT)", type=["txt"], key=f"diccionario_{matriz}",
            help="Haz clic para buscar el archivo o arrástralo aquí. "
                 f"Es el archivo confidencial con los códigos {datos['codigo']} y los nombres de las tiendas.",
        )

    if archivo_dic is None:
        mostrar_bienvenida(matriz)
        return

    contenido_dic = archivo_dic.getvalue()
    try:
        leer_diccionario(contenido_dic, matriz)  # revisa el formato antes de pedir la matriz
    except ErrorArchivo as e:
        st.error(f"❌ {e}")
        return

    # ---------- Barra lateral: cargar la matriz (CSV o Excel) ----------
    with st.sidebar:
        st.header("3. Cargar archivo")
        archivo = st.file_uploader(
            f"Matriz energética ({datos['archivo']})", type=[datos["extension"]], key=f"archivo_{matriz}",
            help="Haz clic para buscar el archivo o arrástralo aquí.",
        )

    if archivo is None:
        mostrar_bienvenida(matriz, diccionario_cargado=True)
        return

    contenido = archivo.getvalue()
    try:
        df_original, df, tabla_consumo, tabla_perfil, avisos = procesar_en_cache(contenido, contenido_dic, matriz)
    except ErrorArchivo as e:
        mostrar_error_archivo(archivo, str(e), matriz)
        return
    except Exception as e:
        mostrar_error_archivo(archivo, f"Ocurrió un error inesperado al procesar el archivo: {e}", matriz)
        return

    boton_informacion(archivo.name, avisos, df_original=df_original, df=df)

    # ---------- Barra lateral: elegir vista ----------
    with st.sidebar:
        st.header("4. Elegir vista")
        modo = st.radio(
            "Vista", [MODO_TIENDA, MODO_GLOBAL, MODO_ANALISIS, MODO_COMPARAR],
            label_visibility="collapsed",
        )

    recordar_filtros(contenido, contenido_dic, tabla_consumo)

    st.divider()
    if modo == MODO_TIENDA:
        mostrar_modo_tienda(df, tabla_consumo, tabla_perfil, matriz)
    elif modo == MODO_GLOBAL:
        mostrar_modo_global(tabla_consumo)
    elif modo == MODO_ANALISIS:
        mostrar_modo_analisis(tabla_consumo, causas_diarias_en_cache(contenido, contenido_dic, matriz),
                              calidad_diaria_en_cache(contenido, contenido_dic, matriz), matriz)
    else:
        mostrar_modo_comparar(tabla_consumo)


# ==========================================================
# MODO 1 - POR TIENDA (igual que antes)
# ==========================================================

MODO_TIENDA = "🏬 Por tienda"
MODO_GLOBAL = "🌎 Resumen global"
MODO_ANALISIS = "🔎 Análisis"
MODO_COMPARAR = "⚖️ Comparar períodos"


def mostrar_mapa_calor(reparto, matriz):
    """Apartado del modo 'Por tienda': cuándo hay Reactiva penalizada y qué la causa."""
    st.subheader("🔥 Mapa de calor de Reactiva penalizada")
    total = reparto["Penalizada"].sum()
    if total <= 0:
        st.success("✅ Esta tienda no tiene Reactiva penalizada en el rango elegido.")
        return

    capacitiva, inductiva = reparto["Por capacitiva"].sum(), reparto["Por inductiva"].sum()
    por_hora = reparto.groupby("Hora")["Penalizada"].sum()
    por_dia = reparto.groupby("Fecha")["Penalizada"].sum()
    por_dia_semana = por_dia.groupby(por_dia.index.weekday).mean()
    nombres = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
    st.markdown(
        f"- **Causa principal:** {texto_causa(capacitiva, inductiva)}. Por inductiva: "
        f"{formato_numero(inductiva)}; por capacitiva: {formato_numero(capacitiva)}.\n"
        f"- **Hora con más penalización:** {por_hora.idxmax()} "
        f"({formato_numero(por_hora.max() / total * 100, 1)}% del total).\n"
        f"- **Día de la semana con mayor promedio:** {nombres[por_dia_semana.idxmax()]} "
        f"({formato_numero(por_dia_semana.max())} por día)."
    )
    st.plotly_chart(grafica_mapa_calor(reparto), width="stretch")
    st.caption(
        "Cada fila es un día y cada columna una hora (H1 = de 0:00 a 1:00). Azul = penalización baja o nula, "
        "amarillo = media, rojo = alta; "
        "fila vacía = día sin datos. **Causa:** " + EXPLICACION_CAUSA[matriz]
    )


EXPLICACION_CAUSA = {
    MODO_A: "La penalizada de cada hora se reparte entre capacitiva e inductiva según cuánto hubo de cada una. "
            f"Con {PCT_CAUSA_CLARA} % o más de un lado, esa es la causa; si no, es Mixta.",
    MODO_B: "La penalizada que trae el archivo no cuenta la capacitiva: es la inductiva que pasa de la mitad "
            "de la activa. Por eso la causa siempre es Inductiva.",
}


def mostrar_modo_tienda(df, tabla_consumo, tabla_perfil, matriz):
    # ---------- Barra lateral: elegir tienda ----------
    tiendas = sorted(tabla_consumo["Nombre"].unique())
    with st.sidebar:
        st.header("5. Elegir tienda")
        recordar_opcion("tienda_elegida", tiendas)
        tienda = st.selectbox(
            "Tienda", tiendas, key="tienda_elegida",
            help="Puedes escribir para buscar la tienda.",
        )

    st.header(f"🏬 Tienda: {tienda}")

    rango = selector_rango(tabla_consumo, "rango_tienda")
    if rango is None:
        return
    inicio, fin = rango
    consumo_tienda = filtrar_rango(tabla_consumo[tabla_consumo["Nombre"] == tienda], inicio, fin)
    perfil_tienda = filtrar_rango(tabla_perfil[tabla_perfil["Nombre"] == tienda], inicio, fin)

    # ---------- Botones para mostrar u ocultar cada apartado ----------
    with st.container(horizontal=True, gap="small", key="botones_mostrar_tienda"):
        st.markdown("**Mostrar:**", width="content")
        ver_consumo = st.toggle("Consumo diario", key="ver_tienda_consumo")
        ver_perfil = st.toggle("Perfil horario", key="ver_tienda_perfil")
        ver_mapa = st.toggle("Mapa de calor", key="ver_tienda_mapa")
        ver_tabla = st.toggle("Tabla diaria", key="ver_tienda_tabla")

    if consumo_tienda.empty:
        st.warning("Esta tienda no tiene datos en el rango de fechas elegido.")
        return

    # ---------- Gráfica 1 ----------
    if ver_consumo:
        st.subheader("📈 Consumo diario por tipo de energía")
        st.plotly_chart(grafica_consumo_diario(consumo_tienda), width="stretch")

    # ---------- Gráfica 2 ----------
    if ver_perfil:
        st.subheader("🕒 Perfil horario")
        fechas = sorted(perfil_tienda["Fecha"].unique())
        recordar_opcion(f"fecha_{tienda}", fechas)
        fecha = st.selectbox(
            "Fecha", fechas,
            format_func=lambda f: pd.Timestamp(f).strftime("%d/%m/%Y"),
            key=f"fecha_{tienda}",
        )
        perfil_dia = perfil_tienda[perfil_tienda["Fecha"] == fecha]
        st.plotly_chart(grafica_perfil_horario(perfil_dia), width="stretch")

    # ---------- Mapa de calor y causa de la penalización ----------
    if ver_mapa:
        mostrar_mapa_calor(repartir_penalizada(perfil_tienda, matriz), matriz)

    # ---------- Tabla de consumo diario ----------
    if ver_tabla:
        st.subheader("🗓️ Tabla de consumo diario")
        tabla_mostrar = consumo_tienda.drop(columns="Nombre").copy()
        tabla_mostrar["Fecha"] = tabla_mostrar["Fecha"].dt.strftime("%d/%m/%Y")
        tabla_mostrar.columns.name = None
        st.dataframe(
            tabla_mostrar, width="stretch", hide_index=True,
            column_config={c: st.column_config.NumberColumn(format="%.2f")
                           for c in tabla_mostrar.columns if c != "Fecha"},
        )

    # ---------- Descargas ----------
    st.divider()
    st.subheader("⬇️ Descargas")
    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            "Descargar informe de la tienda",
            data=lambda: generar_informe_tienda(
                filtrar_rango(df, inicio, fin), consumo_tienda, perfil_tienda, tienda),
            file_name=f"Informe_{tienda}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", width="stretch", key="descargar_tienda", on_click="ignore",
        )
        st.caption("Hojas: Matriz Energética, Consumo Diario y Perfil Horario. "
                   f"Incluye del {fecha_corta(inicio)} al {fecha_corta(fin)}.")
    with d2:
        st.download_button(
            "Descargar matriz completa procesada",
            data=lambda: generar_matriz_completa(df),
            file_name=f"DataFrame_Actualizado_{hora_colombia().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch", key="descargar_matriz", on_click="ignore",
        )
        st.caption("Todas las tiendas y todas las fechas del archivo, incluida la Reactiva penalizada. "
                   "Se prepara al hacer clic: con archivos grandes puede tardar cerca de un minuto.")


# ==========================================================
# SELECTOR DE RANGO DE FECHAS (todos los modos)
# ==========================================================

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]


def fechas_rapidas(minima, maxima) -> dict:
    """Rangos de un clic, contados desde la última fecha del archivo. Solo los que aplican."""
    opciones = {"Todo el archivo": (minima, maxima)}
    for dias in (7, 15, 30):
        inicio = maxima - timedelta(days=dias - 1)
        if inicio > minima:
            opciones[f"Últimos {dias} días"] = (inicio, maxima)
    fin = maxima
    for _ in range(3):  # los 3 últimos meses del archivo
        inicio = max(minima, fin.replace(day=1))
        if (inicio, fin) != (minima, maxima):
            opciones[f"{MESES[fin.month - 1].capitalize()} {fin.year}"] = (inicio, fin)
        fin = fin.replace(day=1) - timedelta(days=1)
        if fin < minima:
            break
    return opciones


def aplicar_fecha_rapida(clave, opciones):
    """Se ejecuta al elegir una fecha rápida: pone ese rango en el selector."""
    eleccion = st.session_state.get(f"rapidas_{clave}")
    if eleccion in opciones:
        st.session_state[clave] = opciones[eleccion]


def selector_rango(tabla_consumo, clave, titulo="📅 Rango de fechas", extra=None):
    """
    Muestra el selector de rango de fechas, con un botón pequeño (⚡) de fechas rápidas al lado.
    'extra' son fechas rápidas adicionales. Por defecto, el rango completo del archivo.
    Devuelve (inicio, fin) o None si todavía falta elegir la fecha final.
    """
    minima = tabla_consumo["Fecha"].min().date()
    maxima = tabla_consumo["Fecha"].max().date()
    opciones = {**(extra or {}), **fechas_rapidas(minima, maxima)}
    with st.container(horizontal=True, vertical_alignment="bottom", gap="small", key=f"fechas_{clave}"):
        rango = st.date_input(
            titulo,  # el valor inicial lo pone recordar_filtros()
            min_value=minima, max_value=maxima, format="DD/MM/YYYY", key=clave,
            help="Elige la fecha inicial y luego la final. El botón ⚡ trae fechas rápidas.",
        )
        st.menu_button(
            "⚡", list(opciones), key=f"rapidas_{clave}", type="tertiary",
            help="Fechas rápidas (contadas desde la última fecha del archivo)",
            on_click=aplicar_fecha_rapida, args=(clave, opciones),
        )
    if not isinstance(rango, (tuple, list)) or len(rango) < 2:
        st.info("Elige también la fecha final del rango.")
        return None
    return rango[0], rango[1]


def mostrar_tarjetas_totales(totales: dict):
    """Tarjetas con el total de cada tipo de energía (se adaptan al ancho de la ventana)."""
    tarjetas = "".join(
        f'<div class="tarjeta" style="--color-tarjeta:{colores_para([tipo])[tipo]}">'
        f'<div class="nombre">{tipo}</div><div class="valor">{formato_numero(total, 0)}</div></div>'
        for tipo, total in totales.items()
    )
    st.markdown(f'<div class="tarjetas">{tarjetas}</div>', unsafe_allow_html=True)


def filtro_tiendas(consumo_rango, clave, todas):
    """
    Lista para EXCLUIR una o varias tiendas (vacía = se usan todas).
    'todas' son las tiendas del archivo: así, una excluida sigue excluida aunque cambie el rango.
    Devuelve la tabla sin las tiendas excluidas.
    """
    excluidas = st.multiselect(
        "🚫 Excluir tiendas", sorted(todas), key=clave,
        placeholder="Todas las tiendas incluidas. Escribe o elige para excluir…",
        help="Las tiendas que elijas aquí no se tienen en cuenta.",
    )
    resultado = consumo_rango[~consumo_rango["Nombre"].isin(excluidas)]
    if excluidas:
        st.caption(f"Se excluyeron {len(excluidas)} tienda(s); se usan {resultado['Nombre'].nunique()}.")
    return resultado


def formato_numero(valor, decimales=2) -> str:
    """Escribe 1234567.891 como 1.234.567,89 (formato colombiano)."""
    texto = f"{valor:,.{decimales}f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


# ==========================================================
# MODO 2 - RESUMEN GLOBAL (todas las tiendas sumadas)
# ==========================================================

def mostrar_modo_global(tabla_consumo):
    st.header("🌎 Resumen global de todas las tiendas")

    rango = selector_rango(tabla_consumo, "rango_global")
    if rango is None:
        return
    inicio, fin = rango
    consumo_rango = filtrar_rango(tabla_consumo, inicio, fin)
    if consumo_rango.empty:
        st.warning("No hay datos en el rango de fechas elegido.")
        return

    # ---------- Filtro de tiendas (afecta todo este modo) ----------
    consumo_rango = filtro_tiendas(consumo_rango, "excluir_global", tabla_consumo["Nombre"].unique())
    if consumo_rango.empty:
        st.warning("Excluiste todas las tiendas: no hay datos para mostrar.")
        return

    # ---------- Totales por tipo de energía ----------
    st.subheader(f"Σ Totales del {fecha_corta(inicio)} al {fecha_corta(fin)}")
    mostrar_tarjetas_totales(totales_por_energia(consumo_rango))
    st.caption(
        f"Suma de {consumo_rango['Nombre'].nunique()} tiendas durante "
        f"{consumo_rango['Fecha'].nunique()} días."
    )

    # ---------- Gráfica de consumo diario general ----------
    st.subheader("📈 Consumo diario general por tipo de energía")
    st.plotly_chart(grafica_consumo_diario(consumo_diario_global(consumo_rango)), width="stretch")


# ==========================================================
# MODO 3 - ANÁLISIS (alertas de Reactiva penalizada)
# ==========================================================

def orden_tienda(nombre):
    """Para ordenar: primero las tiendas con número (de menor a mayor) y luego las demás por nombre."""
    nombre = str(nombre)
    return (0, int(nombre), "") if nombre.isdecimal() else (1, 0, nombre)


def selector_tienda_grafica(tiendas, clave):
    """Lista desplegable (en orden de número) para ver la gráfica de una de las tiendas de la alerta."""
    tiendas = sorted(tiendas, key=orden_tienda)
    recordar_opcion(clave, tiendas)
    return st.selectbox(
        "Ver gráfica de la tienda", tiendas, key=clave,
        help="Puedes escribir para buscar la tienda.",
    )


def controles_umbrales(ver_aumentos, ver_picos):
    """Campos para digitar los umbrales. Devuelve (aumento %, veces sobre lo normal, sensibilidad)."""
    with st.container(border=True, key="umbrales"):
        st.markdown("**⚙️ Umbrales de las alertas**")
        u1, u2, u3 = st.columns(3, vertical_alignment="bottom")
        aumento = u1.number_input(
            "Aumento mínimo (%)", min_value=1.0, max_value=1000.0, step=5.0, format="%.1f",
            key="umbral_aumento", disabled=not ver_aumentos,
            help="**Rango permitido: 1 a 1000 %.** Por defecto: 20 %.\n\n"
                 "Cuánto debe subir el promedio diario entre la primera y la segunda mitad del rango "
                 "para que la tienda salga en \"Reactiva en aumento\". Más bajo = más alertas.",
        )
        veces = u2.number_input(
            "Pico: veces sobre lo normal", min_value=1.0, max_value=50.0, step=0.5, format="%.1f",
            key="umbral_veces", disabled=not ver_picos,
            help="**Rango permitido: 1 a 50 veces.** Por defecto: 1,5.\n\n"
                 "Un día solo es pico si llega al menos a este número de veces el valor normal de la tienda. "
                 "Por ejemplo, 2 = el doble de lo normal. Más bajo = más alertas.",
        )
        sensibilidad = u3.number_input(
            "Pico: sensibilidad", min_value=1.0, max_value=20.0, step=0.5, format="%.1f",
            key="umbral_z", disabled=not ver_picos,
            help="**Rango permitido: 1 a 20.** Por defecto: 3,5.\n\n"
                 "Qué tan raro debe ser un día comparado con lo que suele variar esa tienda. "
                 "Un pico debe cumplir esta condición y también la de \"veces sobre lo normal\". "
                 "Más bajo = más alertas; más alto = solo los casos extremos.",
        )
    return aumento, veces, sensibilidad


def mostrar_modo_analisis(tabla_consumo, causas, calidad, matriz):
    st.header("🔎 Análisis de Reactiva penalizada")

    rango = selector_rango(tabla_consumo, "rango_analisis")
    if rango is None:
        return
    inicio, fin = rango
    consumo_rango = filtrar_rango(tabla_consumo, inicio, fin)
    if consumo_rango.empty:
        st.warning("No hay datos en el rango de fechas elegido.")
        return

    # ---------- Filtro de tiendas ----------
    # Afecta las tablas de los 4 apartados y la gráfica del ranking.
    # Las gráficas de "aumento" y "picos" muestran la tienda que elijas en su propia lista.
    todas = set(consumo_rango["Nombre"])
    consumo_rango = filtro_tiendas(consumo_rango, "excluir_analisis", tabla_consumo["Nombre"].unique())
    excluidas = sorted(todas - set(consumo_rango["Nombre"]))
    if consumo_rango.empty:
        st.warning("Excluiste todas las tiendas: no hay datos para analizar.")
        return

    # ---------- Botones para mostrar u ocultar cada apartado ----------
    # Van en fila y, si no caben, bajan a la siguiente línea
    with st.container(horizontal=True, gap="small", key="botones_mostrar"):
        ver_aumentos = st.toggle("Mostrar: Reactiva en aumento", key="ver_aumentos")
        ver_picos = st.toggle("Mostrar: Picos", key="ver_picos")
        ver_ranking = st.toggle("Mostrar: Mayor Reactiva", key="ver_ranking")
        ver_faltantes = st.toggle("Mostrar: Datos faltantes", key="ver_faltantes")

    umbral_aumento, umbral_veces, umbral_z = controles_umbrales(ver_aumentos, ver_picos)

    # Causa (capacitiva o inductiva) de las mismas tiendas y fechas que se están viendo
    causas = filtrar_rango(causas, inicio, fin)
    causas = causas[causas["Nombre"].isin(consumo_rango["Nombre"])]
    ranking = agregar_causa(ranking_penalizada(consumo_rango), causas)

    # Espacio para el botón del informe: se llena al final, cuando ya se conocen las alertas
    zona_informe = st.container()
    aumentos = picos = faltantes = None

    formato_2 = st.column_config.NumberColumn(format="%.2f")

    # ---------- 1. Tiendas con Reactiva penalizada en aumento ----------
    if ver_aumentos:
        st.divider()
        st.subheader("📈 1. Tiendas con Reactiva penalizada en aumento")
        st.caption(
            f"Compara el promedio diario de la segunda mitad del rango con el de la primera. "
            f"Alerta si sube {formato_numero(umbral_aumento, 1)}% o más con tendencia al alza. "
            f"**Abrupto** = subió de golpe (desde la fecha indicada); **Gradual** = subió poco a poco. "
            f"Solo se analizan tiendas con al menos {MIN_DIAS_ANALISIS} días en el rango."
        )
        aumentos = agregar_causa(detectar_aumentos(consumo_rango, umbral_aumento), causas)
        if aumentos.empty:
            st.success("✅ Ninguna tienda muestra un aumento de Reactiva penalizada en este rango.")
        else:
            st.error(f"⚠️ {len(aumentos)} tienda(s) con Reactiva penalizada en aumento.")
            st.dataframe(
                aumentos, width="stretch", hide_index=True,
                column_config={
                    "Promedio diario al inicio": formato_2,
                    "Promedio diario al final": formato_2,
                    "Aumento (%)": st.column_config.NumberColumn(
                        format="%.1f%%", help="Vacío = al inicio era 0 y ahora aparece."),
                },
            )
            tienda = selector_tienda_grafica(aumentos["Tienda"].tolist(), "grafica_aumento")
            st.plotly_chart(
                grafica_penalizada_tienda(serie_penalizada(consumo_rango, tienda), tendencia=True),
                width="stretch",
            )

    # ---------- 2. Picos de Reactiva penalizada ----------
    if ver_picos:
        st.divider()
        st.subheader("⚡ 2. Picos de Reactiva penalizada")
        st.caption(
            "Días en los que la Reactiva penalizada de una tienda fue mucho mayor que su valor "
            f"normal (la mediana de la tienda en el rango) y al menos {formato_numero(umbral_veces, 1)} veces ese valor."
        )
        solo_mayor = st.toggle(
            "Mostrar solo el pico más alto de cada tienda", key="solo_pico_mayor",
            help="Apagado: muestra todos los picos. Encendido: deja uno solo por tienda, el más alto.",
        )
        picos = agregar_causa(detectar_picos(consumo_rango, umbral_z, umbral_veces), causas, por_dia=True)
        if solo_mayor:
            picos = solo_pico_mas_alto(picos)
        if picos.empty:
            st.success("✅ No se encontraron picos de Reactiva penalizada en este rango.")
        else:
            st.error(
                f"⚠️ {len(picos)} pico(s) en {picos['Tienda'].nunique()} tienda(s)."
            )
            picos_mostrar = picos.copy()
            picos_mostrar["Fecha"] = picos_mostrar["Fecha"].dt.strftime("%d/%m/%Y")
            st.dataframe(
                picos_mostrar, width="stretch", hide_index=True,
                column_config={
                    "Reactiva penalizada del día": formato_2,
                    "Valor normal (mediana)": formato_2,
                    "Veces sobre lo normal": st.column_config.NumberColumn(
                        format="%.1f", help="Vacío = el valor normal es 0."),
                },
            )
            tienda = selector_tienda_grafica(picos["Tienda"].unique().tolist(), "grafica_picos")
            st.plotly_chart(
                grafica_penalizada_tienda(
                    serie_penalizada(consumo_rango, tienda),
                    fechas_pico=picos.loc[picos["Tienda"] == tienda, "Fecha"],
                ),
                width="stretch",
            )

    # ---------- 3. Tiendas con mayor Reactiva penalizada ----------
    if ver_ranking:
        st.divider()
        st.subheader("🏆 3. Tiendas con mayor Reactiva penalizada")
        cantidad = min(15, len(ranking))
        st.caption(
            f"Total de Reactiva penalizada de cada tienda del {fecha_corta(inicio)} al {fecha_corta(fin)}. "
            f"La gráfica muestra las {cantidad} mayores; la tabla, todas."
        )
        st.plotly_chart(grafica_ranking(ranking, cantidad), width="stretch")
        st.dataframe(
            ranking, width="stretch", hide_index=True,
            column_config={
                "Total": formato_2,
                "Promedio diario": formato_2,
                "% del total": st.column_config.NumberColumn(format="%.1f%%"),
            },
        )

    # ---------- 4. Datos faltantes ----------
    if ver_faltantes:
        st.divider()
        st.subheader("🕳️ 4. Datos faltantes")
        st.caption(
            "Días que no están y horas en las que la tienda no consumió ni entregó energía activa. "
            "Pueden ser fallas del medidor o de la comunicación, y alterar las alertas de arriba."
        )
        usadas = sorted(set(tabla_consumo["Nombre"]) - set(st.session_state["excluir_analisis"]), key=orden_tienda)
        faltantes, sin_nadie = detectar_faltantes(calidad, inicio, fin, usadas)
        if sin_nadie:
            st.info(f"Ninguna tienda tiene datos en estas fechas: {fechas_resumidas(sin_nadie)}. "
                    "No se cuentan como falla de cada tienda.")
        if faltantes.empty:
            st.success("✅ Todas las tiendas tienen sus datos completos en este rango.")
        else:
            st.warning(f"⚠️ {len(faltantes)} tienda(s) con datos faltantes o en cero.")
            st.dataframe(
                faltantes, width="stretch", hide_index=True,
                column_config={
                    "Datos completos (%)": st.column_config.NumberColumn(format="%.1f%%"),
                    "Detalle": st.column_config.TextColumn(
                        width="large", help="Haz doble clic en la celda para leerla completa."),
                },
            )

    # ---------- Informe en Excel con lo que se ve en pantalla ----------
    with zona_informe:
        if not (ver_aumentos or ver_picos or ver_ranking or ver_faltantes):
            st.info("Activa al menos un apartado para ver las alertas y descargar el informe.")
            return
        ahora = hora_colombia()
        contexto = {
            "inicio": inicio, "fin": fin, "excluidas": excluidas,
            "umbral_aumento": umbral_aumento, "umbral_veces": umbral_veces, "umbral_z": umbral_z,
            "solo_mayor": st.session_state["solo_pico_mayor"], "generado": fecha_corta(ahora.date()),
            "causa": texto_causa(*causas[COLUMNAS_CAUSA].sum()), "explicacion_causa": EXPLICACION_CAUSA[matriz],
        }
        st.download_button(
            "📥 Descargar informe de alertas (Excel)",
            data=lambda: generar_informe_analisis(
                consumo_rango, aumentos, picos, ranking, ver_ranking, contexto, faltantes),
            file_name=f"Informe_Alertas_{ahora.strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", key="descargar_alertas", on_click="ignore",
        )
        st.caption(
            "Incluye solo lo que ves ahora: rango de fechas, tiendas, umbrales y apartados activos. "
            f"Trae los datos de todas las tiendas con alertas y gráficas del top {TOP_GRAFICAS} de cada apartado."
        )
        st.caption("**Causa:** " + EXPLICACION_CAUSA[matriz] + " En la tabla de picos es la causa de ese día; en las otras, la de todo el rango.")


# ==========================================================
# MODO 4 - COMPARAR DOS PERÍODOS
# ==========================================================

def mostrar_modo_comparar(tabla_consumo):
    st.header("⚖️ Comparar dos períodos")
    st.caption(
        "Compara el **promedio diario** de cada período, así el resultado es justo aunque tengan "
        "distinta cantidad de días. Sirve, por ejemplo, para ver si una reparación funcionó."
    )

    # ---------- Los dos períodos ----------
    columna_a, columna_b = st.columns(2)
    extra = {}
    actual_b = st.session_state["rango_comparar_b"]
    if len(actual_b) == 2:  # fecha rápida para A: igual de largo que B y justo antes
        inicio_a = actual_b[0] - (actual_b[1] - actual_b[0]) - timedelta(days=1)
        if inicio_a >= tabla_consumo["Fecha"].min().date():
            extra = {"Justo antes del período B": (inicio_a, actual_b[0] - timedelta(days=1))}
    with columna_a:
        periodo_a = selector_rango(tabla_consumo, "rango_comparar_a", "📅 Período A (antes)", extra)
    with columna_b:
        periodo_b = selector_rango(tabla_consumo, "rango_comparar_b", "📅 Período B (después)")
    if periodo_a is None or periodo_b is None:
        return
    if periodo_a[0] <= periodo_b[1] and periodo_b[0] <= periodo_a[1]:
        st.warning("⚠️ Los dos períodos comparten días. La comparación es más clara si no se cruzan.")

    consumo = filtro_tiendas(tabla_consumo, "excluir_comparar", tabla_consumo["Nombre"].unique())
    prom_a, prom_b = promedios_por_tienda(consumo, periodo_a), promedios_por_tienda(consumo, periodo_b)
    comunes = prom_a.index.intersection(prom_b.index)
    if comunes.empty:
        st.warning("No hay tiendas con datos en los dos períodos.")
        return
    solo_una = sorted(set(prom_a.index) ^ set(prom_b.index), key=orden_tienda)
    if solo_una:
        st.info(f"{len(solo_una)} tienda(s) solo tienen datos en uno de los períodos y no se comparan: "
                f"{', '.join(solo_una)}.")
    prom_a, prom_b = prom_a.loc[comunes], prom_b.loc[comunes]
    consumo = consumo[consumo["Nombre"].isin(comunes)]

    numero = st.column_config.NumberColumn(format="%.2f")
    cambio = st.column_config.NumberColumn(format="%+.2f")
    porcentaje = st.column_config.NumberColumn(format="%+.1f%%", help="Vacío = en el período A era 0.")
    formatos = {"Período A": numero, "Período B": numero, "Cambio": cambio, "Cambio (%)": porcentaje,
                "Tienda": st.column_config.TextColumn(width="medium")}

    # ---------- Todas las tiendas ----------
    st.subheader("🌎 Todas las tiendas, promedio diario")
    st.dataframe(comparar_totales(prom_a, prom_b), width="stretch", hide_index=True, column_config=formatos)

    # ---------- Por tienda ----------
    st.subheader("🏬 Cambio de cada tienda")
    energias = sorted(prom_a.columns, key=lambda t: (t != "Reactiva penalizada", t))
    recordar_opcion("comparar_energia", energias)
    energia = st.selectbox("Tipo de energía", energias, key="comparar_energia")
    tabla = comparar_tiendas(prom_a, prom_b, energia)
    sube, baja = (("🔴 Empeoraron", "🟢 Mejoraron") if energia == "Reactiva penalizada" else ("🔺 Subieron", "🔻 Bajaron"))
    sin_cambio = tabla["Resultado"].str.startswith("⚪")
    c1, c2, c3 = st.columns(3)
    c1.metric(sube, int((~sin_cambio & (tabla["Cambio"] > 0)).sum()))
    c2.metric(baja, int((~sin_cambio & (tabla["Cambio"] < 0)).sum()))
    c3.metric("⚪ Sin cambio importante", int(sin_cambio.sum()), help=f"El cambio es menor al {PCT_SIN_CAMBIO}%.")
    if (tabla["Cambio"] != 0).any():
        st.plotly_chart(grafica_cambios(tabla), width="stretch")
        st.caption("Hasta 10 tiendas que más subieron (rojo) y 10 que más bajaron (verde). La tabla las trae todas.")
    st.dataframe(tabla, width="stretch", hide_index=True, column_config=formatos)

    # ---------- Los dos períodos en la misma gráfica ----------
    st.subheader("📈 Día a día")
    todas = "Todas las tiendas"
    opciones = [todas] + sorted(comunes, key=orden_tienda)
    recordar_opcion("comparar_tienda", opciones)
    tienda = st.selectbox("Ver gráfica de", opciones, key="comparar_tienda", help="Puedes escribir para buscar la tienda.")
    datos = consumo if tienda == todas else consumo[consumo["Nombre"] == tienda]
    st.plotly_chart(grafica_dos_periodos(datos, energia, periodo_a, periodo_b), width="stretch")


if __name__ == "__main__":
    main()
