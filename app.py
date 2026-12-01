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

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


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
# sube en la barra lateral. Formato: una línea por tienda "CódigoSic;Nombre".

# Equivalencias de los tipos de energía
EQUIVALENCIAS_ENERGIA = {
    "kWhD": "Activa importada",
    "kVarhR": "Reactiva capacitiva",
    "kVarhD": "Reactiva inductiva",
    "kWhR": "Activa exportada",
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
# UMBRALES DEL MODO "ANÁLISIS" (se pueden ajustar aquí)
# ----------------------------------------------------------
MIN_DIAS_ANALISIS = 6        # días mínimos de una tienda en el rango para analizarla
UMBRAL_AUMENTO_PCT = 20      # % mínimo de aumento (2ª mitad vs 1ª mitad) para alertar
UMBRAL_PICO_Z = 3.5          # qué tan lejos de lo normal debe estar un día para ser pico
UMBRAL_PICO_VECES = 1.5      # además, el pico debe ser al menos 1,5 veces lo normal


class ErrorArchivo(Exception):
    """Error que se muestra al usuario cuando el archivo no sirve."""


# ==========================================================
# BLOQUE 3 - LEER Y VALIDAR EL CSV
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


def leer_diccionario(contenido: bytes) -> tuple:
    """
    Lee el diccionario de tiendas (.txt) a partir de sus bytes.
    Formato: una línea por tienda  ->  CódigoSic;Nombre de la tienda
    Se ignoran las líneas vacías, las que empiezan con # y el encabezado "Sic;Nombre".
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
        if sic.lower() == "sic" and nombre.lower() == "nombre":
            continue  # encabezado
        if sic in mapa and mapa[sic] != nombre:
            repetidos.append(sic)
        mapa[sic] = nombre

    if not mapa:
        raise ErrorArchivo(
            "El diccionario de tiendas está vacío o no tiene el formato correcto. "
            "Cada línea debe ser: CódigoSic;Nombre de la tienda (por ejemplo: Frt00000;1234)."
        )
    avisos = []
    if malas:
        lista = ", ".join(map(str, malas[:20])) + ("…" if len(malas) > 20 else "")
        avisos.append(f"En el diccionario se ignoraron {len(malas)} línea(s) sin el formato CódigoSic;Nombre (líneas {lista}).")
    if repetidos:
        avisos.append(f"En el diccionario hay códigos repetidos con nombres distintos; se usó el último: {', '.join(sorted(set(repetidos)))}")
    return mapa, avisos


def validar_columnas(df: pd.DataFrame) -> None:
    """Revisa que estén todas las columnas obligatorias; si falta alguna, avisa cuáles."""
    faltantes = [col for col in COLUMNAS_OBLIGATORIAS if col not in df.columns]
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


def preparar_datos(df: pd.DataFrame, avisos: list, mapa_tiendas: dict) -> pd.DataFrame:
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
                f"Hay {len(codigos)} código(s) Sic que no están en el diccionario de tiendas. "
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
                f"Se descartaron {descartadas} fila(s) porque la fecha no tenía el formato dd-mm-aaaa."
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

def procesar(contenido: bytes, contenido_dic: bytes):
    """
    Hace todo el proceso a partir del archivo CSV y del diccionario de tiendas (.txt).
    Devuelve: datos originales, datos procesados, tabla de consumo,
    tabla de perfil y la lista de avisos.
    """
    mapa_tiendas, avisos = leer_diccionario(contenido_dic)
    df_original = leer_csv(contenido)
    validar_columnas(df_original)
    df = preparar_datos(df_original, avisos, mapa_tiendas)
    if df.empty:
        raise ErrorArchivo("El archivo no tiene filas con fechas válidas (formato dd-mm-aaaa).")
    df = calcular_reactiva_penalizada(df, avisos)
    tabla_consumo = crear_tabla_consumo(df)
    tabla_perfil = crear_tabla_perfil(df)
    return df_original, df, tabla_consumo, tabla_perfil, avisos


@st.cache_data(show_spinner="Procesando el archivo...")
def procesar_en_cache(contenido: bytes, contenido_dic: bytes):
    """Igual que procesar(), pero Streamlit recuerda el resultado para no repetirlo."""
    return procesar(contenido, contenido_dic)


# ==========================================================
# BLOQUES 8 y 9 - EXCEL EN MEMORIA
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


@st.cache_data(show_spinner="Preparando el informe de la tienda...")
def informe_tienda_en_cache(contenido: bytes, contenido_dic: bytes, tienda: str) -> bytes:
    _, df, tabla_consumo, tabla_perfil, _ = procesar_en_cache(contenido, contenido_dic)
    return generar_informe_tienda(df, tabla_consumo, tabla_perfil, tienda)


@st.cache_data(show_spinner="Preparando la matriz completa...")
def matriz_completa_en_cache(contenido: bytes, contenido_dic: bytes) -> bytes:
    _, df, _, _, _ = procesar_en_cache(contenido, contenido_dic)
    return generar_matriz_completa(df)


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


def detectar_aumentos(consumo_rango: pd.DataFrame) -> pd.DataFrame:
    """
    Tiendas cuya Reactiva penalizada sube con el tiempo.
    - Compara el promedio diario de la 2ª mitad del rango contra la 1ª mitad.
    - Alerta si la tendencia (línea recta) sube y el aumento es >= UMBRAL_AUMENTO_PCT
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
            if aumento_pct < UMBRAL_AUMENTO_PCT:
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


def detectar_picos(consumo_rango: pd.DataFrame) -> pd.DataFrame:
    """
    Días con Reactiva penalizada muy por encima de lo normal en esa tienda.
    "Normal" = la mediana de la tienda en el rango. Un día es pico si se aleja
    de lo normal más de UMBRAL_PICO_Z veces la variación típica (MAD) y además
    es al menos UMBRAL_PICO_VECES veces lo normal.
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
            es_pico = (valores - normal) / variacion > UMBRAL_PICO_Z
        else:
            # Casi todos los días son iguales: cualquier día por encima es raro
            es_pico = valores > normal
        es_pico &= valores >= UMBRAL_PICO_VECES * normal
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
</style>
"""


def mostrar_encabezado():
    st.markdown(ESTILOS, unsafe_allow_html=True)
    st.markdown(
        '<div class="encabezado"><h1>⚡ Análisis de matrices energéticas</h1>'
        '<p>By HanSunset</p></div>',
        unsafe_allow_html=True,
    )


def mostrar_bienvenida(diccionario_cargado=False):
    if not diccionario_cargado:
        st.info("👈 Para empezar, carga el **diccionario de tiendas** (archivo TXT) en la barra lateral.")
        st.markdown(
            "**El diccionario** es un archivo de texto confidencial con una tienda por línea, "
            "con el formato `CódigoSic;Nombre de la tienda`. Pídeselo al responsable de la aplicación."
        )
        return
    st.success("✅ Diccionario de tiendas cargado.")
    st.info("👈 Ahora carga la matriz energética (archivo CSV) en la barra lateral.")
    st.markdown(
        "**El archivo debe:** estar separado por punto y coma (`;`), tener las fechas como "
        "`dd-mm-aaaa`, usar coma decimal y traer estas columnas:"
    )
    st.code(", ".join(COLUMNAS_OBLIGATORIAS), language=None)


def fecha_corta(fecha) -> str:
    """Escribe una fecha como 1/10/2026 (día/mes/año, sin ceros a la izquierda)."""
    fecha = pd.Timestamp(fecha)
    return f"{fecha.day}/{fecha.month}/{fecha.year}"


def mostrar_resumen(df_original, df):
    st.subheader("📋 Resumen del archivo")
    c1, c2, c3 = st.columns(3)
    c1.metric("Filas", f"{len(df_original):,}".replace(",", "."))
    c2.metric("Tiendas", df_original["Sic"].nunique())
    c3.metric("Fechas", df_original["Fecha"].nunique())
    # Rango de fechas en letra pequeña debajo del número de fechas
    c3.caption(f"{fecha_corta(df['Fecha'].min())} - {fecha_corta(df['Fecha'].max())}")
    with st.expander("Ver vista previa de los datos (primeras 20 filas)"):
        st.dataframe(df_original.head(20), width="stretch", hide_index=True)


def main():
    st.set_page_config(page_title="Análisis de matrices energéticas", page_icon="⚡", layout="wide")
    mostrar_encabezado()

    # ---------- Barra lateral: cargar diccionario de tiendas (primero) ----------
    with st.sidebar:
        st.header("1. Cargar diccionario de tiendas")
        archivo_dic = st.file_uploader(
            "Diccionario de tiendas (TXT)", type=["txt"],
            help="Haz clic para buscar el archivo o arrástralo aquí. "
                 "Es el archivo confidencial con los códigos Sic y los nombres de las tiendas.",
        )

    if archivo_dic is None:
        mostrar_bienvenida()
        return

    contenido_dic = archivo_dic.getvalue()
    try:
        leer_diccionario(contenido_dic)  # revisa el formato antes de pedir el CSV
    except ErrorArchivo as e:
        st.error(f"❌ {e}")
        return

    # ---------- Barra lateral: cargar archivo CSV ----------
    with st.sidebar:
        st.header("2. Cargar archivo")
        archivo = st.file_uploader(
            "Matriz energética (CSV)", type=["csv"],
            help="Haz clic para buscar el archivo o arrástralo aquí.",
        )

    if archivo is None:
        mostrar_bienvenida(diccionario_cargado=True)
        return

    contenido = archivo.getvalue()
    try:
        df_original, df, tabla_consumo, tabla_perfil, avisos = procesar_en_cache(contenido, contenido_dic)
    except ErrorArchivo as e:
        st.error(f"❌ {e}")
        return
    except Exception as e:
        st.error(f"❌ Ocurrió un error inesperado al procesar el archivo: {e}")
        return

    st.success(f"✅ Archivo cargado: **{archivo.name}**")
    for aviso in avisos:
        st.warning(f"⚠️ {aviso}")

    mostrar_resumen(df_original, df)

    # ---------- Barra lateral: elegir modo ----------
    with st.sidebar:
        st.header("3. Elegir modo")
        modo = st.radio(
            "Modo", [MODO_TIENDA, MODO_GLOBAL, MODO_ANALISIS],
            label_visibility="collapsed",
        )

    st.divider()
    if modo == MODO_TIENDA:
        mostrar_modo_tienda(contenido, contenido_dic, tabla_consumo, tabla_perfil)
    elif modo == MODO_GLOBAL:
        mostrar_modo_global(tabla_consumo)
    else:
        mostrar_modo_analisis(tabla_consumo)


# ==========================================================
# MODO 1 - POR TIENDA (igual que antes)
# ==========================================================

MODO_TIENDA = "🏬 Por tienda"
MODO_GLOBAL = "🌎 Resumen global"
MODO_ANALISIS = "🔎 Análisis"


def mostrar_modo_tienda(contenido, contenido_dic, tabla_consumo, tabla_perfil):
    # ---------- Barra lateral: elegir tienda ----------
    tiendas = sorted(tabla_consumo["Nombre"].unique())
    with st.sidebar:
        st.header("4. Elegir tienda")
        tienda = st.selectbox(
            "Tienda", tiendas,
            help="Puedes escribir para buscar la tienda.",
        )

    st.header(f"🏬 Tienda: {tienda}")

    consumo_tienda = tabla_consumo[tabla_consumo["Nombre"] == tienda]
    perfil_tienda = tabla_perfil[tabla_perfil["Nombre"] == tienda]

    # ---------- Gráfica 1 ----------
    st.subheader("📈 Consumo diario por tipo de energía")
    st.plotly_chart(grafica_consumo_diario(consumo_tienda), width="stretch")

    # ---------- Gráfica 2 ----------
    st.subheader("🕒 Perfil horario")
    fechas = sorted(perfil_tienda["Fecha"].unique())
    fecha = st.selectbox(
        "Fecha", fechas,
        format_func=lambda f: pd.Timestamp(f).strftime("%d/%m/%Y"),
        key=f"fecha_{tienda}",
    )
    perfil_dia = perfil_tienda[perfil_tienda["Fecha"] == fecha]
    st.plotly_chart(grafica_perfil_horario(perfil_dia), width="stretch")

    # ---------- Tabla de consumo diario ----------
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
            data=informe_tienda_en_cache(contenido, contenido_dic, tienda),
            file_name=f"Informe_{tienda}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", width="stretch",
        )
        st.caption("Hojas: Matriz Energética, Consumo Diario y Perfil Horario.")
    with d2:
        st.download_button(
            "Descargar matriz completa procesada",
            data=matriz_completa_en_cache(contenido, contenido_dic),
            file_name=f"DataFrame_Actualizado_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
        st.caption("Todas las tiendas, incluida la Reactiva penalizada.")


# ==========================================================
# SELECTOR DE RANGO DE FECHAS (modos 2 y 3)
# ==========================================================

def selector_rango(tabla_consumo, clave):
    """
    Muestra el selector de rango de fechas. Por defecto, el rango completo del archivo.
    Devuelve (inicio, fin) o None si todavía falta elegir la fecha final.
    """
    minima = tabla_consumo["Fecha"].min().date()
    maxima = tabla_consumo["Fecha"].max().date()
    rango = st.date_input(
        "📅 Rango de fechas", value=(minima, maxima),
        min_value=minima, max_value=maxima, format="DD/MM/YYYY", key=clave,
        help="Elige la fecha inicial y luego la final.",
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


def filtro_tiendas(consumo_rango, clave):
    """
    Lista para EXCLUIR una o varias tiendas (vacía = se usan todas).
    Devuelve la tabla sin las tiendas excluidas.
    """
    tiendas = sorted(consumo_rango["Nombre"].unique())
    excluidas = st.multiselect(
        "🚫 Excluir tiendas", tiendas, key=clave,
        placeholder="Todas las tiendas incluidas. Escribe o elige para excluir…",
        help="Las tiendas que elijas aquí no se tienen en cuenta.",
    )
    if excluidas:
        st.caption(f"Se excluyeron {len(excluidas)} tienda(s); se usan {len(tiendas) - len(excluidas)}.")
    return consumo_rango[~consumo_rango["Nombre"].isin(excluidas)]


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
    consumo_rango = filtro_tiendas(consumo_rango, "excluir_global")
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

def selector_tienda_grafica(tiendas, clave):
    """Lista desplegable para ver la gráfica de una de las tiendas de la alerta."""
    return st.selectbox(
        "Ver gráfica de la tienda", tiendas, key=clave,
        help="Puedes escribir para buscar la tienda.",
    )


def mostrar_modo_analisis(tabla_consumo):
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
    # Afecta las tablas de los 3 apartados y la gráfica del ranking.
    # Las gráficas de "aumento" y "picos" muestran la tienda que elijas en su propia lista.
    consumo_rango = filtro_tiendas(consumo_rango, "excluir_analisis")
    if consumo_rango.empty:
        st.warning("Excluiste todas las tiendas: no hay datos para analizar.")
        return

    # ---------- Botones para mostrar u ocultar cada apartado ----------
    b1, b2, b3 = st.columns(3)
    ver_aumentos = b1.toggle("Mostrar: Reactiva en aumento", value=True)
    ver_picos = b2.toggle("Mostrar: Picos", value=True)
    ver_ranking = b3.toggle("Mostrar: Mayor Reactiva", value=True)

    formato_2 = st.column_config.NumberColumn(format="%.2f")

    # ---------- 1. Tiendas con Reactiva penalizada en aumento ----------
    if ver_aumentos:
        st.divider()
        st.subheader("📈 1. Tiendas con Reactiva penalizada en aumento")
        st.caption(
            f"Compara el promedio diario de la segunda mitad del rango con el de la primera. "
            f"Alerta si sube {UMBRAL_AUMENTO_PCT}% o más con tendencia al alza. "
            f"**Abrupto** = subió de golpe (desde la fecha indicada); **Gradual** = subió poco a poco. "
            f"Solo se analizan tiendas con al menos {MIN_DIAS_ANALISIS} días en el rango."
        )
        aumentos = detectar_aumentos(consumo_rango)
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
            f"normal (la mediana de la tienda en el rango) y al menos {UMBRAL_PICO_VECES} veces ese valor."
        )
        picos = detectar_picos(consumo_rango)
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
        ranking = ranking_penalizada(consumo_rango)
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


if __name__ == "__main__":
    main()
