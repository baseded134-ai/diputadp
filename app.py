# -*- coding: utf-8 -*-
"""
Dashboard interactivo de resultados electorales de Diputados en Panamá.
Procesos: 2014, 2019 y 2024 (Cuadro 06 - Diputados Proclamados, versión DESBLOQ).

Ejecutar con:  streamlit run app.py
Coloque los 3 archivos .xlsx en la raíz del repositorio (junto a este app.py).
"""

import glob
import os

import pandas as pd
import plotly.express as px
import streamlit as st

# ---------------------------------------------------------------------------
# CONFIGURACIÓN DE PÁGINA
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Evolución Electoral - Diputados Panamá",
    page_icon="🗳️",
    layout="wide",  # diseño ancho
)

# Esquema de columnas estándar (homogeneizado para los 3 años)
COLUMNAS_STD = [
    "Circuito", "Tipo_Circuito", "Padron", "Votos_Emitidos", "Participacion",
    "Votos_Validos", "Candidato", "Votos_Obtenidos", "Pct_Votos",
    "Partido", "Tipo_Proclamacion",
]

# Cada fuente trae 12 columnas; descartamos la de "% Abstención" (índice 5)
# para quedarnos con las 11 columnas del esquema estándar.
INDICES_FUENTE = [0, 1, 2, 3, 4, 6, 7, 8, 9, 10, 11]

# Definición de archivos: (patrón_de_búsqueda, hoja, año)
FUENTES = [
    ("*06*Diputado*Proclamados*2014*DESBLOQ*.xlsx", "Hoja1", 2014),
    ("*06*Diputado*Proclamados*2019*DESBLOQ*.xlsx", "Diputado 3", 2019),
    ("*06*Diputado*Proclamados*2024*DESBLOQ*.xlsx", "Diputado 3", 2024),
]

# Paleta fija por partido (consistencia visual entre años y pestañas)
COLORES_PARTIDO = {
    "PRD": "#1F77B4", "CD": "#9467BD", "PANAMEÑISTA": "#D62728",
    "MOLIRENA": "#2CA02C", "RM": "#FF7F0E", "IND_LP": "#7F7F7F",
    "POPULAR": "#17BECF", "MOCA": "#BCBD22", "ALIANZA": "#E377C2",
    "OTRO": "#C7C7C7",
}
COLORES_PROCLAMACION = {
    "COCIENTE": "#2CA02C", "MEDIO COCIENTE": "#1F77B4",
    "RESIDUO": "#FF7F0E", "MAYORÍA DE VOTOS": "#D62728",
}


# ---------------------------------------------------------------------------
# FUNCIONES DE NORMALIZACIÓN (ETL)
# ---------------------------------------------------------------------------
def normaliza_partido(valor):
    """Estandariza el partido: toma el 1er aliado de una alianza y unifica nombres."""
    if pd.isna(valor):
        return "OTRO"
    s = str(valor).split("/")[0].strip().upper()      # 'PRD/MOLIRENA' -> 'PRD'
    if s.startswith("P. "):                            # 'P. Panameñista' -> 'PANAMEÑISTA'
        s = s[3:].strip()
    if s in ("PAN", "PANAMEÑISTA"):
        return "PANAMEÑISTA"
    if s in ("LIBRE POSTULACIÓN", "LIBRE POSTULACION"):
        return "IND_LP"                                # independientes / libre postulación
    if s in ("CD", "CAMBIO DEMOCRÁTICO", "CAMBIO DEMOCRATICO"):
        return "CD"
    return s                                           # PRD, MOLIRENA, RM, POPULAR, MOCA, ALIANZA...


def normaliza_proclamacion(valor):
    """Estandariza el tipo de proclamación en 4 categorías limpias."""
    if pd.isna(valor):
        return "OTRO"
    u = str(valor).strip().upper()
    if "CANDIDATO" in u or "VOTAD" in u:               # 'Candidato más votado'
        return "MAYORÍA DE VOTOS"
    if "RESIDUO" in u:
        return "RESIDUO"
    if "MEDIO" in u or "1/2" in u:                     # 'Medio cociente' / '1/2 Cociente'
        return "MEDIO COCIENTE"
    if "COCIENTE" in u or "CUOCIENTE" in u:            # cubre 'cuociente' (2014) y 'cociente'
        return "COCIENTE"
    return u


def normaliza_circuito(valor):
    """Reduce 'Plurinominal (N)' y 'Uninominal' a dos categorías."""
    return "Uninominal" if "UNINOMINAL" in str(valor).upper() else "Plurinominal"


def resuelve_archivo(patron):
    """Busca el archivo por patrón (tolera espacios o guiones bajos en el nombre)."""
    coincidencias = glob.glob(patron)
    return coincidencias[0] if coincidencias else None


# ---------------------------------------------------------------------------
# CARGA Y CONSOLIDACIÓN DE DATOS (con caché para máxima velocidad)
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner="Cargando y procesando datos electorales...")
def carga_datos():
    """Lee los 3 Excel, homogeneiza, normaliza y concatena en un DataFrame maestro."""
    marcos = []
    faltantes = []

    for patron, hoja, anio in FUENTES:
        ruta = resuelve_archivo(patron)
        if ruta is None:
            faltantes.append(patron)
            continue

        df = pd.read_excel(ruta, sheet_name=hoja)
        df = df.iloc[:, INDICES_FUENTE]          # nos quedamos con 11 columnas
        df.columns = COLUMNAS_STD                # nombres estandarizados

        # Tipado numérico de las métricas cuantitativas
        for col in ["Padron", "Votos_Emitidos", "Participacion",
                    "Votos_Validos", "Votos_Obtenidos"]:
            df[col] = pd.to_numeric(df[col], errors="coerce")

        # Recalculamos el % de votos (el archivo 2024 trae fórmulas como texto)
        df["Pct_Votos"] = (df["Votos_Obtenidos"] / df["Votos_Validos"] * 100).round(2)

        # Normalizaciones categóricas
        df["Partido"] = df["Partido"].map(normaliza_partido)
        df["Tipo_Proclamacion"] = df["Tipo_Proclamacion"].map(normaliza_proclamacion)
        df["Tipo_Circuito"] = df["Tipo_Circuito"].map(normaliza_circuito)
        df["Candidato"] = df["Candidato"].astype(str).str.strip()
        df["Circuito"] = df["Circuito"].astype(str).str.strip()

        df["Año"] = anio
        marcos.append(df)

    if faltantes:
        return None, faltantes

    maestro = pd.concat(marcos, ignore_index=True)
    # Clave numérica para ordenar circuitos (evita que '10.1' quede antes de '2.1')
    maestro["Circuito_ord"] = pd.to_numeric(maestro["Circuito"], errors="coerce")
    return maestro, []


def nivel_circuito(df):
    """Devuelve una fila por (Año, Circuito): útil para métricas que NO son por candidato.
    (Padrón, votos válidos y participación se repiten en cada fila de candidato.)"""
    return df.drop_duplicates(subset=["Año", "Circuito"])


# ---------------------------------------------------------------------------
# CARGA INICIAL
# ---------------------------------------------------------------------------
maestro, faltantes = carga_datos()

if maestro is None:
    st.error("❌ No se encontraron todos los archivos esperados en la raíz del repositorio.")
    st.write("Faltan archivos que coincidan con los patrones:")
    for p in faltantes:
        st.code(p)
    st.info("Asegúrese de colocar los .xlsx junto a `app.py`. "
            "Archivos detectados actualmente en el directorio:")
    st.code("\n".join(sorted(os.path.basename(x) for x in glob.glob("*.xlsx"))) or "(ninguno)")
    st.stop()

# ---------------------------------------------------------------------------
# ENCABEZADO
# ---------------------------------------------------------------------------
st.title("EVOLUCIÓN DE LOS PROCESOS ELECTORALES - DIPUTADOS 2014 - 2019 - 2024")
st.caption("Resultados de Diputados Proclamados"
           " Fuente: Tribunal Electoral de Panamá")

# ---------------------------------------------------------------------------
# SIDEBAR — FILTROS GLOBALES
# ---------------------------------------------------------------------------
st.sidebar.header("🔎 Filtros")

anios_disp = sorted(maestro["Año"].unique())
anios_sel = st.sidebar.multiselect(
    "Año del proceso electoral",
    options=anios_disp,
    default=anios_disp,
)

tipos_disp = ["Uninominal", "Plurinominal"]
tipos_sel = st.sidebar.multiselect(
    "Tipo de circuito",
    options=tipos_disp,
    default=tipos_disp,
)

# Validación de filtros vacíos
if not anios_sel or not tipos_sel:
    st.warning("Seleccione al menos un **año** y un **tipo de circuito** en la barra lateral.")
    st.stop()

# DataFrame filtrado que alimenta todo el tablero
df = maestro[(maestro["Año"].isin(anios_sel)) & (maestro["Tipo_Circuito"].isin(tipos_sel))].copy()
df_circ = nivel_circuito(df)   # versión "una fila por circuito"

##st.sidebar.markdown("---")
##st.sidebar.metric("Registros (diputados) filtrados", f"{len(df):,}")
##st.sidebar.caption("Cada fila = un diputado proclamado.")

# ---------------------------------------------------------------------------
# PESTAÑAS
# ---------------------------------------------------------------------------
tab1, tab2, tab3 = st.tabs([
    "📊 Métricas Globales y Participación",
    "⚖️ Evolución del Balance de Poder",
    "🧮 Métodos de Asignación (Vías al Poder)",
])

# ===========================================================================
# TAB 1 — MÉTRICAS GLOBALES Y PARTICIPACIÓN (MODIFICADO: BARRAS + GLOBAL)
# ===========================================================================
with tab1:
    st.subheader("Indicadores clave por año electoral")

    # 1. Ajuste del cálculo de curules constitucionales fijas de Panamá
    total_curules_fijas = 71
    
    # 2. Desglose de Votos Válidos, Emitidos y Padrón por cada Año seleccionado
    # Agrupamos sumando los totales absolutos por año para calcular la participación global real
    metricas_por_anio = (df_circ.groupby("Año")
                         .agg({
                             "Votos_Validos": "sum", 
                             "Votos_Emitidos": "sum", 
                             "Padron": "sum"
                         })
                         .reset_index())

    # Generamos columnas dinámicas en Streamlit según la cantidad de años seleccionados
    columnas_anios = st.columns(len(anios_sel) if anios_sel else 1)
    
    # Diccionario temporal para guardar los datos listos para las gráficas inferiores
    datos_graficas = []
    
    for i, anio in enumerate(sorted(anios_sel)):
        datos_anio = metricas_por_anio[metricas_por_anio["Año"] == anio]
        if not datos_anio.empty:
            v_val_anio = int(datos_anio["Votos_Validos"].values[0])
            v_emit_anio = float(datos_anio["Votos_Emitidos"].values[0])
            padron_anio = float(datos_anio["Padron"].values[0])
            
            # Cálculo de la Participación Global Real: (Suma Votos Emitidos / Suma Padrón) * 100
            if padron_anio > 0:
                part_global = (v_emit_anio / padron_anio) * 100
            else:
                part_global = 0.0
            
            # Guardamos para el bloque de gráficas
            datos_graficas.append({
                "Año": anio,
                "Votos Válidos": v_val_anio,
                "Participación (%)": round(part_global, 1)
            })
            
            with columnas_anios[i]:
                st.markdown(f"### **Proceso {anio}**")
                st.metric("🗳️ Votos válidos", f"{v_val_anio:,}")
                st.metric("👥 Participación global", f"{part_global:,.1f} %")
                st.metric("🏛️ Curules legislativas", f"{total_curules_fijas}")
                st.markdown("---")

    st.subheader("Análisis Comparativo por Evento Electoral")
    
    if datos_graficas:
        # Convertimos la lista consolidada de métricas en un DataFrame para Plotly
        df_comparativo = pd.DataFrame(datos_graficas)
        # Aseguramos que el año sea tratado como etiqueta discreta (texto) en el eje X
        df_comparativo["Año"] = df_comparativo["Año"].astype(str)
        
        # Convertimos los años seleccionados en el filtro a texto para emparejar con el eje X
        anios_visibles = [str(a) for a in sorted(anios_sel)]
        
        # Creamos 2 columnas principales: una para Votos Válidos y otra para Participación
        col_votos, col_participacion = st.columns(2)
        
        # --- GRÁFICA 1: VOTOS VÁLIDOS (Color Verde) ---
        with col_votos:
            fig_votos = px.bar(
                df_comparativo,
                x="Año",
                y="Votos Válidos",
                text="Votos Válidos",
                title="Evolución de Votos Válidos (Absolutos)",
                color_discrete_sequence=["#2CA02C"], # Verde institucional
                labels={"Votos Válidos": "Cantidad de Votos", "Año": "Proceso Electoral"},
                category_orders={"Año": ["2014", "2019", "2024"]} # Mantiene la consistencia cronológica
            )
            fig_votos.update_traces(
                texttemplate='%{text:,}', 
                textposition="outside"
            )
            fig_votos.update_layout(
                height=400,
                margin=dict(t=50, b=20, l=20, r=20),
                yaxis=dict(title=None),
                xaxis=dict(
                    type='category',
                    tickmode='array',
                    tickvals=anios_visibles # Muestra dinámicamente solo los años filtrados
                )
            )
            st.plotly_chart(fig_votos, use_container_width=True)
            
        # --- GRÁFICA 2: PARTICIPACIÓN GLOBAL (Color Naranja) ---
        with col_participacion:
            fig_part = px.bar(
                df_comparativo,
                x="Año",
                y="Participación (%)",
                text="Participación (%)",
                title="Porcentaje de Participación Global",
                color_discrete_sequence=["#FF7F0E"], # Naranja institucional
                labels={"Participación (%)": "Porcentaje (%)", "Año": "Proceso Electoral"},
                category_orders={"Año": ["2014", "2019", "2024"]} # Mantiene la consistencia cronológica
            )
            fig_part.update_traces(
                texttemplate='%{text:.1f}%', 
                textposition="outside"
            )
            fig_part.update_layout(
                height=400,
                margin=dict(t=50, b=20, l=20, r=20),
                yaxis=dict(title=None, range=[0, 100]), # Límite del 0 al 100%
                xaxis=dict(
                    type='category',
                    tickmode='array',
                    tickvals=anios_visibles # Muestra dinámicamente solo los años filtrados
                )
            )
            st.plotly_chart(fig_part, use_container_width=True)
            
        st.caption("Nota metodológica: La gráfica de la izquierda (verde) expresa el volumen total de votos válidos "
                   "depositados en las urnas por año. La gráfica de la derecha (naranja) ilustra el rendimiento porcentual exacto "
                   "del electorado calculado de manera global sobre la base del padrón consolidado.")

# ===========================================================================
# TAB 2 — EVOLUCIÓN DEL BALANCE DE PODER
# ===========================================================================
with tab2:
    st.subheader("Diputados electos por partido y año")

    # Conteo de diputados (filas) por Año y Partido
    balance = (df.groupby(["Año", "Partido"])
                 .size()
                 .reset_index(name="Diputados"))

    # Orden de partidos de mayor a menor total (para apilado legible)
    orden_partidos = (balance.groupby("Partido")["Diputados"].sum()
                              .sort_values(ascending=False).index.tolist())

    fig_balance = px.bar(
        balance,
        x="Año",
        y="Diputados",
        color="Partido",
        text="Diputados",
        category_orders={"Partido": orden_partidos},
        color_discrete_map=COLORES_PARTIDO,
        labels={"Diputados": "N.º de diputados", "Año": "Proceso electoral"},
    )
    fig_balance.update_layout(
        barmode="stack",
        xaxis=dict(tickmode="array", tickvals=anios_sel),
        legend_title_text="Partido",
        height=560,
        margin=dict(t=30, b=10),
    )
    fig_balance.update_traces(textposition="inside")
    st.plotly_chart(fig_balance, use_container_width=True)

    st.caption("Lectura sugerida: el ascenso de **IND_LP** (libre postulación) y **RM** frente al "
               "retroceso de los partidos tradicionales evidencia el reacomodo del poder legislativo.")

    # Tabla resumen pivote (Partido x Año)
    with st.expander("Ver tabla resumen (partido × año)"):
        pivote = (balance.pivot(index="Partido", columns="Año", values="Diputados")
                          .fillna(0).astype(int)
                          .reindex(orden_partidos))
        pivote["Total"] = pivote.sum(axis=1)
        st.dataframe(pivote, use_container_width=True)

# ===========================================================================
# TAB 3 — MÉTODOS DE ASIGNACIÓN (VÍAS AL PODER)
# ===========================================================================
with tab3:
    st.subheader("Distribución del método de proclamación por año")

    modo = st.radio(
        "Visualización",
        options=["Cantidad absoluta", "Porcentaje (%)"],
        horizontal=True,
    )

    metodo = (df.groupby(["Año", "Tipo_Proclamacion"])
                .size()
                .reset_index(name="Diputados"))

    if modo == "Porcentaje (%)":
        totales = metodo.groupby("Año")["Diputados"].transform("sum")
        metodo["Valor"] = (metodo["Diputados"] / totales * 100).round(1)
        eje_y, titulo_y = "Valor", "% de diputados"
    else:
        metodo["Valor"] = metodo["Diputados"]
        eje_y, titulo_y = "Valor", "N.º de diputados"

    orden_metodo = ["MAYORÍA DE VOTOS", "COCIENTE", "MEDIO COCIENTE", "RESIDUO"]
    fig_metodo = px.bar(
        metodo,
        x="Año",
        y=eje_y,
        color="Tipo_Proclamacion",
        barmode="stack",
        text="Diputados",
        category_orders={"Tipo_Proclamacion": orden_metodo},
        color_discrete_map=COLORES_PROCLAMACION,
        labels={eje_y: titulo_y, "Año": "Proceso electoral",
                "Tipo_Proclamacion": "Método"},
    )
    fig_metodo.update_layout(
        xaxis=dict(tickmode="array", tickvals=anios_sel),
        legend_title_text="Método de proclamación",
        height=520,
        margin=dict(t=30, b=10),
    )
    st.plotly_chart(fig_metodo, use_container_width=True)
    st.caption("Permite analizar la evolución de las vías de cociente, medio cociente, residuo "
               "y mayoría de votos (circuitos uninominales).")

    st.markdown("---")
    st.subheader("Buscador de diputados electos")

    busqueda = st.text_input(
        "Buscar por nombre de diputado o circuito",
        placeholder="Ej.: Robinson, 8.5, Castañeda...",
    )

    cols_tabla = ["Año", "Circuito", "Tipo_Circuito", "Candidato",
                  "Partido", "Votos_Obtenidos", "Pct_Votos", "Tipo_Proclamacion"]
    tabla = df[cols_tabla].copy()

    if busqueda:
        mask = (
            tabla["Candidato"].str.contains(busqueda, case=False, na=False) |
            tabla["Circuito"].str.contains(busqueda, case=False, na=False)
        )
        tabla = tabla[mask]

    tabla = tabla.sort_values(["Año", "Circuito"]).reset_index(drop=True)
    st.dataframe(
        tabla,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Votos_Obtenidos": st.column_config.NumberColumn("Votos obtenidos", format="%d"),
            "Pct_Votos": st.column_config.NumberColumn("% votos", format="%.2f %%"),
        },
    )
    st.caption(f"{len(tabla):,} diputado(s) en la vista actual.")
