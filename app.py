import datetime
import hashlib
import os
import time
from collections import OrderedDict

import pandas as pd
import streamlit as st

from config import (
    DPI_FIJO,
    HOJA_DEFECTOS,
    ORDEN_VARIEDADES,
    PLANTILLA_GITHUB,
)
from data_loader import cargar_datos_multiformato, filtrar_raw
from ppt_builder import generar_reporte_ppt

# ==========================================
# CONFIGURACIÓN DE LA PÁGINA
# ==========================================
st.set_page_config(page_title="Reporte MP-Calidad", layout="wide", page_icon="📊")
st.title("📊🖥️ Generador de Reportes de MP-Calidad Gerencial")
st.markdown("Sistema de Visualización de Defectos - Alex Pizarro Mendoza *(v1.3)*")

if "reporte_generado" not in st.session_state:
    st.session_state["reporte_generado"] = False
if "cache_reportes" not in st.session_state:
    st.session_state["cache_reportes"] = OrderedDict()


def limpiar_estado():
    st.session_state["reporte_generado"] = False


@st.cache_data(show_spinner=False)
def cargar_datos_cached(file_bytes, file_name, freq, csv_extras_tuple):
    csv_extras = dict(csv_extras_tuple) if csv_extras_tuple else None
    return cargar_datos_multiformato(file_bytes, file_name, freq, csv_extras=csv_extras)


def _construir_clave_cache(
    file_hash,
    freq,
    fecha_ini,
    fecha_fin,
    fundos_sel,
    variedades_sel,
    lotes_sel,
    defectos_sel,
    col_agrupacion,
    tolerancias_defectos,
    titulo_personalizado,
    plantilla_hash,
    modo_seleccion,
    top_n_defectos,
    umbral_min_pct,
    alerta_temprana_pct,
    evaluar_por_lote_tol,
):
    payload = "|".join([
        file_hash,
        str(freq),
        str(fecha_ini),
        str(fecha_fin),
        ",".join(fundos_sel),
        ",".join(variedades_sel),
        ",".join(lotes_sel),
        ",".join(defectos_sel),
        str(col_agrupacion),
        str(sorted(tolerancias_defectos.items())),
        str(titulo_personalizado),
        plantilla_hash,
        str(modo_seleccion),
        str(top_n_defectos),
        str(umbral_min_pct),
        str(alerta_temprana_pct),
        str(evaluar_por_lote_tol),
    ])
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


# ==========================================
# MENÚ LATERAL: CARGA, PERIODICIDAD Y PLANTILLA
# ==========================================
with st.sidebar:
    st.header("📁 1. Carga de Datos")
    uploaded_file = st.file_uploader(
        "Sube tu archivo de datos",
        type=["xlsx", "xlsm", "xls", "xlsb", "csv"],
        on_change=limpiar_estado,
    )
    st.caption(
        f"Formatos: **XLSX, XLSM, XLS, XLSB, CSV**\n\n"
        f"Hoja principal en Excel: **{HOJA_DEFECTOS}**\n"
        "*(Opcionales: Firmeza, Peso, Brix, Acidez)*"
    )

    csv_extras_cargados = {}
    if uploaded_file is not None and uploaded_file.name.lower().endswith(".csv"):
        with st.expander("➕ CSVs adicionales opcionales", expanded=False):
            for clave, etiqueta in [
                ("firmeza", "Firmeza / Semiblando (.csv)"),
                ("peso", "Peso por Fruto (.csv)"),
                ("brix", "Brix (.csv)"),
                ("acidez", "Acidez (.csv)"),
            ]:
                up_ex = st.file_uploader(
                    etiqueta, type=["csv"], key=f"csv_extra_{clave}", on_change=limpiar_estado
                )
                if up_ex is not None:
                    csv_extras_cargados[clave] = (up_ex.name, up_ex.getvalue())

    st.header("⚙️ 2. Periodicidad")
    freq_elegida = {"Diario": "D", "Semanal": "W", "Mensual": "M", "Anual": "Y"}[
        st.selectbox("Agrupar por:", ["Semanal", "Diario", "Mensual", "Anual"], on_change=limpiar_estado)
    ]

    with st.expander("🎨 Plantilla PPTX (opcional)", expanded=False):
        plantilla_subida = st.file_uploader(
            "Reemplazar plantilla corporativa (.pptx)",
            type=["pptx"],
            on_change=limpiar_estado,
        )
        if os.path.exists(PLANTILLA_GITHUB) and plantilla_subida is None:
            st.caption(f"Usando plantilla del proyecto: `{PLANTILLA_GITHUB}`")


# ==========================================
# FLUJO PRINCIPAL
# ==========================================
if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    csv_extras_tuple = tuple(sorted(csv_extras_cargados.items()))

    with st.spinner("Procesando archivo y hojas disponibles..."):
        datos, auditoria, error_carga = cargar_datos_cached(
            file_bytes, uploaded_file.name, freq_elegida, csv_extras_tuple
        )

    if error_carga:
        st.error(f"❌ {error_carga}")
        st.stop()

    hay_advertencias = any(
        a["Estado"] in ("Error", "Incompleta") or a["Descartadas"] > 0 for a in auditoria
    )
    with st.expander("📋 Validación de carga de datos", expanded=hay_advertencias):
        st.dataframe(pd.DataFrame(auditoria), use_container_width=True, hide_index=True)

    if not datos.get("defectos"):
        st.error(f"❌ No se encontraron datos válidos en la hoja/fuente principal ('{HOJA_DEFECTOS}').")
        st.stop()

    df_def_raw = datos["defectos"]["df_raw"]
    lista_defectos = datos["defectos"]["columnas_pct"]

    dfs_extra_raw, cols_met = {}, []
    for key in ["firmeza", "peso", "brix", "acidez"]:
        if datos.get(key):
            dfs_extra_raw[key] = datos[key]["df_raw"]
            cols_met.extend(datos[key]["columnas_met"])
    cols_met = list(dict.fromkeys(cols_met))

    if df_def_raw.empty:
        st.error("❌ La fuente de defectos no tiene registros con fechas válidas.")
        st.stop()

    st.divider()
    col_f1, col_f2 = st.columns(2)
    fecha_min, fecha_max = df_def_raw["Fecha"].min().date(), df_def_raw["Fecha"].max().date()
    fecha_ini = col_f1.date_input(
        "Fecha Inicio", value=fecha_min, min_value=fecha_min, max_value=fecha_max, on_change=limpiar_estado
    )
    fecha_fin = col_f2.date_input(
        "Fecha Fin", value=fecha_max, min_value=fecha_min, max_value=fecha_max, on_change=limpiar_estado
    )

    if fecha_ini > fecha_fin:
        st.warning("⚠️ La Fecha Inicio no puede ser posterior a la Fecha Fin.")
        st.stop()

    periodos_validos = df_def_raw.loc[
        (df_def_raw["Fecha"].dt.date >= fecha_ini) & (df_def_raw["Fecha"].dt.date <= fecha_fin),
        "Orden_Periodo",
    ].unique()
    df_plot = df_def_raw[df_def_raw["Orden_Periodo"].isin(periodos_validos)].copy()

    # Filtros en Cascada Inteligentes
    col1, col2, col3 = st.columns(3)
    fundos_sel = col1.multiselect("Fundos", sorted(df_plot["Fundo"].unique()), on_change=limpiar_estado)
    if fundos_sel:
        df_plot = df_plot[df_plot["Fundo"].isin(fundos_sel)]

    vars_disp = sorted(
        df_plot["Variedad"].unique(),
        key=lambda x: ORDEN_VARIEDADES.index(str(x).upper()) if str(x).upper() in ORDEN_VARIEDADES else 999,
    )
    variedades_sel = col2.multiselect("Variedades", vars_disp, on_change=limpiar_estado)
    if variedades_sel:
        df_plot = df_plot[df_plot["Variedad"].isin(variedades_sel)]

    df_plot["Etiqueta_Lote"] = df_plot["Fundo"] + " - " + df_plot["Lote"]
    lotes_sel = col3.multiselect("Lotes", sorted(df_plot["Etiqueta_Lote"].unique()), on_change=limpiar_estado)
    if lotes_sel:
        df_plot = df_plot[df_plot["Etiqueta_Lote"].isin(lotes_sel)]

    dfs_extra_filtrados = {
        key: filtrar_raw(df_raw, periodos_validos, fundos_sel, variedades_sel, lotes_sel)
        for key, df_raw in dfs_extra_raw.items()
    }

    # --- SELECCIÓN DE DEFECTOS Y MODO AUTOMÁTICO / MANUAL ---
    st.divider()
    st.subheader("🎯 3. Defectos, Métricas y Modo de Selección")

    modo_ui = st.radio(
        "Modo de selección de diapositivas por variedad:",
        ["Automático por variedad (relevantes y alertas)", "Manual (graficar todo lo seleccionado)"],
        horizontal=True,
        on_change=limpiar_estado,
    )
    modo_seleccion = "Automático" if modo_ui.startswith("Automático") else "Manual"

    col_sel_btn1, col_sel_btn2 = st.columns([4, 1])
    with col_sel_btn2:
        st.write("")
        usar_todos_defectos = st.checkbox(
            "Evaluar todos los defectos (%)",
            value=(modo_seleccion == "Automático"),
            help="En modo automático permite evaluar todo el catálogo de defectos para que el sistema elija solo los relevantes por variedad.",
            on_change=limpiar_estado,
        )

    default_sel = lista_defectos if usar_todos_defectos else []
    with col_sel_btn1:
        defectos_sel = st.multiselect(
            "Defectos / Métricas a evaluar o graficar",
            options=lista_defectos + cols_met,
            default=default_sel,
            format_func=lambda x: f"📊 {x}" if x in lista_defectos else f"📐 {x}",
            help="📊 = defecto (%). 📐 = métrica de laboratorio (siempre se grafica si está seleccionada).",
            on_change=limpiar_estado,
        )

    top_n_defectos = 4
    umbral_min_pct = 0.0
    alerta_temprana_pct = 80
    evaluar_por_lote_tol = True

    if modo_seleccion == "Automático":
        col_a1, col_a2, col_a3 = st.columns(3)
        with col_a1:
            top_n_defectos = st.number_input(
                "Top defectos por variedad",
                min_value=1,
                max_value=15,
                value=4,
                step=1,
                help="Número máximo de defectos principales a graficar por variedad (las alertas de tolerancia se incluyen siempre).",
                on_change=limpiar_estado,
            )
        with col_a2:
            umbral_min_pct = st.number_input(
                "Descartar si máximo es menor a (%)",
                min_value=0.0,
                max_value=10.0,
                value=0.0,
                step=0.1,
                help="Con 0.0 se omiten defectos en 0%. Sube a 0.5 para descartar incidencias mínimas sin alerta.",
                on_change=limpiar_estado,
            )
        with col_a3:
            alerta_temprana_pct = st.slider(
                "Alerta preventiva (% de tolerancia)",
                min_value=50,
                max_value=100,
                value=80,
                step=5,
                help="Marca en ámbar e incluye en el PPTX defectos que alcancen este % de su tolerancia (100% = solo si la superan).",
                on_change=limpiar_estado,
            )
        evaluar_por_lote_tol = st.checkbox(
            "Incluir obligatoriamente si al menos un lote/fundo individual supera la tolerancia (aunque el promedio general esté debajo)",
            value=True,
            on_change=limpiar_estado,
        )

    st.divider()
    st.subheader("📈 4. Configuración Visual")
    col_visual1, col_visual2 = st.columns(2)
    with col_visual1:
        col_agrupacion = (
            "Etiqueta_Lote"
            if st.radio("Agrupar líneas por:", ["Por Lote", "Por Fundo"], horizontal=True, on_change=limpiar_estado)
            == "Por Lote"
            else "Fundo"
        )
    with col_visual2:
        titulo_personalizado = st.text_input("Contexto del reporte:", value="SEMANA XX", on_change=limpiar_estado)

    tolerancias_defectos = {}
    defectos_con_tol = [d for d in defectos_sel if d in lista_defectos]
    if defectos_con_tol:
        st.divider()
        st.subheader("📏 5. Tolerancias (%)")
        cols_tol = st.columns(min(len(defectos_con_tol), 4))
        for i, defecto in enumerate(defectos_con_tol):
            with cols_tol[i % 4]:
                tol_val = st.number_input(
                    f"{defecto}",
                    min_value=0.0,
                    max_value=100.0,
                    value=0.0,
                    step=0.5,
                    key=f"tol_{defecto}",
                    on_change=limpiar_estado,
                )
                if tol_val > 0:
                    tolerancias_defectos[defecto] = tol_val

    st.divider()
    if st.button("🚀 Generar Reporte Gerencial", type="primary", use_container_width=True):
        plantilla_source = plantilla_subida.getvalue() if plantilla_subida is not None else PLANTILLA_GITHUB

        if not fundos_sel or not variedades_sel or not defectos_sel:
            st.warning("⚠️ Selecciona al menos un Fundo, Variedad y Defecto/Métrica.")
        elif isinstance(plantilla_source, str) and not os.path.exists(plantilla_source):
            st.error(
                f"❌ Falta '{PLANTILLA_GITHUB}' en tu repositorio (o sube una plantilla en el menú lateral)."
            )
        else:
            file_hash = hashlib.md5(file_bytes).hexdigest()
            if isinstance(plantilla_source, (bytes, bytearray)):
                plantilla_hash = hashlib.md5(plantilla_source).hexdigest()
            else:
                plantilla_hash = f"file:{os.path.getmtime(plantilla_source)}"

            cache_key = _construir_clave_cache(
                file_hash,
                freq_elegida,
                fecha_ini,
                fecha_fin,
                fundos_sel,
                variedades_sel,
                lotes_sel,
                defectos_sel,
                col_agrupacion,
                tolerancias_defectos,
                titulo_personalizado,
                plantilla_hash,
                modo_seleccion,
                top_n_defectos,
                umbral_min_pct,
                alerta_temprana_pct,
                evaluar_por_lote_tol,
            )

            cache_store = st.session_state["cache_reportes"]
            t0 = time.perf_counter()

            if cache_key in cache_store:
                pptx_bytes, num_slides, imagenes_generadas, auditoria_defectos = cache_store[cache_key]
                cache_store.move_to_end(cache_key)
                duracion = time.perf_counter() - t0
            else:
                barra = st.progress(0.0, text="Iniciando generación del reporte...")

                def _actualizar_progreso(pct, msg):
                    barra.progress(pct, text=msg)

                try:
                    pptx_bytes, num_slides, imagenes_generadas, auditoria_defectos = generar_reporte_ppt(
                        df_plot=df_plot,
                        dfs_extra=dfs_extra_filtrados,
                        variedades_sel=variedades_sel,
                        defectos_sel=defectos_sel,
                        col_agrupacion=col_agrupacion,
                        tolerancias_defectos=tolerancias_defectos,
                        titulo_personalizado=titulo_personalizado,
                        plantilla_source=plantilla_source,
                        columnas_pct=lista_defectos,
                        dpi=DPI_FIJO,
                        freq=freq_elegida,
                        modo_seleccion=modo_seleccion,
                        top_n_defectos=int(top_n_defectos),
                        umbral_min_pct=float(umbral_min_pct),
                        alerta_temprana_pct=int(alerta_temprana_pct),
                        evaluar_por_lote_tol=evaluar_por_lote_tol,
                        progress_callback=_actualizar_progreso,
                    )
                    duracion = time.perf_counter() - t0
                    barra.empty()

                    cache_store[cache_key] = (
                        pptx_bytes,
                        num_slides,
                        imagenes_generadas,
                        auditoria_defectos,
                    )
                    while len(cache_store) > 2:
                        cache_store.popitem(last=False)
                except Exception as e:
                    barra.empty()
                    st.error(f"❌ Ocurrió un error al generar el reporte: {e}")
                    st.stop()

            st.session_state["reporte_generado"] = True
            st.session_state["pptx_bytes"] = pptx_bytes
            st.session_state["num_slides"] = num_slides
            st.session_state["imagenes_generadas"] = imagenes_generadas
            st.session_state["auditoria_defectos"] = auditoria_defectos
            st.session_state["duracion_seg"] = duracion

    if st.session_state.get("reporte_generado", False):
        col_ok1, col_ok2 = st.columns([3, 1])
        col_ok1.success(
            f"✅ Reporte generado: **{st.session_state['num_slides']} diapositivas** "
            f"en **{st.session_state.get('duracion_seg', 0.0):.1f} s**."
        )
        col_ok2.download_button(
            label="📥 Descargar PPTX",
            data=st.session_state["pptx_bytes"],
            file_name=f"Reporte_Calidad_{datetime.datetime.now().strftime('%Y%m%d')}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
            use_container_width=True,
        )

        # Bitácora transparente de defectos graficados vs. omitidos por variedad
        aud_def = st.session_state.get("auditoria_defectos", [])
        if aud_def:
            n_graf = sum(1 for r in aud_def if "Graficado" in r["Estado"])
            n_omit = sum(1 for r in aud_def if "Omitido" in r["Estado"])
            with st.expander(
                f"🔍 Auditoría de defectos por variedad ({n_graf} graficados | {n_omit} omitidos)",
                expanded=(modo_seleccion == "Automático"),
            ):
                st.dataframe(pd.DataFrame(aud_def), use_container_width=True, hide_index=True)

        imagenes = st.session_state.get("imagenes_generadas", [])
        if imagenes:
            st.divider()
            st.subheader("👀 Vista Previa de Gráficos")

            por_variedad = OrderedDict()
            for item in imagenes:
                por_variedad.setdefault(item["variedad"], []).append(item)

            tabs = st.tabs([f"📊 {var} ({len(items)})" for var, items in por_variedad.items()])
            for tab, (var, items) in zip(tabs, por_variedad.items()):
                with tab:
                    for item in items:
                        st.caption(f"**{item['titulo']}** — {var}")
                        st.image(item["bytes"], use_container_width=True)
                        st.divider()
else:
    st.info("👋 Sube un archivo Excel o CSV en el menú lateral para comenzar.")
