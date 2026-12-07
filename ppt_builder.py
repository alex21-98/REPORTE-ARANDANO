import io
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Inches, Pt

from chart_engine import renderizar_grafico_bytes
from config import CONFIG_PERIODICIDAD, DPI_FIJO
from data_loader import (
    filtrar_por_lotes_oficiales,
    formatear_valor,
    seleccionar_columna_metrica,
)


def get_layout_by_name(prs, name, default_index=0):
    for layout in prs.slide_layouts:
        if layout.name == name:
            return layout
    return prs.slide_layouts[min(default_index, len(prs.slide_layouts) - 1)]


def inyectar_titulo(slide, texto_titulo):
    if slide.shapes.title:
        slide.shapes.title.text = texto_titulo
        return
    for shape in slide.placeholders:
        if shape.has_text_frame:
            shape.text = texto_titulo
            return
    txbox = slide.shapes.add_textbox(Inches(1.8), Inches(0.4), Inches(17.0), Inches(1.5))
    txbox.text = texto_titulo
    for p in txbox.text_frame.paragraphs:
        p.font.size = Pt(40)
        p.font.bold = True
        p.font.color.rgb = RGBColor(15, 23, 42)


def _construir_lista_analisis(defectos_sel, columnas_pct, df_plot, dfs_extra):
    lista_analisis = []
    for defecto in defectos_sel:
        if defecto in columnas_pct:
            lista_analisis.append(("DEFECTO", defecto, df_plot, None))

    config_extras = [
        ("FIRMEZA", ["firmeza"], None, dfs_extra.get("firmeza")),
        ("SEMIBLANDO", ["semiblando"], None, dfs_extra.get("firmeza")),
        ("PESO POR FRUTO", ["peso por fruto", "peso fruto", "peso_fruto"], "fruto", dfs_extra.get("peso")),
        ("BRIX", ["brix", "brix promedio"], None, dfs_extra.get("brix")),
        ("ACIDEZ", ["acidez", "% acidez"], None, dfs_extra.get("acidez")),
    ]

    for nombre_slide, palabras, req, src_df in config_extras:
        if src_df is None or src_df.empty:
            continue
        if any(kw.lower() in str(col).lower() for col in defectos_sel for kw in palabras):
            col_met = seleccionar_columna_metrica(src_df, nombre_slide, palabras, req)
            if col_met:
                lista_analisis.append((nombre_slide, col_met, src_df, nombre_slide))

    return lista_analisis


def _obtener_peor_entidad(df_base, col_agrupacion, defecto):
    df_prom = df_base.groupby(col_agrupacion, dropna=True)[defecto].mean().reset_index()
    if df_prom.empty or not df_prom[defecto].notna().any():
        return "N/A", 0.0, "N/A"
    idx_max = df_prom[defecto].idxmax()
    peor_lote = str(df_prom.loc[idx_max, col_agrupacion])
    peor_val = float(df_prom.loc[idx_max, defecto])
    val_fmt = peor_val * 100 if peor_val < 1.0 else peor_val
    return peor_lote, peor_val, f"{peor_lote} ({val_fmt:.1f}%)"


def generar_reporte_ppt(
    df_plot,
    dfs_extra,
    variedades_sel,
    defectos_sel,
    col_agrupacion,
    tolerancias_defectos,
    titulo_personalizado,
    plantilla_source,
    columnas_pct,
    dpi=DPI_FIJO,
    freq="W",
    progress_callback=None,
):
    """
    Construye la presentación corporativa conservando al 100% los layouts,
    coordenadas, cálculos y narrativa originales.
    Retorna: (pptx_bytes, diapositivas_creadas, imagenes_estructuradas)
    """
    try:
        prs = (
            Presentation(io.BytesIO(plantilla_source))
            if isinstance(plantilla_source, (bytes, bytearray))
            else Presentation(plantilla_source)
        )
    except Exception as e:
        raise RuntimeError(f"Error cargando la plantilla PowerPoint: {e}") from e

    cfg_per = CONFIG_PERIODICIDAD.get(freq, CONFIG_PERIODICIDAD["W"])
    lista_analisis = _construir_lista_analisis(defectos_sel, columnas_pct, df_plot, dfs_extra)
    defectos_pct_sel = [d for d in defectos_sel if d in columnas_pct]

    # Estimación de pasos para la barra de progreso
    total_pasos = max(1, 1 + len(variedades_sel) * (1 + len(lista_analisis)))
    paso_actual = 0

    def _notificar(mensaje):
        if progress_callback:
            progress_callback(min(paso_actual / total_pasos, 0.99), mensaje)

    diapositivas_creadas = 0
    imagenes_generadas = []

    # --- PORTADA ---
    slide_portada = prs.slides.add_slide(get_layout_by_name(prs, "PORTADA", 0))
    inyectar_titulo(
        slide_portada,
        f"RESUMEN COMPARATIVO - PRINCIPALES DEFECTOS DE MP\nARÁNDANO - {str(titulo_personalizado).upper()}",
    )
    diapositivas_creadas += 1
    paso_actual += 1
    _notificar("Portada generada...")

    layout_resumen = get_layout_by_name(prs, "RESUMEN", 1)
    layout_grafico = get_layout_by_name(prs, "GRAFICO", 2)

    fundos_oficiales = set(df_plot["Fundo"].unique())
    lotes_oficiales = set(df_plot["Etiqueta_Lote"].unique()) if "Etiqueta_Lote" in df_plot.columns else set()

    for var in variedades_sel:
        df_var = df_plot[df_plot["Variedad"] == var].copy()
        if df_var.empty:
            paso_actual += 1 + len(lista_analisis)
            continue
        df_var = df_var.dropna(subset=["Periodo", "Orden_Periodo"]).sort_values("Orden_Periodo")
        if df_var.empty:
            paso_actual += 1 + len(lista_analisis)
            continue

        ultimo_periodo_data = df_var["Periodo"].iloc[-1]
        df_ultimo = df_var[df_var["Periodo"] == ultimo_periodo_data]

        # --- SLIDE RESUMEN TABULAR ---
        if defectos_pct_sel:
            promedios_defectos = df_ultimo[defectos_pct_sel].mean()
            top_defectos = promedios_defectos.sort_values(ascending=False)
            top_defectos = top_defectos[top_defectos > 0]

            if not top_defectos.empty:
                slide_master = prs.slides.add_slide(layout_resumen)
                inyectar_titulo(
                    slide_master,
                    f"VARIEDAD: {str(var).upper()} | RESUMEN ({str(ultimo_periodo_data)})",
                )

                filas = min(len(top_defectos.head(4)) + 1, 5)
                tabla_shape = slide_master.shapes.add_table(
                    filas, 5, Cm(1.0), Cm(7.0), Cm(27.31), Cm(14.11)
                ).table
                tabla_shape.columns[0].width = Cm(5.5)
                tabla_shape.columns[1].width = Cm(2.5)
                tabla_shape.columns[2].width = Cm(5.5)
                tabla_shape.columns[3].width = Cm(6.9)
                tabla_shape.columns[4].width = Cm(6.91)

                encabezados = [
                    "DEFECTO PRINCIPAL",
                    "TOL.",
                    cfg_per["col_prom"],
                    cfg_per["col_inc"],
                    "MAYOR PROM. ACUMULADO",
                ]
                for i, texto in enumerate(encabezados):
                    celda = tabla_shape.cell(0, i)
                    celda.text = texto
                    celda.vertical_anchor = MSO_ANCHOR.MIDDLE
                    p = celda.text_frame.paragraphs[0]
                    p.font.bold = True
                    p.font.size = Pt(20)
                    p.font.color.rgb = RGBColor(255, 255, 255)
                    p.alignment = PP_ALIGN.CENTER
                    celda.fill.solid()
                    celda.fill.fore_color.rgb = RGBColor(32, 56, 100)

                fila_idx = 1
                top1_nombre, top1_prom_sem, top1_tol = "", 0.0, 0.0
                top1_lote_sem, top1_val_sem, top1_lote_hist, top1_val_hist = "", 0.0, "", 0.0

                for defecto, valor_promedio in top_defectos.head(4).items():
                    peor_lote_sem, peor_val_sem, texto_incidencia_sem = _obtener_peor_entidad(
                        df_ultimo, col_agrupacion, defecto
                    )
                    peor_lote_hist, peor_val_hist, texto_acumulado_hist = _obtener_peor_entidad(
                        df_var, col_agrupacion, defecto
                    )

                    if fila_idx == 1:
                        top1_nombre = str(defecto).title()
                        top1_prom_sem = float(valor_promedio)
                        top1_tol = tolerancias_defectos.get(defecto, 0.0)
                        top1_lote_sem, top1_val_sem = peor_lote_sem, peor_val_sem
                        top1_lote_hist, top1_val_hist = peor_lote_hist, peor_val_hist

                    tabla_shape.cell(fila_idx, 0).text = str(defecto).title()
                    tol = tolerancias_defectos.get(defecto, "-")
                    tabla_shape.cell(fila_idx, 1).text = f"{tol}%" if tol != "-" else "-"
                    tabla_shape.cell(fila_idx, 2).text = formatear_valor(valor_promedio, defecto, True)
                    tabla_shape.cell(fila_idx, 3).text = texto_incidencia_sem
                    tabla_shape.cell(fila_idx, 4).text = texto_acumulado_hist

                    for c in range(5):
                        c_cell = tabla_shape.cell(fila_idx, c)
                        c_cell.fill.solid()
                        c_cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                        c_cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
                        c_cell.text_frame.paragraphs[0].font.size = Pt(20)
                        c_cell.fill.fore_color.rgb = (
                            RGBColor(233, 239, 245) if fila_idx % 2 > 0 else RGBColor(210, 222, 239)
                        )
                        if c >= 3:
                            c_cell.text_frame.paragraphs[0].font.bold = True
                    fila_idx += 1

                # Texto ejecutivo lateral
                txbox = slide_master.shapes.add_textbox(Cm(30.0), Cm(7.0), Cm(20.6), Cm(14.11))
                tf = txbox.text_frame
                tf.word_wrap = True
                p = tf.add_paragraph()
                p.text = "RESUMEN DE DATOS:"
                p.font.bold = True
                p.font.size = Pt(28)
                p.font.color.rgb = RGBColor(0, 51, 102)
                p_espacio = tf.add_paragraph()
                p_espacio.text = ""
                p_espacio.font.size = Pt(28)

                str_tol = f"{top1_tol}%" if top1_tol != 0.0 else "N/A"
                str_prom = f"{top1_prom_sem:.2f}%" if top1_prom_sem >= 1.0 else f"{top1_prom_sem * 100:.2f}%"
                str_val_sem = f"{top1_val_sem:.1f}%" if top1_val_sem >= 1.0 else f"{top1_val_sem * 100:.1f}%"
                str_val_hist = f"{top1_val_hist:.1f}%" if top1_val_hist >= 1.0 else f"{top1_val_hist * 100:.1f}%"

                p2 = tf.add_paragraph()
                p2.font.size = Pt(26)
                p2.line_spacing = Pt(35)
                for txt, bold, color in [
                    ("Dentro de los defectos principales, el mayor impacto proviene de ", False, None),
                    (f"{top1_nombre}", True, RGBColor(192, 0, 0)),
                    (" con un ", False, None),
                    (f"{str_prom}", True, None),
                    (" de promedio general (Tolerancia: ", False, None),
                    (f"{str_tol}", True, None),
                    (f"). A nivel de detalle, la mayor incidencia {cfg_per['texto_periodo']} se ubicó en ", False, None),
                    (f"{top1_lote_sem}", True, None),
                    (" (", False, None),
                    (f"{str_val_sem}", True, None),
                    ("). Al evaluar la tendencia histórica, ", False, None),
                    (f"{top1_lote_hist}", True, None),
                    (" registra el promedio acumulado más alto (", False, None),
                    (f"{str_val_hist}", True, None),
                    (").", False, None),
                ]:
                    run = p2.add_run()
                    run.text = txt
                    if bold:
                        run.font.bold = True
                    if color:
                        run.font.color.rgb = color

                diapositivas_creadas += 1

        paso_actual += 1
        _notificar(f"Resumen generado: {var}...")

        # --- GRÁFICOS (Defectos % y Métricas Extra) ---
        for tipo, columna, df_origen, nombre_slide_personalizado in lista_analisis:
            titulo_plot = nombre_slide_personalizado if nombre_slide_personalizado else str(columna).upper()
            paso_actual += 1
            _notificar(f"Generando gráfico: {var} — {titulo_plot}...")

            df_target = df_origen[df_origen["Variedad"] == var].copy()
            if df_target.empty:
                continue

            if df_origen is not df_plot:
                df_target = filtrar_por_lotes_oficiales(df_target, df_plot, var)
                df_target = df_target[df_target["Fundo"].isin(fundos_oficiales)]
                if col_agrupacion == "Etiqueta_Lote":
                    df_target["Etiqueta_Lote"] = df_target["Fundo"] + " - " + df_target["Lote"]
                    df_target = df_target[df_target["Etiqueta_Lote"].isin(lotes_oficiales)]

            if df_target.empty or columna not in df_target.columns:
                continue

            data_agrupada = (
                df_target.groupby([col_agrupacion, "Periodo"], dropna=False)[columna]
                .mean()
                .reset_index()
            )
            orden_map = df_target.groupby("Periodo")["Orden_Periodo"].min().to_dict()
            data_agrupada["Orden_Periodo"] = data_agrupada["Periodo"].map(orden_map)
            data_agrupada = data_agrupada.dropna(
                subset=[col_agrupacion, "Periodo", "Orden_Periodo"]
            ).sort_values("Orden_Periodo")

            if data_agrupada.empty:
                continue

            data_agrupada["Periodo"] = data_agrupada["Periodo"].astype(str)
            periodos_ordenados = data_agrupada["Periodo"].unique().tolist()
            entidades_presentes = data_agrupada[col_agrupacion].dropna().unique().tolist()
            if not entidades_presentes:
                continue

            # Pivot vectorizado (reemplaza búsquedas .loc repetidas)
            pivot_df = (
                data_agrupada.pivot_table(
                    index="Periodo", columns=col_agrupacion, values=columna, aggfunc="mean"
                )
                .reindex(index=periodos_ordenados, columns=entidades_presentes)
            )

            es_porcentaje = (
                (tipo == "DEFECTO")
                or (nombre_slide_personalizado in ["SEMIBLANDO", "ACIDEZ"])
                or ("%" in str(columna))
            )
            max_val = data_agrupada[columna].max()
            es_escala_decimal = bool(pd.notna(max_val) and max_val < 1.0) if es_porcentaje else False
            tol_valor_pct = tolerancias_defectos.get(columna) if tipo == "DEFECTO" else None

            img_bytes = renderizar_grafico_bytes(
                pivot_df=pivot_df,
                periodos_ordenados=periodos_ordenados,
                entidades_presentes=entidades_presentes,
                columna=columna,
                titulo_plot=titulo_plot,
                variedad=var,
                es_porcentaje=es_porcentaje,
                es_escala_decimal=es_escala_decimal,
                tol_valor_pct=tol_valor_pct,
                dpi=dpi,
                freq=freq,
            )

            if img_bytes is None:
                continue

            imagenes_generadas.append({
                "variedad": str(var),
                "titulo": titulo_plot,
                "bytes": img_bytes,
            })

            slide_def = prs.slides.add_slide(layout_grafico)
            inyectar_titulo(slide_def, f"{titulo_plot}\nVARIEDAD: {str(var).upper()}")
            slide_def.shapes.add_picture(
                io.BytesIO(img_bytes), left=Inches(2.3), top=Inches(1.6), width=Inches(16.5)
            )
            diapositivas_creadas += 1

    pptx_stream = io.BytesIO()
    prs.save(pptx_stream)
    pptx_bytes = pptx_stream.getvalue()
    pptx_stream.close()

    if progress_callback:
        progress_callback(1.0, "Reporte completado.")

    return pptx_bytes, diapositivas_creadas, imagenes_generadas