import io
import uuid
import pandas as pd
from lxml import etree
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

COLOR_TEXTO_OSCURO = RGBColor(15, 23, 42)
COLOR_TEXTO_NEUTRO = RGBColor(100, 116, 139)
COLOR_ALERTA_ROJO = RGBColor(198, 40, 40)
COLOR_ALERTA_AMBAR = RGBColor(180, 83, 9)
COLOR_CONTROL_VERDE = RGBColor(46, 125, 50)

# Namespaces y URI oficiales de PowerPoint para secciones nativas
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


def inyectar_secciones_ppt(prs, secciones):
    """
    Inyecta secciones nativas de PowerPoint (p14:sectionLst) en presentation.xml
    agrupando los slide_id de cada bloque sin alterar otras extensiones de la plantilla.
    `secciones`: lista de tuplas (nombre_seccion, [slide_id_1, slide_id_2, ...]).
    """
    secciones_validas = [(nombre, ids) for nombre, ids in secciones if ids]
    if not secciones_validas:
        return

    prs_el = prs.element
    ext_lst = prs_el.find(f"{{{P_NS}}}extLst")
    if ext_lst is None:
        ext_lst = etree.SubElement(prs_el, f"{{{P_NS}}}extLst")

    # Eliminar lista de secciones previa si la plantilla ya traía una
    for ext in list(ext_lst.findall(f"{{{P_NS}}}ext")):
        if ext.get("uri") == SECTION_EXT_URI:
            ext_lst.remove(ext)

    ext_el = etree.SubElement(ext_lst, f"{{{P_NS}}}ext", uri=SECTION_EXT_URI)
    section_lst = etree.SubElement(
        ext_el, f"{{{P14_NS}}}sectionLst", nsmap={"p14": P14_NS}
    )

    for nombre, slide_ids in secciones_validas:
        sec_guid = "{" + str(uuid.uuid4()).upper() + "}"
        sec_el = etree.SubElement(
            section_lst,
            f"{{{P14_NS}}}section",
            name=str(nombre),
            id=sec_guid,
        )
        sld_id_lst = etree.SubElement(sec_el, f"{{{P14_NS}}}sldIdLst")
        for sid in slide_ids:
            etree.SubElement(sld_id_lst, f"{{{P14_NS}}}sldId", id=str(sid))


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
        p.font.color.rgb = COLOR_TEXTO_OSCURO


def _es_columna_decimal(df_ref, columna):
    if df_ref is None or df_ref.empty or columna not in df_ref.columns:
        return False
    max_val = df_ref[columna].max()
    return bool(pd.notna(max_val) and max_val < 1.0)


def _a_pct_100(valor, es_decimal):
    if pd.isna(valor):
        return 0.0
    val = float(valor)
    return val * 100.0 if es_decimal else val


def _color_semaforo(valor_pct, tol, alerta_temprana_pct=80):
    if tol is None or tol <= 0:
        return None
    if valor_pct > tol:
        return COLOR_ALERTA_ROJO
    if valor_pct >= tol * (alerta_temprana_pct / 100.0):
        return COLOR_ALERTA_AMBAR
    return COLOR_CONTROL_VERDE


def _construir_extras_analisis(defectos_sel, dfs_extra):
    extras = []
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
                extras.append((nombre_slide, col_met, src_df, nombre_slide))
    return extras


def _seleccionar_defectos_variedad(
    var,
    df_plot,
    df_var,
    df_ultimo,
    defectos_pct_sel,
    col_agrupacion,
    tolerancias_defectos,
    modo_seleccion="Automático",
    top_n=4,
    umbral_min_pct=0.0,
    alerta_temprana_pct=80,
    evaluar_por_lote_tol=True,
):
    auditoria = []
    if not defectos_pct_sel:
        return [], auditoria

    if modo_seleccion == "Manual":
        for defecto in defectos_pct_sel:
            es_dec = _es_columna_decimal(df_plot, defecto)
            prom_ult = (
                _a_pct_100(df_ultimo[defecto].mean(), es_dec)
                if defecto in df_ultimo.columns and df_ultimo[defecto].notna().any()
                else 0.0
            )
            tol = tolerancias_defectos.get(defecto)
            auditoria.append({
                "Variedad": str(var),
                "Defecto": str(defecto),
                "Prom. Últ. Periodo": f"{prom_ult:.2f}%",
                "Tolerancia": f"{tol:.1f}%" if tol else "-",
                "Estado": "✅ Graficado",
                "Motivo": "Modo manual (selección directa)",
            })
        return list(defectos_pct_sel), auditoria

    obligatorios = []
    candidatos = []

    for defecto in defectos_pct_sel:
        if defecto not in df_var.columns or not df_var[defecto].notna().any():
            auditoria.append({
                "Variedad": str(var),
                "Defecto": str(defecto),
                "Prom. Últ. Periodo": "0.00%",
                "Tolerancia": "-",
                "Estado": "⏭️ Omitido",
                "Motivo": "Sin datos registrados",
            })
            continue

        es_dec = _es_columna_decimal(df_plot, defecto)
        max_hist_pct = _a_pct_100(df_var[defecto].max(), es_dec)
        prom_ult_pct = (
            _a_pct_100(df_ultimo[defecto].mean(), es_dec)
            if df_ultimo[defecto].notna().any()
            else 0.0
        )

        grp_ult = df_ultimo.groupby(col_agrupacion, dropna=True)[defecto].mean()
        max_lote_ult_pct = _a_pct_100(grp_ult.max(), es_dec) if grp_ult.notna().any() else 0.0

        tol = tolerancias_defectos.get(defecto)
        tol_txt = f"{tol:.1f}%" if tol else "-"

        motivo_alerta = None
        if tol is not None and tol > 0:
            umbral_prev = tol * (alerta_temprana_pct / 100.0)
            if prom_ult_pct > tol:
                motivo_alerta = "Supera tolerancia (promedio)"
            elif evaluar_por_lote_tol and max_lote_ult_pct > tol:
                motivo_alerta = "Supera tolerancia (lote/fundo)"
            elif alerta_temprana_pct < 100 and (
                prom_ult_pct >= umbral_prev
                or (evaluar_por_lote_tol and max_lote_ult_pct >= umbral_prev)
            ):
                motivo_alerta = f"Alerta preventiva (≥{alerta_temprana_pct}% tol.)"

        if max_hist_pct <= 0.0:
            auditoria.append({
                "Variedad": str(var),
                "Defecto": str(defecto),
                "Prom. Últ. Periodo": "0.00%",
                "Tolerancia": tol_txt,
                "Estado": "⏭️ Omitido",
                "Motivo": "Sin incidencia (0%)",
            })
            continue

        if motivo_alerta is None and umbral_min_pct > 0 and max_hist_pct < umbral_min_pct:
            auditoria.append({
                "Variedad": str(var),
                "Defecto": str(defecto),
                "Prom. Últ. Periodo": f"{prom_ult_pct:.2f}%",
                "Tolerancia": tol_txt,
                "Estado": "⏭️ Omitido",
                "Motivo": f"Bajo umbral mínimo (< {umbral_min_pct:.1f}%)",
            })
            continue

        registro = {
            "defecto": defecto,
            "prom_ult_pct": prom_ult_pct,
            "max_hist_pct": max_hist_pct,
            "tol_txt": tol_txt,
            "motivo": motivo_alerta,
        }
        if motivo_alerta:
            obligatorios.append(registro)
        else:
            candidatos.append(registro)

    obligatorios.sort(key=lambda x: (x["prom_ult_pct"], x["max_hist_pct"]), reverse=True)
    candidatos.sort(key=lambda x: (x["prom_ult_pct"], x["max_hist_pct"]), reverse=True)

    cupos_restantes = max(0, int(top_n) - len(obligatorios))
    aprobados_cand = candidatos[:cupos_restantes]
    omitidos_cand = candidatos[cupos_restantes:]

    seleccionados = []
    for item in obligatorios:
        seleccionados.append(item["defecto"])
        auditoria.append({
            "Variedad": str(var),
            "Defecto": str(item["defecto"]),
            "Prom. Últ. Periodo": f"{item['prom_ult_pct']:.2f}%",
            "Tolerancia": item["tol_txt"],
            "Estado": "🚨 Graficado (Alerta)",
            "Motivo": item["motivo"],
        })

    for idx, item in enumerate(aprobados_cand, start=1):
        seleccionados.append(item["defecto"])
        auditoria.append({
            "Variedad": str(var),
            "Defecto": str(item["defecto"]),
            "Prom. Últ. Periodo": f"{item['prom_ult_pct']:.2f}%",
            "Tolerancia": item["tol_txt"],
            "Estado": "✅ Graficado",
            "Motivo": f"Top {top_n} por incidencia (#{len(obligatorios) + idx})",
        })

    for item in omitidos_cand:
        auditoria.append({
            "Variedad": str(var),
            "Defecto": str(item["defecto"]),
            "Prom. Últ. Periodo": f"{item['prom_ult_pct']:.2f}%",
            "Tolerancia": item["tol_txt"],
            "Estado": "⏭️ Omitido",
            "Motivo": f"Fuera del Top {top_n} (sin alerta de tolerancia)",
        })

    return seleccionados, auditoria


def _obtener_peor_entidad(df_base, col_agrupacion, defecto):
    df_prom = df_base.groupby(col_agrupacion, dropna=True)[defecto].mean().reset_index()
    if df_prom.empty or not df_prom[defecto].notna().any():
        return "N/A", 0.0, "N/A"
    idx_max = df_prom[defecto].idxmax()
    peor_lote = str(df_prom.loc[idx_max, col_agrupacion])
    peor_val = float(df_prom.loc[idx_max, defecto])
    val_fmt = peor_val * 100 if peor_val < 1.0 else peor_val
    return peor_lote, peor_val, f"{peor_lote} ({val_fmt:.1f}%)"


def _contar_entidades_sobre_tolerancia(df_ultimo, col_agrupacion, defecto, tol, es_decimal):
    if tol is None or tol <= 0 or defecto not in df_ultimo.columns:
        return 0, 0
    grp = df_ultimo.groupby(col_agrupacion, dropna=True)[defecto].mean().dropna()
    if grp.empty:
        return 0, 0
    vals_pct = grp * 100.0 if es_decimal else grp
    return int((vals_pct > tol).sum()), int(len(vals_pct))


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
    modo_seleccion="Automático",
    top_n_defectos=4,
    umbral_min_pct=0.0,
    alerta_temprana_pct=80,
    evaluar_por_lote_tol=True,
    progress_callback=None,
):
    try:
        prs = (
            Presentation(io.BytesIO(plantilla_source))
            if isinstance(plantilla_source, (bytes, bytearray))
            else Presentation(plantilla_source)
        )
    except Exception as e:
        raise RuntimeError(f"Error cargando la plantilla PowerPoint: {e}") from e

    cfg_per = CONFIG_PERIODICIDAD.get(freq, CONFIG_PERIODICIDAD["W"])
    defectos_pct_sel = [d for d in defectos_sel if d in columnas_pct]
    extras_analisis = _construir_extras_analisis(defectos_sel, dfs_extra)

    plan_variedades = []
    auditoria_defectos = []
    total_pasos = 1

    for var in variedades_sel:
        df_var = df_plot[df_plot["Variedad"] == var].copy()
        if df_var.empty:
            continue
        df_var = df_var.dropna(subset=["Periodo", "Orden_Periodo"]).sort_values("Orden_Periodo")
        if df_var.empty:
            continue

        df_periodos = (
            df_var.groupby("Periodo", as_index=False)["Orden_Periodo"]
            .min()
            .sort_values("Orden_Periodo")
        )
        periodos_var = df_periodos["Periodo"].astype(str).tolist()
        ultimo_periodo_data = periodos_var[-1]
        periodo_anterior = periodos_var[-2] if len(periodos_var) >= 2 else None

        df_ultimo = df_var[df_var["Periodo"].astype(str) == ultimo_periodo_data]
        df_anterior = (
            df_var[df_var["Periodo"].astype(str) == periodo_anterior]
            if periodo_anterior is not None
            else None
        )

        defectos_aprobados, aud_var = _seleccionar_defectos_variedad(
            var=var,
            df_plot=df_plot,
            df_var=df_var,
            df_ultimo=df_ultimo,
            defectos_pct_sel=defectos_pct_sel,
            col_agrupacion=col_agrupacion,
            tolerancias_defectos=tolerancias_defectos,
            modo_seleccion=modo_seleccion,
            top_n=top_n_defectos,
            umbral_min_pct=umbral_min_pct,
            alerta_temprana_pct=alerta_temprana_pct,
            evaluar_por_lote_tol=evaluar_por_lote_tol,
        )
        auditoria_defectos.extend(aud_var)

        lista_graficos_var = [
            ("DEFECTO", def_col, df_plot, None) for def_col in defectos_aprobados
        ] + extras_analisis

        plan_variedades.append({
            "var": var,
            "df_var": df_var,
            "df_ultimo": df_ultimo,
            "df_anterior": df_anterior,
            "ultimo_periodo": ultimo_periodo_data,
            "periodo_anterior": periodo_anterior,
            "defectos_aprobados": defectos_aprobados,
            "lista_graficos": lista_graficos_var,
        })
        total_pasos += 1 + len(lista_graficos_var)

    paso_actual = 0

    def _notificar(mensaje):
        if progress_callback:
            progress_callback(min(paso_actual / max(total_pasos, 1), 0.99), mensaje)

    diapositivas_creadas = 0
    imagenes_generadas = []

    # Registrar diapositivas preexistentes en la plantilla (si hubiera)
    secciones_ppt = []
    slides_previos = [s.slide_id for s in prs.slides]
    if slides_previos:
        secciones_ppt.append(("INICIO", slides_previos))

    slide_portada = prs.slides.add_slide(get_layout_by_name(prs, "PORTADA", 0))
    inyectar_titulo(
        slide_portada,
        f"RESUMEN COMPARATIVO - PRINCIPALES DEFECTOS DE MP\nARÁNDANO - {str(titulo_personalizado).upper()}",
    )
    secciones_ppt.append(("PORTADA", [slide_portada.slide_id]))
    diapositivas_creadas += 1
    paso_actual += 1
    _notificar("Portada generada...")

    layout_resumen = get_layout_by_name(prs, "RESUMEN", 1)
    layout_grafico = get_layout_by_name(prs, "GRAFICO", 2)

    fundos_oficiales = set(df_plot["Fundo"].unique())
    lotes_oficiales = set(df_plot["Etiqueta_Lote"].unique()) if "Etiqueta_Lote" in df_plot.columns else set()
    etiqueta_entidad_plural = "lotes" if col_agrupacion == "Etiqueta_Lote" else "fundos"

    for item_var in plan_variedades:
        var = item_var["var"]
        df_var = item_var["df_var"]
        df_ultimo = item_var["df_ultimo"]
        df_anterior = item_var["df_anterior"]
        ultimo_periodo_data = item_var["ultimo_periodo"]
        periodo_anterior = item_var["periodo_anterior"]
        defectos_aprobados = item_var["defectos_aprobados"]
        lista_graficos_var = item_var["lista_graficos"]

        slides_variedad = []

        defectos_para_tabla = (
            defectos_aprobados if modo_seleccion == "Automático" else defectos_pct_sel
        )
        if defectos_para_tabla:
            if modo_seleccion == "Automático":
                top_items = []
                for d_col in defectos_para_tabla:
                    if d_col in df_ultimo.columns:
                        val_m = df_ultimo[d_col].mean()
                        if pd.notna(val_m) and val_m > 0:
                            top_items.append((d_col, float(val_m)))
                top_items = top_items[:4]
            else:
                promedios_defectos = df_ultimo[defectos_para_tabla].mean()
                top_defectos = promedios_defectos.sort_values(ascending=False)
                top_defectos = top_defectos[top_defectos > 0]
                top_items = [(k, float(v)) for k, v in top_defectos.head(4).items()]

            if top_items:
                slide_master = prs.slides.add_slide(layout_resumen)
                slides_variedad.append(slide_master.slide_id)
                inyectar_titulo(
                    slide_master,
                    f"VARIEDAD: {str(var).upper()} | RESUMEN ({str(ultimo_periodo_data)})",
                )

                filas = min(len(top_items) + 1, 5)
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
                    p.font.size = Pt(19)
                    p.font.color.rgb = RGBColor(255, 255, 255)
                    p.alignment = PP_ALIGN.LEFT if i == 0 else PP_ALIGN.CENTER
                    celda.fill.solid()
                    celda.fill.fore_color.rgb = RGBColor(32, 56, 100)

                fila_idx = 1
                top1_info = {}

                for defecto, valor_promedio in top_items:
                    es_dec = _es_columna_decimal(df_plot, defecto)
                    prom_actual_pct = _a_pct_100(valor_promedio, es_dec)

                    delta_pp = None
                    if (
                        df_anterior is not None
                        and defecto in df_anterior.columns
                        and df_anterior[defecto].notna().any()
                    ):
                        prom_ant_pct = _a_pct_100(df_anterior[defecto].mean(), es_dec)
                        delta_pp = prom_actual_pct - prom_ant_pct

                    peor_lote_sem, peor_val_sem, texto_incidencia_sem = _obtener_peor_entidad(
                        df_ultimo, col_agrupacion, defecto
                    )
                    peor_lote_hist, peor_val_hist, texto_acumulado_hist = _obtener_peor_entidad(
                        df_var, col_agrupacion, defecto
                    )

                    peor_val_sem_pct = _a_pct_100(peor_val_sem, es_dec)
                    tol_val = tolerancias_defectos.get(defecto)
                    color_prom = _color_semaforo(prom_actual_pct, tol_val, alerta_temprana_pct)
                    color_inc = _color_semaforo(peor_val_sem_pct, tol_val, alerta_temprana_pct)

                    if fila_idx == 1:
                        n_exc, n_tot = _contar_entidades_sobre_tolerancia(
                            df_ultimo, col_agrupacion, defecto, tol_val, es_dec
                        )
                        top1_info = {
                            "nombre": str(defecto).title(),
                            "prom_sem": valor_promedio,
                            "tol": tol_val if tol_val is not None else 0.0,
                            "lote_sem": peor_lote_sem,
                            "val_sem": peor_val_sem,
                            "lote_hist": peor_lote_hist,
                            "val_hist": peor_val_hist,
                            "delta_pp": delta_pp,
                            "n_exc": n_exc,
                            "n_tot": n_tot,
                        }

                    bg_color = (
                        RGBColor(233, 239, 245) if fila_idx % 2 > 0 else RGBColor(210, 222, 239)
                    )

                    c0 = tabla_shape.cell(fila_idx, 0)
                    c0.text = str(defecto).title()
                    c0.fill.solid()
                    c0.fill.fore_color.rgb = bg_color
                    c0.vertical_anchor = MSO_ANCHOR.MIDDLE
                    p0 = c0.text_frame.paragraphs[0]
                    p0.alignment = PP_ALIGN.LEFT
                    p0.font.size = Pt(19)
                    p0.font.bold = True
                    p0.font.color.rgb = COLOR_TEXTO_OSCURO

                    c1 = tabla_shape.cell(fila_idx, 1)
                    c1.text = f"{tol_val}%" if tol_val is not None else "-"
                    c1.fill.solid()
                    c1.fill.fore_color.rgb = bg_color
                    c1.vertical_anchor = MSO_ANCHOR.MIDDLE
                    p1 = c1.text_frame.paragraphs[0]
                    p1.alignment = PP_ALIGN.CENTER
                    p1.font.size = Pt(19)
                    p1.font.color.rgb = COLOR_TEXTO_OSCURO

                    c2 = tabla_shape.cell(fila_idx, 2)
                    c2.text = ""
                    c2.fill.solid()
                    c2.fill.fore_color.rgb = bg_color
                    c2.vertical_anchor = MSO_ANCHOR.MIDDLE
                    tf2 = c2.text_frame
                    tf2.word_wrap = True

                    p2_main = tf2.paragraphs[0]
                    p2_main.text = formatear_valor(valor_promedio, defecto, True)
                    p2_main.alignment = PP_ALIGN.CENTER
                    p2_main.font.size = Pt(20)
                    p2_main.font.bold = True
                    p2_main.font.color.rgb = color_prom if color_prom else COLOR_TEXTO_OSCURO

                    if delta_pp is not None and periodo_anterior is not None:
                        p2_sub = tf2.add_paragraph()
                        p2_sub.alignment = PP_ALIGN.CENTER
                        p2_sub.font.size = Pt(13)
                        p2_sub.font.bold = True
                        if delta_pp > 0.05:
                            p2_sub.text = f"▲ +{delta_pp:.1f} vs. {periodo_anterior}"
                            p2_sub.font.color.rgb = COLOR_ALERTA_ROJO
                        elif delta_pp < -0.05:
                            p2_sub.text = f"▼ {delta_pp:.1f} vs. {periodo_anterior}"
                            p2_sub.font.color.rgb = COLOR_CONTROL_VERDE
                        else:
                            p2_sub.text = f"= 0.0 vs. {periodo_anterior}"
                            p2_sub.font.color.rgb = COLOR_TEXTO_NEUTRO

                    c3 = tabla_shape.cell(fila_idx, 3)
                    c3.text = texto_incidencia_sem
                    c3.fill.solid()
                    c3.fill.fore_color.rgb = bg_color
                    c3.vertical_anchor = MSO_ANCHOR.MIDDLE
                    p3 = c3.text_frame.paragraphs[0]
                    p3.alignment = PP_ALIGN.CENTER
                    p3.font.size = Pt(18)
                    p3.font.bold = True
                    p3.font.color.rgb = color_inc if color_inc else COLOR_TEXTO_OSCURO

                    c4 = tabla_shape.cell(fila_idx, 4)
                    c4.text = texto_acumulado_hist
                    c4.fill.solid()
                    c4.fill.fore_color.rgb = bg_color
                    c4.vertical_anchor = MSO_ANCHOR.MIDDLE
                    p4 = c4.text_frame.paragraphs[0]
                    p4.alignment = PP_ALIGN.CENTER
                    p4.font.size = Pt(18)
                    p4.font.bold = True
                    p4.font.color.rgb = COLOR_TEXTO_OSCURO

                    fila_idx += 1

                txbox = slide_master.shapes.add_textbox(Cm(30.0), Cm(7.0), Cm(20.6), Cm(14.11))
                tf = txbox.text_frame
                tf.word_wrap = True
                p_tit = tf.paragraphs[0]
                p_tit.text = "RESUMEN DE DATOS:"
                p_tit.font.bold = True
                p_tit.font.size = Pt(26)
                p_tit.font.color.rgb = RGBColor(0, 51, 102)

                p_espacio = tf.add_paragraph()
                p_espacio.text = ""
                p_espacio.font.size = Pt(14)

                top1_prom_sem = top1_info["prom_sem"]
                top1_tol = top1_info["tol"]
                top1_val_sem = top1_info["val_sem"]
                top1_val_hist = top1_info["val_hist"]

                str_tol = f"{top1_tol}%" if top1_tol != 0.0 else "N/A"
                str_prom = f"{top1_prom_sem:.2f}%" if top1_prom_sem >= 1.0 else f"{top1_prom_sem * 100:.2f}%"
                str_val_sem = f"{top1_val_sem:.1f}%" if top1_val_sem >= 1.0 else f"{top1_val_sem * 100:.1f}%"
                str_val_hist = f"{top1_val_hist:.1f}%" if top1_val_hist >= 1.0 else f"{top1_val_hist * 100:.1f}%"

                p_body = tf.add_paragraph()
                p_body.font.size = Pt(23)
                p_body.line_spacing = Pt(31)
                for txt, bold, color in [
                    ("Dentro de los defectos principales, el mayor impacto proviene de ", False, None),
                    (f"{top1_info['nombre']}", True, COLOR_ALERTA_ROJO),
                    (" con un ", False, None),
                    (f"{str_prom}", True, None),
                    (" de promedio general (Tolerancia: ", False, None),
                    (f"{str_tol}", True, None),
                    (f"). A nivel de detalle, la mayor incidencia {cfg_per['texto_periodo']} se ubicó en ", False, None),
                    (f"{top1_info['lote_sem']}", True, None),
                    (" (", False, None),
                    (f"{str_val_sem}", True, None),
                    ("). Al evaluar la tendencia histórica, ", False, None),
                    (f"{top1_info['lote_hist']}", True, None),
                    (" registra el promedio acumulado más alto (", False, None),
                    (f"{str_val_hist}", True, None),
                    (").", False, None),
                ]:
                    run = p_body.add_run()
                    run.text = txt
                    if bold:
                        run.font.bold = True
                    if color:
                        run.font.color.rgb = color

                segmentos_extra = []
                d_pp = top1_info["delta_pp"]
                if d_pp is not None and periodo_anterior is not None:
                    if d_pp > 0.05:
                        segmentos_extra.extend([
                            (f"Respecto a {periodo_anterior}, subió ", False, None),
                            (f"+{d_pp:.1f} pp", True, COLOR_ALERTA_ROJO),
                        ])
                    elif d_pp < -0.05:
                        segmentos_extra.extend([
                            (f"Respecto a {periodo_anterior}, bajó ", False, None),
                            (f"{d_pp:.1f} pp", True, COLOR_CONTROL_VERDE),
                        ])
                    else:
                        segmentos_extra.append(
                            (f"Respecto a {periodo_anterior}, se mantuvo estable", False, None)
                        )

                if top1_tol > 0 and top1_info["n_tot"] > 0:
                    prefijo = ", registrando " if segmentos_extra else "En el periodo actual se registran "
                    if top1_info["n_exc"] > 0:
                        segmentos_extra.extend([
                            (prefijo, False, None),
                            (
                                f"{top1_info['n_exc']} de {top1_info['n_tot']} {etiqueta_entidad_plural}",
                                True,
                                COLOR_ALERTA_ROJO,
                            ),
                            (" por encima de la tolerancia.", False, None),
                        ])
                    else:
                        segmentos_extra.extend([
                            (prefijo, False, None),
                            (
                                f"todos los {etiqueta_entidad_plural} ({top1_info['n_tot']}) dentro de tolerancia.",
                                True,
                                COLOR_CONTROL_VERDE,
                            ),
                        ])
                elif segmentos_extra:
                    segmentos_extra.append((".", False, None))

                if segmentos_extra:
                    p_sep = tf.add_paragraph()
                    p_sep.text = ""
                    p_sep.font.size = Pt(10)

                    p_extra = tf.add_paragraph()
                    p_extra.font.size = Pt(21)
                    p_extra.line_spacing = Pt(28)
                    for txt, bold, color in segmentos_extra:
                        run = p_extra.add_run()
                        run.text = txt
                        if bold:
                            run.font.bold = True
                        if color:
                            run.font.color.rgb = color

                diapositivas_creadas += 1

        paso_actual += 1
        _notificar(f"Resumen generado: {var}...")

        for tipo, columna, df_origen, nombre_slide_personalizado in lista_graficos_var:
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
            slides_variedad.append(slide_def.slide_id)
            inyectar_titulo(slide_def, f"{titulo_plot}\nVARIEDAD: {str(var).upper()}")
            slide_def.shapes.add_picture(
                io.BytesIO(img_bytes), left=Inches(2.3), top=Inches(1.6), width=Inches(16.5)
            )
            diapositivas_creadas += 1

        if slides_variedad:
            secciones_ppt.append((str(var).upper(), slides_variedad))

    # Inyectar secciones nativas en el XML antes de guardar
    inyectar_secciones_ppt(prs, secciones_ppt)

    pptx_stream = io.BytesIO()
    prs.save(pptx_stream)
    pptx_bytes = pptx_stream.getvalue()
    pptx_stream.close()

    if progress_callback:
        progress_callback(1.0, "Reporte completado.")

    return pptx_bytes, diapositivas_creadas, imagenes_generadas, auditoria_defectos
