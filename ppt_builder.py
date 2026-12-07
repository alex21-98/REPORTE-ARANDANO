import io
import uuid
import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Inches, Pt

from chart_engine import renderizar_grafico_bytes
from config import (
    CONFIG_PERIODICIDAD,
    DPI_FIJO,
    PRIORIDAD_CATEGORIA,
    obtener_regla_defecto,
)
from data_loader import (
    filtrar_por_lotes_oficiales,
    formatear_valor,
    seleccionar_columna_metrica,
)

COLOR_TEXTO_OSCURO = RGBColor(15, 23, 42)
COLOR_TEXTO_NEUTRO = RGBColor(100, 116, 139)
COLOR_AZUL_CORP = RGBColor(32, 56, 100)
COLOR_ALERTA_ROJO = RGBColor(198, 40, 40)
COLOR_ALERTA_AMBAR = RGBColor(180, 83, 9)
COLOR_CONTROL_VERDE = RGBColor(46, 125, 50)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


def inyectar_secciones_ppt(prs, secciones):
    """Inyecta secciones nativas de PowerPoint (p14:sectionLst) en presentation.xml."""
    secciones_validas = [(nombre, ids) for nombre, ids in secciones if ids]
    if not secciones_validas:
        return

    prs_el = prs.element
    ext_lst = prs_el.find(f"{{{P_NS}}}extLst")
    if ext_lst is None:
        ext_lst = etree.SubElement(prs_el, f"{{{P_NS}}}extLst")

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


def _regla_efectiva(reglas_defectos, defecto):
    if reglas_defectos and defecto in reglas_defectos:
        return reglas_defectos[defecto]
    return obtener_regla_defecto(defecto)


def _texto_tolerancia_corta(regla):
    tipo = regla.get("tipo", "Sin tol.")
    tol = float(regla.get("tolerancia", 0.0))
    if tipo == "Ausencia":
        return "Ausencia"
    if tipo == "Máx. %" and tol > 0:
        return f"{tol:g}%"
    return "-"


def _texto_tolerancia_narrativa(regla):
    tipo = regla.get("tipo", "Sin tol.")
    tol = float(regla.get("tolerancia", 0.0))
    if tipo == "Ausencia":
        return "Ausencia (0%)"
    if tipo == "Máx. %" and tol > 0:
        return f"{tol:g}%"
    return "N/A"


def _color_semaforo_regla(valor_pct, regla, alerta_temprana_pct=80):
    tipo = regla.get("tipo", "Sin tol.")
    tol = float(regla.get("tolerancia", 0.0))
    if tipo == "Ausencia":
        return COLOR_ALERTA_ROJO if valor_pct > 0.0 else COLOR_CONTROL_VERDE
    if tipo == "Máx. %" and tol > 0:
        if valor_pct > tol:
            return COLOR_ALERTA_ROJO
        if valor_pct >= tol * (alerta_temprana_pct / 100.0):
            return COLOR_ALERTA_AMBAR
        return COLOR_CONTROL_VERDE
    return None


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
    df_ultimos_3,
    defectos_pct_sel,
    col_agrupacion,
    reglas_defectos,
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
            regla = _regla_efectiva(reglas_defectos, defecto)
            es_dec = _es_columna_decimal(df_plot, defecto)
            prom_ult = (
                _a_pct_100(df_ultimo[defecto].mean(), es_dec)
                if defecto in df_ultimo.columns and df_ultimo[defecto].notna().any()
                else 0.0
            )
            auditoria.append({
                "Variedad": str(var),
                "Categoría": regla["categoria"],
                "Defecto": str(defecto),
                "Prom. Últ. Periodo": f"{prom_ult:.2f}%",
                "Tolerancia": _texto_tolerancia_corta(regla),
                "Estado": "✅ Graficado",
                "Motivo": "Modo manual (selección directa)",
            })
        return list(defectos_pct_sel), auditoria

    obligatorios = []
    candidatos = []

    for defecto in defectos_pct_sel:
        regla = _regla_efectiva(reglas_defectos, defecto)
        tol_txt = _texto_tolerancia_corta(regla)
        tipo_tol = regla.get("tipo", "Sin tol.")
        tol_num = float(regla.get("tolerancia", 0.0))
        es_critico = bool(regla.get("critico", False)) or (tipo_tol == "Ausencia")

        if defecto not in df_var.columns or not df_var[defecto].notna().any():
            auditoria.append({
                "Variedad": str(var),
                "Categoría": regla["categoria"],
                "Defecto": str(defecto),
                "Prom. Últ. Periodo": "0.00%",
                "Tolerancia": tol_txt,
                "Estado": "⏭️ Omitido",
                "Motivo": "Sin datos registrados",
            })
            continue

        es_dec = _es_columna_decimal(df_plot, defecto)
        max_hist_pct = _a_pct_100(df_var[defecto].max(), es_dec)
        max_3sem_pct = (
            _a_pct_100(df_ultimos_3[defecto].max(), es_dec)
            if df_ultimos_3 is not None and not df_ultimos_3.empty and df_ultimos_3[defecto].notna().any()
            else 0.0
        )
        prom_ult_pct = (
            _a_pct_100(df_ultimo[defecto].mean(), es_dec)
            if df_ultimo[defecto].notna().any()
            else 0.0
        )

        # Siempre evalúa el peor lote real en el último periodo (evita dilución por fundo)
        col_lote_eval = "Etiqueta_Lote" if "Etiqueta_Lote" in df_ultimo.columns else col_agrupacion
        grp_lote = df_ultimo.groupby(col_lote_eval, dropna=True)[defecto].mean()
        max_lote_ult_pct = _a_pct_100(grp_lote.max(), es_dec) if grp_lote.notna().any() else 0.0

        motivo_alerta = None

        # Regla 1: Defectos críticos / Ausencia con memoria de las últimas 3 semanas
        if es_critico:
            if max_lote_ult_pct > 0.0:
                motivo_alerta = "Crítico / Ausencia activo en último periodo"
            elif max_3sem_pct > 0.0:
                motivo_alerta = "Crítico con presencia en últimas 3 semanas (seguimiento)"
        # Regla 2: Tolerancia numérica (Máx. %)
        elif tipo_tol == "Máx. %" and tol_num > 0:
            umbral_prev = tol_num * (alerta_temprana_pct / 100.0)
            if prom_ult_pct > tol_num:
                motivo_alerta = "Supera tolerancia (promedio)"
            elif evaluar_por_lote_tol and max_lote_ult_pct > tol_num:
                motivo_alerta = "Supera tolerancia (lote individual)"
            elif alerta_temprana_pct < 100 and (
                prom_ult_pct >= umbral_prev
                or (evaluar_por_lote_tol and max_lote_ult_pct >= umbral_prev)
            ):
                motivo_alerta = f"Alerta preventiva (≥{alerta_temprana_pct}% tol.)"

        # Descarte de ruido (0% en todo el rango)
        if max_hist_pct <= 0.0:
            auditoria.append({
                "Variedad": str(var),
                "Categoría": regla["categoria"],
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
                "Categoría": regla["categoria"],
                "Defecto": str(defecto),
                "Prom. Últ. Periodo": f"{prom_ult_pct:.2f}%",
                "Tolerancia": tol_txt,
                "Estado": "⏭️ Omitido",
                "Motivo": f"Bajo umbral mínimo (< {umbral_min_pct:.1f}%)",
            })
            continue

        registro = {
            "defecto": defecto,
            "categoria": regla["categoria"],
            "prio_cat": PRIORIDAD_CATEGORIA.get(regla["categoria"], 9),
            "es_critico": es_critico,
            "prom_ult_pct": prom_ult_pct,
            "max_hist_pct": max_hist_pct,
            "tol_txt": tol_txt,
            "motivo": motivo_alerta,
        }
        if motivo_alerta:
            obligatorios.append(registro)
        else:
            candidatos.append(registro)

    # Alertas ordenadas: críticos/inocuidad primero, luego mayor incidencia
    obligatorios.sort(
        key=lambda x: (x["es_critico"], -x["prio_cat"], x["prom_ult_pct"], x["max_hist_pct"]),
        reverse=True,
    )
    candidatos.sort(key=lambda x: (x["prom_ult_pct"], x["max_hist_pct"]), reverse=True)

    # Los críticos NO consumen cupo del Top N estándar
    no_criticos_alertados = sum(1 for x in obligatorios if not x["es_critico"])
    cupos_restantes = max(0, int(top_n) - no_criticos_alertados)
    aprobados_cand = candidatos[:cupos_restantes]
    omitidos_cand = candidatos[cupos_restantes:]

    seleccionados = []
    for item in obligatorios:
        seleccionados.append(item["defecto"])
        auditoria.append({
            "Variedad": str(var),
            "Categoría": item["categoria"],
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
            "Categoría": item["categoria"],
            "Defecto": str(item["defecto"]),
            "Prom. Últ. Periodo": f"{item['prom_ult_pct']:.2f}%",
            "Tolerancia": item["tol_txt"],
            "Estado": "✅ Graficado",
            "Motivo": f"Top {top_n} por incidencia (#{no_criticos_alertados + idx})",
        })

    for item in omitidos_cand:
        auditoria.append({
            "Variedad": str(var),
            "Categoría": item["categoria"],
            "Defecto": str(item["defecto"]),
            "Prom. Últ. Periodo": f"{item['prom_ult_pct']:.2f}%",
            "Tolerancia": item["tol_txt"],
            "Estado": "⏭️ Omitido",
            "Motivo": f"Fuera del Top {top_n} (sin alerta de tolerancia)",
        })

    return seleccionados, auditoria


def _generar_radar_variedad(
    var,
    df_plot,
    df_var,
    periodos_var,
    defectos_pct_sel,
    reglas_defectos,
    alerta_temprana_pct=80,
):
    """
    Radar privado del analista (solo Streamlit, no se imprime en PPTX):
    evalúa SIEMPRE a nivel de Lote en los últimos 3 periodos y compara contra
    el promedio del fundo para detectar anomalías ocultas por dilución.
    """
    if not periodos_var or not defectos_pct_sel or "Etiqueta_Lote" not in df_var.columns:
        return []

    p0 = periodos_var[-1]
    p1 = periodos_var[-2] if len(periodos_var) >= 2 else None
    p2 = periodos_var[-3] if len(periodos_var) >= 3 else None

    df_p0 = df_var[df_var["Periodo"].astype(str) == p0]
    df_p1 = df_var[df_var["Periodo"].astype(str) == p1] if p1 is not None else None
    df_p2 = df_var[df_var["Periodo"].astype(str) == p2] if p2 is not None else None

    lote_a_fundo = (
        df_var[["Etiqueta_Lote", "Fundo"]]
        .drop_duplicates(subset=["Etiqueta_Lote"])
        .set_index("Etiqueta_Lote")["Fundo"]
        .to_dict()
    )

    alertas = []

    for defecto in defectos_pct_sel:
        if defecto not in df_var.columns:
            continue
        regla = _regla_efectiva(reglas_defectos, defecto)
        tipo_tol = regla.get("tipo", "Sin tol.")
        tol_num = float(regla.get("tolerancia", 0.0))
        es_critico = bool(regla.get("critico", False)) or (tipo_tol == "Ausencia")

        if not es_critico and not (tipo_tol == "Máx. %" and tol_num > 0):
            continue

        es_dec = _es_columna_decimal(df_plot, defecto)

        s_p0 = df_p0.groupby("Etiqueta_Lote")[defecto].mean().dropna()
        s_p1 = df_p1.groupby("Etiqueta_Lote")[defecto].mean().dropna() if df_p1 is not None else pd.Series(dtype=float)
        s_p2 = df_p2.groupby("Etiqueta_Lote")[defecto].mean().dropna() if df_p2 is not None else pd.Series(dtype=float)
        fundo_p0 = df_p0.groupby("Fundo")[defecto].mean().dropna()

        lotes_eval = sorted(set(s_p0.index) | set(s_p1.index) | set(s_p2.index))

        for lote in lotes_eval:
            v0 = _a_pct_100(s_p0[lote], es_dec) if lote in s_p0.index else None
            v1 = _a_pct_100(s_p1[lote], es_dec) if lote in s_p1.index else None
            v2 = _a_pct_100(s_p2[lote], es_dec) if lote in s_p2.index else None

            estado = None
            sev_orden = 9

            if es_critico:
                activo_0 = v0 is not None and v0 > 0.0
                previo_1 = v1 is not None and v1 > 0.0
                previo_2 = v2 is not None and v2 > 0.0
                if activo_0 and (previo_1 or previo_2):
                    estado = "🔴 Reincidente (crítico)"
                    sev_orden = 1
                elif activo_0:
                    estado = "🟠 Brote nuevo (crítico)"
                    sev_orden = 2
                elif previo_1 or previo_2:
                    estado = "🟢 Controlado (en observación)"
                    sev_orden = 4
            else:
                umbral_prev = tol_num * (alerta_temprana_pct / 100.0)
                if v0 is not None and v0 > tol_num:
                    if (v1 is not None and v1 > tol_num) or (v2 is not None and v2 > tol_num):
                        estado = "🔴 Reincidente (> tol.)"
                        sev_orden = 1
                    else:
                        estado = "🟠 Supera tolerancia"
                        sev_orden = 2
                elif v0 is not None and alerta_temprana_pct < 100 and v0 >= umbral_prev:
                    estado = "🟡 Alerta preventiva"
                    sev_orden = 3

            if estado is None:
                continue

            fundo = lote_a_fundo.get(lote, "")
            prom_fundo = (
                _a_pct_100(fundo_p0[fundo], es_dec) if fundo in fundo_p0.index else None
            )

            alertas.append({
                "_prio_cat": PRIORIDAD_CATEGORIA.get(regla["categoria"], 9),
                "_sev": sev_orden,
                "_v0_num": v0 if v0 is not None else -1.0,
                "Estado": estado,
                "Categoría": regla["categoria"],
                "Variedad": str(var),
                "Lote": str(lote),
                "Defecto": str(defecto),
                "Tolerancia": _texto_tolerancia_corta(regla),
                f"Actual ({p0})": f"{v0:.2f}%" if v0 is not None else "-",
                "S-1": f"{v1:.2f}%" if v1 is not None else "-",
                "S-2": f"{v2:.2f}%" if v2 is not None else "-",
                "Prom. Fundo": f"{prom_fundo:.2f}%" if prom_fundo is not None else "-",
                "_periodo_actual": p0,
            })

    return alertas


def _obtener_peor_entidad(df_base, col_agrupacion, defecto):
    df_prom = df_base.groupby(col_agrupacion, dropna=True)[defecto].mean().reset_index()
    if df_prom.empty or not df_prom[defecto].notna().any():
        return "N/A", 0.0, "N/A"
    idx_max = df_prom[defecto].idxmax()
    peor_lote = str(df_prom.loc[idx_max, col_agrupacion])
    peor_val = float(df_prom.loc[idx_max, defecto])
    val_fmt = peor_val * 100 if peor_val < 1.0 else peor_val
    return peor_lote, peor_val, f"{peor_lote} ({val_fmt:.1f}%)"


def _contar_entidades_sobre_tolerancia(df_ultimo, col_agrupacion, defecto, regla, es_decimal):
    tipo_tol = regla.get("tipo", "Sin tol.")
    tol = float(regla.get("tolerancia", 0.0))
    if tipo_tol == "Sin tol." or defecto not in df_ultimo.columns:
        return 0, 0
    grp = df_ultimo.groupby(col_agrupacion, dropna=True)[defecto].mean().dropna()
    if grp.empty:
        return 0, 0
    vals_pct = grp * 100.0 if es_decimal else grp
    if tipo_tol == "Ausencia":
        return int((vals_pct > 0.0).sum()), int(len(vals_pct))
    if tipo_tol == "Máx. %" and tol > 0:
        return int((vals_pct > tol).sum()), int(len(vals_pct))
    return 0, 0


def _insertar_tabla_top_lotes_lateral(
    slide,
    df_ultimo,
    df_anterior,
    columna,
    ultimo_periodo,
    periodo_anterior,
    es_decimal,
    regla,
    alerta_temprana_pct=80,
):
    """
    Inserta al costado derecho del gráfico (11.3 cm) una tabla compacta con los
    Top 5 lotes del último periodo (Lote | Actual | Ant.) resaltando en rojo los
    que incumplen tolerancia. Si en el último periodo no hubo incidencia (>0%),
    muestra los lotes que marcaron en el periodo anterior para confirmar el control.
    """
    if "Etiqueta_Lote" not in df_ultimo.columns or columna not in df_ultimo.columns:
        return

    s_act = df_ultimo.groupby("Etiqueta_Lote", dropna=True)[columna].mean().dropna()
    s_ant = (
        df_anterior.groupby("Etiqueta_Lote", dropna=True)[columna].mean().dropna()
        if df_anterior is not None and columna in df_anterior.columns
        else pd.Series(dtype=float)
    )

    s_act_pct = s_act.apply(lambda v: _a_pct_100(v, es_decimal))
    s_ant_pct = s_ant.apply(lambda v: _a_pct_100(v, es_decimal))

    top_act = s_act_pct[s_act_pct > 0.0].sort_values(ascending=False).head(5)

    filas_datos = []
    subtitulo_box = f"TOP 5 LOTES ({ultimo_periodo})"

    if not top_act.empty:
        for lote, v_act in top_act.items():
            v_ant = s_ant_pct[lote] if lote in s_ant_pct.index else None
            filas_datos.append((str(lote), float(v_act), float(v_ant) if v_ant is not None else None))
    else:
        top_prev = s_ant_pct[s_ant_pct > 0.0].sort_values(ascending=False).head(5)
        if not top_prev.empty and periodo_anterior is not None:
            subtitulo_box = f"LOTES EN SEGUIMIENTO ({ultimo_periodo})"
            for lote, v_ant in top_prev.items():
                v_act = s_act_pct[lote] if lote in s_act_pct.index else None
                filas_datos.append((str(lote), float(v_act) if v_act is not None else None, float(v_ant)))
        else:
            subtitulo_box = f"TOP 5 LOTES ({ultimo_periodo})"

    # Título compacto sobre la tabla lateral
    left_box = Cm(38.5)
    ancho_box = Cm(11.3)
    tx_hdr = slide.shapes.add_textbox(left_box, Cm(4.7), ancho_box, Cm(1.0))
    tf_hdr = tx_hdr.text_frame
    tf_hdr.word_wrap = True
    p_hdr = tf_hdr.paragraphs[0]
    p_hdr.text = subtitulo_box
    p_hdr.font.bold = True
    p_hdr.font.size = Pt(15)
    p_hdr.font.color.rgb = COLOR_AZUL_CORP
    p_hdr.alignment = PP_ALIGN.CENTER

    if not filas_datos:
        tx_empty = slide.shapes.add_textbox(left_box, Cm(6.0), ancho_box, Cm(3.0))
        tf_e = tx_empty.text_frame
        tf_e.word_wrap = True
        p_e = tf_e.paragraphs[0]
        p_e.text = f"Sin lotes con incidencia (>0%) en {ultimo_periodo}."
        p_e.font.size = Pt(14)
        p_e.font.color.rgb = COLOR_CONTROL_VERDE
        p_e.font.bold = True
        p_e.alignment = PP_ALIGN.CENTER
        return

    num_filas = len(filas_datos) + 1
    alto_tabla = Cm(min(13.5, 1.7 + len(filas_datos) * 2.1))
    tabla = slide.shapes.add_table(num_filas, 3, left_box, Cm(5.9), ancho_box, alto_tabla).table
    tabla.columns[0].width = Cm(5.9)
    tabla.columns[1].width = Cm(2.7)
    tabla.columns[2].width = Cm(2.7)

    enc_ant = str(periodo_anterior) if periodo_anterior is not None else "ANT."
    for col_i, txt_h in enumerate(["LOTE", "ACTUAL", enc_ant]):
        celda = tabla.cell(0, col_i)
        celda.text = txt_h
        celda.vertical_anchor = MSO_ANCHOR.MIDDLE
        celda.fill.solid()
        celda.fill.fore_color.rgb = COLOR_AZUL_CORP
        p = celda.text_frame.paragraphs[0]
        p.font.bold = True
        p.font.size = Pt(13)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.LEFT if col_i == 0 else PP_ALIGN.CENTER

    for idx_f, (lote_lbl, v_act, v_ant) in enumerate(filas_datos, start=1):
        bg = RGBColor(233, 239, 245) if idx_f % 2 > 0 else RGBColor(210, 222, 239)

        c0 = tabla.cell(idx_f, 0)
        c0.text = lote_lbl
        c0.fill.solid()
        c0.fill.fore_color.rgb = bg
        c0.vertical_anchor = MSO_ANCHOR.MIDDLE
        p0 = c0.text_frame.paragraphs[0]
        p0.alignment = PP_ALIGN.LEFT
        p0.font.size = Pt(13)
        p0.font.bold = True
        p0.font.color.rgb = COLOR_TEXTO_OSCURO

        c1 = tabla.cell(idx_f, 1)
        c1.text = f"{v_act:.1f}%" if v_act is not None else "-"
        c1.fill.solid()
        c1.fill.fore_color.rgb = bg
        c1.vertical_anchor = MSO_ANCHOR.MIDDLE
        p1 = c1.text_frame.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        p1.font.size = Pt(14)
        p1.font.bold = True
        color_act = (
            _color_semaforo_regla(v_act, regla, alerta_temprana_pct)
            if v_act is not None
            else None
        )
        p1.font.color.rgb = color_act if color_act else COLOR_TEXTO_OSCURO

        c2 = tabla.cell(idx_f, 2)
        c2.text = f"{v_ant:.1f}%" if v_ant is not None else "-"
        c2.fill.solid()
        c2.fill.fore_color.rgb = bg
        c2.vertical_anchor = MSO_ANCHOR.MIDDLE
        p2 = c2.text_frame.paragraphs[0]
        p2.alignment = PP_ALIGN.CENTER
        p2.font.size = Pt(13)
        p2.font.color.rgb = COLOR_TEXTO_NEUTRO


def generar_reporte_ppt(
    df_plot,
    dfs_extra,
    variedades_sel,
    defectos_sel,
    col_agrupacion,
    reglas_defectos,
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
    """
    Construye el reporte corporativo v1.4 con:
    - Tolerancias precargadas (Máx. %, Ausencia 0%, Sin tol.) y memoria de 3 semanas para críticos.
    - Lámina dual en modo Por Fundo (gráfico 14.5" + tabla Top 5 Lotes de 11.3 cm a la derecha).
    - Secciones nativas de PowerPoint por variedad.
    - Radar privado del analista (solo para Streamlit).
    Retorna: (pptx_bytes, diapositivas_creadas, imagenes_estructuradas, auditoria_defectos, radar_analista)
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
    defectos_pct_sel = [d for d in defectos_sel if d in columnas_pct]
    extras_analisis = _construir_extras_analisis(defectos_sel, dfs_extra)

    plan_variedades = []
    auditoria_defectos = []
    radar_analista = []
    total_pasos = 1

    for var in variedades_sel:
        df_var = df_plot[df_plot["Variedad"] == var].copy()
        if df_var.empty:
            continue
        if "Etiqueta_Lote" not in df_var.columns:
            df_var["Etiqueta_Lote"] = df_var["Fundo"].astype(str) + " - " + df_var["Lote"].astype(str)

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
        ultimos_3_periodos = periodos_var[-3:]

        df_ultimo = df_var[df_var["Periodo"].astype(str) == ultimo_periodo_data]
        df_anterior = (
            df_var[df_var["Periodo"].astype(str) == periodo_anterior]
            if periodo_anterior is not None
            else None
        )
        df_ultimos_3 = df_var[df_var["Periodo"].astype(str).isin(ultimos_3_periodos)]

        # Radar privado del analista (siempre a nivel de lote)
        radar_var = _generar_radar_variedad(
            var=var,
            df_plot=df_plot,
            df_var=df_var,
            periodos_var=periodos_var,
            defectos_pct_sel=defectos_pct_sel,
            reglas_defectos=reglas_defectos,
            alerta_temprana_pct=alerta_temprana_pct,
        )
        radar_analista.extend(radar_var)

        defectos_aprobados, aud_var = _seleccionar_defectos_variedad(
            var=var,
            df_plot=df_plot,
            df_var=df_var,
            df_ultimo=df_ultimo,
            df_ultimos_3=df_ultimos_3,
            defectos_pct_sel=defectos_pct_sel,
            col_agrupacion=col_agrupacion,
            reglas_defectos=reglas_defectos,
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

    # Ordenar Radar por Categoría (Inocuidad -> Condición -> Plagas -> Calidad) y Severidad
    radar_analista.sort(key=lambda r: (r["_prio_cat"], r["_sev"], -r["_v0_num"]))

    paso_actual = 0

    def _notificar(mensaje):
        if progress_callback:
            progress_callback(min(paso_actual / max(total_pasos, 1), 0.99), mensaje)

    diapositivas_creadas = 0
    imagenes_generadas = []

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

        # --- SLIDE RESUMEN TABULAR ---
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
                tabla_shape.columns[1].width = Cm(2.7)
                tabla_shape.columns[2].width = Cm(5.3)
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
                    celda.fill.fore_color.rgb = COLOR_AZUL_CORP

                fila_idx = 1
                top1_info = {}

                for defecto, valor_promedio in top_items:
                    regla_def = _regla_efectiva(reglas_defectos, defecto)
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
                    color_prom = _color_semaforo_regla(prom_actual_pct, regla_def, alerta_temprana_pct)
                    color_inc = _color_semaforo_regla(peor_val_sem_pct, regla_def, alerta_temprana_pct)

                    if fila_idx == 1:
                        n_exc, n_tot = _contar_entidades_sobre_tolerancia(
                            df_ultimo, col_agrupacion, defecto, regla_def, es_dec
                        )
                        top1_info = {
                            "nombre": str(defecto).title(),
                            "prom_sem": valor_promedio,
                            "regla": regla_def,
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
                    tol_corta = _texto_tolerancia_corta(regla_def)
                    c1.text = tol_corta
                    c1.fill.solid()
                    c1.fill.fore_color.rgb = bg_color
                    c1.vertical_anchor = MSO_ANCHOR.MIDDLE
                    p1 = c1.text_frame.paragraphs[0]
                    p1.alignment = PP_ALIGN.CENTER
                    p1.font.size = Pt(15 if tol_corta == "Ausencia" else 19)
                    p1.font.bold = (tol_corta == "Ausencia")
                    p1.font.color.rgb = COLOR_ALERTA_ROJO if tol_corta == "Ausencia" else COLOR_TEXTO_OSCURO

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

                # Texto ejecutivo lateral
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
                top1_regla = top1_info["regla"]
                top1_val_sem = top1_info["val_sem"]
                top1_val_hist = top1_info["val_hist"]

                str_tol = _texto_tolerancia_narrativa(top1_regla)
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

                tiene_regla_tol = top1_regla.get("tipo") in ("Ausencia", "Máx. %")
                if tiene_regla_tol and top1_info["n_tot"] > 0:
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

        # --- GRÁFICOS (Defectos + Métricas de laboratorio) ---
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

            regla_graf = _regla_efectiva(reglas_defectos, columna) if tipo == "DEFECTO" else None
            tol_valor_pct = None
            if regla_graf is not None:
                if regla_graf.get("tipo") == "Ausencia":
                    tol_valor_pct = 0.0
                elif regla_graf.get("tipo") == "Máx. %" and float(regla_graf.get("tolerancia", 0.0)) > 0:
                    tol_valor_pct = float(regla_graf["tolerancia"])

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

            # Lámina dual (solo modo Por Fundo + defectos %): gráfico 14.5" izquierda + Top 5 Lotes derecha
            usar_vista_dual = (col_agrupacion == "Fundo") and (tipo == "DEFECTO")
            if usar_vista_dual:
                slide_def.shapes.add_picture(
                    io.BytesIO(img_bytes),
                    left=Cm(1.0),
                    top=Inches(1.8),
                    width=Inches(14.5),
                )
                _insertar_tabla_top_lotes_lateral(
                    slide=slide_def,
                    df_ultimo=df_ultimo,
                    df_anterior=df_anterior,
                    columna=columna,
                    ultimo_periodo=ultimo_periodo_data,
                    periodo_anterior=periodo_anterior,
                    es_decimal=_es_columna_decimal(df_plot, columna),
                    regla=regla_graf,
                    alerta_temprana_pct=alerta_temprana_pct,
                )
            else:
                slide_def.shapes.add_picture(
                    io.BytesIO(img_bytes),
                    left=Inches(2.3),
                    top=Inches(1.6),
                    width=Inches(16.5),
                )

            diapositivas_creadas += 1

        if slides_variedad:
            secciones_ppt.append((str(var).upper(), slides_variedad))

    inyectar_secciones_ppt(prs, secciones_ppt)

    pptx_stream = io.BytesIO()
    prs.save(pptx_stream)
    pptx_bytes = pptx_stream.getvalue()
    pptx_stream.close()

    if progress_callback:
        progress_callback(1.0, "Reporte completado.")

    return pptx_bytes, diapositivas_creadas, imagenes_generadas, auditoria_defectos, radar_analista
