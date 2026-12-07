import io
import math

import matplotlib
matplotlib.use("Agg")

from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd

from config import COLOR_TOLERANCIA, DPI_FIJO, JPEG_QUALITY, obtener_paleta_corporativa
from data_loader import cfg_metrica


def calcular_ylim(valores, tol_plot=None, es_porcentaje=False, num_series=1):
    """
    Calcula límites compactos y proporcionales del eje Y.
    `tol_plot` entra ya en la misma escala graficada para evitar recortes de la
    línea de tolerancia.
    """
    vals = [float(v) for v in valores if pd.notna(v)]
    if tol_plot is not None and pd.notna(tol_plot) and float(tol_plot) > 0:
        vals.append(float(tol_plot))
    vals = [v for v in vals if not math.isnan(v)]

    if not vals:
        return 0.0, 1.0

    d_min, d_max = min(vals), max(vals)
    rango = d_max - d_min
    factor_margen = min(0.15, max(0.05, num_series * 0.01))

    if rango == 0:
        margen = max(abs(d_max) * factor_margen, 1.0)
        return (0.0 if es_porcentaje else max(0.0, d_min - margen)), d_max + margen

    if es_porcentaje:
        y_min = 0.0
        y_max = d_max + max(rango * factor_margen, 0.5)
    else:
        y_min = max(0.0, d_min - (rango * factor_margen))
        y_max = d_max + (rango * factor_margen)

    return y_min, y_max


def configurar_eje_y_sutil(ax, es_porcentaje):
    ax.get_yaxis().set_visible(True)
    ax.yaxis.set_major_locator(mtick.MaxNLocator(nbins=5, prune="lower"))
    ax.tick_params(axis="y", labelsize=10, colors="#9E9E9E", length=0, pad=5)

    if es_porcentaje:
        ax.yaxis.set_major_formatter(mtick.PercentFormatter(xmax=100, decimals=1))

    ax.spines["left"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["top"].set_visible(False)
    ax.spines["bottom"].set_color("#CFD8DC")
    ax.spines["bottom"].set_linewidth(1.5)
    ax.grid(axis="y", color="#F0F4F8", linewidth=1.2, alpha=1.0, zorder=0)


def _medir_congestion_vertical(valores_por_periodo, rango_y):
    """
    Calcula el máximo agrupamiento de puntos que coinciden dentro de una misma
    franja vertical del 18% del eje Y en una misma semana/periodo.
    """
    if rango_y <= 0:
        return max((len(v) for v in valores_por_periodo.values()), default=1)

    ventana = rango_y * 0.18
    max_cluster = 1
    for vals in valores_por_periodo.values():
        if len(vals) <= 1:
            continue
        ordenados = sorted(vals)
        izquierda = 0
        for derecha in range(len(ordenados)):
            while ordenados[derecha] - ordenados[izquierda] > ventana:
                izquierda += 1
            cluster = derecha - izquierda + 1
            if cluster > max_cluster:
                max_cluster = cluster
    return max_cluster


def calcular_tamano_fuente(
    num_periodos,
    num_entidades,
    max_concurrencia,
    max_cluster_vertical,
    max_len_texto,
    ancho_ejes_in=17.2,
):
    """
    Calcula el tamaño óptimo de fuente de etiquetas (8.5–14.5 pt) combinando 5 criterios:
    1. Cantidad de periodos / semanas.
    2. Cantidad total de lotes / entidades.
    3. Máxima concurrencia real de lotes en un mismo periodo.
    4. Congestión vertical local (clustering en la misma franja de Y).
    5. Ancho en caracteres de la etiqueta (evita choques entre semanas vecinas).
    """
    # Criterio 1: base por cantidad de periodos
    if num_periodos <= 6:
        fs_base = 14.5
    elif num_periodos <= 10:
        fs_base = 13.2
    elif num_periodos <= 14:
        fs_base = 11.8
    elif num_periodos <= 18:
        fs_base = 10.5
    else:
        fs_base = max(8.8, 10.5 - (num_periodos - 18) * 0.25)

    # Criterios 2 y 3: densidad efectiva ponderada (concurrencia real + total lotes)
    densidad_series = 0.35 * num_entidades + 0.65 * max_concurrencia
    pen_series = max(0.0, (densidad_series - 4.0) * 0.28)
    pen_series = min(pen_series, 3.2)

    # Criterio 4: congestión vertical local
    pen_cluster = max(0.0, (max_cluster_vertical - 3) * 0.42)
    pen_cluster = min(pen_cluster, 2.2)

    fs = fs_base - pen_series - pen_cluster

    # Criterio 5: límite geométrico horizontal según ancho real de texto y columna
    ancho_col_in = ancho_ejes_in / max(num_periodos, 1)
    factor_ancho_char = (max_len_texto * 0.60 + 1.15) / 72.0
    if factor_ancho_char > 0:
        # La etiqueta ocupa como máximo 86% del ancho de su periodo para no tocar vecinos
        fs_max_horizontal = (ancho_col_in * 0.86) / factor_ancho_char
        fs = min(fs, fs_max_horizontal)

    return round(max(8.5, min(14.5, fs)), 1)


def _separar_1d(y_vals, min_sep, piso):
    """
    Resuelve solapamientos verticales en O(n) por pasada manteniendo el orden
    natural de los datos y el piso mínimo del eje Y.
    """
    n = len(y_vals)
    if n == 0:
        return []
    pos = list(y_vals)
    pos[0] = max(pos[0], piso)
    if n == 1:
        return pos

    for _ in range(35):
        hubo_ajuste = False
        for k in range(1, n):
            gap = pos[k] - pos[k - 1]
            if gap < min_sep:
                delta = min_sep - gap
                pos[k - 1] -= delta * 0.45
                pos[k] += delta * 0.55
                hubo_ajuste = True

        if pos[0] < piso:
            pos[0] = piso
            for k in range(1, n):
                if pos[k] < pos[k - 1] + min_sep:
                    pos[k] = pos[k - 1] + min_sep
                else:
                    break

        if not hubo_ajuste:
            break

    # Barrido final de garantía estricta sin solapamiento
    pos[0] = max(pos[0], piso)
    for k in range(1, n):
        if pos[k] < pos[k - 1] + min_sep:
            pos[k] = pos[k - 1] + min_sep

    return pos


def _resolver_posiciones_etiquetas(
    puntos_por_periodo,
    y_min,
    y_max,
    fs_label,
    max_len_texto,
    num_periodos,
    ancho_ejes_in,
    altura_ejes_in,
):
    """
    Motor determinista de posicionamiento vertical anclado al eje X de cada periodo:
    - Mantiene cada etiqueta exactamente alineada sobre su semana (dx = 0).
    - Separa verticalmente todas las etiquetas que se toquen en < 5 ms.
    - Solo en congestión vertical extrema (>78% de altura útil) y si existe
      holgura horizontal verificada, aplica micro-escalonado alterno <= ±12%
      de la distancia entre semanas (imposible invadir semanas contiguas).
    """
    rango_y = max(y_max - y_min, 1e-6)
    altura_etq_in = (fs_label * 1.48) / 72.0
    min_sep_y = (altura_etq_in / max(altura_ejes_in, 1.0)) * rango_y * 1.12
    piso_y = y_min + 0.38 * min_sep_y

    ancho_col_in = ancho_ejes_in / max(num_periodos, 1)
    ancho_etq_in = (max_len_texto * 0.58 + 1.10) * (fs_label / 72.0)
    ratio_ancho = ancho_etq_in / max(ancho_col_in, 0.01)

    # Desfase horizontal seguro: máximo ±12% de distancia entre semanas
    max_dx_seguro = min(0.12, max(0.0, (0.86 - ratio_ancho) / 2.0))
    puede_micro_escalonar = (2.0 * max_dx_seguro) >= (ratio_ancho * 1.05) and max_dx_seguro >= 0.04

    ubicaciones = []
    max_y_requerido = y_max

    for x_idx, items in puntos_por_periodo.items():
        if not items:
            continue

        # Ordenar por valor real ascendente (desempate determinista por índice de serie)
        ordenados = sorted(items, key=lambda it: (it["y"], it["ent_idx"]))
        y_iniciales = [it["y"] for it in ordenados]
        y_resueltas = _separar_1d(y_iniciales, min_sep_y, piso_y)

        # Evaluar si hay congestión extrema en este periodo
        altura_pila = (y_resueltas[-1] - y_resueltas[0]) if len(y_resueltas) > 1 else 0.0
        if (
            len(ordenados) >= 6
            and (altura_pila > 0.78 * rango_y or y_resueltas[-1] > y_max)
            and puede_micro_escalonar
        ):
            pares = ordenados[0::2]
            impares = ordenados[1::2]
            y_pares = _separar_1d([it["y"] for it in pares], min_sep_y, piso_y)
            y_impares = _separar_1d([it["y"] for it in impares], min_sep_y, piso_y)

            for it, y_pos in zip(pares, y_pares):
                ubicaciones.append({**it, "x_idx": x_idx, "x_txt": x_idx - max_dx_seguro, "y_txt": y_pos})
                max_y_requerido = max(max_y_requerido, y_pos + 0.65 * min_sep_y)
            for it, y_pos in zip(impares, y_impares):
                ubicaciones.append({**it, "x_idx": x_idx, "x_txt": x_idx + max_dx_seguro, "y_txt": y_pos})
                max_y_requerido = max(max_y_requerido, y_pos + 0.65 * min_sep_y)
        else:
            for it, y_pos in zip(ordenados, y_resueltas):
                ubicaciones.append({**it, "x_idx": x_idx, "x_txt": float(x_idx), "y_txt": y_pos})
                max_y_requerido = max(max_y_requerido, y_pos + 0.65 * min_sep_y)

    return ubicaciones, max_y_requerido


def renderizar_grafico_bytes(
    pivot_df,
    periodos_ordenados,
    entidades_presentes,
    columna,
    titulo_plot,
    variedad,
    es_porcentaje,
    es_escala_decimal,
    tol_valor_pct=None,
    dpi=DPI_FIJO,
    freq="W",
):
    """
    Genera el gráfico corporativo en memoria usando la API orientada a objetos
    de Matplotlib (sin estado global pyplot) y retorna bytes JPEG listos para
    insertar en PPTX y vista previa.
    """
    num_periodos = len(periodos_ordenados)
    num_entidades = len(entidades_presentes)
    paleta = obtener_paleta_corporativa(num_entidades)

    # Preparar matriz graficable vectorizada
    plot_matrix = pivot_df.to_numpy(dtype=float, copy=True)
    if es_escala_decimal:
        plot_matrix = plot_matrix * 100.0

    valores_validos = plot_matrix[~np.isnan(plot_matrix)].tolist()
    if not valores_validos:
        return None

    # Disposición dinámica de leyenda (máximo 5 columnas, hasta 6 filas si hay 30 lotes)
    total_elementos = num_entidades + (1 if tol_valor_pct is not None else 0)
    if total_elementos <= 15:
        ncol_dinamico = min(total_elementos, 5)
        fs_leyenda = 13
    elif total_elementos <= 24:
        ncol_dinamico = 6
        fs_leyenda = 11.5
    else:
        ncol_dinamico = 7
        fs_leyenda = 10

    filas_leyenda = math.ceil(total_elementos / max(ncol_dinamico, 1))
    top_dinamico = max(0.70, 0.90 - (filas_leyenda - 1) * 0.036)
    bottom_margin = 0.16 if (num_periodos > 10 or (freq == "D" and num_periodos > 7)) else 0.14
    left_margin, right_margin = 0.07, 0.94

    fig_w, fig_h = 20.0, 10.0
    ancho_ejes_in = fig_w * (right_margin - left_margin)
    altura_ejes_in = fig_h * (top_dinamico - bottom_margin)

    # Límites iniciales de Y (incluyendo la tolerancia en escala consistente)
    y_min_plot, y_max_plot = calcular_ylim(
        valores_validos,
        tol_plot=tol_valor_pct,
        es_porcentaje=es_porcentaje,
        num_series=num_entidades,
    )

    # Preparar puntos y estadísticas para tamaño de fuente (5 criterios)
    cfg = cfg_metrica(columna) if not es_porcentaje else None
    puntos_por_periodo = {p_idx: [] for p_idx in range(num_periodos)}
    valores_por_periodo = {p_idx: [] for p_idx in range(num_periodos)}
    max_len_texto = 4

    for ent_idx, entidad in enumerate(entidades_presentes):
        color_asignado = paleta[ent_idx]
        serie_vals = plot_matrix[:, ent_idx]
        for p_idx, v_plot in enumerate(serie_vals):
            if math.isnan(v_plot):
                continue
            if es_porcentaje:
                txt = f"{v_plot:.1f}%"
            else:
                txt = f"{v_plot:.{cfg['decimales']}f} {cfg['unidad']}".strip()

            if len(txt) > max_len_texto:
                max_len_texto = len(txt)

            valores_por_periodo[p_idx].append(v_plot)
            puntos_por_periodo[p_idx].append({
                "ent_idx": ent_idx,
                "y": v_plot,
                "txt": txt,
                "color": color_asignado,
            })

    max_concurrencia = max((len(v) for v in valores_por_periodo.values()), default=1)
    max_cluster = _medir_congestion_vertical(valores_por_periodo, y_max_plot - y_min_plot)

    fs_label = calcular_tamano_fuente(
        num_periodos=num_periodos,
        num_entidades=num_entidades,
        max_concurrencia=max_concurrencia,
        max_cluster_vertical=max_cluster,
        max_len_texto=max_len_texto,
        ancho_ejes_in=ancho_ejes_in,
    )

    # Pasada 1 de posicionamiento vertical anclado en X
    ubicaciones, max_y_req = _resolver_posiciones_etiquetas(
        puntos_por_periodo=puntos_por_periodo,
        y_min=y_min_plot,
        y_max=y_max_plot,
        fs_label=fs_label,
        max_len_texto=max_len_texto,
        num_periodos=num_periodos,
        ancho_ejes_in=ancho_ejes_in,
        altura_ejes_in=altura_ejes_in,
    )

    # Expansión automática controlada del techo si una pila vertical necesita aire
    if max_y_req > y_max_plot:
        y_max_plot = min(max_y_req * 1.03, y_max_plot * 1.65)
        ubicaciones, _ = _resolver_posiciones_etiquetas(
            puntos_por_periodo=puntos_por_periodo,
            y_min=y_min_plot,
            y_max=y_max_plot,
            fs_label=fs_label,
            max_len_texto=max_len_texto,
            num_periodos=num_periodos,
            ancho_ejes_in=ancho_ejes_in,
            altura_ejes_in=altura_ejes_in,
        )

    # Renderizado OO rápido sin fugas de memoria
    fig = Figure(figsize=(fig_w, fig_h), dpi=dpi, facecolor="#FFFFFF")
    canvas = FigureCanvasAgg(fig)
    ax = fig.add_subplot(111)
    ax.set_facecolor("#FFFFFF")
    fig.subplots_adjust(
        top=top_dinamico, bottom=bottom_margin, left=left_margin, right=right_margin
    )

    fig.suptitle(
        f"{titulo_plot} | VARIEDAD: {str(variedad).upper()}",
        fontsize=21,
        fontweight="bold",
        color="#1A237E",
        y=0.98,
        va="top",
    )

    x_positions = np.arange(num_periodos, dtype=float)

    for ent_idx, entidad in enumerate(entidades_presentes):
        ax.plot(
            x_positions,
            plot_matrix[:, ent_idx],
            label=entidad,
            linewidth=2.8,
            color=paleta[ent_idx],
            alpha=0.88,
            marker="o",
            markersize=4.5,
            zorder=5,
        )

    # Línea de tolerancia exclusiva en Rojo Alerta
    if tol_valor_pct is not None:
        ax.axhline(
            y=tol_valor_pct,
            color=COLOR_TOLERANCIA,
            linestyle="--",
            linewidth=2.8,
            alpha=0.92,
            label=f"Tolerancia ({tol_valor_pct}%)",
            zorder=4,
        )

    # Dibujo de etiquetas sin cruces ni desplazamiento entre semanas
    rango_y_final = max(y_max_plot - y_min_plot, 1e-6)
    for u in ubicaciones:
        desplaz_y = abs(u["y_txt"] - u["y"]) / rango_y_final
        desplaz_x = abs(u["x_txt"] - u["x_idx"])
        necesita_guia = (desplaz_y > 0.025) or (desplaz_x > 0.01)

        arrow_cfg = (
            dict(arrowstyle="-", color=u["color"], lw=1.1, alpha=0.68, shrinkA=2, shrinkB=2)
            if necesita_guia
            else None
        )

        ax.annotate(
            u["txt"],
            xy=(u["x_idx"], u["y"]),
            xytext=(u["x_txt"], u["y_txt"]),
            fontsize=fs_label,
            fontweight="bold",
            color="white",
            ha="center",
            va="center",
            zorder=10,
            bbox=dict(
                facecolor=u["color"],
                alpha=0.94,
                edgecolor="#FFFFFF",
                linewidth=0.6,
                boxstyle="round,pad=0.22",
            ),
            arrowprops=arrow_cfg,
        )

    ax.set_ylim(y_min_plot, y_max_plot)
    ax.set_xlim(-0.48, max(num_periodos - 0.52, 0.48))
    configurar_eje_y_sutil(ax, es_porcentaje=es_porcentaje)

    ax.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, 1.02),
        ncol=ncol_dinamico,
        frameon=False,
        fontsize=fs_leyenda,
        borderaxespad=0.1,
        columnspacing=1.2,
        handlelength=1.8,
    )

    ax.set_xticks(x_positions)
    if num_periodos > 10 or (freq == "D" and num_periodos > 7):
        rotacion, ha_align, fs_xticks = 45, "right", 14
    else:
        rotacion, ha_align, fs_xticks = 0, "center", 16

    ax.set_xticklabels(periodos_ordenados, rotation=rotacion, ha=ha_align, fontsize=fs_xticks)
    ax.tick_params(axis="x", pad=5)

    image_stream = io.BytesIO()
    try:
        canvas.print_figure(
            image_stream,
            format="jpeg",
            dpi=dpi,
            facecolor="#FFFFFF",
            pil_kwargs={"quality": JPEG_QUALITY},
        )
        return image_stream.getvalue()
    finally:
        fig.clear()
        image_stream.close()