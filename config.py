import colorsys
import math

# ==========================================
# PLANTILLA Y RENDIMIENTO
# ==========================================
PLANTILLA_GITHUB = "Green Modern Industry Overview Presentation.pptx"
DPI_FIJO = 130
JPEG_QUALITY = 88

# ==========================================
# ORDEN ESTRICTO DE VARIEDADES
# ==========================================
ORDEN_VARIEDADES = [
    "VENTURA", "EB 9-2", "SEKOYA POP", "ATLAS", "ALBUS",
    "BILOXI", "MADEIRA", "COLOSSUS", "FCM 14-057",
    "FCE 18-015", "FCM 17-132", "FL 19-006 UF", "ANDREA",
]

# ==========================================
# HOJAS DEL EXCEL (5 HOJAS)
# ==========================================
HOJA_DEFECTOS = "BD_MATERIA PRIMA"
HOJA_FIRMEZA  = "FIRMPRO GENERAL"
HOJA_PESO     = "BD_PESO POR FRUTO"
HOJA_BRIX     = "BRIX"
HOJA_ACIDEZ   = "ACIDEZ"

HOJAS_BUSCAR = {
    "defectos": HOJA_DEFECTOS,
    "firmeza":  HOJA_FIRMEZA,
    "peso":     HOJA_PESO,
    "brix":     HOJA_BRIX,
    "acidez":   HOJA_ACIDEZ,
}

# ==========================================
# MÉTRICAS Y EXCLUSIONES
# ==========================================
PALABRAS_CLAVE_METRICAS = [
    "firmeza", "semiblando", "peso por fruto", "peso fruto", "brix", "acidez"
]

UNIDADES_METRICAS = {
    "firmeza":        {"unidad": "",  "decimales": 1},
    "semiblando":     {"unidad": "%", "decimales": 1},
    "peso por fruto": {"unidad": "g", "decimales": 1},
    "peso fruto":     {"unidad": "g", "decimales": 1},
    "brix":           {"unidad": "",  "decimales": 1},
    "acidez":         {"unidad": "%", "decimales": 2},
}

EXCLUIR_PESO = [
    "muestra", "total", "jaba", "caja", "bin", "lote",
    "peso de", "peso-de", "peso m", "peso_m",
    "peso inicial", "peso final", "peso bruto", "peso neto",
]

EXCLUIR_METRICAS = [
    "percentage-acidez-ro2", "porcentaje-acidez", "acidez-ro2"
]

# ==========================================
# MAPEO DE FUNDOS Y COLUMNAS
# ==========================================
MAPA_FUNDOS = {
    "PERU FRESH": "Pacora",
    "PACORA":     "Pacora",
    "JAYANCA":    "Jayanca I",
    "JAYANCA I":  "Jayanca I",
    "JAYANCA VI": "Jayanca I",
    "JAYANCA 6":  "Jayanca I",
    "OLMOS":      "Olmos I",
    "OLMOS I":    "Olmos I",
    "OLMOS 1":    "Olmos I",
    "OLMOS II":   "Olmos II",
    "OLMOS 2":    "Olmos II",
}

MAPEO_COLUMNAS = {
    "Fecha":    ["fecha", "fec", "date"],
    "Mes":      ["mes", "month"],
    "Año":      ["año", "anio", "year"],
    "Semana":   ["semana", "sem", "week", "no sem"],
    "Fundo":    ["fundos", "campo", "fundo"],
    "Lote":     ["lote", "lot", "id lote"],
    "Variedad": ["variedad", "var"],
}

MESES_ES = {
    1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Ago", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic",
}

CONFIG_PERIODICIDAD = {
    "W": {
        "col_prom": "% PROMEDIO (SEMANA)",
        "col_inc": "MAYOR INCIDENCIA SEMANAL",
        "texto_periodo": "de esta semana",
    },
    "D": {
        "col_prom": "% PROMEDIO (DÍA)",
        "col_inc": "MAYOR INCIDENCIA DIARIA",
        "texto_periodo": "de este día",
    },
    "M": {
        "col_prom": "% PROMEDIO (MES)",
        "col_inc": "MAYOR INCIDENCIA MENSUAL",
        "texto_periodo": "de este mes",
    },
    "Y": {
        "col_prom": "% PROMEDIO (AÑO)",
        "col_inc": "MAYOR INCIDENCIA ANUAL",
        "texto_periodo": "de este año",
    },
}

# ==========================================
# PALETA CORPORATIVA (30 CURADOS + GENERADOR INFINITO)
# Exclusión estricta de la franja roja (Hue 335°-25°)
# ==========================================
COLOR_TOLERANCIA = "#C62828"  # Rojo Alerta exclusivo para línea de tolerancia

PALETA_CORPORATIVA_BASE = [
    "#1565C0",  # 1.  Azul Marino Corporativo
    "#2E7D32",  # 2.  Verde Bosque
    "#C77700",  # 3.  Ocre Dorado Oscuro
    "#6A1B9A",  # 4.  Púrpura Profundo
    "#00796B",  # 5.  Teal Corporativo
    "#37474F",  # 6.  Grafito Azulado
    "#283593",  # 7.  Índigo Oscuro
    "#558B2F",  # 8.  Verde Oliva Oscuro
    "#00838F",  # 9.  Cian Petróleo
    "#6D4C1D",  # 10. Bronce Café
    "#4527A0",  # 11. Violeta Profundo
    "#0277BD",  # 12. Azul Acero
    "#827717",  # 13. Oliva Dorado
    "#4A148C",  # 14. Ciruela Oscuro
    "#1B5E20",  # 15. Verde Pino
    "#9A5B13",  # 16. Ámbar Tostado
    "#0D47A1",  # 17. Azul Real Oscuro
    "#004D40",  # 18. Verde Abismo
    "#7B1FA2",  # 19. Amatista
    "#546E7A",  # 20. Gris Acero
    "#33691E",  # 21. Verde Musgo
    "#1E88E5",  # 22. Azul Cielo Corporativo
    "#8E24AA",  # 23. Orquídea Oscuro
    "#5D5C1A",  # 24. Caqui Oscuro
    "#006064",  # 25. Azul Verdoso Profundo
    "#3949AB",  # 26. Azul Cobalto
    "#795524",  # 27. Nogal
    "#512DA8",  # 28. Índigo Violeta
    "#266150",  # 29. Verde Esmeralda Apagado
    "#5B2C6F",  # 30. Berenjena Corporativo
]


def _hex_a_rgb(hex_color):
    h = hex_color.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _distancia_rgb(c1, c2):
    r1, g1, b1 = _hex_a_rgb(c1)
    r2, g2, b2 = _hex_a_rgb(c2)
    return math.sqrt((r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2)


def obtener_paleta_corporativa(cantidad):
    """
    Devuelve una lista de `cantidad` colores hexadecimales corporativos únicos.
    - Hasta 30 series usa la paleta maestra curada de alto contraste.
    - Para 31+ series genera tonos sobrios adicionales mediante ángulo dorado
      fuera de la banda roja (Hue 335°-25°), validando unicidad y distancia
      frente a todos los colores previos y al color exclusivo de tolerancia.
    """
    if cantidad <= len(PALETA_CORPORATIVA_BASE):
        return PALETA_CORPORATIVA_BASE[:cantidad]

    paleta = list(PALETA_CORPORATIVA_BASE)
    usados = set(paleta)

    # Banda segura: Hue en [30°, 325°] -> amplitud 295° (nunca toca rojo/coral/fucsia)
    hue_min, hue_span = 30.0, 295.0
    angulo_dorado = 137.50776405003785
    niveles_luz = [0.27, 0.35, 0.42, 0.22, 0.31, 0.39]
    niveles_sat = [0.58, 0.44, 0.66, 0.50, 0.38, 0.62]

    idx = 0
    dist_min_pares = 24.0
    intentos_sin_exito = 0

    while len(paleta) < cantidad:
        hue_deg = hue_min + ((idx * angulo_dorado) % hue_span)
        lightness = niveles_luz[idx % len(niveles_luz)]
        saturation = niveles_sat[(idx // len(niveles_luz)) % len(niveles_sat)]
        idx += 1

        r_f, g_f, b_f = colorsys.hls_to_rgb(hue_deg / 360.0, lightness, saturation)
        hex_code = f"#{int(round(r_f * 255)):02X}{int(round(g_f * 255)):02X}{int(round(b_f * 255)):02X}"

        if hex_code in usados:
            continue

        # Distancia obligatoria contra el rojo de tolerancia
        if _distancia_rgb(hex_code, COLOR_TOLERANCIA) < 95.0:
            continue

        if all(_distancia_rgb(hex_code, c) >= dist_min_pares for c in paleta):
            paleta.append(hex_code)
            usados.add(hex_code)
            intentos_sin_exito = 0
        else:
            intentos_sin_exito += 1
            if intentos_sin_exito > 120 and dist_min_pares > 8.0:
                dist_min_pares -= 4.0
                intentos_sin_exito = 0
            elif intentos_sin_exito > 300:
                # Garantía de terminación sin repetir jamás un hex
                paleta.append(hex_code)
                usados.add(hex_code)
                intentos_sin_exito = 0

    return paleta