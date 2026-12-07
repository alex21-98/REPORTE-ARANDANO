import colorsys
import math
import re
import unicodedata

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
# CATÁLOGO DE DEFECTOS Y TOLERANCIAS PRECARGADAS (EDITABLES)
# ==========================================
PRIORIDAD_CATEGORIA = {
    "Inocuidad": 1,
    "Condición": 2,
    "Plagas":    3,
    "Calidad":   4,
    "Otros":     5,
}

CATALOGO_DEFECTOS_ARANDANO = [
    # --- INOCUIDAD ---
    {
        "categoria": "Inocuidad",
        "keywords": ["hongo", "moho", "botrytis"],
        "tipo": "Ausencia",
        "tolerancia": 0.0,
        "critico": True,
    },
    {
        "categoria": "Inocuidad",
        "keywords": ["material extrano", "materia extrana", "cuerpo extrano", "extrano"],
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    },
    {
        "categoria": "Inocuidad",
        "keywords": ["excreta", "heces", "guano"],
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    },
    # --- CONDICIÓN ---
    {
        "categoria": "Condición",
        "keywords": ["pudricion", "podrid"],
        "tipo": "Ausencia",
        "tolerancia": 0.0,
        "critico": True,
    },
    {
        "categoria": "Condición",
        "keywords": ["exudacion", "jugo", "mojad"],
        "tipo": "Máx. %",
        "tolerancia": 1.0,
        "critico": False,
    },
    {
        "categoria": "Condición",
        "keywords": ["partid", "rajad", "grieta"],
        "tipo": "Máx. %",
        "tolerancia": 1.0,
        "critico": False,
    },
    {
        "categoria": "Condición",
        "keywords": ["deshidratad", "arrugad"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    {
        "categoria": "Condición",
        "keywords": ["sobremadur"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    {
        "categoria": "Condición",
        "keywords": ["machucon", "machucad"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    {
        "categoria": "Condición",
        "keywords": ["piel abierta", "desgarro", "rasgad"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    {
        "categoria": "Condición",
        "keywords": ["blando", "blanda", "blandos", "blandas"],
        "excluir_si": ["semiblando"],
        "tipo": "Máx. %",
        "tolerancia": 3.0,
        "critico": False,
    },
    # --- DAÑO POR PLAGAS ---
    {
        "categoria": "Plagas",
        "keywords": ["picad", "picadura"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    {
        "categoria": "Plagas",
        "keywords": ["thrip", "trip"],
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    },
    {
        "categoria": "Plagas",
        "keywords": ["queresa", "escama"],
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    },
    # --- CALIDAD ---
    {
        "categoria": "Calidad",
        "keywords": ["telarana", "arana"],
        "tipo": "Ausencia",
        "tolerancia": 0.0,
        "critico": True,
    },
    {
        "categoria": "Calidad",
        "keywords": ["fuera de calibre", "bajo calibre", "calibre menor", "calibre"],
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["inmadur", "rojiz", "fruta roja", "fruto rojo"],
        "tipo": "Máx. %",
        "tolerancia": 7.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["cicatriz", "cicatrices", "russet", "rozamiento", "roce"],
        "tipo": "Máx. %",
        "tolerancia": 5.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["deforme", "deformac"],
        "tipo": "Máx. %",
        "tolerancia": 5.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["restos florales", "resto floral", "floral"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["pruina", "bloom", "sin cera"],
        "tipo": "Máx. %",
        "tolerancia": 5.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["pedunculo", "pedicelo"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["mecanico", "mecanica", "golpe"],
        "tipo": "Máx. %",
        "tolerancia": 5.0,
        "critico": False,
    },
    {
        "categoria": "Calidad",
        "keywords": ["tierra", "polvo"],
        "tipo": "Máx. %",
        "tolerancia": 2.0,
        "critico": False,
    },
    # --- OTROS ---
    {
        "categoria": "Otros",
        "keywords": ["polen"],
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    },
    {
        "categoria": "Otros",
        "keywords": ["halo rosa", "halo"],
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    },
]


def _limpiar_clave_texto(texto):
    s = "".join(
        c for c in unicodedata.normalize("NFKD", str(texto)) if not unicodedata.combining(c)
    )
    return re.sub(r"\s+", " ", s.replace("\xa0", " ")).strip().lower()


def obtener_regla_defecto(nombre_columna):
    """Devuelve la configuración precargada para una columna de defecto del Excel."""
    norm = _limpiar_clave_texto(nombre_columna)
    for item in CATALOGO_DEFECTOS_ARANDANO:
        excluir = item.get("excluir_si", [])
        if any(ex in norm for ex in excluir):
            continue
        if any(kw in norm for kw in item["keywords"]):
            return {
                "categoria": item["categoria"],
                "tipo": item["tipo"],
                "tolerancia": float(item["tolerancia"]),
                "critico": bool(item["critico"]),
            }
    return {
        "categoria": "Otros",
        "tipo": "Sin tol.",
        "tolerancia": 0.0,
        "critico": False,
    }


# ==========================================
# PALETA CORPORATIVA (30 CURADOS + GENERADOR INFINITO)
# Exclusión estricta de la franja roja (Hue 335°-25°)
# ==========================================
COLOR_TOLERANCIA = "#C62828"

PALETA_CORPORATIVA_BASE = [
    "#1565C0", "#2E7D32", "#C77700", "#6A1B9A", "#00796B",
    "#37474F", "#283593", "#558B2F", "#00838F", "#6D4C1D",
    "#4527A0", "#0277BD", "#827717", "#4A148C", "#1B5E20",
    "#9A5B13", "#0D47A1", "#004D40", "#7B1FA2", "#546E7A",
    "#33691E", "#1E88E5", "#8E24AA", "#5D5C1A", "#006064",
    "#3949AB", "#795524", "#512DA8", "#266150", "#5B2C6F",
]


def _hex_a_rgb(hex_color):
    h = hex_color.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _distancia_rgb(c1, c2):
    r1, g1, b1 = _hex_a_rgb(c1)
    r2, g2, b2 = _hex_a_rgb(c2)
    return math.sqrt((r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2)


def obtener_paleta_corporativa(cantidad):
    if cantidad <= len(PALETA_CORPORATIVA_BASE):
        return PALETA_CORPORATIVA_BASE[:cantidad]

    paleta = list(PALETA_CORPORATIVA_BASE)
    usados = set(paleta)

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
                paleta.append(hex_code)
                usados.add(hex_code)
                intentos_sin_exito = 0

    return paleta
