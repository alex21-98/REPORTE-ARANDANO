import csv
import io
import os
import re
import unicodedata
import pandas as pd

from config import (
    EXCLUIR_METRICAS,
    EXCLUIR_PESO,
    HOJA_DEFECTOS,
    HOJAS_BUSCAR,
    MAPA_FUNDOS,
    MAPEO_COLUMNAS,
    MESES_ES,
    PALABRAS_CLAVE_METRICAS,
    UNIDADES_METRICAS,
)


def _sin_tildes(s):
    return "".join(
        c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c)
    )


def _normalizar(nombre):
    n = _sin_tildes(str(nombre)).replace("\xa0", " ")
    return re.sub(r"\s+", " ", n).strip().lower()


def normalizar_fundo(f):
    if pd.isna(f):
        return ""
    s = _sin_tildes(str(f).strip().upper())
    s = re.sub(r"\s+", " ", s)
    if s in MAPA_FUNDOS:
        return MAPA_FUNDOS[s]
    return s.title()


def normalizar_variedad(v):
    if pd.isna(v):
        return ""
    s = str(v).strip().upper()
    s = re.sub(r"\s+", " ", s)
    return re.sub(r"^([A-ZÁÉÍÓÚÑ]+)(\d)", r"\1 \2", s)


def normalizar_lote(l):
    if pd.isna(l):
        return ""
    s = str(l).strip()
    if s.endswith(".0"):
        try:
            s = str(int(float(s)))
        except ValueError:
            pass
    return s.upper()


def es_metrica_absoluta(nombre):
    return any(pk in _normalizar(nombre) for pk in PALABRAS_CLAVE_METRICAS)


def cfg_metrica(nombre):
    n = _normalizar(nombre)
    for k, v in UNIDADES_METRICAS.items():
        if k in n:
            return v
    return {"unidad": "", "decimales": 1}


def detectar_columnas(df):
    cols_pct, cols_met = [], []
    for c in df.columns:
        c_str = str(c).strip().lower()
        if any(ex in c_str for ex in EXCLUIR_METRICAS):
            continue

        c_norm = re.sub(r"[\s\-_]", "", c_str)
        if (
            "obrix" in c_norm
            or "obrix1" in c_norm
            or "obrix2" in c_norm
            or "brix1" in c_norm
            or "brix2" in c_norm
        ):
            continue

        if es_metrica_absoluta(c):
            cols_met.append(c)
        elif "%" in str(c):
            cols_pct.append(c)
    return cols_pct, cols_met


def seleccionar_columna_metrica(df_src, nombre_slide, palabras_clave, requiere_palabra=None):
    if df_src is None or df_src.empty:
        return None
    cols_norm = {c: str(c).lower().strip() for c in df_src.columns}
    if requiere_palabra:
        cols_norm = {c: n for c, n in cols_norm.items() if requiere_palabra in n}
        if not cols_norm:
            return None
    for kw in palabras_clave:
        for c, c_norm in cols_norm.items():
            if kw == c_norm:
                return c
    candidatos = []
    for c, c_norm in cols_norm.items():
        if not any(p in c_norm for p in palabras_clave):
            continue
        if nombre_slide == "PESO POR FRUTO" and any(ex in c_norm for ex in EXCLUIR_PESO):
            continue
        candidatos.append(c)
    if not candidatos:
        return None
    return sorted(candidatos, key=lambda x: len(str(x)), reverse=True)[0]


def formatear_valor(valor, columna, es_pct):
    """Conserva exactamente la lógica original de formateo de porcentajes y métricas."""
    if es_pct:
        return f"{valor:.2f}%" if valor >= 1.0 else f"{valor * 100:.2f}%"
    cfg = cfg_metrica(columna)
    if cfg["unidad"] == "%":
        return f"{valor:.{cfg['decimales']}f}%"
    return f"{valor:.{cfg['decimales']}f} {cfg['unidad']}".strip()


def _asegurar_numericas(df, columnas):
    """Convierte a numérico solo columnas que vinieron como texto (evita fallos en .mean())."""
    for col in columnas:
        if not pd.api.types.is_numeric_dtype(df[col]):
            serie_limpia = (
                df[col]
                .astype(str)
                .str.strip()
                .str.replace("%", "", regex=False)
                .str.replace(",", ".", regex=False)
            )
            df[col] = pd.to_numeric(serie_limpia, errors="coerce")


def _leer_csv_seguro(file_bytes):
    """Lee un CSV detectando automáticamente codificación y delimitador."""
    ultimo_error = None
    for encoding in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            texto = file_bytes.decode(encoding)
            muestra = texto[:8192]
            sep = ","
            try:
                dialecto = csv.Sniffer().sniff(muestra, delimiters=",;\t|")
                sep = dialecto.delimiter
            except csv.Error:
                sep = ";" if muestra.count(";") > muestra.count(",") else ","
            return pd.read_csv(io.StringIO(texto), sep=sep)
        except Exception as e:
            ultimo_error = e
    raise ValueError(f"No se pudo interpretar el archivo CSV ({ultimo_error}).")


def _buscar_hoja_en_excel(sheet_names, nombre_esperado):
    """Coincidencia exacta primero; si no existe, ignora espacios extremos y mayúsculas."""
    if nombre_esperado in sheet_names:
        return nombre_esperado
    objetivo = nombre_esperado.strip().upper()
    for hoja in sheet_names:
        if str(hoja).strip().upper() == objetivo:
            return hoja
    return None


def procesar_dataframe(df_raw, freq, nombre_fuente=""):
    """
    Normaliza columnas, fechas, periodos y dimensiones sin ejecutar cálculos
    redundantes. Retorna datos listos + diccionario de auditoría de carga.
    """
    auditoria = {
        "Fuente": nombre_fuente,
        "Estado": "Sin datos",
        "Filas Leídas": 0,
        "Filas Válidas": 0,
        "Descartadas": 0,
        "Cols %": 0,
        "Cols Métricas": 0,
        "Observación": "",
    }

    if df_raw is None or df_raw.empty:
        auditoria["Observación"] = "Hoja o archivo vacío."
        return None, auditoria

    filas_leidas = len(df_raw)
    auditoria["Filas Leídas"] = filas_leidas

    df_proc = df_raw.copy()
    nuevos_nombres = {}
    for col_excel in df_proc.columns:
        col_limpia = str(col_excel).strip().lower()
        for nombre_estandar, sinonimos in MAPEO_COLUMNAS.items():
            if col_limpia in sinonimos or col_limpia == nombre_estandar.lower():
                nuevos_nombres[col_excel] = nombre_estandar
                break

    df_proc = df_proc.rename(columns=nuevos_nombres)
    df_proc = df_proc.loc[:, ~df_proc.columns.duplicated()]

    columnas_pct, columnas_met = detectar_columnas(df_proc)
    columnas_analisis = columnas_pct + columnas_met

    if "Fecha" in df_proc.columns:
        df_proc["Fecha"] = pd.to_datetime(df_proc["Fecha"], errors="coerce", dayfirst=True)
        df_proc = df_proc.dropna(subset=["Fecha"])

        if freq == "D":
            df_proc["Periodo"] = df_proc["Fecha"].dt.strftime("%d/%m/%Y")
            df_proc["Orden_Periodo"] = df_proc["Fecha"].dt.normalize()
        elif freq == "W":
            df_proc["Orden_Periodo"] = (
                df_proc["Fecha"] - pd.to_timedelta(df_proc["Fecha"].dt.dayofweek, unit="d")
            ).dt.normalize()
            if "Semana" in df_proc.columns:
                sem_num = (
                    pd.to_numeric(
                        df_proc["Semana"].astype(str).str.extract(r"(\d+)")[0],
                        errors="coerce",
                    )
                    .fillna(0)
                    .astype(int)
                )
                df_proc["Periodo"] = "S" + sem_num.astype(str)
            else:
                df_proc["Periodo"] = df_proc["Orden_Periodo"].dt.strftime("S%V")
        elif freq == "M":
            meses_txt = df_proc["Fecha"].dt.month.map(MESES_ES)
            df_proc["Periodo"] = meses_txt + "/" + df_proc["Fecha"].dt.year.astype(str)
            df_proc["Orden_Periodo"] = (
                df_proc["Fecha"] - pd.to_timedelta(df_proc["Fecha"].dt.day - 1, unit="d")
            ).dt.normalize()
        elif freq == "Y":
            df_proc["Periodo"] = df_proc["Fecha"].dt.strftime("%Y")
            df_proc["Orden_Periodo"] = pd.to_datetime(df_proc["Fecha"].dt.year, format="%Y")

    columnas_requeridas = ["Periodo", "Orden_Periodo", "Fundo", "Lote", "Variedad"]
    faltantes = [c for c in columnas_requeridas if c not in df_proc.columns]
    if faltantes:
        auditoria["Estado"] = "Incompleta"
        auditoria["Observación"] = f"Faltan columnas: {', '.join(faltantes)}"
        return None, auditoria

    df_proc["Variedad"] = df_proc["Variedad"].apply(normalizar_variedad)
    df_proc["Fundo"] = df_proc["Fundo"].apply(normalizar_fundo)
    df_proc["Lote"] = df_proc["Lote"].apply(normalizar_lote)

    if columnas_analisis:
        _asegurar_numericas(df_proc, columnas_analisis)

    filas_validas = len(df_proc)
    descartadas = filas_leidas - filas_validas

    auditoria.update({
        "Estado": "Cargada",
        "Filas Válidas": filas_validas,
        "Descartadas": descartadas,
        "Cols %": len(columnas_pct),
        "Cols Métricas": len(columnas_met),
        "Observación": (
            f"{descartadas} filas descartadas por fecha vacía/inválida."
            if descartadas > 0
            else "OK"
        ),
    })

    return {
        "df_raw": df_proc,
        "columnas_pct": columnas_pct,
        "columnas_met": columnas_met,
    }, auditoria


def cargar_datos_multiformato(file_bytes, file_name, freq, csv_extras=None):
    """
    Carga archivos .xlsx, .xlsm, .xls, .xlsb y .csv retornando:
    (resultados_dict, auditoria_list, error_critico_str_o_None)
    """
    ext = os.path.splitext(file_name)[1].lower()
    resultados = {k: None for k in HOJAS_BUSCAR}
    auditoria = []

    if ext == ".csv":
        try:
            df_csv = _leer_csv_seguro(file_bytes)
        except Exception as e:
            return resultados, auditoria, str(e)

        res_main, aud_main = procesar_dataframe(df_csv, freq, nombre_fuente=file_name)
        resultados["defectos"] = res_main
        auditoria.append(aud_main)

        # Si el CSV principal ya incluye métricas absolutas, ponerlas disponibles
        if res_main and res_main["columnas_met"]:
            for clave_extra in ("firmeza", "peso", "brix", "acidez"):
                resultados[clave_extra] = res_main

        # CSVs opcionales adicionales por métrica
        if csv_extras:
            for clave_extra, payload in csv_extras.items():
                if payload is None:
                    continue
                extra_name, extra_bytes = payload
                try:
                    df_ex = _leer_csv_seguro(extra_bytes)
                    res_ex, aud_ex = procesar_dataframe(
                        df_ex, freq, nombre_fuente=f"{clave_extra.upper()} ({extra_name})"
                    )
                    resultados[clave_extra] = res_ex
                    auditoria.append(aud_ex)
                except Exception as e:
                    auditoria.append({
                        "Fuente": f"{clave_extra.upper()} ({extra_name})",
                        "Estado": "Error",
                        "Filas Leídas": 0,
                        "Filas Válidas": 0,
                        "Descartadas": 0,
                        "Cols %": 0,
                        "Cols Métricas": 0,
                        "Observación": str(e),
                    })

        return resultados, auditoria, None

    # Selección de motor Excel según extensión
    engine_map = {
        ".xlsx": "openpyxl",
        ".xlsm": "openpyxl",
        ".xls":  "xlrd",
        ".xlsb": "pyxlsb",
    }
    engine = engine_map.get(ext)
    if engine is None:
        return resultados, auditoria, f"Formato de archivo no soportado: '{ext}'."

    try:
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine=engine)
    except ImportError:
        return (
            resultados,
            auditoria,
            f"Para leer archivos '{ext}' falta instalar la librería '{engine}' (pip install {engine}).",
        )
    except Exception as e:
        return resultados, auditoria, f"Error abriendo '{file_name}': {e}"

    for clave, nombre_esperado in HOJAS_BUSCAR.items():
        hoja_real = _buscar_hoja_en_excel(xls.sheet_names, nombre_esperado)
        if hoja_real is None:
            auditoria.append({
                "Fuente": nombre_esperado,
                "Estado": "No encontrada",
                "Filas Leídas": 0,
                "Filas Válidas": 0,
                "Descartadas": 0,
                "Cols %": 0,
                "Cols Métricas": 0,
                "Observación": "Obligatoria" if clave == "defectos" else "Opcional",
            })
            continue

        try:
            df_raw = pd.read_excel(xls, sheet_name=hoja_real)
            res_hoja, aud_hoja = procesar_dataframe(df_raw, freq, nombre_fuente=hoja_real)
            resultados[clave] = res_hoja
            auditoria.append(aud_hoja)
        except Exception as e:
            auditoria.append({
                "Fuente": hoja_real,
                "Estado": "Error",
                "Filas Leídas": 0,
                "Filas Válidas": 0,
                "Descartadas": 0,
                "Cols %": 0,
                "Cols Métricas": 0,
                "Observación": str(e),
            })

    return resultados, auditoria, None


def filtrar_raw(df_raw, periodos_validos, fundos_sel, variedades_sel, lotes_sel):
    if df_raw is None or df_raw.empty:
        return df_raw
    d = df_raw[df_raw["Orden_Periodo"].isin(periodos_validos)].copy()
    if fundos_sel:
        d = d[d["Fundo"].isin(fundos_sel)]
    if variedades_sel:
        d = d[d["Variedad"].isin(variedades_sel)]
    d["Etiqueta_Lote"] = d["Fundo"].astype(str) + " - " + d["Lote"].astype(str)
    if lotes_sel:
        d = d[d["Etiqueta_Lote"].isin(lotes_sel)]
    return d


def filtrar_por_lotes_oficiales(df_met, df_mp, var):
    if df_met is None or df_met.empty:
        return df_met
    mp_var = df_mp[df_mp["Variedad"] == var][["Fundo", "Lote"]].drop_duplicates()
    mp_keys = set(mp_var["Fundo"].astype(str) + "||" + mp_var["Lote"].astype(str))
    met_keys = df_met["Fundo"].astype(str) + "||" + df_met["Lote"].astype(str)
    return df_met[met_keys.isin(mp_keys)].copy()