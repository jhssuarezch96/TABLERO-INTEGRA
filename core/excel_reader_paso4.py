# ============================================================
#  core/excel_reader_paso4.py
#  Lectura del Excel para el Paso 4 (Ensambles / Subproductos).
#
#  Archivo: datos_registros_ensa_subp.xlsx
#
#  Columnas requeridas:
#    C  → "Padre"          (Código Antiguo del nuevo registro)
#    E  → "Descripción"    (nombre del subproducto/producto)
#    P  → "Sublínea"       (dropdown Sublínea en estructuraproducto)
#    Q  → "Familia"        (picklist Familia en estructuraproducto)
#    T  → "Tipo registro"  (MP | PP | PT — dropdown Tipo de registro)
#    U  → "Despacha"       (SI | NO — checkbox Despacha)
# ============================================================

import logging
import pandas as pd

logger = logging.getLogger("erp_automation")

EXCEL_PASO4      = "data/input/datos_registros_ensa_subp.xlsx"
COL_PADRE        = "Padre"
COL_DESCRIPCION  = "Descripción"
COL_SUBLINEA     = "Sublínea"
COL_FAMILIA      = "Familia"
COL_TIPO_REG     = "Tipo de registro"
COL_DESPACHA     = "Despacha"

# Mapa de valores del Excel al texto exacto del dropdown del ERP
TIPO_REGISTRO_MAP = {
    "MP": "MATERIA PRIMA",
    "PP": "PRODUCTO EN PROCESO",
    "PT": "PRODUCTO TERMINADO",
    # Por si viene el texto completo directamente
    "MATERIA PRIMA":          "MATERIA PRIMA",
    "PRODUCTO EN PROCESO":    "PRODUCTO EN PROCESO",
    "PRODUCTO TERMINADO":     "PRODUCTO TERMINADO",
}


def cargar_datos_paso4(ruta: str = EXCEL_PASO4) -> list[dict]:
    """
    Carga y valida el Excel para el Paso 4.
    Retorna lista de dicts con claves:
      padre, descripcion, sublinea, familia, tipo_registro, despacha
    """
    logger.info(f"[Paso 4] Cargando Excel: {ruta}")

    try:
        df = pd.read_excel(ruta, dtype=str, engine="openpyxl")
    except FileNotFoundError:
        logger.critical(f"[Paso 4] No se encontró: {ruta}")
        raise

    # ── Validar columnas obligatorias ────────────────────────
    requeridas = {COL_PADRE, COL_DESCRIPCION, COL_SUBLINEA,
                  COL_FAMILIA, COL_TIPO_REG, COL_DESPACHA}
    faltantes = requeridas - set(df.columns)
    if faltantes:
        raise ValueError(
            f"[Paso 4] Columnas faltantes en '{ruta}': {faltantes}\n"
            f"  Columnas encontradas: {list(df.columns)}"
        )

    df = df[[COL_PADRE, COL_DESCRIPCION, COL_SUBLINEA,
             COL_FAMILIA, COL_TIPO_REG, COL_DESPACHA]].copy()

    for col in df.columns:
        df[col] = df[col].str.strip()

    # ── Eliminar filas vacías ─────────────────────────────────
    df = df[
        df[COL_PADRE].notna()       & (df[COL_PADRE]       != "") &
        df[COL_DESCRIPCION].notna() & (df[COL_DESCRIPCION] != "")
    ]

    registros = []
    for _, row in df.iterrows():
        tipo_raw = str(row[COL_TIPO_REG]).strip().upper()
        tipo_erp = TIPO_REGISTRO_MAP.get(tipo_raw)
        if not tipo_erp:
            logger.warning(
                f"[Paso 4] Tipo registro '{tipo_raw}' desconocido para "
                f"Padre '{row[COL_PADRE]}' — se usará 'PRODUCTO EN PROCESO'."
            )
            tipo_erp = "PRODUCTO EN PROCESO"

        despacha_raw = str(row[COL_DESPACHA]).strip().upper()
        despacha_si  = despacha_raw == "SI"

        registros.append({
            "padre":         str(row[COL_PADRE]).strip(),
            "descripcion":   str(row[COL_DESCRIPCION]).strip(),
            "sublinea":      str(row[COL_SUBLINEA]).strip(),
            "familia":       str(row[COL_FAMILIA]).strip(),
            "tipo_registro": tipo_erp,
            "despacha":      despacha_si,  # True = hacer click, False = no tocar
        })

    logger.info(f"[Paso 4] Filas válidas: {len(registros)}")
    return registros
