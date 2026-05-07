# ============================================================
#  core/excel_reader.py
#  Lectura del Excel UNIFICADO para el Paso 1.
#
#  Archivo: datos_piezas.xlsx  (mismo que Paso 2 y Paso 3)
#  Columnas usadas:
#    C  → "Padre"       (Código Antiguo del artículo)
#    E  → "Descripción" (nombre del producto a crear)
# ============================================================

import logging
import pandas as pd

from config.settings import EXCEL_PATH, COL_DESCRIPCION, COL_COD_ANTIGUO

logger = logging.getLogger("erp_automation")


def cargar_datos(ruta: str = EXCEL_PATH) -> list[dict]:
    """
    Lee el Excel unificado y devuelve las filas válidas para el Paso 1.

    Retorna:
        [{"descripcion": ..., "cod_antiguo": ...}, ...]
    """
    logger.info(f"[Paso 1] Cargando Excel unificado: {ruta}")

    try:
        df = pd.read_excel(ruta, dtype=str, engine="openpyxl")
    except FileNotFoundError:
        logger.critical(f"[Paso 1] No se encontró el archivo: {ruta}")
        raise
    except Exception as exc:
        logger.critical(f"[Paso 1] Error al leer el Excel: {exc}")
        raise

    # ── Validar columnas ─────────────────────────────────────
    requeridas = {COL_DESCRIPCION, COL_COD_ANTIGUO}
    faltantes  = requeridas - set(df.columns)
    if faltantes:
        raise ValueError(
            f"[Paso 1] Columnas faltantes en '{ruta}': {faltantes}\n"
            f"  Columnas encontradas: {list(df.columns)}"
        )

    df = df[[COL_DESCRIPCION, COL_COD_ANTIGUO]].copy()
    df[COL_DESCRIPCION] = df[COL_DESCRIPCION].str.strip()
    df[COL_COD_ANTIGUO] = df[COL_COD_ANTIGUO].str.strip()

    df = df[
        df[COL_DESCRIPCION].notna() & (df[COL_DESCRIPCION] != "") &
        df[COL_COD_ANTIGUO].notna() & (df[COL_COD_ANTIGUO]  != "")
    ]

    registros = [
        {
            "descripcion": row[COL_DESCRIPCION],
            "cod_antiguo": row[COL_COD_ANTIGUO],
        }
        for _, row in df.iterrows()
    ]

    logger.info(f"[Paso 1] Filas válidas: {len(registros)}")
    return registros
