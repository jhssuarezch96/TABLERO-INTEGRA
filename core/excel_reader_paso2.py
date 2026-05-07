# ============================================================
#  core/excel_reader_paso2.py
#  Lectura del Excel de piezas para el Paso 2.
#  Columnas requeridas:
#    C  → "Padre"     (Código Antiguo a buscar)
#    P  → "Sublínea"  (opción del dropdown)
#    Q  → "Familia"   (ítem a seleccionar en el picklist)
# ============================================================

import logging
import pandas as pd

logger = logging.getLogger("erp_automation")

EXCEL_PASO2 = "data/input/datos_piezas.xlsx"  # mismo Excel unificado
COL_PADRE     = "Padre"
COL_SUBLINEA  = "Sublínea"
COL_FAMILIA   = "Familia"


def cargar_datos_paso2(ruta: str = EXCEL_PASO2) -> list[dict]:
    logger.info(f"[Paso 2] Cargando Excel: {ruta}")

    try:
        df = pd.read_excel(ruta, dtype=str, engine="openpyxl")
    except FileNotFoundError:
        logger.critical(f"No se encontró el archivo: {ruta}")
        raise

    # Validar columnas
    requeridas = {COL_PADRE, COL_SUBLINEA, COL_FAMILIA}
    faltantes  = requeridas - set(df.columns)
    if faltantes:
        raise ValueError(f"Columnas faltantes en datos_piezas.xlsx: {faltantes}")

    df = df[[COL_PADRE, COL_SUBLINEA, COL_FAMILIA]].copy()
    for col in [COL_PADRE, COL_SUBLINEA, COL_FAMILIA]:
        df[col] = df[col].str.strip()

    # Eliminar filas donde los tres campos críticos estén vacíos
    df.dropna(subset=[COL_PADRE, COL_SUBLINEA, COL_FAMILIA], how="all", inplace=True)
    df = df[
        df[COL_PADRE].notna()    & (df[COL_PADRE]    != "") &
        df[COL_SUBLINEA].notna() & (df[COL_SUBLINEA] != "") &
        df[COL_FAMILIA].notna()  & (df[COL_FAMILIA]  != "")
    ]

    registros = [
        {
            "padre":    row[COL_PADRE],
            "sublinea": row[COL_SUBLINEA],
            "familia":  row[COL_FAMILIA],
        }
        for _, row in df.iterrows()
    ]

    logger.info(f"[Paso 2] Filas válidas: {len(registros)}")
    return registros
