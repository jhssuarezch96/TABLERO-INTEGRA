import math
# ============================================================
#  core/excel_reader_paso3.py
#  Lectura del Excel de piezas para el Paso 3 (Materia Prima).
#
#  Columnas requeridas en datos_piezas.xlsx:
#    C  → "Padre"    (Código Antiguo — usado para buscar en el ERP)
#    D  → "MP"       (Código de Materia Prima — se busca en autocomplete)
#    I  → "Consumo"  (Coeficiente de consumo — reemplaza ',' por '.')
#    R  → "Subarea"  (Dropdown Subarea del formulario)
#
#  NOTA CRÍTICA sobre el campo MP (paso 9 del flujo):
#    El autocomplete del ERP muestra: "1000005256 - 1526"
#    El código en el Excel es la parte POSTERIOR al " - "  (ej: "1526")
#    La validación debe ser EXACTA, no por similaridad, para evitar
#    asignar una materia prima incorrecta.
# ============================================================

import logging
import pandas as pd

logger = logging.getLogger("erp_automation")

EXCEL_PASO3 = "data/input/datos_piezas.xlsx"  # mismo Excel unificado
COL_PADRE    = "Padre"
COL_MP       = "MP"
COL_CORTES   = "Cortes"
COL_CONSUMO  = "Consumo"
COL_SUBAREA  = "Subarea"


def cargar_datos_paso3(ruta: str = EXCEL_PASO3) -> list[dict]:
    """
    Carga y valida el Excel para el Paso 3.
    Retorna lista de dicts con claves: padre, mp, consumo, subarea.

    Manejo especial:
    - consumo: reemplaza ',' por '.' para formato numérico ERP
    - subarea: si está vacío o es "NO ENCONTRADO" se marca con error
      para que el procesador lo detecte y registre sin interrumpir el lote
    """
    logger.info(f"[Paso 3] Cargando Excel: {ruta}")

    try:
        # data_only=True lee valores calculados en lugar de formulas
        import openpyxl as _opx
        wb_check = _opx.load_workbook(ruta, read_only=True, data_only=True)
        ws_check = wb_check.active
        data = list(ws_check.values)
        headers_raw = data[0]
        import pandas as _pd
        df = _pd.DataFrame(data[1:], columns=headers_raw)
        # Convertir numericos sin decimales para evitar "740573101.0"
        def _a_str(x):
            if x is None:
                return ""
            if isinstance(x, float):
                if math.isnan(x):
                    return ""
                if x == int(x):
                    return str(int(x))
            return str(x)
        for col in df.columns:
            df[col] = df[col].apply(_a_str)
    except FileNotFoundError:
        logger.critical(f"[Paso 3] No se encontró el archivo: {ruta}")
        raise

    # ── Validar columnas obligatorias ────────────────────────
    requeridas = {COL_PADRE, COL_MP, COL_CORTES, COL_CONSUMO, COL_SUBAREA}
    faltantes  = requeridas - set(df.columns)
    if faltantes:
        raise ValueError(
            f"[Paso 3] Columnas faltantes en datos_piezas.xlsx: {faltantes}\n"
            f"  Columnas encontradas: {list(df.columns)}"
        )

    df = df[[COL_PADRE, COL_MP, COL_CORTES, COL_CONSUMO, COL_SUBAREA]].copy()

    # ── Limpieza de espacios ─────────────────────────────────
    for col in [COL_PADRE, COL_MP, COL_CORTES, COL_CONSUMO, COL_SUBAREA]:
        df[col] = df[col].str.strip()

    # ── Normalizar consumo: mantener coma decimal (el ERP no acepta punto) ─
    def _normalizar_consumo(val):
        if not val or str(val).strip() in ("", "nan"):
            return "0"
        try:
            num = float(str(val).replace(",", "."))
            resultado = f"{num:f}".rstrip("0").rstrip(".")
            return resultado.replace(".", ",")
        except ValueError:
            return str(val).strip()
    df[COL_CONSUMO] = df[COL_CONSUMO].apply(_normalizar_consumo)

    # ── Eliminar filas completamente vacías ──────────────────
    df.dropna(subset=[COL_PADRE, COL_MP], how="all", inplace=True)
    df = df[
        df[COL_PADRE].notna() & (df[COL_PADRE] != "") &
        df[COL_MP].notna()    & (df[COL_MP]    != "")
    ]

    registros = []
    for _, row in df.iterrows():
        subarea_val = row[COL_SUBAREA]
        consumo_val = row[COL_CONSUMO]

        # Detectar subarea no definida — se marca pero NO se descarta
        # para que el procesador genere el error en el reporte
        subarea_invalida = (
            pd.isna(subarea_val)
            or str(subarea_val).strip() == ""
            or str(subarea_val).strip().upper() == "NO ENCONTRADO"
        )

        cortes_val = row[COL_CORTES]
        registros.append({
            "padre":            str(row[COL_PADRE]).strip(),
            "mp":               str(row[COL_MP]).strip(),
            "cortes":           str(cortes_val).strip() if pd.notna(cortes_val) else "",
            "consumo":          str(consumo_val).strip() if pd.notna(consumo_val) else "0",
            "subarea":          str(subarea_val).strip() if not subarea_invalida else "",
            "subarea_invalida": subarea_invalida,
        })

    logger.info(f"[Paso 3] Filas válidas cargadas: {len(registros)}")
    invalidas = sum(1 for r in registros if r["subarea_invalida"])
    if invalidas:
        logger.warning(f"[Paso 3] {invalidas} fila(s) con Subarea no definida — se registrarán como error")

    return registros
