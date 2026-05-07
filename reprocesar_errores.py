#!/usr/bin/env python3
# ============================================================
#  reprocesar_errores.py
#  Lee los reportes de auditoría (reporte_paso2.xlsx y/o
#  reporte_paso3.xlsx) y reprocesa ÚNICAMENTE las filas que
#  fallaron, usando el mismo flujo que main.py.
#
#  Uso:
#    python reprocesar_errores.py --paso 2
#    python reprocesar_errores.py --paso 3
#    python reprocesar_errores.py --paso 2 3   (ambos)
# ============================================================

import sys
import os
import argparse

if not os.path.exists(".env"):
    print("\n  ⚠️  No se encontró el archivo .env")
    print("  → Crea el archivo .env con tus credenciales.\n")
    sys.exit(1)

import pandas as pd
from config.settings   import EXCEL_PATH, TIMEOUT
from core.navegador    import crear_driver, cerrar_driver
from core.login        import hacer_login, LoginFallidoError
from core.menu_navegacion import (
    navegar_a_estructura_producto,
    navegar_a_crear_registro,
)
from core.procesador_paso2 import procesar_paso2
from core.procesador_paso3 import procesar_paso3
from core.procesador_paso5 import procesar_paso5
from utils.logger      import get_logger

logger = get_logger("reprocesar_errores")

REPORTE_PASO2 = "data/output/reporte_paso2.xlsx"
REPORTE_PASO3 = "data/output/reporte_paso3.xlsx"
REPORTE_PASO5 = "data/output/reporte_paso5.xlsx"
EXCEL_DATOS   = EXCEL_PATH


# ── Lectura de errores desde el reporte Excel ────────────────

def leer_filas_error_paso2(ruta_reporte: str) -> list[dict]:
    """
    Lee el reporte_paso2.xlsx y extrae las filas con Estado = ERROR.
    Retorna lista de dicts compatibles con procesar_paso2.
    """
    if not os.path.exists(ruta_reporte):
        logger.error(f"No se encontró el reporte: {ruta_reporte}")
        return []

    try:
        # El reporte tiene encabezados en fila 8 (fila_enc = 8)
        df = pd.read_excel(ruta_reporte, sheet_name="Detalle Paso 2",
                           header=7, dtype=str)
    except Exception as exc:
        logger.error(f"Error leyendo reporte Paso 2: {exc}")
        return []

    # Filtrar solo filas con error
    df = df[df["Estado"].str.strip().str.upper() == "ERROR"].copy()
    if df.empty:
        logger.info("[Reprocesar P2] No hay filas con error en el reporte.")
        return []

    # Obtener datos originales del Excel para completar info
    df_origen = pd.read_excel(EXCEL_DATOS, dtype=str, engine="openpyxl")
    for col in df_origen.columns:
        df_origen[col] = df_origen[col].str.strip()

    registros = []
    for _, fila in df.iterrows():
        padre = str(fila.get("Padre", "")).strip()
        if not padre:
            continue
        # Buscar en el Excel original para obtener Sublínea y Familia
        match = df_origen[df_origen["Padre"] == padre]
        if match.empty:
            logger.warning(f"[P2] Padre '{padre}' no encontrado en Excel origen.")
            continue
        row = match.iloc[0]
        registros.append({
            "padre":    padre,
            "sublinea": str(row.get("Sublínea", "")).strip(),
            "familia":  str(row.get("Familia", "")).strip(),
        })

    logger.info(f"[Reprocesar P2] {len(registros)} filas con error para reprocesar.")
    return registros


def leer_filas_error_paso3(ruta_reporte: str) -> list[dict]:
    """
    Lee el reporte_paso3.xlsx y extrae las filas con Estado = ERROR.
    Retorna lista de dicts compatibles con procesar_paso3.
    """
    if not os.path.exists(ruta_reporte):
        logger.error(f"No se encontró el reporte: {ruta_reporte}")
        return []

    try:
        df = pd.read_excel(ruta_reporte, sheet_name="Detalle Paso 3",
                           header=7, dtype=str)
    except Exception as exc:
        logger.error(f"Error leyendo reporte Paso 3: {exc}")
        return []

    # Filtrar solo filas con error (no alertas)
    df = df[df["Estado"].str.strip().str.upper() == "ERROR"].copy()
    if df.empty:
        logger.info("[Reprocesar P3] No hay filas con error en el reporte.")
        return []

    # Obtener datos originales del Excel
    df_origen = pd.read_excel(EXCEL_DATOS, dtype=str, engine="openpyxl")
    for col in df_origen.columns:
        df_origen[col] = df_origen[col].str.strip()

    def _normalizar_consumo(val):
        if not val or str(val).strip() in ("", "nan"):
            return "0"
        try:
            num = float(str(val).replace(",", "."))
            resultado = f"{num:f}".rstrip("0").rstrip(".")
            return resultado.replace(".", ",")
        except ValueError:
            return str(val).strip()

    registros = []
    for _, fila in df.iterrows():
        padre = str(fila.get("Padre", "")).strip()
        mp    = str(fila.get("MP", "")).strip()
        if not padre or not mp:
            continue

        # Obtener datos completos del Excel origen
        match = df_origen[df_origen["Padre"] == padre]
        if match.empty:
            logger.warning(f"[P3] Padre '{padre}' no encontrado en Excel origen.")
            continue
        row = match.iloc[0]

        subarea_val = str(row.get("Subarea", "")).strip()
        subarea_invalida = (
            not subarea_val or
            subarea_val.upper() == "NO ENCONTRADO"
        )

        registros.append({
            "padre":            padre,
            "mp":               mp,
            "cortes":           str(row.get("Cortes", "")).strip(),
            "consumo":          _normalizar_consumo(row.get("Consumo", "0")),
            "subarea":          subarea_val if not subarea_invalida else "",
            "subarea_invalida": subarea_invalida,
        })

    logger.info(f"[Reprocesar P3] {len(registros)} filas con error para reprocesar.")
    return registros


def leer_filas_error_paso5(ruta_reporte: str) -> list[dict]:
    """
    Lee la hoja "Errores por línea" del reporte_paso5.xlsx.
    Retorna lista de dicts agrupados por padre con sus MP/componentes fallidos.
    """
    if not os.path.exists(ruta_reporte):
        logger.error(f"No se encontró el reporte: {ruta_reporte}")
        return []

    try:
        df = pd.read_excel(ruta_reporte, sheet_name="Errores por línea",
                           header=0, dtype=str)
    except Exception as exc:
        logger.error(f"Error leyendo reporte Paso 5: {exc}")
        return []

    df = df.fillna("").applymap(str.strip) if hasattr(df, 'applymap') else df.fillna("")
    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()

    # Cargar Excel de sub_productos para obtener info completa
    excel_p5 = "data/input/sub_productos.xlsx"
    try:
        from core.excel_reader_paso5 import cargar_datos_paso5
        todos = cargar_datos_paso5(excel_p5)
        todos_dict = {r["padre"]: r for r in todos}
    except Exception as exc:
        logger.error(f"Error cargando sub_productos.xlsx: {exc}")
        return []

    # Agrupar errores por padre
    padres_con_error = df["Padre"].unique()
    registros = []
    for padre in padres_con_error:
        if not padre or padre == "nan":
            continue
        if padre not in todos_dict:
            logger.warning(f"[P5] Padre '{padre}' no encontrado en sub_productos.xlsx")
            continue
        registros.append(todos_dict[padre])
        logger.info(f"[Reprocesar P5] Subproducto {padre!r} agregado para reproceso.")

    logger.info(f"[Reprocesar P5] {len(registros)} subproductos con error para reprocesar.")
    return registros


# ── Main ─────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Reprocesar únicamente las filas con error de los reportes"
    )
    parser.add_argument(
        "--paso", type=int, nargs="+", choices=[2, 3, 5],
        required=True,
        help="Paso(s) a reprocesar: --paso 2, --paso 3, o --paso 2 3"
    )
    args = parser.parse_args()

    pasos = set(args.paso)
    os.makedirs("data/output", exist_ok=True)
    os.makedirs("logs", exist_ok=True)

    logger.info("=" * 55)
    logger.info("REPROCESAR ERRORES")
    logger.info(f"  Pasos: {sorted(pasos)}")
    logger.info("=" * 55)

    # Cargar registros de error antes de abrir el navegador
    registros_p2 = leer_filas_error_paso2(REPORTE_PASO2) if 2 in pasos else []
    registros_p3 = leer_filas_error_paso3(REPORTE_PASO3) if 3 in pasos else []
    registros_p5 = leer_filas_error_paso5(REPORTE_PASO5) if 5 in pasos else []

    if not registros_p2 and not registros_p3 and not registros_p5:
        print("\n  ✔ No hay errores que reprocesar. Todos los registros están OK.")
        return

    driver = crear_driver()

    try:
        # Login
        logger.info("── Login automático ────────────────────────────────")
        try:
            hacer_login(driver, url_destino=None)
            logger.info("── Login completado ────────────────────────────")
        except LoginFallidoError as exc:
            logger.critical(f"[Login] Fallo: {exc}")
            print(f"\n  ✘  Login fallido: {exc}\n")
            sys.exit(1)

        # ── Reprocesar Paso 2 ─────────────────────────────────
        if registros_p2:
            logger.info(f"── Reprocesando {len(registros_p2)} errores Paso 2 ──────")
            try:
                navegar_a_estructura_producto(driver)
            except Exception as exc:
                logger.error(f"[P2] Error navegando: {exc}")
                input("  → Navega manualmente y presiona ENTER: ")

            # Borrar checkpoint anterior para forzar reproceso limpio
            cp2 = "data/progress_paso2.json"
            if os.path.exists(cp2):
                os.remove(cp2)

            try:
                procesar_paso2(driver, registros_p2)
            except Exception as exc:
                logger.error(f"[P2] Error durante reproceso: {exc}", exc_info=True)
            logger.info("── Paso 2 reprocesado ──────────────────────────")

        # ── Reprocesar Paso 3 ─────────────────────────────────
        if registros_p3:
            logger.info(f"── Reprocesando {len(registros_p3)} errores Paso 3 ──────")

            if not registros_p2:
                # Si no procesamos P2 antes, necesitamos navegar
                try:
                    navegar_a_estructura_producto(driver)
                except Exception as exc:
                    logger.error(f"[P3] Error navegando: {exc}")
                    input("  → Navega manualmente y presiona ENTER: ")
            else:
                # Venimos del P2 — refresh para estado limpio
                import time
                logger.info("[P3] Refresh de página para estado limpio.")
                driver.refresh()
                time.sleep(3)

            # Borrar checkpoint anterior
            cp3 = "data/progress_paso3.json"
            if os.path.exists(cp3):
                os.remove(cp3)

            try:
                procesar_paso3(driver, registros_p3)
            except Exception as exc:
                logger.error(f"[P3] Error durante reproceso: {exc}", exc_info=True)
            logger.info("── Paso 3 reprocesado ──────────────────────────")

        # ── Reprocesar Paso 5 ─────────────────────────────────
        if registros_p5:
            logger.info(f"── Reprocesando {len(registros_p5)} subproductos Paso 5 ──")
            import time
            try:
                from core.menu_navegacion import navegar_a_estructura_producto
                navegar_a_estructura_producto(driver)
            except Exception as exc:
                logger.error(f"[P5] Error navegando: {exc}")
                input("  → Navega manualmente a Estructura producto y presiona ENTER: ")

            cp5 = "data/progress_paso5.json"
            if os.path.exists(cp5):
                os.remove(cp5)

            try:
                procesar_paso5(driver, registros_p5)
            except Exception as exc:
                logger.error(f"[P5] Error durante reproceso: {exc}", exc_info=True)
            logger.info("── Paso 5 reprocesado ──────────────────────────")

    except KeyboardInterrupt:
        logger.warning("Interrumpido por el usuario.")

    except Exception as exc:
        logger.critical(f"Error inesperado: {exc}", exc_info=True)

    finally:
        cerrar_driver(driver)
        logger.info("FIN")
        print("\n  Reportes actualizados en data/output/")
        if registros_p2: print("    Paso 2 → data/output/reporte_paso2.xlsx")
        if registros_p3: print("    Paso 3 → data/output/reporte_paso3.xlsx")
        if registros_p5: print("    Paso 5 → data/output/reporte_paso5.xlsx")


if __name__ == "__main__":
    main()
