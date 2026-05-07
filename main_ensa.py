#!/usr/bin/env python3
# ============================================================
#  main_ensa.py — Orquestador de Ensambles / Subproductos
#
#  PASO 4: Crear registros + configurar estructura
#          Lee: data/input/datos_registros_ensa_subp.xlsx
#
#  PASO 5: Asignar componentes y MP directas
#          Lee: data/input/paso5/*.xlsx (un archivo por producto)
#
#  Uso:
#    python main_ensa.py          → ejecuta Paso 4 + Paso 5
#    python main_ensa.py --paso 4 → solo Paso 4
#    python main_ensa.py --paso 5 → solo Paso 5
# ============================================================

import sys
import os
import argparse
import time

if not os.path.exists(".env"):
    print("\n  ⚠️  No se encontró el archivo .env")
    print("  → Crea el archivo .env con tus credenciales.\n")
    sys.exit(1)

from config.settings         import TIMEOUT
from core.navegador          import crear_driver, cerrar_driver
from core.login              import hacer_login, LoginFallidoError
from core.menu_navegacion    import (
    navegar_a_crear_registro,
    navegar_a_estructura_producto,
)
from core.excel_reader_paso4 import cargar_datos_paso4, EXCEL_PASO4
from core.procesador_paso4   import procesar_paso4, CHECKPOINT_PASO4
from core.procesador_paso5   import procesar_paso5, CHECKPOINT_PASO5
from core.formulario_paso4   import FormularioPaso4A, FormularioPaso4B
from utils.helpers           import esperar_pagina_lista
from utils.logger            import get_logger

logger = get_logger("erp_ensa")

ANCLA_REGISTRO   = "TblRegistroListForm:datalist:createButton"
ANCLA_ESTRUCTURA = "TblEstructuraProductoForm:regStrCodAntiguoIni"
CARPETA_PASO5    = "data/input/paso5"


def verificar_reanudacion(checkpoint_path: str, etiqueta: str) -> bool:
    import json
    if not os.path.exists(checkpoint_path):
        return False
    try:
        with open(checkpoint_path) as f:
            cp = json.load(f)
        if cp.get("ultimo_indice", cp.get("exitosos", -1)) <= 0:
            return False
        exitosos = cp.get("exitosos", 0)
        fallidos = cp.get("fallidos", 0)
        print(f"\n  [{etiqueta}] Progreso previo: {exitosos} exitosos, {fallidos} fallidos.")
        respuesta = input("  ¿Deseas reanudar donde quedaste? (s/n): ").strip().lower()
        if respuesta != "s":
            os.remove(checkpoint_path)
            print("  Iniciando desde el principio.\n")
            return False
        return True
    except Exception:
        return False


def main() -> None:
    parser = argparse.ArgumentParser(
        description="ERP Ensambles — Pasos 4 y 5"
    )
    parser.add_argument(
        "--paso", type=int, choices=[4, 5],
        help="Ejecutar solo el paso indicado. Sin este arg ejecuta ambos."
    )
    args = parser.parse_args()

    os.makedirs("data/output", exist_ok=True)
    os.makedirs("logs", exist_ok=True)
    os.makedirs(CARPETA_PASO5, exist_ok=True)

    ejecutar_paso4 = args.paso in (None, 4)
    ejecutar_paso5 = args.paso in (None, 5)

    logger.info("=" * 55)
    logger.info("INICIO — ERP Ensambles (Paso 4 + Paso 5)")
    logger.info("=" * 55)

    driver = crear_driver()

    try:
        # ── Login ─────────────────────────────────────────────
        logger.info("── Login automático ────────────────────────────────")
        try:
            hacer_login(driver, url_destino=None)
            logger.info("── Login completado ────────────────────────────")
        except LoginFallidoError as exc:
            logger.critical(f"[Login] Fallo: {exc}")
            print(f"\n  ✘  Login fallido: {exc}\n")
            sys.exit(1)

        # ════════════════════════════════════════════════════
        #  PASO 4
        # ════════════════════════════════════════════════════
        if ejecutar_paso4:
            logger.info("── PASO 4: Crear registros ensamble ────────────────")
            try:
                registros_p4 = cargar_datos_paso4(EXCEL_PASO4)
            except Exception as exc:
                logger.critical(f"[Paso 4] No se pudo cargar el Excel: {exc}")
                sys.exit(1)

            if not registros_p4:
                logger.warning("[Paso 4] Sin registros válidos.")
            else:
                verificar_reanudacion(CHECKPOINT_PASO4, "Paso 4")

                # Navegar a registro.xhtml para Fase 4A
                # La Fase 4B navega internamente a estructuraproducto — NO navegar aqui
                try:
                    navegar_a_crear_registro(driver)
                    logger.info("[Paso 4A] Página Crear registro lista.")
                except Exception as exc:
                    logger.error(f"[Paso 4A] Error navegando: {exc}")
                    input("  → Navega manualmente a Crear registro y presiona ENTER: ")
                    time.sleep(3)

                formulario_4a = FormularioPaso4A(driver)
                formulario_4b = FormularioPaso4B(driver)

                try:
                    procesar_paso4(driver, registros_p4, formulario_4a, formulario_4b)
                except Exception as exc:
                    logger.error(f"[Paso 4] Error: {exc}", exc_info=True)
                logger.info("── PASO 4 completado ───────────────────────────")

        # ════════════════════════════════════════════════════
        #  PASO 5
        # ════════════════════════════════════════════════════
        if ejecutar_paso5:
            logger.info("── PASO 5: Asignar componentes y MP ────────────────")
            from core.excel_reader_paso5 import cargar_datos_paso5, EXCEL_PASO5
            try:
                registros_p5 = cargar_datos_paso5(EXCEL_PASO5)
            except Exception as exc:
                logger.critical(f"[Paso 5] No se pudo cargar el Excel: {exc}")
                registros_p5 = []

            if not registros_p5:
                logger.warning("[Paso 5] Sin registros validos en sub_productos.xlsx.")
            else:
                verificar_reanudacion(CHECKPOINT_PASO5, "Paso 5")
                if not ejecutar_paso4:
                    try:
                        navegar_a_estructura_producto(driver)
                    except Exception as exc:
                        logger.error(f"[Paso 5] Error navegando: {exc}")
                        input("  → Navega a Estructura producto y presiona ENTER: ")
                        try:
                            esperar_pagina_lista(driver, ANCLA_ESTRUCTURA, TIMEOUT + 15)
                        except Exception:
                            time.sleep(5)
                else:
                    logger.info("[Paso 5] Refresh para estado limpio.")
                    driver.refresh()
                    time.sleep(3)
                    try:
                        esperar_pagina_lista(driver, ANCLA_ESTRUCTURA, TIMEOUT + 15)
                    except Exception:
                        time.sleep(5)
                try:
                    procesar_paso5(driver, registros_p5)
                except Exception as exc:
                    logger.error(f"[Paso 5] Error: {exc}", exc_info=True)
                logger.info("── PASO 5 completado ───────────────────────────")

    except KeyboardInterrupt:
        logger.warning("Interrumpido (Ctrl+C). Progreso guardado.")
        print("\n  Ejecuta 'python main_ensa.py --paso X' para reanudar.")

    except Exception as exc:
        logger.critical(f"Error inesperado: {exc}", exc_info=True)

    finally:
        cerrar_driver(driver)
        logger.info("FIN")
        print("\n  Reportes generados:")
        if ejecutar_paso4: print("    Paso 4 → data/output/reporte_paso4.xlsx")
        if ejecutar_paso5: print("    Paso 5 → data/output/reporte_paso5.xlsx")


if __name__ == "__main__":
    main()
