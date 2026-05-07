#!/usr/bin/env python3
# ============================================================
#  main.py — Orquestador principal
#
#  PASO 1: Crea registros        → INGENIERIA > Materiales > Crear registro
#  PASO 2: Estructura de producto → INGENIERIA > Estructura productos > Estructura producto
#  PASO 3: Materia Prima          → misma página que Paso 2
#
#  Los tres pasos leen el MISMO archivo: datos_piezas.xlsx
#  Las credenciales se configuran en el archivo .env
#
#  Uso:
#    python main.py          → ejecuta los tres pasos
#    python main.py --paso 1 → solo Paso 1
#    python main.py --paso 2 → solo Paso 2
#    python main.py --paso 3 → solo Paso 3
# ============================================================

import sys
import os
import argparse

# ── Validar .env antes de importar settings ──────────────────
if not os.path.exists(".env"):
    print("\n  ⚠️  No se encontró el archivo .env")
    print("  → Crea el archivo .env con tus credenciales.")
    print("  → Puedes copiar .env.example como punto de partida.\n")
    sys.exit(1)

from config.settings   import URL_ERP, EXCEL_PATH, TIMEOUT
from core.navegador    import crear_driver, cerrar_driver
from core.login        import hacer_login, LoginFallidoError
from core.menu_navegacion import (
    navegar_a_crear_registro,
    navegar_a_estructura_producto,
    ANCLA_PASO1,
)
from core.excel_reader       import cargar_datos
from core.excel_reader_paso2 import cargar_datos_paso2
from core.excel_reader_paso3 import cargar_datos_paso3
from core.procesador         import procesar_registros
from core.procesador_paso2   import procesar_paso2
from core.procesador_paso3   import procesar_paso3
from utils.logger            import get_logger
from memoria                 import filtrar_no_procesados, registrar_exitosos

logger = get_logger("erp_automation")

EXCEL_UNIFICADO = EXCEL_PATH


def verificar_reanudacion(checkpoint_path: str, etiqueta: str) -> bool:
    import json
    if not os.path.exists(checkpoint_path):
        return False
    try:
        with open(checkpoint_path) as f:
            cp = json.load(f)
        if cp.get("ultimo_indice", -1) < 0:
            return False
        print(f"\n  [{etiqueta}] Progreso previo: "
              f"{cp['exitosos']} exitosos, {cp['fallidos']} fallidos.")
        respuesta = input("  ¿Deseas reanudar donde quedaste? (s/n): ").strip().lower()
        if respuesta != "s":
            os.remove(checkpoint_path)
            print("  Iniciando desde el principio.\n")
            return False
        return True
    except Exception:
        return False


def main() -> None:
    parser = argparse.ArgumentParser(description="Automatización ERP — 3 pasos")
    parser.add_argument(
        "--paso", type=int, choices=[1, 2, 3],
        help="Ejecutar solo el paso indicado (1, 2 o 3). Sin este arg ejecuta los tres."
    )
    args = parser.parse_args()

    os.makedirs("data/output", exist_ok=True)
    os.makedirs("logs", exist_ok=True)

    logger.info("=" * 55)
    logger.info("INICIO — Automatización ERP (Paso 1 + Paso 2 + Paso 3)")
    logger.info(f"Excel unificado: {EXCEL_UNIFICADO}")
    logger.info("=" * 55)

    ejecutar_paso1 = args.paso in (None, 1)
    ejecutar_paso2 = args.paso in (None, 2)
    ejecutar_paso3 = args.paso in (None, 3)

    driver = crear_driver()

    try:
        # ════════════════════════════════════════════════════
        #  LOGIN — navega al ERP y autentica automáticamente.
        #  Tras el login el ERP redirige a su página principal
        #  con el menú ya disponible.
        # ════════════════════════════════════════════════════
        logger.info("── Login automático ────────────────────────────────")
        try:
            # Login sin url_destino: dejar que el ERP redirija a su home
            hacer_login(driver, url_destino=None)
            # El home del ERP no tiene menú visible todavía.
            # La hamburguesa se abre en navegar_a_*() antes de cada paso.
            logger.info("── Login completado — en página home ───────────")
        except LoginFallidoError as exc:
            logger.critical(f"[Login] Fallo: {exc}")
            print(f"\n  ✘  Login fallido: {exc}")
            print("  → Verifica ERP_USUARIO y ERP_PASSWORD en tu archivo .env\n")
            sys.exit(1)

        # ════════════════════════════════════════════════════
        #  PASO 1 — Crear registros
        #  Navega por menú: INGENIERIA → Materiales → Crear registro
        # ════════════════════════════════════════════════════
        if ejecutar_paso1:
            logger.info("── PASO 1: Carga de registros ──────────────────────")
            try:
                registros_p1 = cargar_datos(EXCEL_UNIFICADO)
            except Exception as exc:
                logger.critical(f"[Paso 1] No se pudo cargar el Excel: {exc}")
                sys.exit(1)

            if not registros_p1:
                logger.warning("[Paso 1] Sin registros válidos.")
            else:
                verificar_reanudacion("data/progress.json", "Paso 1")
                try:
                    navegar_a_crear_registro(driver)
                except Exception as exc:
                    logger.error(
                        f"[Paso 1] Error al navegar por el menú: {exc}\n"
                        f"  → El navegador permanece abierto. Revisa la pantalla.\n"
                        f"  → Cierra cualquier popup de Chrome y presiona ENTER para reintentar."
                    )
                    input("  → ENTER para reintentar la navegación: ")
                    try:
                        navegar_a_estructura_producto(driver)
                    except Exception as exc2:
                        logger.error(
                            f"[Paso 1] Reintento fallido: {exc2}\n"
                            f"  → El navegador sigue abierto. Revisa manualmente."
                        )
                        input("  → Presiona ENTER para continuar de todos modos: ")
                procesar_registros(driver, registros_p1)
                logger.info("── PASO 1 completado ───────────────────────────")

        # ════════════════════════════════════════════════════
        #  PASO 2 — Estructura de producto
        #  Navega por menú: INGENIERIA → Estructura productos → Estructura producto
        # ════════════════════════════════════════════════════
        if ejecutar_paso2:
            logger.info("── PASO 2: Estructura de producto ──────────────────")
            try:
                registros_p2 = cargar_datos_paso2(EXCEL_UNIFICADO)
            except Exception as exc:
                logger.critical(f"[Paso 2] No se pudo cargar el Excel: {exc}")
                sys.exit(1)

            if not registros_p2:
                logger.warning("[Paso 2] Sin registros válidos.")
            else:
                from core.procesador_paso2 import CHECKPOINT_PASO2
                verificar_reanudacion(CHECKPOINT_PASO2, "Paso 2")
                try:
                    navegar_a_estructura_producto(driver)
                except Exception as exc:
                    logger.error(
                        f"[Paso 2] Error al navegar por el menú: {exc}\n"
                        f"  → El navegador permanece abierto. Revisa la pantalla.\n"
                        f"  → Cierra cualquier popup de Chrome y presiona ENTER para reintentar."
                    )
                    input("  → ENTER para reintentar la navegación: ")
                    try:
                        navegar_a_estructura_producto(driver)
                    except Exception as exc2:
                        logger.error(
                            f"[Paso 2] Reintento fallido: {exc2}\n"
                            f"  → El navegador sigue abierto. Revisa manualmente."
                        )
                        input("  → Presiona ENTER para continuar de todos modos: ")
                procesar_paso2(driver, registros_p2)
                logger.info("── PASO 2 completado ───────────────────────────")

        # ════════════════════════════════════════════════════
        #  PASO 3 — Materia Prima (misma página que Paso 2)
        #  Si viene del Paso 2 ya está en la página correcta.
        #  Si se ejecuta solo, navega por menú igual que Paso 2.
        # ════════════════════════════════════════════════════
        if ejecutar_paso3:
            logger.info("── PASO 3: Materia Prima ────────────────────────────")
            try:
                registros_p3 = cargar_datos_paso3(EXCEL_UNIFICADO)
            except Exception as exc:
                logger.critical(f"[Paso 3] No se pudo cargar el Excel: {exc}")
                sys.exit(1)

            if not registros_p3:
                logger.warning("[Paso 3] Sin registros válidos.")
            else:
                from core.procesador_paso3 import CHECKPOINT_PASO3
                verificar_reanudacion(CHECKPOINT_PASO3, "Paso 3")
                # Si viene del Paso 2, ya estamos en la página correcta — no navegar.
                # Solo navegar si el Paso 3 se ejecuta de forma independiente.
                if not ejecutar_paso2:
                    try:
                        navegar_a_estructura_producto(driver)
                    except Exception as exc:
                        logger.error(
                            f"[Paso 3] Error al navegar por el menú: {exc}\n"
                            f"  → El navegador permanece abierto. Revisa la pantalla.\n"
                            f"  → Cierra cualquier popup y presiona ENTER para reintentar."
                        )
                        input("  → ENTER para reintentar la navegación: ")
                        try:
                            navegar_a_estructura_producto(driver)
                        except Exception as exc2:
                            logger.error(
                                f"[Paso 3] Reintento fallido: {exc2}\n"
                                f"  → El navegador sigue abierto. Revisa manualmente."
                            )
                            input("  → ENTER para continuar de todos modos: ")
                else:
                    logger.info("[Paso 3] Recargando página para estado limpio antes del Paso 3.")
                    import time
                    from utils.helpers import esperar_pagina_lista
                    from core.menu_navegacion import ANCLA_PASO3
                    # Recargar la página con F5 para limpiar el estado del DOM
                    # sin perder la sesión del ERP
                    driver.refresh()
                    time.sleep(3)
                    try:
                        esperar_pagina_lista(driver, ancla_id=ANCLA_PASO3, timeout=TIMEOUT + 15)
                        logger.info("[Paso 3] Página recargada y lista.")
                    except Exception:
                        logger.warning("[Paso 3] Página no estable tras refresh — esperando 5s.")
                        time.sleep(5)
                try:
                    procesar_paso3(driver, registros_p3)
                except Exception as exc:
                    logger.error(f"[Paso 3] Error durante procesamiento: {exc}", exc_info=True)
                logger.info("── PASO 3 completado ───────────────────────────")

    except KeyboardInterrupt:
        logger.warning("Interrumpido por el usuario (Ctrl+C). Progreso guardado.")
        print("\n  Ejecuta 'python main.py --paso X' para reanudar.")

    except Exception as exc:
        logger.critical(f"Error inesperado: {exc}", exc_info=True)

    finally:
        cerrar_driver(driver)
        logger.info("FIN")
        print("\n  Reportes generados:")
        if ejecutar_paso1: print("    Paso 1 → data/output/reporte_resultado.xlsx")
        if ejecutar_paso2: print("    Paso 2 → data/output/reporte_paso2.xlsx")
        if ejecutar_paso3: print("    Paso 3 → data/output/reporte_paso3.xlsx")


if __name__ == "__main__":
    main()
