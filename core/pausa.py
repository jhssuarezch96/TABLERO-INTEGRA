# ============================================================
#  utils/pausa.py
#  Freno de mano manual para el proceso de automatizacion.
#
#  Para pausar: crear el archivo data/PAUSA en cualquier momento.
#    Windows:  echo. > data\PAUSA
#    O simplemente crear el archivo con el explorador.
#
#  El proceso se detiene en el proximo punto seguro (entre
#  subproductos, antes de COMPONENTES, antes de MATERIA PRIMA).
#  Presiona ENTER en la terminal para continuar.
# ============================================================

import logging
import os
import time

logger = logging.getLogger("erp_automation")

ARCHIVO_PAUSA = "data/PAUSA"


def verificar_pausa(mensaje: str = "") -> None:
    """
    Verifica si existe el archivo data/PAUSA.
    Si existe, detiene la ejecucion y espera ENTER para continuar.
    """
    if not os.path.exists(ARCHIVO_PAUSA):
        return

    logger.warning("PAUSA ACTIVA — proceso detenido en punto seguro.")
    if mensaje:
        logger.info(f"  Contexto: {mensaje}")

    print("\n" + "=" * 60)
    print("  PROCESO EN PAUSA")
    if mensaje:
        print(f"  Contexto: {mensaje}")
    print()
    print("  Puedes interactuar con el ERP manualmente.")
    print("  Cuando estes listo, presiona ENTER para continuar.")
    print("=" * 60)
    input("  → ENTER para continuar: ")

    # Eliminar archivo de pausa al reanudar
    try:
        os.remove(ARCHIVO_PAUSA)
    except Exception:
        pass

    logger.info("Reanudando proceso...")
    time.sleep(1)
