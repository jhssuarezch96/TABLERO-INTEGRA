# ============================================================
#  utils/pausa.py
#  Sistema de pausa interactiva durante la ejecución.
#  Uso: llamar verificar_pausa() en cualquier punto del flujo.
#  Para pausar: crear el archivo "data/PAUSA" durante ejecución.
# ============================================================

import logging
import os
import time

logger = logging.getLogger("erp_automation")

ARCHIVO_PAUSA = "data/PAUSA"


def pausar() -> None:
    """Crea el archivo de pausa para detener el proceso en el próximo checkpoint."""
    os.makedirs("data", exist_ok=True)
    open(ARCHIVO_PAUSA, "w").close()
    print("\n  ⏸  Pausa solicitada — el proceso se detendrá en el próximo punto seguro.")


def reanudar() -> None:
    """Elimina el archivo de pausa."""
    if os.path.exists(ARCHIVO_PAUSA):
        os.remove(ARCHIVO_PAUSA)
        print("\n  ▶  Pausa liberada.")


def verificar_pausa(mensaje: str = "") -> None:
    """
    Verifica si existe el archivo de pausa.
    Si existe, detiene la ejecución y espera a que el usuario presione ENTER.
    Llamar en cualquier punto seguro del flujo (entre registros, entre tabs, etc.)
    """
    if not os.path.exists(ARCHIVO_PAUSA):
        return

    logger.warning("⏸  PAUSA ACTIVA — proceso detenido en punto seguro.")
    if mensaje:
        logger.info(f"  Contexto: {mensaje}")

    print("\n" + "="*55)
    print("  ⏸  PROCESO EN PAUSA")
    if mensaje:
        print(f"  Contexto: {mensaje}")
    print("  Puedes interactuar con el ERP manualmente.")
    print("  Cuando estés listo, presiona ENTER para continuar.")
    print("="*55)
    input("  → ENTER para continuar: ")

    reanudar()
    logger.info("▶  Reanudando proceso...")
    time.sleep(1)