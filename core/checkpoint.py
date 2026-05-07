# ============================================================
#  core/checkpoint.py
#  Guarda y recupera el progreso para poder reanudar
#  una ejecución interrumpida sin reprocesar filas ya hechas.
# ============================================================

import json
import logging
import os

from config.settings import CHECKPOINT_PATH

logger = logging.getLogger("erp_automation")


def cargar_checkpoint() -> dict:
    """
    Lee el archivo de progreso. Si no existe, retorna estado inicial.
    Estructura:
    {
        "ultimo_indice": 42,          <- última fila procesada (base 0)
        "exitosos": 40,
        "fallidos": 2,
        "errores": [{"fila": 5, ...}]
    }
    """
    if not os.path.exists(CHECKPOINT_PATH):
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}

    try:
        with open(CHECKPOINT_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        logger.info(f"Checkpoint encontrado — reanudando desde fila {data['ultimo_indice'] + 2}")
        return data
    except Exception as exc:
        logger.warning(f"No se pudo leer el checkpoint, iniciando desde el principio: {exc}")
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}


def guardar_checkpoint(estado: dict) -> None:
    """Persiste el estado actual en disco."""
    os.makedirs(os.path.dirname(CHECKPOINT_PATH), exist_ok=True)
    try:
        with open(CHECKPOINT_PATH, "w", encoding="utf-8") as f:
            json.dump(estado, f, ensure_ascii=False, indent=2)
    except Exception as exc:
        logger.error(f"No se pudo guardar el checkpoint: {exc}")


def borrar_checkpoint() -> None:
    """Elimina el checkpoint al finalizar exitosamente."""
    if os.path.exists(CHECKPOINT_PATH):
        os.remove(CHECKPOINT_PATH)
        logger.info("Checkpoint eliminado — proceso completado.")
