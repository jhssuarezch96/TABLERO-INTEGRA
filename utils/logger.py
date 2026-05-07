# ============================================================
#  utils/logger.py
#  Logger centralizado con salida a consola y archivo.
# ============================================================

import logging
import os
from datetime import datetime

LOG_DIR  = "logs"
LOG_FILE = os.path.join(LOG_DIR, f"erp_{datetime.now():%Y%m%d_%H%M%S}.log")


def get_logger(name: str = "erp_automation") -> logging.Logger:
    """
    Devuelve un logger configurado con handlers para consola y archivo.
    Llamar una sola vez desde main.py; el resto de módulos usa
    logging.getLogger(name) directamente.
    """
    os.makedirs(LOG_DIR, exist_ok=True)

    logger = logging.getLogger(name)
    logger.setLevel(logging.DEBUG)

    if logger.handlers:          # evitar duplicados en recargas
        return logger

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)-8s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # ── Consola ──────────────────────────────────────────────
    ch = logging.StreamHandler()
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)

    # ── Archivo ──────────────────────────────────────────────
    fh = logging.FileHandler(LOG_FILE, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)

    logger.addHandler(ch)
    logger.addHandler(fh)

    return logger
