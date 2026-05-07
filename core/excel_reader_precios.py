# ============================================================
#  excel_reader_precios.py
#  Lee Precios_2026k.xlsx y retorna registros listos para ERP.
#
#  Mapa CONFIRMADO de columnas Excel → campos del formulario:
#
#  Col T (idx 19) → cop_cf_valor   → Cliente Final Pesos Valor
#  Col U (idx 20) → cop_cf_desc    → Cliente Final Pesos Descuento
#  Col V (idx 21) → cop_dist_valor → Canal Dist. Pesos Valor
#                                    Y Empleado Valor (mismo valor)
#  Col X (idx 23) → usd_cf_valor   → Cliente Final Dólares Valor
#  Col Y (idx 24) → usd_cf_desc    → Cliente Final Dólares Descuento
#  Col Z (idx 25) → usd_dist_valor → Canal Dist. Dólares Valor
#  Col AA (idx 26)→ usd_dist_desc  → Canal Dist. Dólares Descuento
#  Col AB (idx 27)→ eur_dist_valor → Canal Dist. Euros Valor
#  Col AC (idx 28)→ eur_dist_desc  → Canal Dist. Euros Descuento
#
#  Col C (idx 2)  → codigo         → Búsqueda código antiguo
#  Col E (idx 4)  → descripcion    → Solo informativo
#
#  Primera fila de datos: fila 10 (índice 9, 0-based)
#  Valores: solo números enteros, sin decimales ni símbolos
# ============================================================

import logging
import os
import re

import pandas as pd

logger = logging.getLogger("erp_automation")

EXCEL_PATH  = (
    r"C:\Users\diseno2mubi\MODELOS_IA\BO_INTEGRA V2 + COMPARADOR"
    r"\data\input\Precios_2026k.xlsx"
)
FILA_INICIO = 9   # índice 0-based de la primera fila de datos (fila 10 Excel)

# Índices de columna (0-based): A=0, B=1, C=2, ...
# Mapa confirmado del HTML real del ERP
# Sufijo campo → Col Excel → Índice 0-based
COL = {
    "codigo":         2,   # C  — Código SIM (búsqueda)
    "descripcion":    4,   # E  — Descripción (informativo)
    "cop_dist_valor": 21,  # V  → cprNumValor_input (Canal Dist Pesos) + j_idt779 (Empleado)
    "usd_dist_valor": 25,  # Z  → j_idt719_input (Canal Dist USD Valor)
    "usd_dist_desc":  26,  # AA → j_idt729_input (Canal Dist USD Desc)
    "eur_dist_valor": 27,  # AB → j_idt734_input (Canal Dist EUR Valor)
    "eur_dist_desc":  28,  # AC → j_idt744_input (Canal Dist EUR Desc)
    "usd_cf_valor":   23,  # X  → j_idt749_input (CF USD Valor)
    "usd_cf_desc":    24,  # Y  → j_idt759_input (CF USD Desc)
    "cop_cf_valor":   19,  # T  → j_idt764_input (CF Pesos Valor)
    "cop_cf_desc":    20,  # U  → j_idt774_input (CF Pesos Desc)
}


def _limpiar_numero(val) -> str:
    """
    Extrae el número entero de una celda con fórmula.
    Elimina: $, USD, COP, EUR, %, puntos de miles, espacios.
    Retorna "0" si no hay valor válido.
    """
    if val is None or (isinstance(val, float) and val != val):
        return "0"
    s = str(val).strip()
    # Quitar símbolos de moneda, texto y espacios
    s = re.sub(r'[^\d,.]', '', s)
    if not s:
        return "0"
    # Resolver separadores: punto de miles vs decimal
    if ',' in s and '.' in s:
        # Formato colombiano: 18.089.000,00 o 18,089,000.00
        if s.index(',') > s.index('.'):
            # Punto = miles, coma = decimal → quitar puntos, tomar antes de coma
            s = s.replace('.', '').split(',')[0]
        else:
            # Coma = miles, punto = decimal → quitar comas, tomar antes de punto
            s = s.replace(',', '').split('.')[0]
    elif ',' in s:
        # Solo coma → puede ser miles o decimal
        partes = s.split(',')
        if len(partes) == 2 and len(partes[1]) == 3:
            s = s.replace(',', '')  # miles
        else:
            s = partes[0]  # decimal → solo parte entera
    elif '.' in s:
        partes = s.split('.')
        if len(partes) > 2 or (len(partes) == 2 and len(partes[1]) == 3):
            s = s.replace('.', '')  # miles
        else:
            s = partes[0]  # decimal → solo parte entera

    try:
        return str(int(float(s)))
    except Exception:
        return "0"


def cargar_precios(ruta: str = EXCEL_PATH) -> list[dict]:
    """
    Carga el Excel de precios y retorna lista de dicts listos para el ERP.

    Returns:
        Lista de dicts con claves:
            codigo, descripcion, fila_excel,
            cop_cf_valor, cop_cf_desc, cop_dist_valor,
            usd_cf_valor, usd_cf_desc,
            usd_dist_valor, usd_dist_desc,
            eur_dist_valor, eur_dist_desc
    """
    logger.info(f"[Precios] Cargando: {ruta}")

    if not os.path.exists(ruta):
        raise FileNotFoundError(f"Archivo de precios no encontrado:\n{ruta}")

    df = pd.read_excel(ruta, header=None, dtype=str)
    logger.info(f"[Precios] Excel cargado: {len(df)} filas × {len(df.columns)} columnas")

    registros      = []
    filas_sin_cod  = 0

    for idx in range(FILA_INICIO, len(df)):
        row = df.iloc[idx]

        # Código antiguo (columna C)
        codigo_raw = row.iloc[COL["codigo"]] if COL["codigo"] < len(row) else None
        codigo = str(codigo_raw).strip() if pd.notna(codigo_raw) else ""
        if not codigo or codigo.lower() in ("nan", "none", ""):
            filas_sin_cod += 1
            continue

        desc_raw = row.iloc[COL["descripcion"]] if COL["descripcion"] < len(row) else ""
        desc = str(desc_raw).strip() if pd.notna(desc_raw) else ""

        def get(key):
            col_idx = COL[key]
            if col_idx >= len(row):
                return "0"
            return _limpiar_numero(row.iloc[col_idx])

        reg = {
            "codigo":          codigo,
            "descripcion":     desc,
            "fila_excel":      idx + 1,
            # Claves coinciden exactamente con _CAMPOS en formulario_precios.py
            "cop_dist_valor":  get("cop_dist_valor"),  # V  → cprNumValor + j_idt779
            "usd_dist_valor":  get("usd_dist_valor"),  # Z  → j_idt719
            "usd_dist_desc":   get("usd_dist_desc"),   # AA → j_idt729
            "eur_dist_valor":  get("eur_dist_valor"),  # AB → j_idt734
            "eur_dist_desc":   get("eur_dist_desc"),   # AC → j_idt744
            "usd_cf_valor":    get("usd_cf_valor"),    # X  → j_idt749
            "usd_cf_desc":     get("usd_cf_desc"),     # Y  → j_idt759
            "cop_cf_valor":    get("cop_cf_valor"),    # T  → j_idt764
            "cop_cf_desc":     get("cop_cf_desc"),     # U  → j_idt774
        }

        logger.debug(
            f"[Precios] Fila {idx+1}: {codigo!r} "
            f"COP={reg['cop_cf_valor']} USD={reg['usd_cf_valor']} EUR={reg['eur_dist_valor']}"
        )
        registros.append(reg)

    logger.info(
        f"[Precios] {len(registros)} registros válidos | "
        f"{filas_sin_cod} filas sin código ignoradas"
    )

    if not registros:
        raise ValueError(f"No se encontraron registros válidos desde fila 10 en:\n{ruta}")

    return registros
