# ============================================================
#  core/excel_reader_paso5.py
#  Lee sub_productos.xlsx para el Paso 5.
#
#  Columnas requeridas (mínimas):
#    Col A (Nivel):      0 = nuevo subproducto | vacío = pieza o MP
#    Col C (Padre):      código pieza (COMPONENTE) | vacío = es MP
#    Col D (MP):         código de la MP
#    Col F (Proceso):    subarea para COMPONENTES (ENSA, SOLD)
#    Col G (Coef CF):    cantidad del componente
#    Col H (Cortes):     unidad (M, KG, UND...)
#    Col I (Consumo):    cantidad de la MP
#    Col K (Transforma): subarea para MATERIA PRIMA (ENSA, SOLD, PINT, EMPQ, DSGR)
# ============================================================

import logging
import pandas as pd

logger = logging.getLogger("erp_automation")

EXCEL_PASO5 = "data/input/sub_productos.xlsx"

# Subarea para COMPONENTES (piezas) — solo dos casos
PROCESO_COMP_MAP = {
    "ENSA": "ENSAMBLE",
    "SOLD": "SOLDADURA",
}

# Subarea para MATERIA PRIMA — desde col K Transforma
TRANSFORMA_MP_MAP = {
    "ENSA": "ENSAMBLE",
    "SOLD": "SOLDADURA",
    "PINT": "PINTURA",
    "EMPQ": "EMPAQUE",
    "DSGR": "DISENO GRAFICO",
    "CERR": "TROQUELADO, CERRAJERIA",
    "LAMI": "ENSAMBLE",
    "LASE": "ENSAMBLE",
    "MECA": "ENSAMBLE",
    "PREP": "ENSAMBLE",
}

# Exportar para uso en formulario
PROCESO_SUBAREA_MAP = TRANSFORMA_MP_MAP


def _normalizar_consumo(val) -> str:
    if not val or str(val).strip() in ("", "nan"):
        return "0"
    try:
        num = float(str(val).replace(",", "."))
        resultado = f"{num:f}".rstrip("0").rstrip(".")
        return resultado.replace(".", ",")
    except ValueError:
        return str(val).strip()


def cargar_datos_paso5(ruta: str = EXCEL_PASO5) -> list[dict]:
    """
    Parsea sub_productos.xlsx y retorna lista de subproductos.

    Reglas:
      Nivel=0          → nuevo subproducto (col C = código padre)
      Nivel="" + col C → COMPONENTE, subarea de col F (Proceso)
      Nivel="" + col C vacía + col D → MP directa, subarea de col K (Transforma)
    """
    logger.info(f"[Paso 5] Cargando: {ruta}")

    try:
        df = pd.read_excel(ruta, dtype=str, engine="openpyxl", header=0)
    except Exception as exc:
        logger.error(f"[Paso 5] Error leyendo {ruta}: {exc}")
        raise

    df.columns = [str(c).strip() for c in df.columns]
    df = df.fillna("")
    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()

    # Verificar columnas mínimas
    requeridas = {"Nivel", "Padre", "MP", "Proceso", "Coef CF", "Cortes", "Consumo"}
    faltantes  = requeridas - set(df.columns)
    if faltantes:
        raise ValueError(
            f"[Paso 5] Columnas faltantes en '{ruta}': {faltantes}\n"
            f"  Encontradas: {list(df.columns)}"
        )

    # Transforma puede no existir si se eliminó la columna — usar Proceso como fallback
    tiene_transforma = "Transforma" in df.columns

    registros = []
    actual    = None

    for _, row in df.iterrows():
        nivel      = row.get("Nivel", "").strip()
        padre      = row.get("Padre", "").strip()
        mp         = row.get("MP", "").strip()
        proceso    = row.get("Proceso", "").strip().upper()
        coef       = _normalizar_consumo(row.get("Coef CF", ""))
        cortes     = row.get("Cortes", "").strip().upper()
        consumo    = _normalizar_consumo(row.get("Consumo", ""))
        transforma = row.get("Transforma", "").strip().upper() if tiene_transforma else proceso

        # ── Nivel = 0 → nuevo subproducto ────────────────────
        if nivel == "0":
            actual = {"padre": padre, "componentes": [], "mp_directas": []}
            registros.append(actual)
            # Si la misma fila del subproducto tiene una MP directa — capturarla
            if mp:
                subarea_mp = TRANSFORMA_MP_MAP.get(
                    row.get("Transforma", "").strip().upper() if tiene_transforma
                    else proceso, "ENSAMBLE"
                )
                actual["mp_directas"].append({
                    "mp":      mp,
                    "subarea": subarea_mp,
                    "consumo": consumo,
                    "cortes":  cortes,
                })
            continue

        if actual is None:
            continue

        # ── Cualquier otro valor (vacío, 2, 3, 4...) → pieza o MP ──
        if nivel == "" or (nivel != "0"):
            if padre:
                # Col C tiene valor → COMPONENTE
                # Subarea desde col F (Proceso): solo ENSA o SOLD
                subarea_comp = PROCESO_COMP_MAP.get(proceso, "SOLDADURA")
                actual["componentes"].append({
                    "codigo_antiguo": padre,
                    "coef":           coef,
                    "subarea":        subarea_comp,
                })
            elif mp:
                # Col C vacía + col D con valor → MP directa
                # Subarea desde col K (Transforma)
                subarea_mp = TRANSFORMA_MP_MAP.get(transforma, "ENSAMBLE")
                actual["mp_directas"].append({
                    "mp":      mp,
                    "subarea": subarea_mp,
                    "consumo": consumo,
                    "cortes":  cortes,
                })

    total_comp = sum(len(r["componentes"]) for r in registros)
    total_mp   = sum(len(r["mp_directas"])  for r in registros)
    logger.info(
        f"[Paso 5] {len(registros)} subproductos | "
        f"{total_comp} componentes | {total_mp} MP directas"
    )
    return registros
