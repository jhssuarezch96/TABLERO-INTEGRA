# ============================================================
#  generar_reporte.py
#  Regenera cualquier reporte de auditoría desde el checkpoint.
#
#  Uso:
#    python generar_reporte.py --paso 1
#    python generar_reporte.py --paso 2
#    python generar_reporte.py --paso 3
# ============================================================

import argparse
import json
import os
import sys

parser = argparse.ArgumentParser()
parser.add_argument("--paso", type=int, choices=[1, 2, 3], required=True)
args = parser.parse_args()

CHECKPOINTS = {
    1: "data/progress.json",
    2: "data/progress_paso2.json",
    3: "data/progress_paso3.json",
}

cp_path = CHECKPOINTS[args.paso]

if not os.path.exists(cp_path):
    print(f"  ✘ No se encontró checkpoint en: {cp_path}")
    print(f"  → El proceso del Paso {args.paso} ya finalizó y el checkpoint fue borrado.")
    print(f"  → Si tienes el reporte Excel anterior, ya contiene toda la información.")
    sys.exit(1)

with open(cp_path, "r", encoding="utf-8") as f:
    estado = json.load(f)

print(f"  Checkpoint encontrado: {estado['exitosos']} exitosos, {estado['fallidos']} fallidos")
print(f"  Regenerando reporte Paso {args.paso}...")

if args.paso == 1:
    from core.excel_reader import cargar_datos
    from config.settings import EXCEL_PATH
    from core.reporte import generar_reporte
    registros = cargar_datos(EXCEL_PATH)
    generar_reporte(registros, estado["errores"])
    print("  ✔ Reporte generado: data/output/reporte_resultado.xlsx")

elif args.paso == 2:
    from core.excel_reader_paso2 import cargar_datos_paso2
    from core.procesador_paso2 import _generar_reporte_paso2
    registros = cargar_datos_paso2()
    _generar_reporte_paso2(registros, estado["errores"])
    print("  ✔ Reporte generado: data/output/reporte_paso2.xlsx")

elif args.paso == 3:
    from core.excel_reader_paso3 import cargar_datos_paso3
    from core.procesador_paso3 import _generar_reporte_paso3
    registros = cargar_datos_paso3()
    _generar_reporte_paso3(registros, estado["errores"])
    print("  ✔ Reporte generado: data/output/reporte_paso3.xlsx")