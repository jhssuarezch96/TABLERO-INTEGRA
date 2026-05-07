#!/usr/bin/env python3
# ============================================================
#  memoria.py
#  Memoria persistente de registros procesados.
#  Se construye desde AHORA — no depende de logs anteriores.
#
#  Archivo: data/memoria/procesados.json
#  {
#    "paso1": ["780174105", "780174112", ...],
#    "paso2": ["780174105", ...],
#    "paso3": ["780174105/1526", ...],   formato: padre/mp
#    "paso4": ["730238", "351309CS", ...],
#    "paso5": ["730238", ...]
#  }
#
#  Uso CLI:
#    python memoria.py --ver
#    python memoria.py --exportar
#    python memoria.py --resetear --paso paso3
#    python memoria.py --resetear --todo
# ============================================================

import json
import os
import argparse
from datetime import datetime

import openpyxl
from openpyxl.styles import PatternFill, Font

MEMORIA_DIR  = "data/memoria"
MEMORIA_PATH = "data/memoria/procesados.json"


# ══════════════════════════════════════════════════════════════
#  Carga y guardado (operación instantánea)
# ══════════════════════════════════════════════════════════════

def cargar_memoria() -> dict:
    os.makedirs(MEMORIA_DIR, exist_ok=True)
    if not os.path.exists(MEMORIA_PATH):
        _crear_memoria_vacia()
    try:
        with open(MEMORIA_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return _estructura_vacia()


def guardar_memoria(memoria: dict) -> None:
    os.makedirs(MEMORIA_DIR, exist_ok=True)
    memoria["ultima_actualizacion"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(MEMORIA_PATH, "w", encoding="utf-8") as f:
        json.dump(memoria, f, ensure_ascii=False, indent=2)


def _estructura_vacia() -> dict:
    return {
        "paso1": [], "paso2": [], "paso3": [],
        "paso4": [], "paso5": [],
        "ultima_actualizacion": ""
    }


def _crear_memoria_vacia() -> None:
    guardar_memoria(_estructura_vacia())


# ══════════════════════════════════════════════════════════════
#  API pública para los procesadores
# ══════════════════════════════════════════════════════════════

def ya_procesado(paso: str, clave: str) -> bool:
    """
    Verifica si una clave ya fue procesada en ese paso.
    Paso 1/2/4/5: clave = código padre
    Paso 3:       clave = "padre/mp"
    """
    memoria = cargar_memoria()
    return clave in memoria.get(paso, [])


def filtrar_no_procesados(paso: str, registros: list,
                           campo_clave: str = "padre",
                           campo_mp: str = None) -> tuple:
    """
    Filtra registros eliminando los ya procesados en memoria.
    Retorna (registros_nuevos, registros_omitidos).

    Para Paso 3: campo_clave="padre", campo_mp="mp"
      → clave compuesta = "padre/mp"
    Para el resto: campo_clave="padre" (o "cod_antiguo" para paso1)
      → clave simple = código
    """
    memoria   = cargar_memoria()
    procesados = set(memoria.get(paso, []))

    if not procesados:
        return registros, []

    nuevos   = []
    omitidos = []
    for reg in registros:
        padre = str(reg.get(campo_clave, "")).strip()
        if campo_mp:
            mp    = str(reg.get(campo_mp, "")).strip()
            clave = f"{padre}/{mp}"
        else:
            clave = padre

        if clave in procesados:
            omitidos.append(reg)
        else:
            nuevos.append(reg)

    if omitidos:
        print(f"  [Memoria] {len(omitidos)} omitidos (ya procesados en {paso}).")
    if nuevos:
        print(f"  [Memoria] {len(nuevos)} nuevos a procesar.")

    return nuevos, omitidos


def registrar_exitosos(paso: str, claves: list) -> None:
    """
    Guarda claves exitosas en memoria al FINAL de cada paso.
    No llamar durante el procesamiento — solo al terminar.
    """
    if not claves:
        return
    memoria   = cargar_memoria()
    existentes = set(memoria.get(paso, []))
    nuevas     = [c for c in claves if c not in existentes]
    if nuevas:
        memoria[paso] = sorted(existentes | set(nuevas))
        guardar_memoria(memoria)
        print(f"  [Memoria] +{len(nuevas)} guardados en {paso}.")


# ══════════════════════════════════════════════════════════════
#  Ver resumen
# ══════════════════════════════════════════════════════════════

def ver_resumen() -> None:
    memoria = cargar_memoria()
    print("\n" + "=" * 50)
    print("  MEMORIA DE REGISTROS PROCESADOS")
    print("=" * 50)
    print(f"  Última actualización: {memoria.get('ultima_actualizacion', 'N/A')}")
    print()
    total = 0
    for paso in ["paso1", "paso2", "paso3", "paso4", "paso5"]:
        n = len(memoria.get(paso, []))
        total += n
        print(f"  {paso.upper()}: {n:,} registros")
    print(f"\n  TOTAL: {total:,} registros en memoria")
    print(f"  Archivo: {MEMORIA_PATH}")
    print("=" * 50)


# ══════════════════════════════════════════════════════════════
#  Exportar a Excel para revisión
# ══════════════════════════════════════════════════════════════

def exportar_excel() -> None:
    memoria = cargar_memoria()
    ruta    = "data/output/memoria_exportada.xlsx"
    os.makedirs("data/output", exist_ok=True)
    ahora   = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    wb  = openpyxl.Workbook()
    ws  = wb.active
    ws.title = "Resumen"

    fill_hdr = PatternFill("solid", fgColor="1F3864")
    fill_alt = PatternFill("solid", fgColor="F5F5F5")

    ws["A1"] = "MEMORIA DE REGISTROS PROCESADOS"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"Exportado: {ahora}"
    ws["A3"] = f"Última actualización: {memoria.get('ultima_actualizacion', 'N/A')}"

    fila = 5
    for paso in ["paso1", "paso2", "paso3", "paso4", "paso5"]:
        codigos = memoria.get(paso, [])
        c = ws.cell(row=fila, column=1,
                    value=f"{paso.upper()} — {len(codigos):,} registros")
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill_hdr
        ws.column_dimensions["A"].width = 35
        fila += 1

        for i, codigo in enumerate(codigos):
            c = ws.cell(row=fila, column=1, value=codigo)
            if i % 2 == 0:
                c.fill = fill_alt
            fila += 1
        fila += 1

    wb.save(ruta)
    print(f"\n  ✔ Memoria exportada: {ruta}")


# ══════════════════════════════════════════════════════════════
#  Resetear
# ══════════════════════════════════════════════════════════════

def resetear(paso: str = None) -> None:
    memoria = cargar_memoria()
    if paso and paso != "todo":
        n = len(memoria.get(paso, []))
        memoria[paso] = []
        guardar_memoria(memoria)
        print(f"  ✔ Memoria de {paso} reseteada ({n} registros eliminados).")
    else:
        conf = input(
            "  ⚠️  Esto borrará TODA la memoria. Escribe 'CONFIRMAR': "
        ).strip()
        if conf == "CONFIRMAR":
            for p in ["paso1", "paso2", "paso3", "paso4", "paso5"]:
                memoria[p] = []
            guardar_memoria(memoria)
            print("  ✔ Toda la memoria reseteada.")
        else:
            print("  Cancelado.")


# ══════════════════════════════════════════════════════════════
#  CLI
# ══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Memoria de registros procesados"
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--ver",      action="store_true", help="Ver resumen")
    group.add_argument("--exportar", action="store_true", help="Exportar a Excel")
    group.add_argument("--resetear", action="store_true", help="Resetear memoria")
    parser.add_argument(
        "--paso", type=str,
        choices=["paso1","paso2","paso3","paso4","paso5","todo"],
        help="Paso específico para --resetear"
    )
    group.add_argument("--eliminar-rango", nargs=2, metavar=("DESDE", "HASTA"),
                       help="Eliminar rango de códigos de la memoria")
    args = parser.parse_args()

    if args.ver:
        ver_resumen()
    elif args.exportar:
        exportar_excel()
    elif args.resetear:
        resetear(args.paso or "todo")
    elif args.eliminar_rango:
        if not args.paso:
            print("  ⚠️  Debes especificar --paso con --eliminar-rango")
        else:
            eliminar_rango(args.paso, args.eliminar_rango[0], args.eliminar_rango[1])

def eliminar_codigos(paso: str, codigos: list[str]) -> None:
    """
    Elimina códigos específicos de la memoria de un paso.
    Útil para forzar reprocesamiento de registros puntuales.
    """
    memoria   = cargar_memoria()
    existentes = set(memoria.get(paso, []))
    a_eliminar = set(codigos)
    no_encontrados = a_eliminar - existentes
    encontrados    = a_eliminar & existentes

    if no_encontrados:
        print(f"  ⚠️  No encontrados en {paso}: {sorted(no_encontrados)}")
    if encontrados:
        memoria[paso] = sorted(existentes - a_eliminar)
        guardar_memoria(memoria)
        print(f"  ✔ Eliminados de {paso}: {sorted(encontrados)}")
    else:
        print(f"  Sin cambios — ningún código encontrado en {paso}.")

def eliminar_rango(paso: str, desde: str, hasta: str) -> None:
    """
    Elimina todos los códigos entre 'desde' y 'hasta' (inclusive)
    de la memoria de un paso. El orden es el del archivo JSON (alfabético).
    """
    memoria   = cargar_memoria()
    existentes = memoria.get(paso, [])

    if desde not in existentes:
        print(f"  ⚠️  Código inicio '{desde}' no encontrado en {paso}.")
        return
    if hasta not in existentes:
        print(f"  ⚠️  Código fin '{hasta}' no encontrado en {paso}.")
        return

    idx_desde = existentes.index(desde)
    idx_hasta = existentes.index(hasta)

    if idx_desde > idx_hasta:
        print(f"  ⚠️  '{desde}' aparece después de '{hasta}' en la lista.")
        print(f"       Invierte el orden o revisa los códigos.")
        return

    a_eliminar = existentes[idx_desde:idx_hasta + 1]
    print(f"  Se eliminarán {len(a_eliminar)} códigos de {paso}:")
    print(f"    Desde: {desde}")
    print(f"    Hasta: {hasta}")
    confirmacion = input("  ¿Confirmar? (s/n): ").strip().lower()
    if confirmacion != "s":
        print("  Cancelado.")
        return

    memoria[paso] = [c for c in existentes if c not in set(a_eliminar)]
    guardar_memoria(memoria)
    print(f"  ✔ {len(a_eliminar)} códigos eliminados de {paso}.")

if __name__ == "__main__":
    main()
