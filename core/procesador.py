# ============================================================
#  core/procesador.py
#  Orquesta el procesamiento con reintentos, checkpoint y
#  detección de sesión expirada.
# ============================================================

import logging
import time

from selenium.webdriver.remote.webdriver import WebDriver

from config.settings import (
    URL_ERP, LOGIN_INDICADOR,
    MAX_REINTENTOS, REINTENTO_ESPERA,
)
from core.formulario  import FormularioERP
from core.checkpoint  import cargar_checkpoint, guardar_checkpoint, borrar_checkpoint
from core.reporte     import generar_reporte
from utils.helpers    import sesion_activa
from memoria          import filtrar_no_procesados, registrar_exitosos

logger = logging.getLogger("erp_automation")


def procesar_registros(driver: WebDriver, registros: list[dict]) -> dict:
    """
    Procesa cada registro con:
      - Reanudación desde checkpoint si el proceso fue interrumpido
      - Detección de sesión expirada con pausa para re-login
      - Reintentos automáticos por fila (hasta MAX_REINTENTOS)
      - Captura del mensaje de error real del ERP
      - Reporte Excel al finalizar
    """
    # Filtrar registros ya procesados en memoria
    registros, omitidos = filtrar_no_procesados(
        "paso1", registros, campo_clave="cod_antiguo"
    )
    if not registros:
        logger.info("[Paso 1] Todos los registros ya están en memoria — nada que procesar.")
        return {"exitosos": 0, "fallidos": 0, "errores": []}

    formulario = FormularioERP(driver)
    estado     = cargar_checkpoint()

    inicio_desde = estado["ultimo_indice"] + 1   # 0-based
    total        = len(registros)

    if inicio_desde > 0:
        logger.info(f"Reanudando desde fila {inicio_desde + 1} de {total} "
                    f"({estado['exitosos']} exitosos, {estado['fallidos']} fallidos hasta ahora)")

    for idx in range(inicio_desde, total):
        fila        = registros[idx]
        num_fila    = idx + 1           # para logs (1-based, legible)
        descripcion = fila["descripcion"]
        cod_antiguo = fila["cod_antiguo"]

        logger.info(f"Procesando fila {num_fila}/{total} — {descripcion!r}")

        # ── Verificar sesión antes de cada fila ─────────────
        if not sesion_activa(driver, LOGIN_INDICADOR):
            logger.warning("⚠️  Sesión expirada. Inicia sesión nuevamente.")
            print("\n" + "="*55)
            print("  La sesión del ERP expiró. Inicia sesión en el navegador.")
            print("  Luego presiona ENTER para continuar.")
            print("="*55)
            input("  → Presiona ENTER: ")
            driver.get(URL_ERP)
            time.sleep(2)

        # ── Reintentos por fila ──────────────────────────────
        exito  = False
        detalle = ""

        for intento in range(1, MAX_REINTENTOS + 1):
            try:
                formulario.click_crear()
                formulario.esperar_formulario()
                formulario.llenar_descripcion(descripcion)
                formulario.seleccionar_tipo_registro()
                formulario.llenar_codigo_antiguo(cod_antiguo)
                formulario.click_guardar()
                formulario.confirmar_dialogo_si()  # diálogo '¿Desea guardar? → Si'

                exito, detalle = formulario.obtener_resultado()

                if exito:
                    break   # salir del loop de reintentos
                else:
                    # Error reportado por el ERP — no reintentar (dato inválido)
                    logger.warning(f"ERP rechazó fila {num_fila}: {detalle}")
                    break

            except Exception as exc:
                detalle = str(exc)
                logger.warning(f"Intento {intento}/{MAX_REINTENTOS} fallido en fila {num_fila}: {exc}")

                if intento < MAX_REINTENTOS:
                    _recuperar_estado(driver)
                    time.sleep(REINTENTO_ESPERA)
                else:
                    logger.error(f"Error en fila {num_fila} tras {MAX_REINTENTOS} intentos: {exc}")

        # ── Registrar resultado ──────────────────────────────
        if exito:
            logger.info(f"✔ Registro creado — fila {num_fila}")
            estado["exitosos"] += 1
        else:
            logger.error(f"✘ Error en fila {num_fila} — {descripcion!r}: {detalle}")
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila":        num_fila,
                "descripcion": descripcion,
                "cod_antiguo": cod_antiguo,
                "error":       detalle,
            })

        # Guardar checkpoint después de cada fila
        estado["ultimo_indice"] = idx
        guardar_checkpoint(estado)

    # ── Finalizar ────────────────────────────────────────────
    # Guardar exitosos en memoria
    codigos_ok = [
        r["cod_antiguo"] for r in registros
        if not any(e["fila"] == registros.index(r)+1 for e in estado["errores"])
    ]
    registrar_exitosos("paso1", codigos_ok)

    generar_reporte(registros, estado["errores"])
    borrar_checkpoint()
    _imprimir_resumen(estado, total)
    return estado


def _recuperar_estado(driver: WebDriver) -> None:
    """Envía Escape para cerrar modales/diálogos abiertos."""
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.common.action_chains import ActionChains
    try:
        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
    except Exception:
        pass


def _imprimir_resumen(estado: dict, total: int) -> None:
    logger.info("=" * 55)
    logger.info("RESUMEN FINAL")
    logger.info(f"  Total filas   : {total}")
    logger.info(f"  ✔ Exitosos    : {estado['exitosos']}")
    logger.info(f"  ✘ Fallidos    : {estado['fallidos']}")
    if estado["errores"]:
        logger.info("  Filas con error:")
        for e in estado["errores"]:
            logger.info(f"    Fila {e['fila']:>4}: {e['descripcion'][:30]} → {e['error'][:60]}")
    logger.info("=" * 55)
    logger.info(f"Reporte detallado: data/output/reporte_resultado.xlsx")
