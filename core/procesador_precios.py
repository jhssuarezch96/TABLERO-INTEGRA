# ============================================================
#  procesador_precios.py
#  Orquesta la carga masiva de precios al ERP Integra.
#
#  - Lee Precios_2026k.xlsx (127 registros desde fila 10)
#  - Login con credenciales COMERCIAL del .env
#  - Navega a Estructura de Producto
#  - Por cada registro: busca código → tab COMERCIAL → "+" → llena → guarda
#  - Checkpoint JSON para reanudar si se interrumpe
#  - Reporte Excel de auditoría al finalizar
# ============================================================

import json
import logging
import os
import time
from datetime import datetime

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from excel_reader_precios import cargar_precios, EXCEL_PATH
from formulario_precios import FormularioPrecios
from erp_base import navegar_estructura_producto, cerrar_driver_limpio

logger = logging.getLogger("erp_automation")

CHECKPOINT_FILE = "data/progress_precios.json"
REPORTE_FILE    = "data/output/reporte_precios.xlsx"

# .env keys para perfil comercial
ENV_USUARIO  = "ERP_USUARIO_COM"
ENV_PASSWORD = "ERP_PASSWORD_COM"
# Fallback al perfil de ingeniería si no hay perfil comercial
ENV_USUARIO_FB  = "ERP_USUARIO"
ENV_PASSWORD_FB = "ERP_PASSWORD"


# ══════════════════════════════════════════════════════════════
#  CHECKPOINT
# ══════════════════════════════════════════════════════════════

def _cargar_cp() -> dict:
    if not os.path.exists(CHECKPOINT_FILE):
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}
    try:
        with open(CHECKPOINT_FILE, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}


def _guardar_cp(estado: dict):
    os.makedirs(os.path.dirname(CHECKPOINT_FILE), exist_ok=True)
    with open(CHECKPOINT_FILE, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=2)


def _borrar_cp():
    if os.path.exists(CHECKPOINT_FILE):
        os.remove(CHECKPOINT_FILE)


# ══════════════════════════════════════════════════════════════
#  LOGIN COMERCIAL
# ══════════════════════════════════════════════════════════════

def login_comercial(driver, env: dict, timeout: int = 20) -> None:
    """
    Login con credenciales del perfil COMERCIAL.
    Usa ERP_USUARIO_COM / ERP_PASSWORD_COM del .env.
    Si no existen, usa ERP_USUARIO / ERP_PASSWORD como fallback.
    """
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    url_login = env.get("URL_LOGIN", "")
    usuario   = env.get(ENV_USUARIO) or env.get(ENV_USUARIO_FB, "")
    password  = env.get(ENV_PASSWORD) or env.get(ENV_PASSWORD_FB, "")

    if not usuario or not password:
        raise RuntimeError(
            f"Faltan credenciales comerciales en .env\n"
            f"Agrega: {ENV_USUARIO} y {ENV_PASSWORD}\n"
            f"O verifica: {ENV_USUARIO_FB} y {ENV_PASSWORD_FB}"
        )

    perfil = "COMERCIAL" if env.get(ENV_USUARIO) else "INGENIERIA (fallback)"
    logger.info(f"[Precios] Login con perfil {perfil}: {usuario!r}")

    driver.get(url_login)

    wait = WebDriverWait(driver, timeout)
    try:
        u = wait.until(EC.element_to_be_clickable(
            (By.ID, "frmContent:txt_usuario")))
    except Exception:
        u = wait.until(EC.presence_of_element_located(
            (By.XPATH, "//input[@type='text' and not(@disabled)][1]")))

    u.clear(); u.send_keys(usuario)

    p = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.ID, "frmContent:txt_password")))
    p.clear(); p.send_keys(password)

    btn = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.ID, "frmContent:btn_ingresar")))
    driver.execute_script("arguments[0].click();", btn)

    # Esperar redirección
    import time as _t
    deadline = _t.time() + timeout
    while _t.time() < deadline:
        cur = driver.current_url.lower()
        if "login" not in cur or "interno" in cur:
            break
        try:
            err = driver.find_element(
                By.XPATH,
                "//*[contains(@class,'ui-messages-error')][normalize-space()!='']"
            )
            if err.is_displayed():
                raise RuntimeError(f"ERP rechazó las credenciales: {err.text.strip()}")
        except RuntimeError:
            raise
        except Exception:
            pass
        _t.sleep(0.8)
    else:
        raise RuntimeError(
            f"Timeout de login ({timeout}s). La red interna puede estar lenta."
        )

    logger.info(f"[Precios] ✔ Login exitoso como {perfil}")


# ══════════════════════════════════════════════════════════════
#  PROCESADOR PRINCIPAL
# ══════════════════════════════════════════════════════════════

def procesar_precios(driver, excel_path: str = EXCEL_PATH,
                     env: dict = None) -> dict:
    """
    Carga el Excel y sube todos los precios al ERP.

    Args:
        driver:     WebDriver ya inicializado y logueado
        excel_path: Ruta al archivo Precios_2026k.xlsx
        env:        Dict con variables del .env (para re-login si hay timeout)

    Returns:
        Dict con estadísticas: exitosos, fallidos, errores
    """
    logger.info("[Precios] Cargando registros del Excel…")
    registros = cargar_precios(excel_path)
    total = len(registros)
    logger.info(f"[Precios] {total} registros a procesar.")

    formulario = FormularioPrecios(driver)
    estado     = _cargar_cp()
    inicio     = estado["ultimo_indice"] + 1

    if inicio > 0:
        logger.info(f"[Precios] Reanudando desde registro {inicio + 1}/{total}")

    for i in range(inicio, total):
        reg = registros[i]
        num = i + 1

        logger.info(
            f"[Precios] {num}/{total} — {reg['codigo']!r} "
            f"({reg.get('descripcion','')[:30]})"
        )

        # Navegar a Estructura de Producto antes de cada registro
        try:
            navegar_estructura_producto(driver)
        except Exception as exc:
            logger.error(f"[Precios] Error navegando: {exc}")
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila":    reg["fila_excel"],
                "codigo":  reg["codigo"],
                "error":   f"Navegación fallida: {exc}",
            })
            estado["ultimo_indice"] = i
            _guardar_cp(estado)
            continue

        # Subir precio
        ok, detalle = formulario.subir_precio(reg)

        if ok:
            logger.info(f"[Precios] ✔ {reg['codigo']!r} — {detalle}")
            estado["exitosos"] += 1
        else:
            logger.error(f"[Precios] ✘ {reg['codigo']!r} — {detalle}")
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila":    reg["fila_excel"],
                "codigo":  reg["codigo"],
                "desc":    reg.get("descripcion", ""),
                "error":   detalle,
            })

        estado["ultimo_indice"] = i
        _guardar_cp(estado)

        # Pausa cada 20 registros para no saturar el servidor
        if (i + 1) % 20 == 0:
            logger.info("[Precios] ⏸ Pausa 5s cada 20 registros…")
            time.sleep(5)

    # Generar reporte
    _generar_reporte(registros, estado)
    _borrar_cp()

    logger.info(
        f"[Precios] COMPLETADO — "
        f"{estado['exitosos']} exitosos | {estado['fallidos']} fallidos"
    )
    return estado


# ══════════════════════════════════════════════════════════════
#  REPORTE EXCEL
# ══════════════════════════════════════════════════════════════

def _generar_reporte(registros: list, estado: dict):
    os.makedirs("data/output", exist_ok=True)
    ahora  = datetime.now().strftime("%d/%m/%Y %H:%M")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Precios Subidos"

    borde = Border(*[Side(style="thin", color="BFBFBF")] * 4)
    fill_ok  = PatternFill("solid", fgColor="C6EFCE")
    fill_err = PatternFill("solid", fgColor="FFC7CE")
    fill_hdr = PatternFill("solid", fgColor="1F3864")

    hdrs  = ["#", "Fila Excel", "Código", "Descripción",
             "COP Dist.", "USD Cliente", "COP CF", "USD CF", "USD Emp.",
             "Estado", "Detalle"]
    anchos = [5, 10, 14, 35, 14, 14, 14, 14, 12, 10, 45]

    for ci, (h, w) in enumerate(zip(hdrs, anchos), 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = Font(bold=True, color="FFFFFF", name="Calibri")
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    errores_idx = {e["fila"]: e for e in estado.get("errores", [])}

    for num, reg in enumerate(registros, 1):
        fila_xl = num + 1
        err     = errores_idx.get(reg["fila_excel"])
        fill    = fill_err if err else fill_ok
        estado_txt = "FALLO" if err else "OK"

        vals = [
            num, reg["fila_excel"], reg["codigo"], reg.get("descripcion", ""),
            reg.get("cop_distribuidor", ""), reg.get("usd_cliente", ""),
            reg.get("cop_cf", ""), reg.get("usd_cf", ""), reg.get("usd_empleado", ""),
            estado_txt, err["error"] if err else "",
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=fila_xl, column=ci, value=v)
            c.fill = fill
            c.border = borde
            c.alignment = Alignment(
                vertical="center",
                horizontal="center" if ci in (1, 2, 10) else "left"
            )

    # Resumen
    f = len(registros) + 3
    ws.cell(row=f, column=1, value=f"Fecha: {ahora}")
    ws.cell(row=f+1, column=1, value=f"Total: {len(registros)}")
    ws.cell(row=f+2, column=1, value=f"Exitosos: {estado['exitosos']}")
    ws.cell(row=f+3, column=1, value=f"Fallidos: {estado['fallidos']}")

    wb.save(REPORTE_FILE)
    logger.info(f"[Precios] Reporte guardado: {REPORTE_FILE}")
