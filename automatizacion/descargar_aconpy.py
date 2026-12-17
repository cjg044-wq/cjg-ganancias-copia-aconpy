"""
Descarga de Aconpy el Libro IVA discriminado (ventas y compras) de los clientes configurados.

Cómo funciona:
1. Abre un Chrome con perfil propio (queda guardado en config "perfil_navegador"),
   así la sesión de Aconpy se recuerda entre corridas. Si no hay sesión, espera
   a que ingreses con tu usuario y clave en esa ventana. Si guardaste el usuario y la
   clave con `guardar_clave_aconpy.py` (quedan en el Administrador de credenciales de
   Windows, «EstudioCJG Aconpy»), ingresa solo.
2. Lee de "Mis clientes" la relación CUIT -> ID interno de Aconpy y el token de la sesión.
3. Baja cada libro con la misma URL que usa el botón "Exportar excel"
   (excel/facturas_discriminadas, tfac_id 2 = ventas, 1 = compras).
"""
import datetime, json, re, sys, calendar
import os
from pathlib import Path
from playwright.sync_api import sync_playwright

APP = "https://app.aconpy.com"
API = "https://admin.aconpy.com/aconpy/excel/facturas_discriminadas"
TIPOS = {"VENTAS": 2, "COMPRAS": 1}


def periodo_mes(aaaamm):
    a, m = int(aaaamm[:4]), int(aaaamm[-2:])
    return datetime.date(a, m, 1), datetime.date(a, m, calendar.monthrange(a, m)[1])


def mes_anterior():
    hoy = datetime.date.today().replace(day=1) - datetime.timedelta(days=1)
    return hoy.strftime("%Y%m")


SERVICIO = "EstudioCJG Aconpy"


def _credenciales():
    """(mail, clave) del Administrador de credenciales de Windows, o None."""
    try:
        import keyring
        mail = keyring.get_password(SERVICIO, "__usuario__")
        clave = keyring.get_password(SERVICIO, mail) if mail else None
        return (mail, clave) if mail and clave else None
    except Exception:
        return None


def _ingresar_solo(page, log):
    cred = _credenciales()
    if not cred:
        return False
    log("Ingresando a Aconpy con el usuario guardado...")
    try:
        page.goto("https://www.aconpy.com/clientes")
        page.fill("input[name=email]", cred[0])
        page.fill("input[name=password]", cred[1])
        page.click("button[type=submit]:has-text('Ingresar')")
        page.wait_for_url(re.compile(r"app\.aconpy\.com"), timeout=60_000)
        return True
    except Exception:
        log("No se pudo ingresar solo (¿cambió la clave o pide un paso extra?).")
        return False


def _logueado(page):
    return "app.aconpy.com" in page.url and page.evaluate("typeof token_admin !== 'undefined' && !!token_admin")


def _abrir_sesion(p, perfil, headless, log):
    """Abre el navegador y deja la sesión iniciada. Devuelve (ctx, page) o None si en modo oculto no pudo entrar solo."""
    ctx = p.chromium.launch_persistent_context(str(perfil), headless=headless, accept_downloads=True)
    page = ctx.pages[0] if ctx.pages else ctx.new_page()
    page.goto(f"{APP}/index.php?panel=usuario_contador_list&items_por_pagina=500")
    if not _logueado(page):
        if not _ingresar_solo(page, log):
            if headless:
                ctx.close()
                return None
            log("Iniciá sesión en Aconpy en la ventana que se abrió (tenés 5 minutos)...")
            if "aconpy.com/clientes" not in page.url:
                page.goto("https://www.aconpy.com/clientes")
            page.wait_for_url(re.compile(r"app\.aconpy\.com"), timeout=300_000)
        page.goto(f"{APP}/index.php?panel=usuario_contador_list&items_por_pagina=500")
        if not _logueado(page):
            raise RuntimeError("No se pudo confirmar la sesión de Aconpy.")
    return ctx, page


def parar_pedido():
    """La app del estudio pide detener creando el archivo que indica CJG_PARAR: se corta entre un cliente y otro."""
    p = os.environ.get("CJG_PARAR")
    return bool(p) and os.path.exists(p)


def ids_clientes(page):
    """{CUIT: id interno de Aconpy} de la pantalla «Mis clientes» (donde queda la página al abrir la sesión)."""
    try:
        page.wait_for_load_state("networkidle", timeout=30_000)
        page.wait_for_selector('[id^="tr_"]', timeout=30_000)
    except Exception:
        pass
    # cada fila de "Mis clientes" tiene id tr_<id interno>; el CUIT se busca en el texto de la fila
    pares = page.evaluate(
        """[...document.querySelectorAll('[id^="tr_"]')].map(r => {
               const t = (r.innerText || '').replace(/(\\d)[-.](?=\\d)/g, '$1');
               const m = t.match(/\\b(\\d{11})\\b/);
               return m ? [m[1], r.id.slice(3)] : null;
           }).filter(Boolean)""")
    ids = {}
    for c, i in pares:
        ids.setdefault(c, i)
    return ids


def descargar(cfg, desde, hasta, cuits=None, log=print, headless=True):
    """headless=True: el navegador trabaja oculto. Si no puede entrar solo (sin clave guardada,
    o Aconpy pide un paso extra), abre la ventana para que ingreses a mano."""
    destino = Path(cfg["carpeta_descargas"]); destino.mkdir(parents=True, exist_ok=True)
    perfil = Path(cfg["perfil_navegador"]); perfil.mkdir(parents=True, exist_ok=True)
    cuits = cuits or list(cfg["clientes"].keys())
    bajados = []
    with sync_playwright() as p:
        ses = _abrir_sesion(p, perfil, headless, log) if headless else None
        if ses is None:
            if headless:
                log("No pude entrar solo a Aconpy: abro la ventana para que ingreses.")
            ses = _abrir_sesion(p, perfil, False, log)
        ctx, page = ses
        token = page.evaluate("token_admin")
        ids = ids_clientes(page)
        if not ids:
            dbg = destino / "aconpy_mis_clientes_debug.html"
            dbg.write_text(page.content(), encoding="utf-8")
            raise RuntimeError(f"No encontré la lista de clientes en Aconpy. Guardé la página en {dbg} para revisarla.")
        log(f"Sesión OK. {len(ids)} clientes en Aconpy.")
        for cuit in cuits:
            if parar_pedido():
                log("Detenido: no se bajan los clientes que faltaban.")
                break
            nombre = cfg["clientes"].get(cuit, {}).get("nombre", cuit)
            cid = ids.get(cuit)
            if not cid:
                log(f"  {nombre}: el CUIT {cuit} no está en 'Mis clientes' de Aconpy.")
                continue
            for tipo, tfac in TIPOS.items():
                url = (f"{API}?filter_fecha_desde={desde:%Y-%m-%d}&filter_fecha_hasta={hasta:%Y-%m-%d}"
                       f"&cuit={cid}&tfac_id={tfac}&es_id=0")
                r = ctx.request.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=120_000)
                ct = r.headers.get("content-type", "")
                if r.status != 200 or "json" in ct:
                    msg = r.text()[:200]
                    log(f"  {nombre} {tipo}: sin archivo ({r.status}) {msg}")
                    continue
                f = destino / f"LIBRO_IVA_DISCRIMINADO_{tipo}_{cuit}_{desde:%Y%m%d}-{hasta:%Y%m%d}.xlsx"
                f.write_bytes(r.body())
                bajados.append(str(f))
                log(f"  {nombre} {tipo}: {f.name} ({len(r.body()):,} bytes)")
        ctx.close()
    return bajados
