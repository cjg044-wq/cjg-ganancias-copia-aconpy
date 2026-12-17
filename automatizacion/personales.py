"""
Hoja PERSONALES (16/12/2026, pedido por Cristian).

Las compras de proveedores clasificados PERSONALES o NO CORRESPONDE en «Clasif Prov» (categoría de Ganancias, col. R,
o de IVA, col. S) no van a Compras: se guardan en la hoja PERSONALES, en los dos Excel (ACONPY y ACTUAL).

- Al cargar un libro, esas compras van directo a PERSONALES.
- Si un proveedor se clasifica después, en la carga siguiente sus compras pasan de Compras a PERSONALES.
- «Estado en Aconpy» sale del propio libro del mes: si el comprobante vino en el libro, «En Aconpy»; si ya no viene, «Eliminada».
  «A verificar»: pasó de un mes cuyo libro no se bajó en esa corrida; «No cargada»: nunca estuvo en Aconpy.
- Borrarlas de Aconpy (no se puede deshacer) es un paso aparte que confirma Cristian desde la app del estudio
  (Ganancias e IVA > Personales) o con:
      python personales.py                      -> lista las que siguen en Aconpy (no borra nada)
      python personales.py --borrar lista.json  -> borra solo las de la lista ({"CUIT": ["FC|A|7|21272|20123456789", ...]})
"""
import datetime, json, re, sys
from pathlib import Path

HOJA = "PERSONALES"
COLS = ["Mes contable", "Fecha", "Tipo", "Comprobante", "Proveedor", "Cond.", "CUIT", "Neto 21%", "IVA 21%", "Neto 10,5%",
        "IVA 10,5%", "Neto 27%", "IVA 27%", "Otros Netos", "Otros IVA's", "Perc. IVA", "Perc. IIBB", "Imp. Internos",
        "Perc. Gcias", "Otras Perc.", "No grav./Exento", "Total", "Categoría", "Origen", "Estado en Aconpy", "Actualizado"]
TITULO = ("PERSONALES: compras que no van a la liquidación (proveedor clasificado PERSONALES o NO CORRESPONDE en Clasif Prov)")
FILA1 = 3
NCOLS = len(COLS)
MAX_PERS = 5000
C_CAT, C_ORIGEN, C_ESTADO, C_ACT = 22, 23, 24, 25
EN_ACONPY, ELIMINADA, NO_CARGADA, A_VERIFICAR = "En Aconpy", "Eliminada", "No cargada", "A verificar"


def es_personal(*categorias):
    for c in categorias:
        t = str(c or "").strip().upper()
        if t in ("PERSONAL", "PERSONALES") or t.startswith("NO CORRESPOND"):
            return True
    return False


def nombre_norm(v):
    return re.sub(r"\s+", " ", str(v or "")).strip().upper()


def _txt(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v)


def _n(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def _fecha(v):
    if isinstance(v, datetime.datetime):
        return v
    m = re.match(r"^'?(\d{2})/(\d{2})/(\d{4})", str(v or "").strip())
    return datetime.datetime(int(m[3]), int(m[2]), int(m[1])) if m else None


def _clase(tipo):
    t = str(tipo or "").strip().upper()
    if t.startswith(("NC", "N/C")):
        return "NC"
    if t.startswith(("ND", "N/D")):
        return "ND"
    return "FC"


def clave(tipo, letra, numero, cuit):
    """«clase|letra|pv|número|cuit», igual para el formato de Aconpy y el de Holistor. None si no hay número."""
    t = _txt(numero).strip()
    if "-" in t:
        pv, nro = [re.sub(r"\D", "", x) for x in t.split("-")[-2:]]
    else:
        d = re.sub(r"\D", "", t)
        pv, nro = d[:-8], d[-8:]
    if not nro:
        return None
    c = re.sub(r"\D", "", _txt(cuit))
    return "|".join([_clase(tipo), str(letra or "").strip().upper(), str(int(pv or 0)), str(int(nro)), c])


def clave_fila(r):
    """Clave de una fila con el formato de Aconpy (mes, fecha, tipo, número, proveedor, cond., CUIT…)."""
    if not r[2] or not r[3]:
        return None
    t = str(r[2]).strip()
    return clave(t, t[-1:], r[3], r[6])


def clave_holistor(r):
    if not r[2] or not r[4]:
        return None
    return clave(r[2], r[3], r[4], r[6])


def clasif(wb):
    """{proveedor: categoría} de los clasificados PERSONALES / NO CORRESPONDE en la hoja Clasif Prov del libro abierto."""
    if not wb.tiene_hoja("Clasif Prov"):
        return {}
    vals, _ = wb.bloque("Clasif Prov", 1, 17, 1500, 3, formulas=False)
    out, vistos = {}, set()
    for p, cg, ci in vals:
        k = nombre_norm(p)
        if not k or k in vistos:              # BUSCARV toma la primera aparición
            continue
        vistos.add(k)
        if es_personal(cg, ci):
            out[k] = str(cg if es_personal(cg) else ci).strip().upper()
    return out


def clasif_archivo(path):
    """Lo mismo, leyendo el archivo guardado (para unir la clasificación de los dos Excel del cliente)."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if "Clasif Prov" not in wb.sheetnames:
            return {}
        ws = wb["Clasif Prov"]
        ws.reset_dimensions()
        out, vistos = {}, set()
        for r in ws.iter_rows(min_col=17, max_col=19, values_only=True):
            r = tuple(r) + (None,) * 3
            k = nombre_norm(r[0])
            if not k or k in vistos:
                continue
            vistos.add(k)
            if es_personal(r[1], r[2]):
                out[k] = str(r[1] if es_personal(r[1]) else r[2]).strip().upper()
        return out
    finally:
        wb.close()


def _trasladar(f, de, a):
    return re.sub(r"(?<![A-Za-z0-9_$!])(\$?[A-Z]{1,3})" + str(de) + r"(?!\d)", lambda m: m.group(1) + str(a), f)


def sacar_filas(wb, hoja, fila1, ncols, nombre_col, nro_col, max_fila, pers, aux=35):
    """Saca de la hoja las filas de proveedores de `pers` y sube las de abajo (solo las columnas de datos: las fórmulas
    auxiliares quedan en su lugar; si alguna auxiliar tiene un valor puesto a mano, sube con su fila). Devuelve los valores."""
    vals, _ = wb.bloque(hoja, fila1, 1, max_fila - fila1 + 1, ncols, formulas=False)
    con = [i for i, r in enumerate(vals) if r[nro_col] not in (None, "")]
    sel = [i for i in con if nombre_norm(vals[i][nombre_col]) in pers]
    if not sel:
        return []
    ini, fin = sel[0], con[-1]
    n, quitar = fin - ini + 1, set(sel)
    v, f = wb.bloque(hoja, fila1 + ini, 1, n, ncols + aux)
    quedan = [i for i in range(n) if ini + i not in quitar]

    def celda(i, j, destino):
        x = f[i][j]
        if isinstance(x, str) and x.startswith("="):
            return _trasladar(x, fila1 + ini + i, fila1 + ini + destino)
        return v[i][j]
    nuevas = [[celda(i, j, k) for j in range(ncols)] for k, i in enumerate(quedan)]
    nuevas += [[None] * ncols for _ in range(n - len(quedan))]
    # columnas auxiliares con algún valor cargado a mano: se mueven junto con su fila
    manuales = [j for j in range(ncols, ncols + aux)
                if any(v[i][j] not in (None, "") and not str(f[i][j] or "").startswith("=") for i in range(n))]
    cols_aux = {}
    for j in manuales:
        base = next((i for i in range(n - 1, -1, -1) if str(f[i][j] or "").startswith("=")), None)
        col = [celda(i, j, k) for k, i in enumerate(quedan)]
        col += [_trasladar(f[base][j], fila1 + ini + base, fila1 + ini + k) if base is not None else None
                for k in range(len(quedan), n)]
        cols_aux[j] = col
    wb.poner_valores(hoja, fila1 + ini, 1, nuevas)
    for j, col in cols_aux.items():
        wb.poner_valores(hoja, fila1 + ini, j + 1, [[x] for x in col])
    return [list(vals[i]) for i in sel]


def de_holistor(filas):
    """Filas de Compras en formato Holistor → formato de la hoja PERSONALES (une las líneas por alícuota)."""
    out = {}
    for r in filas:
        k = clave_holistor(r) or f"?{len(out)}"
        letra = str(r[3] or "").strip().upper()
        neto, iva = _n(r[7]), _n(r[8]) + _n(r[9])
        d = re.sub(r"\D", "", _txt(r[4]))
        g = out.get(k)
        if g is None:
            cuit = re.sub(r"\D", "", _txt(r[6]))
            g = out[k] = [r[0], _fecha(r[1]) or r[1], f"{_clase(r[2])} {letra}".strip(),
                          f"{int(d[:-8] or 0):04d} - {d[-8:]}" if d else _txt(r[4]), r[5], None,
                          int(cuit) if cuit else None] + [0.0] * 15
        if letra in ("B", "C"):
            g[20] += neto + iva
        else:
            tasa = round(iva / neto, 3) if neto else 0
            i = 7 if abs(tasa - .21) < .006 else 9 if abs(tasa - .105) < .006 else 11 if abs(tasa - .27) < .006 else 13
            g[i] += neto
            g[i + 1] += iva
        g[20] += _n(r[10]) + _n(r[11])
        g[19] += _n(r[12])
        g[21] += _n(r[14])
    return [[round(x, 2) if isinstance(x, float) else x for x in g] for g in out.values()]


def leer_hoja(wb):
    """(filas con datos, última fila usada)."""
    if not wb.tiene_hoja(HOJA):
        return [], FILA1 - 1
    vals, _ = wb.bloque(HOJA, FILA1, 1, MAX_PERS, NCOLS, formulas=False)
    ult = FILA1 - 1
    for i, r in enumerate(vals):
        if r[3] not in (None, ""):
            ult = FILA1 + i
    return [list(r) for r in vals[:ult - FILA1 + 1]], ult


def guardar_hoja(wb, nuevas, libros, pers, despues_de, log=print):
    """Agrega a PERSONALES las compras nuevas (sin repetir) y actualiza el estado en Aconpy con los libros del período.
    nuevas: [(fila en formato Aconpy con el mes adelante, origen)]. Devuelve cuántas agregó."""
    hoy = datetime.datetime.combine(datetime.date.today(), datetime.time())
    filas, ult = leer_hoja(wb)
    claves = {clave_fila(r): i for i, r in enumerate(filas)}
    compras = [l for l in libros if l["tipo"] == "compras"]
    en_libro = {clave_fila([None] + list(r)) for l in compras for r in l["filas"]}
    meses = {(l["desde"].year, l["desde"].month) for l in compras}
    cambios = 0
    for i, r in enumerate(filas):
        k, est = clave_fila(r), r[C_ESTADO]
        if k in en_libro:
            nuevo = EN_ACONPY
        elif est in (EN_ACONPY, A_VERIFICAR) and hasattr(r[0], "month") and (r[0].year, r[0].month) in meses:
            nuevo = ELIMINADA if est == EN_ACONPY else NO_CARGADA
        else:
            continue
        if nuevo != est:
            if est == ELIMINADA:
                log(f"  ATENCIÓN: {r[2]} {r[3]} {r[4]} se había eliminado y volvió a aparecer en Aconpy.")
            wb.poner_valores(HOJA, FILA1 + i, C_ESTADO + 1, [[nuevo, hoy]])
            cambios += 1
    agregar = []
    for r, origen in nuevas:
        k = clave_fila(r)
        if k in claves:
            continue
        claves[k] = True
        cat = pers.get(nombre_norm(r[4]), "")
        del_mes = hasattr(r[0], "month") and (r[0].year, r[0].month) in meses
        estado = EN_ACONPY if k in en_libro else NO_CARGADA if del_mes else A_VERIFICAR
        agregar.append(list(r)[:22] + [cat, origen, estado, hoy])
    if agregar:
        if not wb.tiene_hoja(HOJA):
            wb.crear_hoja(HOJA, despues_de)
            wb.poner_valores(HOJA, 1, 1, [[TITULO]])
            wb.poner_valores(HOJA, 2, 1, [COLS])
            wb.formato_personales(HOJA, NCOLS)
        wb.poner_valores(HOJA, ult + 1, 1, agregar)
    if agregar or cambios:
        log(f"  {HOJA}: {len(agregar)} compra(s) agregada(s)"
            + (f", {cambios} con el estado actualizado" if cambios else ""))
    return len(agregar)


def marcar_eliminadas(excel, claves, cfg, log=print):
    """Después de borrarlas en Aconpy: Estado = Eliminada."""
    from cargar_excel import abrir
    wb = abrir(excel)
    try:
        filas, _ = leer_hoja(wb)
        hoy = datetime.datetime.combine(datetime.date.today(), datetime.time())
        n = 0
        for i, r in enumerate(filas):
            if clave_fila(r) in claves and r[C_ESTADO] != ELIMINADA:
                wb.poner_valores(HOJA, FILA1 + i, C_ESTADO + 1, [[ELIMINADA, hoy]])
                n += 1
    except Exception:
        wb.descartar()
        raise
    if n:
        wb.guardar()
    else:
        wb.descartar()
    return n


# ---------------------------------------------------------------- listar / borrar en Aconpy
def leer_archivo(path):
    """Filas de la hoja PERSONALES del archivo guardado."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if HOJA not in wb.sheetnames:
            return []
        ws = wb[HOJA]
        ws.reset_dimensions()
        out = []
        for r in ws.iter_rows(min_row=FILA1, max_col=NCOLS, values_only=True):
            r = list(r) + [None] * (NCOLS - len(r))
            if r[3] not in (None, ""):
                out.append(r)
        return out
    finally:
        wb.close()


# Busca en Compras > Comprobantes (la misma consulta de la pantalla) y devuelve los renglones de la empresa en uso
_JS_BUSCAR = """async ([desde, hasta, texto]) => {
  const g = new URLSearchParams({filter_fecha_cualquiera: 0, filter_fecha_desde: desde, filter_fecha_hasta: hasta, dir_id: '', texto: texto});
  const p = new URLSearchParams({panel: 'comprobantes_compras', pagina: 0, items_por_pagina: 500, controller: '', execute_action: '', texto_busqueda: ''});
  const r = await fetch('/index.php?' + g, {method: 'POST', body: p});
  const d = new DOMParser().parseFromString(await r.text(), 'text/html');
  const c = d.querySelector('#cuit');
  return {empresa: c ? c.value : '', filas: [...d.querySelectorAll('[id^="remove_factura_"]')].map(t =>
    [t.id.slice(15), ...[...t.cells].slice(1, 10).map(x => x.textContent.trim().replace(/\\s+/g, ' '))])};
}"""
# El mismo pedido que hace la pantalla con «Eliminar»: si uno no se puede borrar, Aconpy no borra ninguno
_JS_BORRAR = """async ([ids, empresa]) => {
  const f = new FormData(); f.append('fac_ids', ids.join(',')); f.append('cuit', empresa);
  const r = await fetch(API_ADMIN + 'aconpy/facturas/delete_facturas', {method: 'POST', headers: {'Authorization': 'Bearer ' + token_admin}, body: f});
  return await r.json();
}"""


def _importe(t):
    """«$ 28,215.00» → 28215.0"""
    try:
        return float(re.sub(r"[^\d.\-]", "", t or ""))
    except ValueError:
        return None


def _letras(v):
    return re.sub(r"[^A-Z0-9]", "", nombre_norm(v))        # Aconpy muestra «NU?EZ» por «NUÑEZ»


def elegir_id(fila, filas_web):
    """El comprobante de Aconpy que corresponde a la fila: tienen que coincidir tipo, letra, punto de venta, número,
    proveedor, fecha y total. Devuelve (id, motivo, no_esta); id = None si no hay exactamente uno."""
    clase, letra, pv, nro, _ = clave_fila(fila).split("|")
    fecha = fila[1].strftime("%d/%m/%Y") if hasattr(fila[1], "strftime") else str(fila[1])
    mismos, ok = [], []
    for w in filas_web:
        m = re.match(r"^([A-Z]+)\s*-\s*(\d+)\s*-\s*(\d+)$", w[3])
        if not m or (_clase(w[2]), m[1], int(m[2]), int(m[3])) != (clase, letra, int(pv), int(nro)):
            continue
        mismos.append(w)
        total = _importe(w[9])
        if (w[1] == fecha and _letras(w[4])[:8] == _letras(fila[4])[:8]
                and total is not None and abs(abs(total) - abs(_n(fila[21]))) <= 0.02):
            ok.append(w[0])
    if len(ok) == 1:
        return ok[0], "", False
    if ok:
        return None, f"hay {len(ok)} iguales en Aconpy: borrala a mano", False
    if [w for w in mismos if _letras(w[4])[:8] == _letras(fila[4])[:8]]:
        return None, "en Aconpy está con otra fecha o importe: no se borra, revisala a mano", False
    return None, "no está en Aconpy", True


def borrar_en_aconpy(cfg, pedido, log=print):
    """pedido: {cuit: [claves]}. Borra en Aconpy y marca Eliminada en los dos Excel. Devuelve la cantidad borrada."""
    from playwright.sync_api import sync_playwright
    from descargar_aconpy import APP, _abrir_sesion, ids_clientes, parar_pedido
    perfil = Path(cfg["perfil_navegador"])
    perfil.mkdir(parents=True, exist_ok=True)
    total, resumen = 0, []
    with sync_playwright() as p:
        ses = _abrir_sesion(p, perfil, True, log)
        if ses is None:
            log("No pude entrar solo a Aconpy: abro la ventana para que ingreses.")
            ses = _abrir_sesion(p, perfil, False, log)
        ctx, page = ses
        try:
            ids = ids_clientes(page)
            for cuit, claves in pedido.items():
                if parar_pedido():
                    log("Detenido: no se borran las que faltaban.")
                    break
                cli = cfg["clientes"].get(cuit)
                cid = ids.get(cuit)
                if not cli or not cid:
                    log(f"ERROR: el CUIT {cuit} no está en el config o en 'Mis clientes' de Aconpy.")
                    continue
                log(f"{cli['nombre']}")
                filas = {clave_fila(r): r for r in leer_archivo(cli["excel"])}
                page.goto(f"{APP}/index.ajax.php?controller=add_edit_user&execute_action=edit_cambiar_cuit&_cuit_={cid}")
                page.goto(f"{APP}/index.php?panel=comprobantes_compras")
                borrar, ya_no = {}, []
                for k in claves:
                    r = filas.get(k)
                    if r is None:
                        log(f"  ERROR: {k} no está en la hoja {HOJA}; no se borra.")
                        continue
                    d, h = [(r[1] + datetime.timedelta(days=x)).strftime("%Y-%m-%d") for x in (-5, 5)]
                    w = page.evaluate(_JS_BUSCAR, [d, h, f"{int(k.split('|')[3]):08d}"])
                    if str(w["empresa"]) != str(cid):
                        raise RuntimeError(f"Aconpy está en otra empresa ({w['empresa']}): no se borra nada.")
                    i, motivo, no_esta = elegir_id(r, w["filas"])
                    if i:
                        borrar[i] = k
                    else:
                        log(f"  {r[2]} {r[3]} {r[4]}: {motivo}.")
                        if no_esta:
                            ya_no.append(k)
                hechas = list(ya_no)
                if borrar:
                    if str(page.evaluate("(document.querySelector('#cuit') || {}).value || ''")) != str(cid):
                        raise RuntimeError("Aconpy cambió de empresa: no se borra nada.")
                    res = page.evaluate(_JS_BORRAR, [list(borrar), str(cid)])
                    if res.get("error") is False:
                        for k in borrar.values():
                            r = filas[k]
                            log(f"  Borrada de Aconpy: {r[2]} {r[3]} {r[4]} $ {_n(r[21]):,.2f}")
                        hechas += list(borrar.values())
                        total += len(borrar)
                    else:
                        log(f"  ERROR: Aconpy no borró ninguna: {re.sub('<[^>]+>', ' ', str(res.get('message')))[:300]}")
                resumen.append((cli["nombre"], len(borrar) if len(hechas) > len(ya_no) else 0))
                if hechas:
                    for x in [cli["excel"]] + ([cli["holistor"]["excel"]] if cli.get("holistor") else []):
                        try:
                            marcar_eliminadas(x, set(hechas), cfg, log)
                        except Exception as e:
                            log(f"  ERROR: se borró en Aconpy pero no pude anotarlo en {Path(x).name}: {e} "
                                "(se corrige solo en la próxima actualización del mes).")
        finally:
            ctx.close()
    log("\nResumen:")
    for n, c in resumen:
        log(f"  {n}: {c} compra(s) borrada(s) de Aconpy")
    return total


def main():
    import argparse
    from cargar_excel import cargar_config
    ap = argparse.ArgumentParser()
    ap.add_argument("--borrar", help="JSON con {cuit: [claves]} a borrar de Aconpy")
    a = ap.parse_args()
    cfg = cargar_config()
    if a.borrar:
        pedido = json.loads(Path(a.borrar).read_text(encoding="utf-8"))
        borrar_en_aconpy(cfg, pedido)
        return
    for cuit, c in cfg["clientes"].items():
        try:
            filas = [r for r in leer_archivo(c["excel"]) if r[C_ESTADO] in (EN_ACONPY, A_VERIFICAR)]
        except Exception as e:
            print(f"{c['nombre']}: ERROR {e}")
            continue
        for r in filas:
            print(f"{c['nombre']}: {r[1]:%d/%m/%Y} {r[2]} {r[3]} {r[4]} $ {_n(r[21]):,.2f}  [{clave_fila(r)}]")


if __name__ == "__main__":
    main()
