"""
Pasa el Libro IVA discriminado de Aconpy al formato de las hojas Ventas / Compras de Holistor
(archivo de Ganancias "ACTUAL") y lo agrega al final, sin duplicar.

Ventas (A:N): fecha texto | FACTURA/N/C. | letra | nro 13 dígitos | cliente | cuit texto | neto | iva (solo A) |
              iva_recar | concnograv | op_exen | percepcion | deb_fiscal | total
Compras (A:O): mes | fecha texto | cpbte | letra | nro | proveedor | cuit | neto | iva | iva_recar | concnograv |
               op_exen | percepcion | cred_fisca | total
Una compra con varias alícuotas se carga en una línea por alícuota (así la col. V da la alícuota exacta).
Las columnas con fórmulas (Ventas P:Q, Compras Q:X) se completan copiando la fórmula de la fila anterior.
"""
import re, datetime
from cargar_excel import abrir, backup
import personales as PS

CPBTE = {"FC": "FACTURA", "NC": "N/C.", "ND": "N/D."}
FMT_FILA = None


def _cpbte(tipo):
    t = str(tipo).strip().upper()
    return CPBTE.get(t[:2], t[:-2].strip() if len(t) > 2 else t), t[-1]


def _txt(v):
    """Texto de una celda; Excel (xlwings) devuelve los números como float (30123456789.0)."""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v)


def _nro(num, ancho_pv=5):
    pv, nro = [int(re.sub(r"\D", "", x)) for x in str(num).split("-")]
    return pv, nro, f"{pv:0{ancho_pv}d}{nro:08d}"


def _cuit(c):
    d = re.sub(r"\D", "", _txt(c))
    return d.zfill(11) if d else ""


def _n(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):   # celdas con fórmula leídas sin calcular
        return 0.0


def filas_ventas(lib, ancho_pv=5):
    out = []
    for r in lib["filas"]:
        (fecha, tipo, num, razon, cond, cuit, n21, i21, n105, i105, n27, i27, on, oi,
         piva, piibb, impint, pgan, potras, nge, total) = r[:21]
        cp, letra = _cpbte(tipo); pv, nro, d = _nro(num, ancho_pv)
        neto = _n(n21) + _n(n105) + _n(n27) + _n(on); iva = _n(i21) + _n(i105) + _n(i27) + _n(oi)
        perc = _n(piva) + _n(piibb) + _n(impint) + _n(pgan) + _n(potras)
        out.append([fecha.strftime("%d/%m/%Y"), cp, letra, d, razon, _cuit(cuit), round(neto, 2),
                    round(iva, 2) if letra == "A" else 0, 0, 0, round(_n(nge), 2), round(perc, 2), round(iva, 2), round(_n(total), 2)])
    return out


def filas_compras(lib, ancho_pv=5):
    mes = datetime.datetime(lib["desde"].year, lib["desde"].month, 1)
    out = []
    for r in lib["filas"]:
        (fecha, tipo, num, razon, cond, cuit, n21, i21, n105, i105, n27, i27, on, oi,
         piva, piibb, impint, pgan, potras, nge, total) = r[:21]
        cp, letra = _cpbte(tipo); pv, nro, e = _nro(num, ancho_pv)
        m = _n(piva) + _n(piibb) + _n(pgan) + _n(potras)
        if letra in ("B", "C"):
            # B y C: sin crédito fiscal, todo el importe va como neto (igual que en Holistor)
            partes = [(sum(_n(x) for x in (n21, i21, n105, i105, n27, i27, on, oi, nge)), 0.0)]
            k = _n(impint)
        else:
            partes = [(_n(a), _n(b)) for a, b in ((n21, i21), (n105, i105), (n27, i27), (on, oi)) if _n(a) or _n(b)] or [(0.0, 0.0)]
            k = _n(nge) + _n(impint)
        for i, (neto, iva) in enumerate(partes):
            kk, mm = (k, m) if i == 0 else (0.0, 0.0)
            out.append([mes, fecha.strftime("%d/%m/%Y"), cp, letra, e, razon, _cuit(cuit), round(neto, 2), round(iva, 2), 0,
                        round(kk, 2), 0, round(mm, 2), round(iva, 2), round(neto + iva + kk + mm, 2)])
    return out


def _pv_nro(txt):
    d = re.sub(r"\D", "", _txt(txt))
    if len(d) < 9: return None
    return int(d[:-8]), int(d[-8:])


def _fecha_txt(v):
    return v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else str(v or "").strip().lstrip("'")


def _clave_v(row):   # (cpbte, letra, pv, nro, fecha): hay numeraciones de controlador fiscal que se repiten
    p = _pv_nro(row[3])
    if not p or not row[1]: return None
    return (str(row[1]).strip().upper(), str(row[2]).strip().upper()) + p + (_fecha_txt(row[0]),)


def _clave_c(row):   # (pv, nro, cuit, alícuota)
    p = _pv_nro(row[4])
    if not p or not row[2]: return None
    h, i = _n(row[7]), _n(row[8])
    return p + (_cuit(row[6]), round(i / h, 3) if h else 0)


DEF = {"ventas": dict(hoja="Ventas", fila1=2, ncols=14, clave=_clave_v, armar=filas_ventas, formulas=list(range(15, 31))),
       "compras": dict(hoja="Compras", fila1=6, ncols=15, clave=_clave_c, armar=filas_compras, formulas=list(range(16, 31)))}


# fórmulas por defecto cuando la última fila tiene un valor fijo (ej. punto de venta cargado a mano)
DEFECTO = {("ventas", 16): '=+EOMONTH(A{r},-1)+1',
           ("ventas", 17): '=IF($D{r}="","",VALUE(LEFT($D{r},LEN($D{r})-8)))'}


def _trasladar(f, de, a):
    return re.sub(r"(?<![A-Za-z0-9_$])(\$?[A-Z]{1,3})" + str(de) + r"(?!\d)", lambda m: m.group(1) + str(a), f)


def cargar_holistor(libs, conf, cfg, log=print, max_fila=40000, personales=None):
    excel = conf["excel"]
    log(f"  Backup: {backup(excel, cfg)}")
    wb = abrir(excel)
    try:
        total = 0
        pers = {**(personales or {}), **PS.clasif(wb)}
        a_personales = []
        hoja_c = conf.get("hoja_compras", "Compras")
        compras = [l for l in libs if l["tipo"] == "compras"]
        if pers and compras:
            sacadas = PS.sacar_filas(wb, hoja_c, 6, 15, 5, 4, 12000, pers, aux=15)
            a_personales += [(r, hoja_c) for r in PS.de_holistor(sacadas)]
            if a_personales:
                log(f"  {len(a_personales)} compra(s) pasan de {hoja_c} a {PS.HOJA}")
            for lib in compras:
                mes = datetime.datetime(lib["desde"].year, lib["desde"].month, 1)
                a_personales += [([mes] + list(r), "Libro Aconpy") for r in lib["filas"] if PS.nombre_norm(r[3]) in pers]
            libs = [dict(l, filas=[r for r in l["filas"] if PS.nombre_norm(r[3]) not in pers]) if l["tipo"] == "compras" else l
                    for l in libs]
        for lib in libs:
            d = DEF[lib["tipo"]]
            hoja = conf.get(f"hoja_{lib['tipo']}", d["hoja"])
            filas = wb.leer(hoja, d["fila1"], 1, max_fila - d["fila1"] + 1, d["ncols"])
            ult = d["fila1"] - 1; claves = set(); ancho_pv = 5
            col_nro = 3 if lib["tipo"] == "ventas" else 4
            for i, row in enumerate(filas):
                if any(v not in (None, "") for v in row[:5]):
                    ult = d["fila1"] + i
                    k = d["clave"](row)
                    if k: claves.add(k)
                    dig = re.sub(r"\D", "", _txt(row[col_nro]))
                    if len(dig) in (12, 13):      # mismo ancho de punto de venta que lo ya cargado (4 o 5 dígitos)
                        ancho_pv = len(dig) - 8
            armadas = d["armar"](lib, ancho_pv)
            nuevas = []
            for row in armadas:
                k = d["clave"](row)
                if k in claves: continue
                claves.add(k); nuevas.append(row)
            if nuevas:
                fmts = [wb.formato(hoja, ult, c) for c in range(1, d["ncols"] + 1)]
                wb.escribir(hoja, ult + 1, 1, nuevas)
                for i in range(len(nuevas)):
                    wb.poner_formato(hoja, ult + 1 + i, 1, d["ncols"], fmts)
                # fórmulas auxiliares: si la fila nueva no tiene, se copia la de la última fila cargada
                for col in d["formulas"]:
                    base = wb.formula(hoja, ult, col)
                    if not base and (lib["tipo"], col) in DEFECTO:
                        base = DEFECTO[(lib["tipo"], col)].format(r=ult)
                    if not base: continue
                    fmt = wb.formato(hoja, ult, col)
                    for i in range(len(nuevas)):
                        r = ult + 1 + i
                        if not wb.formula(hoja, r, col):
                            wb.poner_formula(hoja, r, col, _trasladar(base, ult, r), fmt)
            rep = len(armadas) - len(nuevas)
            log(f"  {hoja} (Holistor): {len(nuevas)} filas nuevas desde la fila {ult + 1}" + (f" ({rep} ya estaban)" if rep else ""))
            total += len(nuevas)
        PS.guardar_hoja(wb, a_personales, [*compras], pers, hoja_c, log)
    except Exception:
        wb.descartar()
        raise
    wb.guardar()
    return total
