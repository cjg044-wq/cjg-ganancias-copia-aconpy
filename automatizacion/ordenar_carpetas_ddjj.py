# -*- coding: utf-8 -*-
"""Deja las carpetas de mes de DDJJ\\AAAA de cada cliente con el formato "MM AAAA".

- Toma los clientes de config.json (los de la automatización de Ganancias).
- Renombra 112026, 2026 11, 11-2026, etc. a "11 2026".
- Si ya existe "11 2026", pasa ahí los archivos y saca la carpeta que quedó vacía.
- No borra ni pisa archivos: si hay dos con el mismo nombre, al que llega le agrega
  el nombre de la carpeta de origen.
- Primero muestra lo que va a hacer y pide confirmación. Guarda un registro .csv.
Uso: python ordenar_carpetas_ddjj.py [AÑO ...]   (sin año: 2026; "todos": todos los años)
"""
import csv, datetime, json, os, re, sys

AQUI = os.path.dirname(os.path.abspath(__file__))
MARCA = "Clientes Actuales"


def largo(p):
    """Permite rutas de más de 260 caracteres en Windows."""
    return "\\\\?\\" + p if os.name == "nt" and not p.startswith("\\\\") else p


def destino(nombre, anio):
    n = nombre.strip()
    for patron, orden in ((r"(\d{2})[ ._-]*(\d{4})", (1, 2)), (r"(\d{4})[ ._-]*(\d{2})", (2, 1))):
        m = re.fullmatch(patron, n)
        if m and m[orden[1]] == anio and 1 <= int(m[orden[0]]) <= 12:
            return f"{m[orden[0]]} {anio}"
    return None


def carpetas_ddjj(cfg):
    vistas = []
    for c in cfg["clientes"].values():
        partes = re.split(r"[\\/]", c["excel"])
        i = partes.index(MARCA)
        # La carpeta del cliente llega hasta antes de GANANCIAS o DDJJ (ej. PEREZ\\SUCESION)
        j = next((k for k in range(i + 2, len(partes) - 1)
                  if re.match(r"(DDJJ|GANANCIAS)\b", partes[k], re.I)), i + 2)
        p = os.sep.join(partes[:j] + ["DDJJ"])
        if p not in [v[1] for v in vistas]:
            vistas.append((c["nombre"], p))
    return vistas


def subcarpetas(p):
    return sorted(d for d in os.listdir(largo(p)) if os.path.isdir(largo(os.path.join(p, d))))


def planear(cfg, anios):
    plan, avisos = [], []
    for nombre, base in carpetas_ddjj(cfg):
        if not os.path.isdir(largo(base)):
            avisos.append(f"{nombre}: no encontré {base}")
            continue
        for anio in subcarpetas(base):
            if not re.fullmatch(r"20\d\d", anio) or (anios and anio not in anios):
                continue
            pa = os.path.join(base, anio)
            subs = subcarpetas(pa)
            quedan = {d for d in subs if destino(d, anio) == d}
            for d in subs:
                t = destino(d, anio)
                if t is None:
                    if re.search(r"\d", d):
                        avisos.append(f"{nombre} {anio}: '{d}' no es un mes; queda como está")
                elif t != d:
                    plan.append((nombre, pa, d, t, "juntar" if t in quedan else "renombrar"))
                    quedan.add(t)
    return plan, avisos


def libre(carpeta, archivo, origen):
    """Nombre que no exista en la carpeta."""
    b, e = os.path.splitext(archivo)
    n, k = f"{b} ({origen}){e}", 2
    while os.path.exists(largo(os.path.join(carpeta, n))):
        n, k = f"{b} ({origen} {k}){e}", k + 1
    return n


def juntar(src, dst, origen, reg):
    fallos = 0
    for x in os.listdir(largo(src)):
        a, b = os.path.join(src, x), os.path.join(dst, x)
        if x.lower() == "desktop.ini":
            continue
        if os.path.isdir(largo(a)) and os.path.isdir(largo(b)):
            fallos += juntar(a, b, origen, reg)
            continue
        if os.path.exists(largo(b)):
            b = os.path.join(dst, libre(dst, x, origen))
        try:
            os.rename(largo(a), largo(b))
            reg("movido", a, b)
        except OSError as e:
            fallos += 1
            reg("ERROR", a, b, e)
    if not fallos:
        try:
            ini = os.path.join(src, "desktop.ini")   # archivo del sistema de Drive, no es del cliente
            if os.path.exists(largo(ini)):
                try:
                    os.remove(largo(ini))
                except OSError:
                    pass
            os.rmdir(largo(src))                     # solo saca la carpeta si está vacía
            reg("carpeta vacía sacada", src, "")
        except OSError as e:
            fallos += 1
            reg("ERROR", src, "", e)
    return fallos


def main(args):
    anios = None if "todos" in [a.lower() for a in args] else (args or ["2026"])
    with open(os.path.join(AQUI, "config.json"), encoding="utf-8-sig") as f:
        cfg = json.load(f)
    plan, avisos = planear(cfg, anios)
    for nombre, pa, d, t, que in plan:
        print(f"  {nombre:28.28} {os.path.basename(pa)}   {d}  ->  {t}   ({que})")
    for a in avisos:
        print("  AVISO:", a)
    if not plan:
        print("\nNo hay nada para cambiar.")
        return 0
    print(f"\nTotal: {len(plan)} carpetas. Cerrá los archivos de esas carpetas antes de seguir.")
    if input("Escribí SI para aplicar los cambios: ").strip().upper() not in ("SI", "SÍ"):
        print("No se cambió nada.")
        return 0
    log = os.path.join(AQUI, f"carpetas_ddjj_{datetime.datetime.now():%Y%m%d-%H%M%S}.csv")
    errores = 0
    with open(log, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["accion", "de", "a", "error"])

        def reg(accion, a, b, err=""):
            w.writerow([accion, a, b, err])
            f.flush()
            if accion == "ERROR":
                print("  ERROR:", a, "-", err)

        for nombre, pa, d, t, _ in plan:
            a, b = os.path.join(pa, d), os.path.join(pa, t)
            if os.path.isdir(largo(b)):
                errores += juntar(a, b, d, reg)
            else:
                try:
                    os.rename(largo(a), largo(b))
                    reg("renombrada", a, b)
                except OSError as e:
                    errores += 1
                    reg("ERROR", a, b, e)
    print(f"\nListo. Errores: {errores}. Registro: {log}")
    if errores:
        print("Los errores suelen ser archivos abiertos: cerralos y volvé a correrlo, sigue desde donde quedó.")
    return 1 if errores else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
