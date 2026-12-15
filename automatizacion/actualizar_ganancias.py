"""
Baja de Aconpy los Libros IVA y los carga en el Excel de Ganancias de cada cliente.

Ejemplos:
    python actualizar_ganancias.py                     -> mes anterior, todos los clientes de config.json
    python actualizar_ganancias.py 202611              -> noviembre 2026
    python actualizar_ganancias.py 202611 202612       -> de noviembre a diciembre (un libro por mes)
    python actualizar_ganancias.py 202611 --cuit 20123456789
    python actualizar_ganancias.py --solo-cargar       -> no descarga, carga lo que haya en la carpeta
    python actualizar_ganancias.py 202611 --ver        -> muestra el navegador mientras descarga
    (también se corre desde la app del estudio: Ganancias e IVA > Actualizar desde Aconpy)

Todo corre por detrás: el navegador y Excel trabajan ocultos. Si un Excel ya está abierto,
carga sobre ese mismo (sin cerrarlo) y no hace falta cerrarlo antes.
"""
import argparse, datetime
from cargar_excel import cargar_config, procesar
from descargar_aconpy import descargar, periodo_mes, mes_anterior


def meses(d, h):
    a, m = int(d[:4]), int(d[4:])
    while f"{a}{m:02d}" <= h:
        yield f"{a}{m:02d}"
        m += 1
        if m == 13: a, m = a + 1, 1


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("desde", nargs="?", default=mes_anterior(), help="AAAAMM")
    ap.add_argument("hasta", nargs="?", help="AAAAMM (opcional)")
    ap.add_argument("--cuit", action="append", help="solo este CUIT (se puede repetir)")
    ap.add_argument("--solo-cargar", action="store_true")
    ap.add_argument("--solo-descargar", action="store_true")
    ap.add_argument("--ver", action="store_true", help="mostrar el navegador mientras descarga")
    a = ap.parse_args()
    cfg = cargar_config()
    archivos = []
    if not a.solo_cargar:
        for mm in meses(a.desde, a.hasta or a.desde):
            d, h = periodo_mes(mm)
            print(f"== Descargando {d:%m/%Y} ==")
            archivos += descargar(cfg, d, h, a.cuit, headless=not a.ver)
    if a.solo_descargar:
        return
    if a.solo_cargar:
        from pathlib import Path
        archivos = sorted(str(p) for p in Path(cfg["carpeta_descargas"]).glob("LIBRO_IVA_DISCRIMINADO_*"))
        if a.cuit:   # solo los clientes pedidos (el nombre del archivo lleva el CUIT)
            archivos = [x for x in archivos if any(f"_{c}_" in Path(x).name for c in a.cuit)]
        print(f"{len(archivos)} libro(s) en la carpeta de descargas.")
    print("== Cargando en los Excel ==")
    res = procesar(archivos, cfg)
    print("\nResumen:")
    for n, k in res:
        print(f"  {n}: {k} comprobantes nuevos")


if __name__ == "__main__":
    main()
