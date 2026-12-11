"""
Baja de Aconpy los Libros IVA y los carga en el Excel de Ganancias de cada cliente.

Ejemplos:
    python actualizar_ganancias.py                     -> mes anterior, todos los clientes de config.json
    python actualizar_ganancias.py 202611              -> noviembre 2026
    python actualizar_ganancias.py 202611 202612       -> de noviembre a diciembre (un libro por mes)
    python actualizar_ganancias.py 202611 --cuit 20123456789
    python actualizar_ganancias.py --solo-cargar       -> no descarga, carga lo que haya en la carpeta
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
    a = ap.parse_args()
    cfg = cargar_config()
    archivos = []
    if not a.solo_cargar:
        for mm in meses(a.desde, a.hasta or a.desde):
            d, h = periodo_mes(mm)
            print(f"== Descargando {d:%m/%Y} ==")
            archivos += descargar(cfg, d, h, a.cuit)
    if a.solo_descargar:
        return
    if a.solo_cargar:
        from pathlib import Path
        archivos = sorted(str(p) for p in Path(cfg["carpeta_descargas"]).glob("LIBRO_IVA_DISCRIMINADO_*"))
    print("== Cargando en los Excel ==")
    res = procesar(archivos, cfg)
    print("\nResumen:")
    for n, k in res:
        print(f"  {n}: {k} comprobantes nuevos")


if __name__ == "__main__":
    main()
