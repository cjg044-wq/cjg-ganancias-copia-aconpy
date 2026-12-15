"""
Carga el Libro IVA discriminado de Aconpy (ventas o compras) en el Excel de Ganancias del cliente.

- Identifica solo el cliente (por el CUIT del encabezado del libro) y el período (Desde/Hasta).
- Copia SOLO las filas de comprobantes (descarta encabezados y totales del pie).
- No duplica: si un comprobante (tipo + número + CUIT) ya está en la hoja, lo saltea.
- Compras: completa la col. A "Mes contable" con el mes del período del libro.
- Antes de escribir guarda un backup del Excel.
- Si el Excel está abierto en Windows usa Excel mismo (xlwings); si no, openpyxl.

Uso:
    python cargar_excel.py                    -> procesa todo lo que haya en carpeta_descargas
    python cargar_excel.py archivo1 archivo2  -> procesa esos archivos
"""
import sys, os, io, json, shutil, datetime, re
from pathlib import Path
import openpyxl

BASE = Path(__file__).resolve().parent
HOJA = {"ventas": ("Ventas Aconpy", 1), "compras": ("Compras Aconpy", 2)}   # (hoja, columna donde arranca el pegado)
PRIMERA_FILA = 3
MAX_FILA = 1500
NCOLS = 21   # A:U del export


def cargar_config():
    with open(BASE / "config.json", encoding="utf-8") as f:
        cfg = json.load(f)
    for k in ("carpeta_descargas", "carpeta_backups"):
        p = Path(cfg.get(k) or k.split("_")[1].capitalize())
        cfg[k] = str(p if p.is_absolute() else BASE / p)
    if not cfg.get("perfil_navegador"):
        cfg["perfil_navegador"] = str(Path(os.environ.get("LOCALAPPDATA", Path.home())) / "aconpy_ganancias" / "perfil")
    return cfg


def _fecha(txt):
    if isinstance(txt, datetime.datetime):
        return txt
    d, m, a = str(txt).strip().split("/")
    return datetime.datetime(int(a), int(m), int(d))


def leer_libro(path):
    """Devuelve dict con tipo, cuit, empresa, desde, hasta y filas de comprobantes."""
    data = Path(path).read_bytes()          # el archivo viene como .xlsx.xls: se abre desde memoria
    ws = openpyxl.load_workbook(io.BytesIO(data), data_only=True).active
    titulo = " ".join(str(c.value) for row in ws.iter_rows(max_row=3) for c in row if c.value).lower()
    if "ventas" in titulo:
        tipo = "ventas"
    elif "compras" in titulo:
        tipo = "compras"
    else:
        raise ValueError(f"{path}: no parece un Libro IVA discriminado de ventas o compras")
    meta = {}
    hdr_row = None
    for r in range(1, 30):
        k = ws.cell(r, 1).value
        if isinstance(k, str):
            k2 = k.strip().rstrip(":").lower()
            if k2 in ("empresa", "cuit", "desde", "hasta"):
                meta[k2] = ws.cell(r, 2).value
            if k2 == "fecha" and str(ws.cell(r, 2).value).strip().lower() == "tipo":
                hdr_row = r
                break
    if hdr_row is None:
        raise ValueError(f"{path}: no encontré la fila de títulos (Fecha / Tipo / ...)")
    filas = []
    for row in ws.iter_rows(min_row=hdr_row + 1, max_col=NCOLS, values_only=True):
        if not row[1] or not row[2]:          # sin Tipo o sin Número => total / resumen
            continue
        row = list(row)
        row[0] = _fecha(row[0])
        filas.append(row)
    return {
        "tipo": tipo,
        "cuit": re.sub(r"\D", "", str(meta.get("cuit", ""))),
        "empresa": meta.get("empresa"),
        "desde": _fecha(meta["desde"]),
        "hasta": _fecha(meta["hasta"]),
        "filas": filas,
        "archivo": str(path),
    }


def _txt(v):
    """Texto de una celda; Excel (xlwings) devuelve los números como float (30123456789.0)."""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v)


def clave(tipo, numero, cuit):
    return (_txt(tipo).strip().upper(), _txt(numero).replace(" ", ""), re.sub(r"\D", "", _txt(cuit)))


# ---------------- escritura ----------------
class LibroOpenpyxl:
    def __init__(self, path):
        lock = Path(path).with_name("~$" + Path(path).name)
        if lock.exists():
            raise RuntimeError(f"El Excel está abierto ({Path(path).name}). Cerralo o instalá xlwings para cargar con Excel abierto.")
        self.path = path
        self.wb = openpyxl.load_workbook(path)

    def leer(self, hoja, fila, col, nfilas, ncols):
        ws = self.wb[hoja]
        return [[ws.cell(fila + i, col + j).value for j in range(ncols)] for i in range(nfilas)]

    def escribir(self, hoja, fila, col, filas, formato_col=None):
        ws = self.wb[hoja]
        for i, row in enumerate(filas):
            for j, v in enumerate(row):
                c = ws.cell(fila + i, col + j, v)
                if isinstance(v, datetime.datetime):
                    c.number_format = "mmm-yy" if (formato_col and j in formato_col) else "dd/mm/yyyy"

    def formula(self, hoja, fila, col):
        v = self.wb[hoja].cell(fila, col).value
        return v if isinstance(v, str) and v.startswith("=") else None

    def poner_formula(self, hoja, fila, col, f, fmt=None):
        c = self.wb[hoja].cell(fila, col, f)
        if fmt: c.number_format = fmt

    def formato(self, hoja, fila, col):
        return self.wb[hoja].cell(fila, col).number_format

    def poner_formato(self, hoja, fila, col, ncols, fmts):
        ws = self.wb[hoja]
        for j in range(ncols):
            if fmts[j]: ws.cell(fila, col + j).number_format = fmts[j]

    def guardar(self):
        self.wb.save(self.path)

    def descartar(self):
        pass


class LibroXlwings:
    def __init__(self, path):
        import xlwings as xw
        self.xw = xw
        self.path = str(Path(path).resolve())
        self.book = None
        for app in xw.apps:
            for b in app.books:
                if os.path.normcase(b.fullname) == os.path.normcase(self.path):
                    self.book = b
        self.abierto_por_mi = self.book is None
        self.app = None
        if self.book is None:
            # Excel oculto: el archivo se abre, se carga y se guarda sin mostrarse
            self.app = xw.App(visible=False, add_book=False)
            self.app.display_alerts = False
            self.app.screen_updating = False
            try:
                self.book = self.app.books.open(self.path, update_links=False)
            except Exception:
                self.app.quit()
                raise

    def leer(self, hoja, fila, col, nfilas, ncols):
        sh = self.book.sheets[hoja]
        v = sh.range((fila, col), (fila + nfilas - 1, col + ncols - 1)).value
        return v

    def escribir(self, hoja, fila, col, filas, formato_col=None):
        sh = self.book.sheets[hoja]
        rng = sh.range((fila, col), (fila + len(filas) - 1, col + len(filas[0]) - 1))
        # textos que Excel convertiría solo (fechas "02/11/2026", números con ceros "0000500004581") van con apóstrofo
        filas = [["'" + v if isinstance(v, str) and re.fullmatch(r"[\d/.\-]+", v) else v for v in row] for row in filas]
        rng.value = filas
        # fecha del comprobante
        fc = 1 if col == 2 else 0
        sh.range((fila, col + fc), (fila + len(filas) - 1, col + fc)).number_format = "dd/mm/yyyy"
        if col == 2:
            sh.range((fila, 1), (fila + len(filas) - 1, 1)).number_format = "mmm-yy"

    def formula(self, hoja, fila, col):
        v = self.book.sheets[hoja].range((fila, col)).formula
        return v if isinstance(v, str) and v.startswith("=") else None

    def poner_formula(self, hoja, fila, col, f, fmt=None):
        r = self.book.sheets[hoja].range((fila, col))
        r.formula = f
        if fmt: r.number_format = fmt

    def formato(self, hoja, fila, col):
        return self.book.sheets[hoja].range((fila, col)).number_format

    def poner_formato(self, hoja, fila, col, ncols, fmts):
        sh = self.book.sheets[hoja]
        for j in range(ncols):
            if fmts[j]: sh.range((fila, col + j)).number_format = fmts[j]

    def guardar(self):
        try:
            self.book.save()
        finally:
            if self.abierto_por_mi:
                self.book.close()
                if self.app is not None:
                    self.app.quit()

    def descartar(self):
        """Si algo falla, cierra el Excel oculto sin guardar (para que no quede abierto por detrás)."""
        if self.abierto_por_mi:
            try:
                self.book.close()
            finally:
                if self.app is not None:
                    self.app.quit()


def abrir(path):
    if sys.platform.startswith("win"):
        try:
            import xlwings  # noqa
            return LibroXlwings(path)
        except ImportError:
            pass
    return LibroOpenpyxl(path)


def backup(excel, cfg):
    dest = Path(cfg.get("carpeta_backups") or Path(excel).parent / "Backups")
    dest.mkdir(parents=True, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    b = dest / f"{Path(excel).stem} - backup {ts}{Path(excel).suffix}"
    shutil.copy2(excel, b)
    return b


def cargar_libros(libros, excel, cfg, log=print, max_fila=MAX_FILA):
    """max_fila: número, o {"ventas": n, "compras": n} si cada hoja tiene distinta capacidad."""
    capacidad = max_fila
    """Carga uno o varios libros (ya leídos) del MISMO cliente en su Excel."""
    b = backup(excel, cfg)
    log(f"  Backup: {b}")
    wb = abrir(excel)
    try:
        total = 0
        for lib in libros:
            hoja, col = HOJA[lib["tipo"]]
            ancho = NCOLS + (col - 1)
            max_fila = capacidad.get(lib["tipo"], MAX_FILA) if isinstance(capacidad, dict) else capacidad
            existentes = wb.leer(hoja, PRIMERA_FILA, 1, max_fila - PRIMERA_FILA + 1, ancho)
            ult = PRIMERA_FILA - 1
            claves = set()
            for i, row in enumerate(existentes):
                datos = row[col - 1:]
                if datos[1] not in (None, ""):
                    ult = PRIMERA_FILA + i
                    claves.add(clave(datos[1], datos[2], datos[5]))
            nuevas = []
            mes = datetime.datetime(lib["desde"].year, lib["desde"].month, 1)
            for r in lib["filas"]:
                k = clave(r[1], r[2], r[5])
                if k in claves:
                    continue
                claves.add(k)
                nuevas.append(([mes] if col == 2 else []) + r)
            if ult + len(nuevas) > max_fila:
                raise RuntimeError(f"{hoja}: no entran {len(nuevas)} filas (las fórmulas llegan a la fila {max_fila}). "
                                   "Extender las fórmulas de la hoja y subir 'filas_aconpy' del cliente en config.json.")
            if nuevas:
                wb.escribir(hoja, ult + 1, 1, nuevas, formato_col={0} if col == 2 else None)
            repetidas = len(lib["filas"]) - len(nuevas)
            log(f"  {hoja}: {len(nuevas)} comprobantes nuevos desde la fila {ult + 1}"
                + (f" ({repetidas} ya estaban cargados, se saltearon)" if repetidas else ""))
            total += len(nuevas)
    except Exception:
        wb.descartar()
        raise
    wb.guardar()
    return total


def procesar(archivos, cfg, log=print, mover=True):
    leidos = []
    for a in archivos:
        try:
            leidos.append(leer_libro(a))
        except Exception as e:
            log(f"ERROR leyendo {a}: {e}")
    por_cliente = {}
    for lib in leidos:
        por_cliente.setdefault(lib["cuit"], []).append(lib)
    resumen = []
    for cuit, libs in por_cliente.items():
        _p = os.environ.get("CJG_PARAR")
        if _p and os.path.exists(_p):
            log("Detenido: los libros que faltaban quedan en la carpeta de descargas (se cargan con «Solo cargar»).")
            break
        cli = cfg["clientes"].get(cuit)
        nombre = libs[0]["empresa"]
        if not cli:
            log(f"SIN CONFIGURAR: {nombre} (CUIT {cuit}). Agregalo en config.json -> clientes.")
            continue
        log(f"{cli['nombre']} - {', '.join(l['tipo'] + ' ' + l['desde'].strftime('%m/%Y') for l in libs)}")
        try:
            n = cargar_libros(libs, cli["excel"], cfg, log, max_fila=cli.get("filas_aconpy", MAX_FILA))
            resumen.append((cli["nombre"], n))
            if cli.get("holistor"):
                from cargar_holistor import cargar_holistor
                h = cli["holistor"]
                log(f"  Formato Holistor -> {Path(h['excel']).name}")
                nh = cargar_holistor(libs, h, cfg, log, max_fila=h.get("max_fila", 40000))
                resumen.append((cli["nombre"] + " (Holistor)", nh))
            if mover:
                dest = Path(libs[0]["archivo"]).parent / "Procesados"
                dest.mkdir(exist_ok=True)
                for l in libs:
                    shutil.move(l["archivo"], dest / Path(l["archivo"]).name)
        except Exception as e:
            log(f"  ERROR: {e}")
    return resumen


if __name__ == "__main__":
    cfg = cargar_config()
    archivos = sys.argv[1:]
    if not archivos:
        carpeta = Path(cfg["carpeta_descargas"])
        archivos = sorted(str(p) for p in carpeta.glob("LIBRO_IVA_DISCRIMINADO_*"))
        if not archivos:
            print(f"No hay libros para procesar en {carpeta}")
    procesar(archivos, cfg)
