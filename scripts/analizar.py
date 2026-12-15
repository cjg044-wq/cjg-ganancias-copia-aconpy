"""Diagnóstico previo de un Excel de Ganancias / IVA antes de armar la copia ACONPY.
Uso: python analizar.py ARCHIVO.xlsx
Muestra la estructura detectada y los puntos a consultar con Cristian. No modifica nada."""
import sys, re, collections, posixpath
import openpyxl
sys.path.insert(0, __import__('os').path.dirname(__file__))
from common import find_label, is_formula, last_data_row

f = sys.argv[1]
wb = openpyxl.load_workbook(f)
wv = openpyxl.load_workbook(f, data_only=True)
print('ARCHIVO:', f)
print('Hojas:', wb.sheetnames)
d = wv['Datos'] if 'Datos' in wv.sheetnames else None
if d:
    print(f"Datos: nombre={d['B3'].value!r} año={d['B5'].value!r} CUIT={d['B7'].value!r}  <- verificar que sean de este cliente")

# hoja del cliente
cand = [s for s in wb.sheetnames if find_label(wb[s], 'E.I. BS', cols=range(1, 8))]
if 'RESULTADO 2' in wb.sheetnames:
    modo = 'resultado2 (RESULTADO 2 + hoja de patrimonio)'
elif cand:
    modo = 'estándar'
else:
    modo = 'pj / solo IVA (sin hoja de liquidación persona humana)'
print('Modo sugerido:', modo, '| hoja del cliente:', cand)

if cand and 'RESULTADO 2' not in wb.sheetnames:
    cl = wb[cand[0]]; clv = wv[cand[0]]
    labels = {'ei': 'E.I. BS', 'ef': 'E.F. BS', 'ti': 'TOTAL INGRESOS - TOTAL R.1', 'cg': 'COMPRAS Y GASTOS - COL.IV', 'qb': 'QUEBRANTO/BENEFICIO',
              'b5': 'BIENES(R.5)', 't5': '. Total R.5', 'd6': 'DEUDAS(R.6)', 't6': '. Total R.6', 'cap': 'CAPITAL NETO AFEC',
              'a': 'a. T.Ingresos', 'c': 'c. Gastos y deduc', 'e': 'e. Resultado Neto Total', 'f': 'f. Seguro de Vida', 'g': 'g. Aportes a Obras',
              'i': 'i. Subtotal', 'l': 'l. Quebrantos', 'n': 'n. G.N.I', 'ns': 'Ganancia neta sujeta', 'o': 'o. Impuesto Determinado',
              'gex': 'Importes de ganancias net', 'her': 'Bienes recibidos por here', 'mc': 'Monto consumido'}
    K = {k: find_label(cl, t) for k, t in labels.items()}
    falt = [labels[k] for k, v in K.items() if v is None]
    print('Rótulos encontrados:', {k: v for k, v in K.items() if v})
    if falt: print('!! FALTAN rótulos (el armado estándar va a fallar, adaptar):', falt)
    esc = find_label(cl, 'Ganancia neta imponible acum', cols=range(15, 16))
    print('Escala (fila del impuesto M):', esc, '| H impuesto:', cl[f"H{K['o']}"].value if K['o'] else None)
    if K['n']:
        n = K['n']; car = find_label(cl, 'Cargas de familia', start=n)
        print(f"GNI B{n}={cl[f'B{n}'].value!r}  deduc.esp D{n}={cl[f'D{n}'].value!r}  cargas C{car}={cl[f'C{car}'].value!r}")
        print('   -> si la deducción especial es una fórmula (ej. =D84, cuarta categoría), preguntar si se mantiene')
    aut = [clv[f'N{r}'].value for r in range(27, 39)]
    print('Autónomos/caja (col. N 27-38): meses con importe =', sum(1 for x in aut if isinstance(x, (int, float)) and x > 0), '/12')
    hojas_ref = set()
    for row in cl.iter_rows():
        for c in row:
            if is_formula(c.value):
                for s in re.findall(r"'?([A-Za-z][\w .]*)'?!", c.value): hojas_ref.add(s)
    print('Hojas que usa la hoja del cliente:', sorted(hojas_ref))
    if 'sueldos' in [h.lower() for h in hojas_ref]:
        print('   -> usa hoja "sueldos": confirmar que tenga ingresos de cuarta categoría')

# Ventas: punto de venta
if 'Ventas' in wb.sheetnames:
    v = wb['Ventas']; lv = last_data_row(v, {1, 2, 4}, 2)
    q = collections.Counter('fórmula' if is_formula(v.cell(r, 17).value) else ('vacío' if v.cell(r, 17).value in (None, '') else 'fijo') for r in range(2, lv + 1))
    lens = collections.Counter(len(str(v.cell(r, 4).value)) for r in range(2, lv + 1) if v.cell(r, 4).value)
    meses = collections.Counter()
    for r in range(2, lv + 1):
        a = v.cell(r, 1).value
        if isinstance(a, str) and len(a) == 10: meses[a[3:5]] += 1
        elif hasattr(a, 'month'): meses[f'{a.month:02d}'] += 1
    print(f'Ventas: {lv - 1} filas, meses {dict(sorted(meses.items()))}, PV col.Q {dict(q)}, largo número {dict(lens)}')
    if q.get('fijo'): print('   -> hay PV cargados a mano: se respetan salvo que se pida corregir (pv_fix)')
if 'Compras' in wb.sheetnames:
    c = wb['Compras']; lc = last_data_row(c, {2, 5, 6}, 6)
    yrs = collections.Counter(str(c.cell(r, 2).value)[6:10] for r in range(6, lc + 1) if isinstance(c.cell(r, 2).value, str))
    print(f'Compras: {lc - 5} filas, años de comprobante {dict(yrs)}')
    extra = [c.cell(5, x).value for x in range(25, c.max_column + 1) if c.cell(5, x).value]
    if extra: print('   -> columnas extra en Compras (ej. prorrateo):', extra)

# IVA
if 'IVA-IIBB-CEI' in wb.sheetnames:
    iv = wb['IVA-IIBB-CEI']
    e13 = str(iv['E13'].value)
    print('IVA: PV E8/F8/J8 =', iv['E8'].value, iv['F8'].value, iv['J8'].value, '| filtra por PV (se quita al armar la copia):', ('$Q:$Q' in e13), '| usa F8:', ('F$8' in e13 or 'F8' in e13))
    farm = any(isinstance(iv[f'J{7+30*b}'].value, str) and re.search('medicam|farmac', iv[f'J{7+30*b}'].value, re.I) for b in range(12))
    print('   rótulos de farmacia en IVA:', farm, '(sacarlos si el cliente no es farmacia)')

# vínculos externos y errores
if 'IVA-IIBB-CEI' in wb.sheetnames:
    _iv = wb['IVA-IIBB-CEI']; _std = {0.105, 0.21, 0.27, 0.0145, 5, 1, 0}
    _fij = [(c.coordinate, c.value) for row in _iv.iter_rows() for c in row
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and c.value not in _std]
    print('Valores fijos en IVA-IIBB-CEI (revisar si son de otra planilla, ej. E84/F115/F145/F204/I209):', _fij[:20])
print('Vínculos externos:', [posixpath.basename(l.file_link.Target).replace('%20', ' ') for l in wb._external_links if l.file_link])
errs = collections.Counter()
for ws in wv.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith('#') and c.value[-1] in '!?A': errs[ws.title] += 1
print('Errores guardados por hoja:', dict(errs))
if 'AJUSTE xINF' in wb.sheetnames:
    aj = wv['AJUSTE xINF']
    for t in ('ANTICIPOS PAGADOS', 'RETENCIONES', 'IMP DEB CRED', 'IMP LEY 25413'):
        r = find_label(wb['AJUSTE xINF'], t, cols=range(3, 6), exact=True)
        if r: print(f'AJUSTE xINF {t}: F{r} = {aj[f"F{r}"].value!r}  -> tomar de la DDJJ del año anterior (carpeta GANANCIAS/año-1)')
