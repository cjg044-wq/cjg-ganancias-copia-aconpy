"""Utilidades comunes para armar las copias ACONPY de los Excel de Ganancias."""
import re, datetime
from copy import copy
import openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from openpyxl.formula.translate import Translator
from openpyxl.formatting.rule import CellIsRule

import os
TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'assets', 'plantilla_aconpy.xlsx')
BLUE = Font(name='Arial', size=8, color='0000FF')
BOLD = Font(name='Arial', size=8, bold=True)
INP = PatternFill('solid', fgColor='FFF2CC')
SEC = PatternFill('solid', fgColor='BDD7EE')
TOT = PatternFill('solid', fgColor='DDEBF7')
KEY = PatternFill('solid', fgColor='FCE4D6')
HDRFILL = PatternFill('solid', fgColor='DDEBF7')
MONTHS = 12


def is_formula(v):
    return isinstance(v, str) and v.startswith('=')


def drop_cells(ws, maxrow=None, maxcol=None):
    for k in list(ws._cells):
        r, c = k
        if (maxrow and r > maxrow) or (maxcol and c > maxcol):
            del ws._cells[k]
    for k in list(ws.row_dimensions):
        if maxrow and k > maxrow:
            del ws.row_dimensions[k]


def last_data_row(ws, cols, start):
    last = start - 1
    for (r, c), cell in ws._cells.items():
        if c in cols and r >= start and cell.value not in (None, ''):
            last = max(last, r)
    return last


def find_label(ws, text, cols=range(1, 12), start=1, end=None, exact=False):
    """Primera fila cuyo texto (en cols) contiene `text` (sin mayúsculas)."""
    end = end or ws.max_row
    t = text.lower()
    for r in range(start, end + 1):
        for c in cols:
            v = ws.cell(r, c).value
            if isinstance(v, str) and not v.startswith('='):
                s = v.strip().lower()
                if (s == t) if exact else (t in s):
                    return r
    return None


# ---------- copia de hojas entre libros ----------
def copy_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font); dst.fill = copy(src.fill); dst.border = copy(src.border)
        dst.alignment = copy(src.alignment); dst.number_format = src.number_format
        dst.protection = copy(src.protection)


def copy_sheet(src_ws, wb, title, index, max_row=None):
    ws = wb.create_sheet(title, index)
    mr = max_row or src_ws.max_row
    for row in src_ws.iter_rows(min_row=1, max_row=mr):
        for c in row:
            if type(c).__name__ == 'MergedCell':
                continue
            d = ws.cell(c.row, c.column, c.value)
            copy_style(c, d)
            if c.comment:
                d.comment = Comment(c.comment.text, c.comment.author or 'Claude')
    for k, dim in src_ws.column_dimensions.items():
        ws.column_dimensions[k].width = dim.width
        ws.column_dimensions[k].hidden = dim.hidden
    for k, dim in src_ws.row_dimensions.items():
        if k <= mr and dim.height:
            ws.row_dimensions[k].height = dim.height
    for m in src_ws.merged_cells.ranges:
        if m.max_row <= mr:
            ws.merge_cells(str(m))
    ws.freeze_panes = src_ws.freeze_panes
    ws.sheet_view.showGridLines = src_ws.sheet_view.showGridLines
    return ws


def extend_rows(ws, tmpl_row, first, last, cols):
    """Copia fórmulas y estilos de tmpl_row a las filas first..last en las columnas dadas."""
    for c in cols:
        src = ws.cell(tmpl_row, c)
        f = src.value
        for r in range(first, last + 1):
            d = ws.cell(r, c)
            if is_formula(f):
                d.value = Translator(f, origin=src.coordinate).translate_formula(d.coordinate)
            copy_style(src, d)


# ---------- fórmulas ----------
def calls(f, fn='SUMIFS('):
    out = []; i = 0
    while True:
        j = f.find(fn, i)
        if j < 0:
            break
        k = j + len(fn); depth = 1
        while depth:
            depth += {'(': 1, ')': -1}.get(f[k], 0); k += 1
        out.append((j, k)); i = k
    return out


VMAP = {L(i): L(i + 22) for i in range(1, 18)}
CMAP = {L(i): L(i + 23) for i in range(1, 25)}
RATE = {'E': 'AV', 'F': 'AW', 'G': 'AX'}
VS = "'Ventas Aconpy'"
CS = "'Compras Aconpy'"


def tr_call(s):
    m = re.search(r"Compras!\$V:\$V,('IVA-IIBB-CEI'!)?\$?([EFG])\$19", s)
    if m:
        args = s[len('SUMIFS('):-1]
        x = re.search(r"Compras!\$X:\$X,([^,]+)", args).group(1)
        a_ = re.search(r"Compras!\$A:\$A,([^,)]+)", args).group(1)
        rc = RATE[m.group(2)]
        return f"SUMIFS({CS}!${rc}:${rc},{CS}!$AU:$AU,{x},{CS}!$X:$X,{a_})"

    def rep(mm):
        sh, c1, c2 = mm.group(1), mm.group(2), mm.group(3)
        mp = VMAP if sh == 'Ventas' else CMAP
        if c1 not in mp or c2 not in mp:
            raise KeyError(f'columna sin equivalente Aconpy: {sh}!{c1}')
        return f"{VS if sh == 'Ventas' else CS}!${mp[c1]}:${mp[c2]}"
    return re.sub(r"(?<![A-Za-z' ])(Ventas|Compras)!\$([A-Z]+):\$([A-Z]+)", rep, s)


def wrap_sumifs(f):
    """Cada SUMIFS sobre Ventas/Compras pasa a (SUMIFS Holistor + SUMIFS Aconpy)."""
    new = f
    for j, k in reversed(calls(f)):
        s_ = f[j:k]
        if re.search(r"(?<![A-Za-z' ])(Ventas|Compras)!\$[A-Z]+:\$[A-Z]+", s_):
            new = new[:j] + '(' + s_ + '+' + tr_call(s_) + ')' + new[k:]
    return new


def rename_hol(f):
    f = re.sub(r"(?<![A-Za-z0-9_'\. ])Ventas!", "'Ventas Hol'!", f)
    f = re.sub(r"(?<![A-Za-z0-9_'\. ])Compras!", "'Compras Hol'!", f)
    return f.replace("'Ventas'!", "'Ventas Hol'!").replace("'Compras'!", "'Compras Hol'!")


def arial8(ws, rows=None):
    for row in ws.iter_rows(min_row=rows[0] if rows else 1, max_row=rows[1] if rows else ws.max_row):
        for c in row:
            if type(c).__name__ == 'MergedCell':
                continue
            if c.value is None and not c.has_style:
                continue
            f = copy(c.font); f.name = 'Arial'; f.sz = 8; c.font = f


# ---------- parámetros 2026 ----------
GNI = 6019671.36
ESC = [(0, 2336953.69, 0, .05), (2336953.69, 4673907.36, 116847.68, .09), (4673907.36, 7010861.05, 327173.52, .12),
       (7010861.05, 10516291.59, 607607.96, .15), (10516291.59, 21032583.18, 1133422.54, .19),
       (21032583.18, 31548874.77, 3131517.94, .23), (31548874.77, 47323312.16, 5550265.01, .27),
       (47323312.16, 70984968.25, 9809363.10, .31), (70984968.25, None, 17144476.49, .35)]
ESCR = "Datos!$G$13:$K$21"


def imp(x):
    return (f'IF({x}<=0,0,VLOOKUP({x},{ESCR},3,TRUE)+({x}-VLOOKUP({x},{ESCR},5,TRUE))'
            f'*VLOOKUP({x},{ESCR},4,TRUE))')


def datos_2026(d, nombre=None, cuit=None, anio=None):
    if nombre: d['B3'] = nombre
    if cuit: d['B7'] = int(cuit)
    elif cuit == '': d['B7'] = None
    if anio: d['B5'] = anio
    for k in list(d._cells):
        r, cc = k
        if r >= 11 or (r <= 6 and cc >= 5):
            del d._cells[k]
    d.merged_cells.ranges = set()
    d['A11'] = 'PARÁMETROS PERÍODO FISCAL'; d['B11'] = '=B5'; d['A11'].font = BOLD; d['B11'].font = BOLD
    for col, t in zip('ABCDE', ['Concepto', 'Importe anual', 'Cantidad', 'Computable', 'Fuente / nota']):
        d[f'{col}12'] = t
    src = 'ARCA - Deducciones art. 30 LIG, período anual 2026'
    rows = [(13, 'Ganancia no imponible [art. 30 a)]', GNI, 1),
            (14, 'Cónyuge / unión convivencial [art. 30 b) 1]', 5669323.06, '=COUNTIF($B$32:$B$39,"CONYUGE")'),
            (15, 'Hijo [art. 30 b) 2]', 2859060.31, '=COUNTIF($B$32:$B$39,"HIJO")'),
            (16, 'Hijo incapacitado para el trabajo [art. 30 b) 2.1]', 5718120.60, '=COUNTIF($B$32:$B$39,"HIJO INCAPACITADO")'),
            (17, 'Deducción especial [art. 30 c) ap. 1] (3,5 GNI)', 21068849.78, 1),
            (18, 'Deducción especial nuevos profesionales/emprendedores', 24078685.46, 0)]
    for r, t, impo, q in rows:
        d[f'A{r}'] = t; d[f'B{r}'] = impo; d[f'B{r}'].font = BLUE; d[f'C{r}'] = q
        if not isinstance(q, str): d[f'C{r}'].font = BLUE; d[f'C{r}'].fill = INP
        d[f'D{r}'] = f'=B{r}*C{r}'; d[f'E{r}'] = src
    d['E17'] = 'Poner 1 si trabaja personalmente en la actividad (art. 53)'
    d['E18'] = 'Reemplaza a la de la fila 17: poner 1 sólo si corresponde'
    d['A19'] = 'Total deducciones personales'; d['D19'] = '=SUM(D13:D18)'; d['A19'].font = BOLD; d['D19'].font = BOLD
    d['A21'] = 'TOPES DEDUCCIONES GENERALES'; d['A21'].font = BOLD
    tops = [(22, 'Seguros de vida / mixtos / FCI con fines de retiro', 753472.14, 'ARCA F.1359 Tabla 4 - Topes 2026'),
            (23, 'Seguros de retiro privados', 753472.14, 'ARCA F.1359 Tabla 4 - Topes 2026'),
            (24, 'Gastos de sepelio', 996.23, 'ARCA F.1359 Tabla 4 - Topes 2026'),
            (25, 'Intereses créditos hipotecarios', 20000, 'ARCA F.1359 Tabla 4 - Topes 2026'),
            (26, 'Servicio doméstico (tope = GNI)', '=B13', 'Tope igual a la GNI anual'),
            (27, 'Alquiler casa habitación (40% con tope GNI)', '=B13', 'Se deduce el 40% del alquiler, con tope en la GNI')]
    for r, t, impo, s in tops:
        d[f'A{r}'] = t; d[f'B{r}'] = impo; d[f'E{r}'] = s
        if not isinstance(impo, str): d[f'B{r}'].font = BLUE
    d['A28'] = 'Cuota médico asistencial, honorarios médicos (40%) y donaciones'
    d['E28'] = 'Tope 5% de la ganancia neta del ejercicio (se calcula en la hoja del cliente / F711)'
    d['A30'] = 'CARGAS DE FAMILIA'; d['A30'].font = BOLD
    d['A31'] = 'Nombre'; d['B31'] = 'Relación (CONYUGE / HIJO / HIJO INCAPACITADO)'
    for r in range(32, 40):
        for col in 'AB': d[f'{col}{r}'].fill = INP
    d['G11'] = 'ESCALA ART. 94 LIG - ANUAL'; d['G11'].font = BOLD; d['J11'] = '=B5'
    for col, t in zip('GHIJK', ['Más de $', 'A $', 'Pagarán $', 'Más el %', 'Sobre el excedente de $']):
        d[f'{col}12'] = t
    for i, (a1, b1, f1, p1) in enumerate(ESC):
        r = 13 + i
        d[f'G{r}'] = a1; d[f'H{r}'] = b1 if b1 is not None else 'en adelante'; d[f'I{r}'] = f1; d[f'J{r}'] = p1; d[f'K{r}'] = a1
        for col in 'GHIK': d[f'{col}{r}'].number_format = '#,##0.00'; d[f'{col}{r}'].font = BLUE
        d[f'J{r}'].number_format = '0%'; d[f'J{r}'].font = BLUE
    d['G22'] = 'Fuente: ARCA - Tabla art. 94 LIG, liquidación anual y final 2026'
    for r in list(range(13, 20)) + list(range(22, 28)):
        for col in 'BD': d[f'{col}{r}'].number_format = '#,##0.00'
    d.column_dimensions['A'].width = 52; d.column_dimensions['E'].width = 48
    for col in 'GHIK': d.column_dimensions[col].width = 16

# ---------- ventas sin filtro por punto de venta (15/12/2026, decidido por Cristian) ----------
# El modelo filtraba las ventas por punto de venta (IVA-IIBB-CEI E8/F8/J8 → 'Ventas Hol'!Q / 'Ventas Aconpy'!AM). No
# clasificaba nada (gravado = neto, exento = op. exentas, por columna) y dejaba afuera los puntos de venta nuevos.
# Se quita el criterio y, si quedan sumandos repetidos (uno por cada punto de venta), se deja uno solo.
_PV_CRIT = re.compile(r",'?Ventas( Hol)?'?!\$?Q:\$?Q,[^,()]+|,'Ventas Aconpy'!\$?AM:\$?AM,[^,()]+")


def _sumandos(expr):
    out, d, q, cur = [], 0, False, ''
    for ch in expr:
        if ch == "'": q = not q
        if not q:
            if ch == '(': d += 1
            elif ch == ')': d -= 1
            elif ch == '+' and d == 0:
                out.append(cur); cur = ''; continue
        cur += ch
    out.append(cur)
    return out


def sin_filtro_pv(f):
    """Fórmula sin el criterio de punto de venta (y sin sumandos repetidos). Igual si no lo tenía."""
    if not is_formula(f):
        return f
    s2 = _PV_CRIT.sub('', f[1:])
    if s2 == f[1:]:
        return f
    ts = _sumandos(s2)
    lead = ts[0] == ''
    vistos, res = set(), []
    for t in ts:
        k = t.strip()
        if not k or k in vistos: continue
        vistos.add(k); res.append(t)
    return '=' + ('+' if lead else '') + '+'.join(res)


def quitar_filtro_pv(ws):
    """Aplica sin_filtro_pv a toda la hoja. Devuelve cuántas fórmulas cambió."""
    n = 0
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if is_formula(v):
                nv = sin_filtro_pv(v)
                if nv != v: c.value = nv; n += 1
    return n
