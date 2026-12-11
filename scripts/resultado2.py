"""Modo 'resultado2': la liquidación está en 'RESULTADO 2' (resultado) y en la hoja del cliente, renombrada Ganancias (patrimonio y F.400)."""
import re
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
from openpyxl.styles import Font, PatternFill
from openpyxl.comments import Comment
from common import *

NUM = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
R2 = "'RESULTADO 2'"


def paso3(wb, cl, clv, CL, key, log):
    K = {}
    # deducciones personales desde Datos (antes DEDUCCION Y TABLAS, valores 2013)
    cl['K24'] = '=Datos!D13'; cl['M24'] = '=Datos!D17+Datos!D18'; cl['L25'] = '=Datos!D14+Datos!D15+Datos!D16'
    for x in ('K24', 'M24', 'L25'): cl[x].number_format = '#,##0.00'
    # servicio doméstico con tope
    cl['O13'] = '=Datos!B26'; cl['P13'] = f"=MIN({R2}!Q81,O13)"
    # escala V78:Z86 desde Datos, impuesto T76 por tramo
    assert cl['Y86'].value in (35, 0.35), cl['Y86'].value
    for i in range(9):
        r = 78 + i
        for col, dc in zip('VWXYZ', 'GHIJK'):
            if type(cl[f'{col}{r}']).__name__ != 'MergedCell': cl[f'{col}{r}'] = f'=Datos!{dc}{13+i}'
        cl[f'Y{r}'].number_format = '0%'
        for col in 'VWXZ': cl[f'{col}{r}'].number_format = '#,##0.00'
    for r in range(77, 87):
        for col in ['S', 'U', 'AB', 'AC', 'AD', 'AE']:
            if type(cl[f'{col}{r}']).__name__ != 'MergedCell': cl[f'{col}{r}'].value = None
    imp_ant = clv['T76'].value
    cl['T76'] = '=' + imp('S76'); cl['T76'].number_format = '#,##0.00'; cl['U76'] = 'Impuesto s/ escala Datos'
    for row in cl.iter_rows():
        for x in row:
            if isinstance(x.value, str) and x.value.strip() == '' and type(x).__name__ != 'MergedCell': x.value = None
    log.append((CL, f'GNI (K24), deducción especial (M24) y cargas de familia (L25) ahora vienen de Datos 2026 (antes de la hoja DEDUCCION Y TABLAS, con valores de 2013). '
                f'Servicio doméstico (P13): lo pagado con tope GNI (O13). Escala art. 94 (V78:Z86) desde Datos y el impuesto (T76) busca el tramo; '
                f'antes estaba fijo en el tramo del 35% de una escala vieja y daba {imp_ant:,.0f}.'))
    log.append(('DEDUCCION Y TABLAS', 'Ya no la usa ninguna fórmula (quedó como referencia histórica).'))
    K.update(dict(ei='H34', ef='H36', comp='H35', am='G44', vbu='H45', qbG='G47', qbH='H47', ti='H41'))
    return K


def _line_factory(rs, r, MES):
    def money(x): x.number_format = NUM
    def sec(t):
        rs[f'A{r[0]}'] = t; rs[f'A{r[0]}'].font = BOLD
        for c in ['A', 'B'] + MES + ['O', 'P', 'Q']: rs[f'{c}{r[0]}'].fill = SEC
        r[0] += 1
    def line(label, fm=None, ptot='sum', bold=False, fill=None, o=None):
        rr = r[0]; rs[f'A{rr}'] = label
        if fm:
            for i, c in enumerate(MES):
                v = fm(c, i)
                if v is not None: rs[f'{c}{rr}'] = v
        if o is not None: rs[f'O{rr}'] = o
        if ptot == 'sum': rs[f'P{rr}'] = f'=SUM(C{rr}:O{rr})'
        elif ptot: rs[f'P{rr}'] = ptot
        for c in MES + ['O', 'P']: money(rs[f'{c}{rr}'])
        if bold or fill:
            for c in ['A'] + MES + ['O', 'P', 'Q']:
                rs[f'{c}{rr}'].font = BOLD
                if fill: rs[f'{c}{rr}'].fill = fill
        r[0] += 1; return rr
    return sec, line, money


def build_resultado(rs, cl, CL, QC, K, wb, log):
    r2 = wb['RESULTADO 2']
    MES = [L(c) for c in range(3, 15)]
    r = [3]; sec, line, money = _line_factory(rs, r, MES)
    rs['A1'] = 'ESTADO DE RESULTADOS MENSUAL'; rs['A1'].font = Font(name='Arial', size=12, bold=True)
    rs['B1'] = '=Datos!B3&" - "&Datos!B5'; rs['B1'].font = BOLD
    rs['A2'] = 'Concepto'; rs['B2'] = 'Param.'
    for i, c in enumerate(MES): rs[f'{c}2'] = f'={R2}!$B${10+i}'; rs[f'{c}2'].number_format = 'mmm-yy'
    rs['O2'] = 'Ajuste anual'; rs['P2'] = 'TOTAL AÑO'; rs['Q2'] = 'Computable'
    sec('INGRESOS')
    ing = [line(f'Ingresos - {r2[f"{col}9"].value} (col. {col})', lambda c, i, col=col: f'={R2}!{col}{10+i}', o=f'={R2}!{col}22') for col in 'CDE']
    otros = line('Otros resultados (RESULTADO 2 H45)', None, o=f'={R2}!H45')
    ti = line('TOTAL INGRESOS', lambda c, i: f'=SUM({c}{ing[0]}:{c}{otros})', o=f'=SUM(O{ing[0]}:O{otros})', bold=True, fill=TOT)
    sec('COSTO DE VENTAS (mensual estimado por margen; anual con inventario real)')
    ei = r[0]; cmv = ei + 4
    line('Existencia inicial bienes de cambio', lambda c, i: f'={R2}!$H$34' if i == 0 else f'={MES[i-1]}{ei+3}', ptot=f'=C{ei}')
    comp = [line(f'Compras - {r2[f"{col}10"].value} (col. {col})', lambda c, i, col=col: f'={R2}!{col}{11+i}', o=f'={R2}!{col}23') for col in 'JK']
    ef = r[0]
    line('Existencia final (mensual estimada / anual real)', lambda c, i: f'={c}{ei}+{c}{comp[0]}+{c}{comp[1]}-{c}{cmv}', ptot=f'={R2}!H36')
    line('COSTO DE VENTAS', lambda c, i: f'={c}{ti}/(1+$B${cmv+1})', ptot=f'=P{ei}+P{comp[0]}+P{comp[1]}-P{ef}', bold=True, o=f'=P{cmv}-SUM(C{cmv}:N{cmv})')
    rs[f'Q{cmv}'] = 'Col. O = diferencia entre lo estimado y el costo real'
    mg = r[0]; rs[f'A{mg}'] = 'Margen sobre costo para el CMV mensual (editable)'; rs[f'B{mg}'] = 0.3
    rs[f'B{mg}'].number_format = '0.0%'; rs[f'B{mg}'].font = Font(name='Arial', size=8, bold=True, color='0000FF'); rs[f'B{mg}'].fill = PatternFill('solid', fgColor='FFFF00')
    rs[f'B{mg}'].comment = Comment('CMV mensual = ingresos / (1 + este %). El total anual usa el inventario real (RESULTADO 2 H34 y H36).', 'Claude')
    rs[f'Q{mg}'] = f'=IFERROR("Real del año: "&TEXT((P{ti}-O{ti})/P{cmv}-1,"0%"),"")'; rs[f'Q{mg}'].font = Font(name='Arial', size=8, bold=True, color='C00000')
    r[0] += 1
    rb = line('RESULTADO BRUTO', lambda c, i: f'={c}{ti}-{c}{cmv}', ptot=f'=P{ti}-P{cmv}', bold=True, fill=TOT, o=f'=O{ti}-O{cmv}')
    mb = r[0]; rs[f'A{mb}'] = 'Margen bruto sobre ventas'
    for c in MES + ['P']:
        rs[f'{c}{mb}'] = f'=IFERROR({c}{rb}/{c}{ti},0)'; rs[f'{c}{mb}'].number_format = '0.0%'; rs[f'{c}{mb}'].font = Font(name='Arial', size=8, italic=True, color='808080')
    r[0] += 1
    sec('GASTOS DE LA ACTIVIDAD (RESULTADO 2 col. M y N)')
    gas = [line('Compras y gastos * IVA DISC. (col. M)', lambda c, i: f'={R2}!M{11+i}')]
    det = []
    for x in range(CI('C'), CI('P')):
        col = L(x); h = r2[f'{col}52'].value
        if h: det.append(line(f'{h} (detalle fila 53)', lambda c, i, col=col: f'={R2}!{col}{53+i}'))
    for x in range(CI('C'), CI('I')):
        col = L(x); h = r2[f'{col}69'].value
        if h: det.append(line(f'{h} (detalle fila 70)', lambda c, i, col=col: f'={R2}!{col}{70+i}'))
    if det:
        gas += det
        gas.append(line('Diferencia del detalle con la col. N (ajustes de la planilla)', lambda c, i: f'={R2}!N{11+i}-SUM({c}{det[0]}:{c}{det[-1]})'))
    tg = line('TOTAL GASTOS', lambda c, i: f'=SUM({c}{gas[0]}:{c}{gas[-1]})', bold=True, fill=TOT)
    am = line('Amortizaciones (anual / 12)', lambda c, i: f'={R2}!$G$44/12')
    rn = line('RESULTADO NETO 3RA CATEGORÍA', lambda c, i: f'={c}{rb}-{c}{tg}-{c}{am}', ptot=f'=P{rb}-P{tg}-P{am}', bold=True, fill=KEY, o=f'=O{rb}-O{tg}-O{am}')
    ac = line('Resultado acumulado', lambda c, i: f'=C{rn}' if i == 0 else f'={MES[i-1]}{r[0]}+{c}{rn}', ptot=None)
    for c in MES: rs[f'{c}{ac}'].font = Font(name='Arial', size=8, italic=True, color='808080')
    sec('DEDUCCIONES GENERALES (importes pagados, RESULTADO 2 filas 70-81)')
    ded = []
    for col in ('K', 'L', 'M', 'O', 'P', 'Q'):
        h = r2[f'{col}69'].value or r2[f'{col}68'].value
        if h and not is_formula(h) and str(h).strip().upper() != 'TOTAL':
            ded.append(line(f'{str(h).strip()} (col. {col})', lambda c, i, col=col: f'={R2}!{col}{70+i}'))
    sec('PAGOS A CUENTA')
    ret = line('Retenciones y percepciones de Ganancias', lambda c, i: f'=SUMIFS(Retenciones!$J:$J,Retenciones!$P:$P,{c}$2)')
    line('Anticipos ingresados', None, o='=F711!B53'); line('Imp. créditos y débitos computable (Ley 25413)', None, o='=F711!B54')
    sec('LIQUIDACIÓN ANUAL (hoja F711)')
    for t, f, kk in [('Resultado neto 3ra categoría', '=F711!B22', 0), ('Ajuste por inflación impositivo', '=F711!B23', 0),
                     ('Deducciones generales computables', '=-F711!B33', 0), ('Quebrantos de ejercicios anteriores', '=-F711!B36', 0),
                     ('Deducciones personales', '=-F711!B41', 0), ('GANANCIA NETA SUJETA A IMPUESTO', '=F711!B44', 1),
                     ('IMPUESTO DETERMINADO', '=F711!B45', 1), ('Pagos a cuenta', '=-F711!B56', 0), ('SALDO A PAGAR / (A FAVOR)', '=F711!B57', 1)]:
        rr = r[0]; rs[f'A{rr}'] = t; rs[f'P{rr}'] = f; money(rs[f'P{rr}'])
        if kk: rs[f'A{rr}'].font = BOLD; rs[f'P{rr}'].font = BOLD; rs[f'P{rr}'].fill = KEY
        r[0] += 1
    rr = r[0]; rs[f'A{rr}'] = 'Control: resultado mensual vs RESULTADO 2 (debe dar 0)'
    rs[f'P{rr}'] = f'=ROUND(P{rn}-({R2}!H47-{R2}!G47),2)'; money(rs[f'P{rr}'])
    rs[f'Q{rr}'] = f'=IF(P{rr}=0,"OK","REVISAR")'; rs[f'Q{rr}'].font = BOLD
    rs.column_dimensions['A'].width = 48; rs.column_dimensions['B'].width = 7
    for c in MES + ['O', 'P', 'Q']: rs.column_dimensions[c].width = 12
    rs.freeze_panes = 'C3'
    K['rs_rn'] = rn; K['rs_ret'] = ret; K['rs_ctrl'] = rr
    log.append(('Resultado', 'Rehecha (la hoja Resultado vieja no se usaba): una columna por mes, ajuste anual y total del año, con los mismos importes de RESULTADO 2 '
                '(ingresos C:E, compras J:K, gastos M y N con su detalle, amortizaciones G44). El costo de ventas mensual se estima con el margen editable; el anual usa el inventario real. '
                'La última fila controla que el resultado coincida con RESULTADO 2.'))


def build_f711(f7, cl, clv, CL, QC, K, wb, log):
    def money(x): x.number_format = NUM
    f7['A1'] = 'IMPUESTO A LAS GANANCIAS - PERSONA HUMANA (orden F.711) - datos de RESULTADO 2 y Ganancias'; f7['A1'].font = Font(name='Arial', size=12, bold=True)
    f7['C1'] = 'Período:'; f7['D1'] = '=Datos!B5'; f7['A2'] = '=Datos!B3'; f7['C2'] = 'CUIT:'; f7['D2'] = '=Datos!B7'; f7['D2'].number_format = '0'
    def row(r, label, b=None, c=None, d=None, bold=False, fill=None, inp=()):
        f7[f'A{r}'] = label
        for col, v in zip('BCD', (b, c, d)):
            if v is not None: f7[f'{col}{r}'] = v
            money(f7[f'{col}{r}'])
            if col in inp: f7[f'{col}{r}'].font = BLUE; f7[f'{col}{r}'].fill = INP
        if bold or fill:
            for col in 'ABCD':
                f7[f'{col}{r}'].font = Font(name='Arial', size=8, bold=True, color=('0000FF' if col in inp else None))
                if fill: f7[f'{col}{r}'].fill = fill
    def sec(r, t, h=('Importe', '', '')):
        f7[f'A{r}'] = t
        for c, x in zip('BCD', h):
            if x: f7[f'{c}{r}'] = x
    sec(4, '1. RESULTADO DE LA ACTIVIDAD (3ra categoría)')
    row(5, 'Ingresos de la actividad', f'={R2}!H41'); row(6, 'Otros resultados', f'={R2}!H45'); row(7, 'Total ingresos', '=B5+B6', bold=True)
    row(8, 'Existencia inicial de bienes de cambio', f'={R2}!H34'); row(9, 'Compras del ejercicio', f'={R2}!H35')
    row(10, 'Existencia final de bienes de cambio', f'={R2}!H36'); row(11, 'Costo de ventas', '=B8+B9-B10', bold=True)
    row(12, 'RESULTADO BRUTO', '=B7-B11', bold=True, fill=TOT); f7['C12'] = '=IFERROR(B12/B7,0)'; f7['C12'].number_format = '0.0%'; f7['D12'] = 'margen bruto'
    row(13, 'Gastos de la actividad (RESULTADO 2 col. M y N)', f'={R2}!G43'); row(19, 'Total gastos', '=B13', bold=True)
    row(20, 'Amortizaciones', f'={R2}!G44'); row(21, 'Resultado venta de bienes de uso', None)
    row(22, 'RESULTADO NETO 3RA CATEGORÍA', '=B12-B19-B20+B21', bold=True, fill=KEY)
    f7['C22'] = f'=IF(AND(ROUND(B22-Resultado!P{K["rs_rn"]},0)=0,ROUND(B22-({R2}!H47-{R2}!G47),0)=0),"OK vs Resultado y RESULTADO 2","DIFERENCIA")'
    f7['C22'].font = Font(name='Arial', size=8, bold=True, color='008000')
    row(23, 'Ajuste por inflación impositivo (AJUSTE xINF F26:F28)', "='AJUSTE xINF'!F26+'AJUSTE xINF'!F27+'AJUSTE xINF'!F28")
    row(24, 'RESULTADO NETO AJUSTADO', '=B22+B23', bold=True)
    sec(26, '2. DEDUCCIONES GENERALES (según la hoja Ganancias)')
    row(27, 'Gastos y deducciones especiales - aportes (Ganancias N8)', '=Ganancias!N8')
    row(28, 'Servicio doméstico (Ganancias P13, pagado con tope)', '=Ganancias!P13')
    row(29, 'Cuota médico asistencial (Ganancias P15)', '=N(Ganancias!P15)')
    row(33, 'Total deducciones generales', '=SUM(B27:B32)', bold=True)
    sec(35, '3. DETERMINACIÓN DEL IMPUESTO')
    row(36, 'Quebrantos de ejercicios anteriores (Ganancias P21)', '=N(Ganancias!P21)')
    row(37, 'Ganancia neta antes de deducciones personales', '=B24-B33-B36', bold=True)
    row(38, 'Ganancia no imponible (Ganancias K24)', '=N(Ganancias!K24)'); row(39, 'Cargas de familia (Ganancias L25)', '=N(Ganancias!L25)')
    row(40, 'Deducción especial (Ganancias M24)', '=N(Ganancias!M24)'); row(41, 'Total deducciones personales', '=SUM(B38:B40)', bold=True)
    row(42, 'Ganancia neta sujeta según hoja Ganancias (P29, sin ajuste por inflación)', '=Ganancias!P29')
    row(43, 'Ganancia (quebranto) neta sujeta según este cálculo', '=B37-B41')
    row(44, 'GANANCIA NETA SUJETA A IMPUESTO (la que usa Ganancias: S76 = AJUSTE xINF F33)', '=Ganancias!S76', bold=True, fill=KEY)
    f7['C44'] = '=IF(ROUND(MAX(0,B44)-MAX(0,B43),0)=0,"igual al cálculo","distinta: revisar AJUSTE xINF")'; f7['C44'].font = Font(name='Arial', size=8, bold=True, color='C00000')
    row(45, 'IMPUESTO DETERMINADO', '=' + imp('B44'), bold=True, fill=KEY)
    f7['C45'] = '=IFERROR(VLOOKUP(B44,Datos!$G$13:$J$21,4,TRUE),0)'; f7['C45'].number_format = '0%'; f7['D45'] = 'alícuota marginal'
    f7['A46'] = 'Control: impuesto vs hoja Ganancias (P31)'; f7['B46'] = '=ROUND(B45-Ganancias!P31,0)'; money(f7['B46'])
    f7['C46'] = '=IF(B46=0,"OK","REVISAR")'; f7['C46'].font = Font(name='Arial', size=8, bold=True, color='008000')
    sec(51, '4. SALDO DE LA DECLARACIÓN JURADA')
    row(52, 'Retenciones y percepciones (hoja Retenciones)', f'=Resultado!P{K["rs_ret"]}')
    row(53, 'Anticipos ingresados (AJUSTE xINF F38)', "=N('AJUSTE xINF'!F38)")
    row(54, 'Imp. créditos y débitos computable (AJUSTE xINF F40)', "=N('AJUSTE xINF'!F40)")
    row(55, 'Saldo a favor de la DDJJ anterior', 0, inp=('B',))
    row(56, 'Total pagos a cuenta', '=SUM(B52:B55)', bold=True)
    row(57, 'SALDO A PAGAR / (A FAVOR)', '=B45-B56', bold=True, fill=KEY); f7['C57'] = '=IF(B57>=0,"a pagar","a favor")'
    row(58, 'Anticipos período siguiente: base (impuesto - retenciones)', '=MAX(0,B45-B52)', None, '=B58*20%'); f7['C58'] = '5 anticipos de'
    r = 60; sec(r, '5. CAPITAL AFECTADO A LA ACTIVIDAD', (None, None, None))
    f7[f'B{r}'] = '=Ganancias!D2'; f7[f'C{r}'] = '=Ganancias!E2'
    for c in 'BC': f7[f'{c}{r}'].number_format = 'dd/mm/yyyy'
    r += 1
    def lbl(rr, cols):
        p = [str(cl[f'{c}{rr}'].value).strip(' .') for c in cols if isinstance(cl[f'{c}{rr}'].value, str) and not is_formula(cl[f'{c}{rr}'].value)]
        return ' - '.join(p) if p else f'(fila {rr} sin rótulo)'
    for rr in range(4, 11):
        if cl[f'D{rr}'].value is None and cl[f'E{rr}'].value is None: continue
        row(r, lbl(rr, 'ABCF'), f'=Ganancias!D{rr}', f'=Ganancias!E{rr}'); r += 1
    row(r, 'Total bienes', '=Ganancias!D11', '=Ganancias!E11', bold=True); tb = r; r += 1
    for rr in range(13, 18):
        if cl[f'D{rr}'].value is None and cl[f'E{rr}'].value is None: continue
        row(r, 'Deuda: ' + lbl(rr, 'AB'), f'=Ganancias!D{rr}', f'=Ganancias!E{rr}'); r += 1
    row(r, 'Total deudas', '=Ganancias!D18', '=Ganancias!E18', bold=True); td = r; r += 1
    row(r, 'CAPITAL AFECTADO', f'=B{tb}-B{td}', f'=C{tb}-C{td}', bold=True, fill=TOT); r += 2
    sec(r, '6. PATRIMONIO TOTAL (bienes y deudas)', (None, None, 'Nota')); f7[f'B{r}'] = '=B60'; f7[f'C{r}'] = '=C60'
    for c in 'BC': f7[f'{c}{r}'].number_format = 'dd/mm/yyyy'
    r += 1
    for rr in range(25, 41):
        if cl[f'F{rr}'].value is None and cl[f'G{rr}'].value is None: continue
        row(r, lbl(rr, 'ABD'), f'=Ganancias!F{rr}', f'=Ganancias!G{rr}'); r += 1
    row(r, 'Total bienes', '=Ganancias!F41', '=Ganancias!G41', bold=True); r += 1
    for rr in range(43, 47):
        if cl[f'F{rr}'].value is None and cl[f'G{rr}'].value is None: continue
        row(r, 'Deuda: ' + lbl(rr, 'A'), f'=Ganancias!F{rr}', f'=Ganancias!G{rr}'); r += 1
    row(r, 'Total deudas', '=Ganancias!F47', '=Ganancias!G47', bold=True); r += 1
    row(r, 'PATRIMONIO NETO', '=Ganancias!F48', '=Ganancias!G48', bold=True, fill=TOT); pn = r; r += 2
    sec(r, '7. JUSTIFICACIÓN DE VARIACIONES PATRIMONIALES'); r += 1
    j0 = r
    row(r, 'Patrimonio neto al inicio', f'=B{pn}'); r += 1
    row(r, 'Ganancia neta del ejercicio', '=B37'); r += 1
    row(r, 'Amortizaciones (no generan salida de fondos)', '=B20'); r += 1
    row(r, 'Ganancias exentas / no gravadas', '=N(Ganancias!P34)'); r += 1
    row(r, 'Herencias, legados y donaciones recibidas', '=N(Ganancias!P35)'); r += 1
    row(r, 'Total que justifica', f'=SUM(B{j0}:B{r-1})', bold=True); tj = r; r += 1
    row(r, 'Patrimonio neto al cierre', f'=C{pn}'); r += 1
    row(r, 'Otros conceptos que no justifican', '=N(Ganancias!O40)'); r += 1
    row(r, 'MONTO CONSUMIDO', f'=B{tj}-B{tj+1}-B{tj+2}', bold=True, fill=KEY)
    f7[f'C{r}'] = '=Ganancias!O39'; f7[f'D{r}'] = '← según hoja Ganancias (O39)'; money(f7[f'C{r}'])
    f7.column_dimensions['A'].width = 62
    for c in 'BC': f7.column_dimensions[c].width = 13
    f7.column_dimensions['D'].width = 26
    f7.freeze_panes = 'A4'
    log.append(('F711', 'Hoja nueva con la liquidación en el orden del F.711, tomando RESULTADO 2, Ganancias y AJUSTE xINF: resultado de la actividad, ajuste por inflación, '
                'deducciones generales, determinación del impuesto con la escala 2026, saldo de la DDJJ, capital afectado, patrimonio y justificación. '
                'Controla resultado e impuesto contra RESULTADO 2 / Ganancias.'))
