"""Hoja 'DDJJ Ganancias PJ' para sociedades (liquidación de IVA + estimación de Ganancias art. 73)."""
from openpyxl.utils import get_column_letter as L
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from common import *

NUM = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
ESC73 = [(0, 133514185.74, 0, .25), (133514185.74, 1335141857.38, 33378546.43, .30), (1335141857.38, None, 393866847.93, .35)]
VH, VA, CP = "'Ventas Hol'", "'Ventas Aconpy'", "'Clasif Prov'"


def datos(d, cfg, log):
    if cfg.get('nombre_fix'): d['B3'] = cfg['nombre_fix']
    if cfg.get('cuit_fix'): d['B7'] = int(cfg['cuit_fix'])
    elif cfg.get('cuit_fix') == '': d['B7'] = None
    for k in list(d._cells):
        r, c = k
        if (11 <= r <= 30) or (r <= 6 and c >= 5): del d._cells[k]
    d.merged_cells.ranges = set()
    log.append(('Datos', f"Corregidos contribuyente y CUIT (venían de otra planilla): {cfg.get('nombre_fix')} - {cfg.get('cuit_fix') or 'CUIT a completar'}. "
                'Se borraron la escala y deducciones de personas humanas (no aplican a una sociedad y daban #REF).'))


def build(ws, wb, cfg, log):
    MES = [L(c) for c in range(3, 15)]
    def money(x): x.number_format = NUM
    ws['A1'] = 'IMPUESTO A LAS GANANCIAS - PERSONA JURÍDICA (art. 73 LIG) - estimación desde la liquidación de IVA'
    ws['A1'].font = Font(name='Arial', size=12, bold=True)
    ws['A2'] = '=Datos!B3&"  -  CUIT "&Datos!B7&"  -  ejercicio "&YEAR(Datos!B9)'
    ws['A3'] = 'Concepto'; ws['B3'] = 'Param.'
    for i, c in enumerate(MES):
        ws[f'{c}3'] = '=Datos!$B$9' if i == 0 else f'=DATE(YEAR({MES[i-1]}3),MONTH({MES[i-1]}3)+1,1)'
        ws[f'{c}3'].number_format = 'mmm-yy'
    ws['O3'] = 'Ajuste anual'; ws['P3'] = 'TOTAL AÑO'; ws['Q3'] = 'Nota'
    r = [4]
    def sec(t):
        ws[f'A{r[0]}'] = t; ws[f'A{r[0]}'].font = BOLD
        for c in ['A', 'B'] + MES + ['O', 'P', 'Q']: ws[f'{c}{r[0]}'].fill = SEC
        r[0] += 1
    def line(label, fm=None, ptot='sum', bold=False, fill=None, o=None, inp=False, inp_o=False, nota=None):
        rr = r[0]; ws[f'A{rr}'] = label
        if fm:
            for i, c in enumerate(MES):
                v = fm(c, i)
                if v is not None: ws[f'{c}{rr}'] = v
        if o is not None: ws[f'O{rr}'] = o
        if ptot == 'sum': ws[f'P{rr}'] = f'=SUM(C{rr}:O{rr})'
        elif ptot: ws[f'P{rr}'] = ptot
        for c in MES + ['O', 'P']:
            money(ws[f'{c}{rr}'])
            if (inp and c in MES) or (inp_o and c == 'O'): ws[f'{c}{rr}'].font = BLUE; ws[f'{c}{rr}'].fill = INP
        if bold or fill:
            for c in ['A'] + MES + ['O', 'P']:
                ws[f'{c}{rr}'].font = Font(name='Arial', size=8, bold=True, color=('0000FF' if ((inp and c in MES) or (inp_o and c == 'O')) else None))
                if fill: ws[f'{c}{rr}'].fill = fill
        if nota: ws[f'Q{rr}'] = nota
        r[0] += 1; return rr
    def hl(row, c):
        return f"IFERROR(HLOOKUP({c}$3,{CP}!$C${row[0]}:$N${row[1]},{row[1]-row[0]+1},0),0)"
    sec('1. ESTADO DE RESULTADOS (desde los libros de IVA y Clasif Prov)')
    vg = line('Ventas netas gravadas', lambda c, i: f"=SUMIFS({VH}!$G:$G,{VH}!$P:$P,{c}$3)+SUMIFS({VA}!$AC:$AC,{VA}!$AL:$AL,{c}$3)")
    ve = line('Ventas exentas / no gravadas', lambda c, i: f"=SUMIFS({VH}!$K:$K,{VH}!$P:$P,{c}$3)+SUMIFS({VA}!$AG:$AG,{VA}!$AL:$AL,{c}$3)")
    oi = line('Otros ingresos', None, inp=True, inp_o=True)
    ti = line('TOTAL INGRESOS', lambda c, i: f'=SUM({c}{vg}:{c}{oi})', o=f'=O{oi}', bold=True, fill=TOT)
    ei = line('Existencia inicial de mercadería', None, ptot='=O{}'.format(r[0]), inp_o=True, nota='cargar en col. O')
    cg = line('Compras de mercadería gravadas (Clasif Prov fila 2)', lambda c, i: f"={hl((1, 2), c)}")
    ce = line('Compras de mercadería exentas (Clasif Prov fila 3)', lambda c, i: f"={hl((1, 3), c)}")
    ef = line('Existencia final de mercadería', None, ptot='=O{}'.format(r[0]), inp_o=True, nota='cargar en col. O')
    cmv = line('COSTO DE MERCADERÍA VENDIDA', lambda c, i: f'={c}{cg}+{c}{ce}', ptot=f'=P{ei}+P{cg}+P{ce}-P{ef}', bold=True,
               o=f'=O{ei}-O{ef}', nota='mensual = compras; anual con existencias')
    rb = line('RESULTADO BRUTO', lambda c, i: f'={c}{ti}-{c}{cmv}', ptot=f'=P{ti}-P{cmv}', bold=True, fill=TOT, o=f'=O{ti}-O{cmv}')
    sec('GASTOS')
    cps = wb['Clasif Prov']
    gas = []
    for rr in range(10, 22):
        lab = cps[f'B{rr}'].value
        if lab and not is_formula(lab):
            gas.append(line(f'{str(lab).strip().capitalize()} (Clasif Prov fila {rr})', lambda c, i, rr=rr: f"={hl((9, rr), c)}"))
    for t in ['Sueldos y cargas sociales', 'Ingresos brutos y tasas', 'Gastos bancarios e Imp. créditos y débitos (parte no computable)',
              'Amortizaciones de bienes de uso', 'Otros gastos (sin comprobante en el libro de IVA)']:
        gas.append(line(t, None, inp=True, inp_o=True))
    tg = line('TOTAL GASTOS', lambda c, i: f'=SUM({c}{gas[0]}:{c}{gas[-1]})', o=f'=SUM(O{gas[0]}:O{gas[-1]})', bold=True, fill=TOT)
    rc = line('RESULTADO CONTABLE ANTES DE IMPUESTO', lambda c, i: f'={c}{rb}-{c}{tg}', ptot=f'=P{rb}-P{tg}', bold=True, fill=KEY, o=f'=O{rb}-O{tg}')
    line('Resultado acumulado', lambda c, i: f'=C{rc}' if i == 0 else f'={MES[i-1]}{r[0]}+{c}{rc}', ptot=None)
    r[0] += 1
    sec('2. DETERMINACIÓN DEL IMPUESTO (importes anuales, col. P)')
    def an(label, f=None, inp=False, bold=False, fill=None, nota=None):
        rr = r[0]; ws[f'A{rr}'] = label
        if f is not None: ws[f'P{rr}'] = f
        money(ws[f'P{rr}'])
        if inp: ws[f'P{rr}'].font = BLUE; ws[f'P{rr}'].fill = INP
        if bold or fill:
            ws[f'A{rr}'].font = BOLD; ws[f'P{rr}'].font = Font(name='Arial', size=8, bold=True, color=('0000FF' if inp else None))
            if fill: ws[f'P{rr}'].fill = fill
        if nota: ws[f'Q{rr}'] = nota
        r[0] += 1; return rr
    a0 = an('Resultado contable antes de impuesto', f'=P{rc}')
    a1 = an('(+) Gastos no deducibles', 0, inp=True, nota='multas, gastos sin comprobante, excedentes de topes, etc.')
    a2 = an('(+) Impuesto a las ganancias contabilizado como gasto', 0, inp=True)
    a3 = an('(-) Ingresos exentos o no gravados', 0, inp=True)
    a4 = an('(+/-) Ajuste por inflación impositivo', 0, inp=True, nota='Título VI LIG (si corresponde)')
    a5 = an('(+/-) Otros ajustes impositivos', 0, inp=True)
    ri = an('RESULTADO IMPOSITIVO DEL EJERCICIO', f'=P{a0}+P{a1}+P{a2}-P{a3}+P{a4}+P{a5}', bold=True, fill=TOT)
    qd = an('Quebrantos de ejercicios anteriores disponibles', 0, inp=True)
    qc = an('(-) Quebrantos computados', f'=MIN(P{qd},MAX(P{ri},0))')
    gn = an('GANANCIA NETA SUJETA A IMPUESTO', f'=MAX(0,P{ri}-P{qc})', bold=True, fill=KEY)
    esc0 = None  # se completa abajo
    imp_r = an('IMPUESTO DETERMINADO (escala art. 73)', None, bold=True, fill=KEY)
    al = an('Alícuota marginal', None)
    ws[f'Q{al}'] = 'efectiva:'
    sec('3. SALDO DE LA DECLARACIÓN JURADA')
    p1 = an('Retenciones y percepciones de Ganancias (hoja Retenciones)', '=SUMIFS(Retenciones!$J:$J,Retenciones!$C:$C,"*GANANCIA*")+SUMIFS(Retenciones!$J:$J,Retenciones!$D:$D,"*GANANCIA*")',
            nota='revisar: suma las filas cuyo impuesto dice Ganancias')
    p2 = an('Anticipos ingresados', 0, inp=True)
    p3 = an('Imp. créditos y débitos computable (Ley 25413)', 0, inp=True)
    p4 = an('Saldo a favor del ejercicio anterior', 0, inp=True)
    tp = an('Total pagos a cuenta', f'=SUM(P{p1}:P{p4})', bold=True)
    sd = an('SALDO A PAGAR / (A FAVOR)', f'=P{imp_r}-P{tp}', bold=True, fill=KEY)
    ws[f'Q{sd}'] = f'=IF(P{sd}>=0,"a pagar","a favor")'
    ba = an('Anticipos ejercicio siguiente: base (impuesto - retenciones)', f'=MAX(0,P{imp_r}-P{p1})')
    a_1 = an('   1° anticipo (25%)', f'=P{ba}*25%'); a_n = an('   2° a 10° anticipo (8,33% c/u)', f'=P{ba}*8.33%')
    r[0] += 1
    # escala art. 73
    e0 = r[0]
    ws[f'A{e0}'] = 'ESCALA ART. 73 LIG - ejercicios iniciados desde el 01/01/2026 (ARCA)'; ws[f'A{e0}'].font = BOLD
    for j, h in enumerate(['Más de $', 'A $', 'Pagarán $', 'Más el %', 'Sobre el excedente de $']):
        ws.cell(e0 + 1, 3 + j, h)
    for i, (a, b, f, p) in enumerate(ESC73):
        rr = e0 + 2 + i
        ws.cell(rr, 3, a); ws.cell(rr, 4, b if b is not None else 'en adelante'); ws.cell(rr, 5, f); ws.cell(rr, 6, p); ws.cell(rr, 7, a)
        for cc in (3, 4, 5, 7): money(ws.cell(rr, cc)); ws.cell(rr, cc).font = BLUE
        ws.cell(rr, 6).number_format = '0%'; ws.cell(rr, 6).font = BLUE
    ws[f'A{e0+5}'] = 'Fuente: ARCA - Ganancias-Escala-PJ-2026.pdf (los montos se actualizan cada año por IPC; para ejercicios desde 2027 hay escala nueva).'
    ws[f'A{e0+5}'].font = Font(name='Arial', size=8, italic=True, color='808080')
    rng = f'$C${e0+2}:$G${e0+4}'
    x = f'P{gn}'
    ws[f'P{imp_r}'] = f'=IF({x}<=0,0,VLOOKUP({x},{rng},3,TRUE)+({x}-VLOOKUP({x},{rng},5,TRUE))*VLOOKUP({x},{rng},4,TRUE))'
    ws[f'P{al}'] = f'=IFERROR(VLOOKUP({x},{rng},4,TRUE),0.25)'; ws[f'P{al}'].number_format = '0%'
    ws[f'R{al}'] = f'=IFERROR(P{imp_r}/P{gn},0)'; ws[f'R{al}'].number_format = '0.0%'
    ws.column_dimensions['A'].width = 52; ws.column_dimensions['B'].width = 6
    for c in MES + ['O', 'P']: ws.column_dimensions[c].width = 12
    ws.column_dimensions['Q'].width = 34
    ws.freeze_panes = 'C4'
    ws.sheet_view.showGridLines = False
    ws.auto_filter.ref = f'A3:Q{ws.max_row}'
    log.append(('DDJJ Ganancias PJ', 'Hoja nueva para estimar el impuesto a las ganancias de la sociedad: estado de resultados mensual con ventas (Holistor + Aconpy), '
                'compras de mercadería y gastos según Clasif Prov; celdas azules para lo que no surge del IVA (existencias, sueldos, impuestos, amortizaciones, otros ingresos). '
                'Luego ajustes impositivos, quebrantos, impuesto con la escala del art. 73 (2026), pagos a cuenta, saldo y anticipos del ejercicio siguiente (1° 25% y 9 de 8,33%).'))


def formato(ws, hdr):
    hdr(ws, ws[3][:17])
