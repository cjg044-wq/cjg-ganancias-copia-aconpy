"""Arma la copia ACONPY de un Excel de Ganancias persona humana (estructura estándar del estudio).
Uso: python build_ph.py CLIENTE   (ver CLIENTES abajo)"""
import sys, re, json
from copy import copy
import openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from common import *

FMT = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
NUM = FMT

import os
CLIENTES_PATH = os.environ.get('CLIENTES_JSON', 'clientes.json')
CLIENTES = json.load(open(CLIENTES_PATH)) if os.path.exists(CLIENTES_PATH) else {}


def build(key):
    cfg = CLIENTES[key]
    SRC = cfg['src']; OUT = cfg['out']
    wb = openpyxl.load_workbook(SRC)
    wv = openpyxl.load_workbook(SRC, data_only=True)
    tpl = openpyxl.load_workbook(TEMPLATE)
    log = [tuple(x) for x in cfg.get('notas_leeme', [])]; warn = []
    CL = cfg['hoja']
    if cfg.get('renombrar_hoja'):
        new = cfg['renombrar_hoja']
        wb[CL].title = new
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if is_formula(c.value) and (CL + '!') in c.value:
                        c.value = re.sub(rf"(?<![A-Za-z'])'?{CL}'?!", f"{new}!", c.value)
        for dn in list(wb.defined_names):
            t = str(wb.defined_names[dn].attr_text)
            if (CL + '!') in t: wb.defined_names[dn].attr_text = re.sub(rf"'?{CL}'?!", f"{new}!", t)
        extra = ''
        log.append(('Hoja del cliente', f'La hoja "{CL}"{extra} se renombró "{new}" (mismo nombre en todos los archivos) y se actualizaron las fórmulas que la usan.'))
        wv[CL].title = new
        CL = new
    cl = wb[CL]; clv = wv[CL]
    QC = f"'{CL}'" if ' ' in CL else CL   # referencia a la hoja del cliente en fórmulas

    # ---------- 0. hojas sobrantes ----------
    for s in ['Notif al cliente Mensual']:
        if s in wb.sheetnames and wb[s].max_row <= 1 and wb[s].max_column <= 1:
            del wb[s]; log.append(('Hojas', f'Eliminada "{s}" (vacía).'))

    # ---------- 1. Ventas / Compras Holistor ----------
    v = wb['Ventas']; c = wb['Compras']
    lv = last_data_row(v, {1, 2, 4}, 2); lc = last_data_row(c, {2, 5, 6}, 6)
    MV = max(2000, lv + 200); MC = max(2000, lc + 200)
    drop_cells(v, maxrow=MV); drop_cells(c, maxrow=MC)
    v['Q1'] = 'Pto Vta'
    for r in range(2, MV + 1):
        v[f'P{r}'] = (f'=IF($A{r}="","",IF(ISNUMBER($A{r}),DATE(YEAR($A{r}),MONTH($A{r}),1),'
                      f'DATE(VALUE(RIGHT($A{r},4)),VALUE(MID($A{r},4,2)),1)))')
        v[f'P{r}'].number_format = 'mmm-yy'
        if cfg.get('pv_fix') or is_formula(v[f'Q{r}'].value) or v[f'Q{r}'].value in (None, ''):
            v[f'Q{r}'] = f'=IF($D{r}="","",VALUE(LEFT($D{r},LEN($D{r})-8)))'
    tmpl = {'Q': '=IF($F{r}="","",IFERROR(VLOOKUP($F{r},\'Clasif Prov\'!$Q:$R,2,0),"REVISAR"))',
            'R': '=IF($B{r}="","",IF(ISNUMBER($B{r}),DATE(YEAR($B{r}),MONTH($B{r}),1),DATE(VALUE(RIGHT($B{r},4)),VALUE(MID($B{r},4,2)),1)))',
            'S': '=IF($B{r}="","",$H{r}+$K{r}+$L{r})',
            'V': '=IF($B{r}="","",IF($N{r}=0,0,ROUND($N{r}/$H{r},3)))',
            'W': '=IF($B{r}="","",IFERROR(IF(V{r}=0,"OK",IF(OR(V{r}=0.105,V{r}=0.21,V{r}=0.27),"OK","VER")),"VER"))',
            'X': '=IF($F{r}="","",IFERROR(VLOOKUP($F{r},\'Clasif Prov\'!$Q:$S,3,0),"REVISAR"))'}
    for r in range(6, MC + 1):
        for col, f in tmpl.items():
            if not (is_formula(c[f'{col}{r}'].value) or c[f'{col}{r}'].value in (None, '')):
                continue   # valor cargado a mano: se respeta
            c[f'{col}{r}'] = f.format(r=r)
            if col == 'R': c[f'{col}{r}'].number_format = 'mmm-yy'
    c.auto_filter.ref = f'A5:X{MC}'
    log.append(('Ventas / Compras Hol', f'Datos hasta la fila {lv} (Ventas) y {lc} (Compras): formato y fórmulas recortados a {MV} / {MC} filas. ' +
                ('Punto de venta (Ventas col. Q) recalculado en todas las filas con una sola fórmula para números de 12 y 13 dígitos. ' if cfg.get('pv_fix') else 'Punto de venta (Ventas col. Q): las fórmulas pasan a una sola que sirve para números de 12 y 13 dígitos; los valores cargados a mano se respetan. ') +
                'Fórmulas auxiliares sin errores en filas vacías.'))

    for ref, why in (cfg.get('nota_a_comentario') or {}).items():
        sh, a = ref.split('!')
        x = wb[sh][a]
        if isinstance(x.value, str):
            x.comment = Comment(x.value, 'Nota original'); x.value = None
            log.append((sh, f'{a}: el texto "{x.comment.text}" estaba dentro de un rango que se suma ({why}) y daba #VALOR; se pasó a comentario de la celda.'))
    # ---------- 2. Datos ----------
    d = wb['Datos']
    if cfg.get('modo') == 'pj':
        import pj; pj.datos(d, cfg, log)
    else:
      datos_2026(d, cfg.get('nombre_fix'), cfg.get('cuit_fix'), cfg.get('anio_fix'))
      msg = 'Nueva tabla de parámetros 2026 (GNI, cargas de familia, deducción especial, topes y escala art. 94; fuente ARCA). Las cargas de familia se cargan en A32:B39.'
      if cfg.get('nombre_fix') or cfg.get('cuit_fix'):
          msg += f" Corregidos nombre y CUIT del contribuyente (venían de otra planilla): {cfg.get('nombre_fix')} - {cfg.get('cuit_fix')}."
      if cfg.get('anio_fix'):
          msg += f" Año corregido a {cfg['anio_fix']} (decía 2025)."
      log.append(('Datos', msg))

    if cfg.get('quitar_sueldos'):
        n0 = 0
        for row in cl.iter_rows():
            for x in row:
                if is_formula(x.value) and 'sueldos!' in x.value.lower(): x.value = None; n0 += 1
        if 'sueldos' in wb.sheetnames: del wb['sueldos']
        log.append((CL, f'Se quitó la hoja "sueldos" y las {n0} celdas que la tomaban (col. E, ingresos y aportes): eran datos de otro contribuyente; no tiene ingresos de cuarta categoría.'))
    # ---------- 3. hoja del cliente ----------
    if cfg.get('modo') == 'pj':
        K = {}
    elif cfg.get('modo') in ('resultado2',):
        import resultado2 as r2mod; K = r2mod.paso3(wb, cl, clv, CL, key, log)
    else:
        K = paso3_std(cl, clv, CL, key, log, cfg)
    if 'D. Generales' in wb.sheetnames and cfg.get('modo') not in ('resultado2',):
        wb['D. Generales']['A8'] = 'AUTONOMO / CAJA PREVISIONAL (JUBILACION)'; cl['N26'] = 'AUTON./CAJA'
    elif cfg.get('modo') in ('resultado2',):
        wb['RESULTADO 2']['O68'] = 'AUTONOMO / CAJA PREVISIONAL'
    # deducción especial: sólo si pagó autónomos los 12 meses
    if cfg.get('modo') in ('resultado2',):
        rng, txt = "'RESULTADO 2'!O70:O81", "RESULTADO 2 col. O (CPSPSPC)"
    else:
        rng, txt = f"{QC}!N27:N38", f"{CL} col. N (AUTONOMO)"
    d['F16'] = '¿Computa? (SI/NO)'; d['F17'] = 'SI'; d['F17'].fill = PatternFill('solid', fgColor='FFFF00'); d['F17'].font = Font(name='Arial', size=8, bold=True, color='0000FF')
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type='list', formula1='"SI,NO"', allow_blank=False); d.add_data_validation(dv); dv.add('F17')
    d['C17'] = '=IF(UPPER(TRIM(F17))="NO",0,1)'; d['C17'].font = Font(name='Arial', size=8); d['C17'].fill = PatternFill(fill_type=None)
    d['E17'] = f'="Poner SI o NO en F17 (SI por defecto). Meses con autónomos pagos: "&COUNTIF({rng},">0")&"/12"'
    log.append(('Datos', 'Deducción especial: se computa según F17 (SI/NO, por defecto SI); E17 informa los meses de autónomos cargados. Ganancia no imponible para todos.'))
    # ---------- 4. vínculos externos ----------
    import posixpath
    ext = {}
    for i, lk in enumerate(wb._external_links, start=1):
        ext[str(i)] = lk.file_link.Target if lk.file_link else '?'
    n_ext = 0; n_own = 0
    for ws in wb.worksheets:
        wsv = wv[ws.title] if ws.title in wv.sheetnames else None
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not (is_formula(f) and re.search(r"\[\d+\]", f)): continue
                own = re.sub(rf"'?\[\d+\]{re.escape(cfg['hoja'])}'?!", f"{QC}!", f)
                if ws.title == 'AJUSTE xINF' and own != f and not re.search(r"\[\d+\]", own):
                    cell.value = own; n_own += 1
                else:
                    cell.value = wsv[cell.coordinate].value if wsv else None; n_ext += 1
    wb._external_links = []
    for n in list(wb.defined_names):
        if '#REF' in str(wb.defined_names[n].attr_text): del wb.defined_names[n]
    if ext:
        t = f"Se quitaron los vínculos a otros archivos ({'; '.join(posixpath.basename(x).replace('%20', ' ') for x in ext.values())}): {n_ext} celdas pasadas a valor."
        if n_own: t += f" En AJUSTE xINF, {n_own} fórmulas que tomaban la hoja {cfg['hoja']} de otro año ahora toman la de este archivo (deducciones e impuesto 2026)."
        log.append(('Vínculos', t))

    # ---------- 5. hojas Aconpy ----------
    cap = cfg.get('filas_aconpy', 1500)
    for name, after, ncols_data, first_col in (('Ventas Aconpy', 'Ventas', 21, 1), ('Compras Aconpy', 'Compras', 22, 1)):
        src = tpl[name]
        ws = copy_sheet(src, wb, name, wb.sheetnames.index(after) + 1)
        for r in range(3, 1501):
            for cc in range(first_col, first_col + ncols_data):
                ws.cell(r, cc).value = None
        if cap > 1500:
            hcols = [cc for cc in range(1, ws.max_column + 1) if is_formula(ws.cell(3, cc).value) or ws.cell(3, cc).has_style]
            extend_rows(ws, 1500, 1501, cap, hcols)
        last = max(cap, 1500)
        for cc in range(1, ws.max_column + 1):
            x = ws.cell(1, cc)
            if is_formula(x.value): x.value = x.value.replace('1500', str(last))
        ws.auto_filter.ref = re.sub(r'\d+$', str(last), src.auto_filter.ref)
        RED = PatternFill('solid', start_color='FFC7CE', end_color='FFC7CE'); REDF = Font(name='Arial', size=8, bold=True, color='9C0006')
        GRN = PatternFill('solid', start_color='C6EFCE', end_color='C6EFCE'); GRNF = Font(name='Arial', size=8, bold=True, color='006100')
        if name == 'Ventas Aconpy':
            ws.conditional_formatting.add(f'AN3:AN{last}', CellIsRule(operator='equal', formula=['"VER"'], fill=RED, font=REDF)); cnt = 'D1'
        else:
            for col in ('AN', 'AT', 'AU'):
                for vv in ('REVISAR', 'VER'):
                    ws.conditional_formatting.add(f'{col}3:{col}{last}', CellIsRule(operator='equal', formula=[f'"{vv}"'], fill=RED, font=REDF))
            cnt = 'E1'
        ws.conditional_formatting.add(cnt, CellIsRule(operator='greaterThan', formula=['0'], fill=RED, font=REDF))
        ws.conditional_formatting.add(cnt, CellIsRule(operator='equal', formula=['0'], fill=GRN, font=GRNF))
    log.append(('Hojas Aconpy', f'"Ventas Aconpy" y "Compras Aconpy" (vacías, preparadas para {max(cap,1500):,} comprobantes). Se pega el Libro IVA discriminado desde la fila 3 '
                '(solo comprobantes). En Compras la col. A es el mes contable (vacía = mes de la fecha). Columnas auxiliares ocultas, controles en rojo y contador de errores en la fila 1.'))

    iv = wb['IVA-IIBB-CEI']
    for colx, val in (cfg.get('iva_pv') or {}).items():
        iv[f'{colx}8'] = val; ndup = 0
        for row in iv.iter_rows():
            for cell in row:
                f = cell.value
                if not (is_formula(f) and "'IVA-IIBB-CEI'!$E$8" in f and f"${colx}$8" not in f): continue
                new = f
                for j, k in reversed(calls(f)):
                    s_ = f[j:k]
                    if "'IVA-IIBB-CEI'!$E$8" in s_:
                        new = new[:j] + s_ + '+' + s_.replace("'IVA-IIBB-CEI'!$E$8", f"'IVA-IIBB-CEI'!${colx}$8") + new[k:]
                if new != f: cell.value = new; ndup += 1
        log.append(('IVA-IIBB-CEI', f'Punto de venta {val} agregado (celda {colx}8) y sumado en {ndup} fórmulas de los 12 bloques: antes esas facturas entraban porque el PV estaba cargado fijo como 4.'))
    # ---------- 6. traducción de fórmulas (Holistor + Aconpy) ----------
    nt = 0
    skip = {'Ventas', 'Compras', 'Ventas Aconpy', 'Compras Aconpy', 'Resultado'}
    for ws in wb.worksheets:
        if ws.title in skip: continue
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not (is_formula(f) and re.search(r"(?<![A-Za-z' ])(Ventas|Compras)!\$[A-Z]+:\$", f)): continue
                try:
                    new = wrap_sumifs(f)
                except KeyError as e:
                    warn.append(f'{ws.title}!{cell.coordinate}: {e}'); continue
                if new != f: cell.value = new; nt += 1
    log.append(('Resúmenes', f'{nt} fórmulas (IVA-IIBB-CEI, Clasif Prov, {CL} y otras) suman la hoja de Holistor más la de Aconpy. '
                'En el crédito fiscal por alícuota, lo de Aconpy usa el neto real de cada alícuota.'))
    iv = wb['IVA-IIBB-CEI']
    if not cfg.get('farmacia'):
        nl = 0
        for b in range(12):
            o = 30 * b
            for x in (f'J{7+o}', f'N{10+o}', f'N{9+o}'):
                if isinstance(iv[x].value, str) and re.search('medicam|farmac|colfacor', iv[x].value, re.I): iv[x].value = None; nl += 1
        if nl: log.append(('IVA-IIBB-CEI', 'Se sacaron los rótulos de farmacia ("Venta de Medicamentos", "COLFACOR") que venían de la planilla modelo.'))

    # renombrar Holistor
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if is_formula(cell.value) and ('Ventas' in cell.value or 'Compras' in cell.value):
                    g = rename_hol(cell.value)
                    if g != cell.value: cell.value = g
    wb['Ventas'].title = 'Ventas Hol'; wb['Compras'].title = 'Compras Hol'

    # ---------- 7. IVA mensual ----------
    ivm = copy_sheet(tpl['IVA mensual'], wb, 'IVA mensual', wb.sheetnames.index('IVA-IIBB-CEI') + 1)
    ivm.merged_cells.ranges = set()
    for m_ in tpl['IVA mensual'].merged_cells.ranges: ivm.merge_cells(str(m_))
    for rr in range(5, 17):
        for colx in 'DEH':
            x = ivm[f'{colx}{rr}']
            if is_formula(x.value): x.value = x.value.replace(',"B",', ',"<>A",')
    ivm['E1'] = iv['E8'].value; ivm['F1'] = iv['F8'].value; ivm['J1'] = iv['J8'].value if iv['J8'].value is not None else 0
    if "$Q:$Q" not in str(iv['E13'].value) and "$AM:$AM" not in str(iv['E13'].value):
        ivm['E1'] = '<>0'; ivm['F1'] = 0; ivm['J1'] = '<>0'
        ivm['C1'] = 'Ptos. vta.: todos ("<>0")'
        log.append(('IVA mensual', 'En IVA-IIBB-CEI las ventas no se filtran por punto de venta, así que en IVA mensual se toman todos (E1 y J1 = "<>0").'))
    ivv = wv['IVA-IIBB-CEI']
    for b in range(12):
        x = iv[f'E{25+30*b}'].value
        if is_formula(x):
            mm = re.match(r'=\+?([\d.]+)\*', x)
            x = float(mm.group(1)) if mm else ivv[f'E{25+30*b}'].value
        ivm[f'X{5+b}'] = x if isinstance(x, (int, float)) else None
    log.append(('IVA mensual', 'Liquidación de IVA resumida: una fila por mes, mismos cálculos que IVA-IIBB-CEI (débito por punto de venta, crédito por categoría y alícuota, '
                'prorrata por ventas exentas, contribuciones F931). Parámetros en la fila 1 (puntos de venta tomados del bloque de enero). '
                'Los ajustes cargados a mano dentro de cada bloque de IVA-IIBB-CEI no están en esta hoja.'))

    # ---------- 8. Resultado (nuevo, desde la hoja del cliente) ----------
    rs = f7 = None
    if cfg.get('modo') == 'pj' and cfg.get('sin_ddjj_pj'):
        log.append(('DDJJ Ganancias PJ', f"No se agrega: el ejercicio cierra en {cfg.get('cierre', 'otro mes')} (la hoja calcula año calendario)."))
    elif cfg.get('modo') == 'pj':
        pjs = wb.create_sheet('DDJJ Ganancias PJ', wb.sheetnames.index('IVA mensual') + 1)
        pj.build(pjs, wb, cfg, log)
    else:
      idx = wb.sheetnames.index('Resultado'); del wb['Resultado']
      rs = wb.create_sheet('Resultado', idx)
      if cfg.get('modo') in ('resultado2',): r2mod.build_resultado(rs, cl, CL, QC, K, wb, log)
      else: build_resultado(rs, cl, CL, QC, K, wb, log)
    # ---------- 9. F711 ----------
    if cfg.get('modo') != 'pj':
      f7 = wb.create_sheet('F711', wb.sheetnames.index(CL) + 1)
      if cfg.get('modo') in ('resultado2',): r2mod.build_f711(f7, cl, clv, CL, QC, K, wb, log)
      else: build_f711(f7, cl, clv, CL, QC, K, wb, log)

    pg = cfg.get('pagos')
    if pg is not None and f7 is not None:
        aj = wb['AJUSTE xINF']
        f7['B53'] = pg['anticipos']; f7['B55'] = pg['saldo_favor']; f7['B54'] = 0
        f7['A53'] = 'Anticipos ingresados (según DDJJ del año anterior)'; f7['A54'] = 'Imp. créditos y débitos computable (Ley 25413)'
        for a in ('B53', 'B54', 'B55'):
            f7[a].font = BLUE; f7[a].fill = INP; f7[a].number_format = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
        f7['B53'].comment = Comment(pg['nota_ant'], 'Claude'); f7['B55'].comment = Comment(pg['nota_saldo'], 'Claude')
        for lbl_, fml in (('ANTICIPOS PAGADOS', '=F711!B53'), ('RETENCIONES', '=F711!B52'), ('IMP DEB CRED', '=F711!B54')):
            rr = find_label(aj, lbl_, cols=range(3, 6), exact=True)
            if rr: aj[f'F{rr}'] = fml
        log.append(('F711 / AJUSTE xINF', 'Anticipos, retenciones y Ley 25413 de AJUSTE xINF venían copiados de otra planilla. Ahora AJUSTE xINF toma los de F711: '
                    f"retenciones de la hoja Retenciones; anticipos {pg['anticipos']:,.2f} y saldo a favor anterior {pg['saldo_favor']:,.2f} según {pg['fuente']} (ver comentarios en F711 B53 y B55)."))
    # ---------- 10. LEEME ----------
    lm = wb.create_sheet('LEEME', 0)
    lm['A1'] = f"CAMBIOS EN ESTA COPIA (respecto de {cfg['src_name']})"; lm['A1'].font = Font(name='Arial', size=12, bold=True)
    lm['A2'] = 'Hoja'; lm['B2'] = 'Cambio'
    for i, (h, t) in enumerate(log, start=3):
        lm[f'A{i}'] = h; lm[f'A{i}'].font = BOLD; lm[f'B{i}'] = t; lm[f'B{i}'].alignment = Alignment(wrap_text=True, vertical='top')
    lm.column_dimensions['A'].width = 20; lm.column_dimensions['B'].width = 120
    lm.auto_filter.ref = f'A2:B{lm.max_row}'

    # ---------- 11. formato ----------
    ref = tpl['Ventas Aconpy']['A2']
    def hdr(ws, cells, wrap=False):
        for x in cells:
            if type(x).__name__ == 'MergedCell' or x.value is None: continue
            x.font = copy(ref.font); x.fill = copy(ref.fill); x.border = copy(ref.border)
            a = copy(ref.alignment); a.wrap_text = wrap; x.alignment = a
    hdr(lm, lm[2][:2])
    if rs is not None: hdr(rs, rs[2][:17])
    if 'DDJJ Ganancias PJ' in wb.sheetnames: pj.formato(wb['DDJJ Ganancias PJ'], hdr)
    for r in range(1, (f7.max_row + 1) if f7 is not None else 0):
        if isinstance(f7.cell(r, 1).value, str) and re.match(r'^\d\. ', f7.cell(r, 1).value):
            for x in f7[r][:4]:
                if x.value is None: x.value = ''
            hdr(f7, f7[r][:4])
            for x in f7[r][:4]:
                if x.value == '': x.value = None
    if cfg.get('modo') != 'pj':
        for r in (12, 31): hdr(d, [d.cell(r, i) for i in range(1, 12)])
    for n in [x for x in ['LEEME', 'Resultado', 'F711', 'DDJJ Ganancias PJ'] if x in wb.sheetnames]:
        arial8(wb[n]); wb[n].sheet_view.showGridLines = False
    for n in ['IVA mensual', 'Ventas Aconpy', 'Compras Aconpy']:
        wb[n].sheet_view.showGridLines = False
    if cfg.get('modo') != 'pj': arial8(d, (11, 45))
    if rs is not None: rs.auto_filter.ref = f'A2:Q{rs.max_row}'
    if f7 is not None: f7.auto_filter.ref = f'A4:D{f7.max_row}'
    for ws in wb.worksheets:
        ws.sheet_view.selection[0].activeCell = 'A1'; ws.sheet_view.selection[0].sqref = 'A1'
        ws.sheet_view.topLeftCell = 'A1'
        for p in ws.sheet_view.pane and [ws.sheet_view.pane] or []: pass
    for n in ['LEEME', 'IVA mensual', 'Ventas Aconpy', 'Compras Aconpy', 'Resultado', 'F711', 'DDJJ Ganancias PJ']:
        if n in wb.sheetnames:
            ws = wb[n]; ws.sheet_format.defaultRowHeight = 11.25; ws.sheet_format.customHeight = True
            for r in range(1, ws.max_row + 1): ws.row_dimensions[r].height = 11.25
    wb.active = 0
    for ws in wb.worksheets: ws.sheet_view.tabSelected = (ws.title == 'LEEME')
    # error de tipeo del modelo (bloque de mayo): K141 multiplicaba por 5141 en vez de $J$20
    if 'IVA-IIBB-CEI' in wb.sheetnames:
        iv = wb['IVA-IIBB-CEI']; fix = []
        for row in iv.iter_rows(min_col=11, max_col=13):
            for x in row:
                if isinstance(x.value, str) and re.fullmatch(r'=\+E(\d+)\*E\$19\*5141', x.value):
                    x.value = x.value.replace('*5141', '*$J$20'); fix.append(x.coordinate)
        if fix and 'LEEME' in wb.sheetnames:
            lm = wb['LEEME']; r = lm.max_row + 1
            lm[f'A{r}'] = 'IVA-IIBB-CEI'; lm[f'A{r}'].font = BOLD
            lm[f'B{r}'] = f"Corregido error de tipeo del modelo en el bloque de mayo ({', '.join(fix)}): multiplicaba por 5141 en vez de $J$20."
            lm[f'B{r}'].alignment = Alignment(wrap_text=True, vertical='top'); lm.auto_filter.ref = f'A2:B{r}'
    wb.save(OUT)
    return log, warn, K


def paso3_std(cl, clv, CL, key, log, cfg=None):
    # ---------- 3. hoja del cliente ----------
    K = {}
    def lab(name, text, **kw):
        r = find_label(cl, text, **kw)
        if r is None: raise RuntimeError(f'{key}: no encuentro "{text}" en {CL}')
        K[name] = r; return r
    lab('ei', 'E.I. BS'); lab('ef', 'E.F. BS'); lab('ti', 'TOTAL INGRESOS - TOTAL R.1')
    lab('cv', 'COSTO DE VENTAS', start=K['ef']); lab('cg', 'COMPRAS Y GASTOS - COL.IV')
    lab('am', 'AMORTIZACIONES', start=K['ti']); lab('vbu', 'RESULTADO VTA. BS. USO'); lab('qb', 'QUEBRANTO/BENEFICIO')
    lab('b5', 'BIENES(R.5)'); lab('t5', '. Total R.5'); lab('d6', 'DEUDAS(R.6)'); lab('t6', '. Total R.6'); lab('cap', 'CAPITAL NETO AFEC')
    lab('a', 'a. T.Ingresos'); lab('c', 'c. Gastos y deduc'); lab('e', 'e. Resultado Neto Total'); lab('f', 'f. Seguro de Vida')
    lab('g', 'g. Aportes a Obras'); lab('i', 'i. Subtotal'); lab('l', 'l. Quebrantos'); lab('n', 'n. G.N.I')
    lab('car', 'Cargas de familia', start=K['n']); lab('ns', 'Ganancia neta sujeta'); lab('o', 'o. Impuesto Determinado')
    lab('rb1', 'Inc RUBRO 1 - BIENES', cols=range(9, 14)); lab('rb1t', 'TOTAL - Suma inc', cols=range(9, 14), start=K['rb1'])
    lab('rb2', 'Inc RUBRO 2 - DEUDAS', cols=range(9, 14)); lab('rb2t', 'TOTAL - Suma inc', cols=range(9, 14), start=K['rb2'])
    lab('r7', 'RUBRO 7 - TOTAL DEL P.N', cols=range(9, 14))
    lab('gex', 'Importes de ganancias net'); lab('her', 'Bienes recibidos por here'); lab('mc', 'Monto consumido')
    K['tot'] = K['car'] + 1
    ho = cl[f"H{K['o']}"].value
    mr = find_label(cl, 'Ganancia neta imponible acum', cols=range(15, 16))
    if mr is None: raise RuntimeError(f'{key}: no encuentro la escala (O "Ganancia neta imponible acum")')
    K['m'] = mr
    if not re.match(rf"=\+?\$?M\$?{mr}$", str(ho).strip()):
        cl[f"H{K['o']}"] = f'=+M{mr}'
        log.append((CL, f"El impuesto determinado (H{K['o']}) estaba {'vacío' if ho is None else 'como ' + str(ho)}: ahora toma M{mr} (impuesto según escala)."))
    if cl[f'R{mr+10}'].value not in (35, 0.35):
        raise RuntimeError(f'{key}: escala no está donde se espera (R{mr+10}={cl[f"R{mr+10}"].value})')
    nblank = 0
    for row in cl.iter_rows():
        for x in row:
            if isinstance(x.value, str) and x.value.strip() == '' and type(x).__name__ != 'MergedCell':
                x.value = None; nblank += 1
    if nblank: log.append((CL, f'{nblank} celdas que tenían solo espacios se vaciaron (sumadas en fórmulas daban #VALOR).'))
    # GNI / deducción especial / cargas
    keep = []
    for x, fml, txt in ((f"B{K['n']}", '=Datos!D13', 'GNI'), (f"D{K['n']}", '=Datos!D17+Datos!D18', 'deducción especial'),
                        (f"C{K['car']}", '=Datos!D14+Datos!D15+Datos!D16', 'cargas de familia')):
        v0 = cl[x].value
        propia = (txt == 'deducción especial' and (cfg or {}).get('deduc_especial_propia'))
        if not propia:
            cl[x] = fml; cl[x].number_format = '#,##0.00'
        else:
            keep.append(f'{txt} ({x} = {v0}, cuarta categoría)')
    if keep:
        log.append((CL, 'Se mantiene la deducción especial propia de cuarta categoría: ' + '; '.join(keep) + '.'))
    # escala
    for i in range(9):
        r = mr + 2 + i; dr = 13 + i
        for col, dc in zip('OPQRS', 'GHIJK'):
            if type(cl[f'{col}{r}']).__name__ != 'MergedCell':
                cl[f'{col}{r}'] = f'=Datos!{dc}{dr}'
        cl[f'R{r}'].number_format = '0%'
        for col in 'OPQS': cl[f'{col}{r}'].number_format = '#,##0.00'
    for r in range(mr, mr + 11):
        for col in ['L', 'N', 'U', 'V', 'W', 'X']:
            if (col == 'L' and r == mr): continue
            if type(cl[f'{col}{r}']).__name__ != 'MergedCell': cl[f'{col}{r}'].value = None
    linput = cl[f'L{mr}'].value
    cl[f'M{mr}'] = '=' + imp(f'L{mr}'); cl[f'M{mr}'].number_format = '#,##0.00'
    cl[f'N{mr}'] = 'Impuesto s/ escala Datos'
    imp_ant = clv[f"H{K['o']}"].value
    log.append((CL, f"Escala art. 94 (O{mr+2}:S{mr+10}) tomada de Datos 2026. El impuesto (M{mr}) busca el tramo que corresponde; antes estaba fijo en un tramo y daba {imp_ant:,.0f}. "
                f"GNI (B{K['n']}), deducción especial (D{K['n']}) y cargas de familia (C{K['car']}) vienen de Datos. Se borraron columnas auxiliares viejas de la escala."
                if isinstance(imp_ant, (int, float)) else f"Escala art. 94 (O{mr+2}:S{mr+10}) tomada de Datos 2026 e impuesto (M{mr}) por tramo. GNI, deducción especial y cargas desde Datos."))
    # obra social con tope
    hg = cl[f"H{K['g']}"].value
    if is_formula(hg) and '5%' in hg and cl['M26'].value == 'TOTAL':
        cl[f"H{K['g']}"] = f"=MIN(M39,H{K['e']}*5%)"; cl[f"G{K['g']}"] = 'PAGADO (TOPE 5%)'
        log.append((CL, f"Cuota médico asistencial (H{K['g']}): computa lo pagado con tope del 5% (antes deducía siempre el tope)."))
    # textos donde iba un número (ej. "AGREGAR")
    for r in (K['n'], K['car'], K['tot']):
        for col in 'BCDEFGH':
            x = cl[f'{col}{r}']
            if isinstance(x.value, str) and not is_formula(x.value) and x.value.strip().upper() in ('AGREGAR',):
                x.value = None

    return K

def build_resultado(rs, cl, CL, QC, K, wb, log):
    MES = [L(c) for c in range(3, 15)]
    def money(x): x.number_format = NUM
    rs['A1'] = 'ESTADO DE RESULTADOS MENSUAL'; rs['A1'].font = Font(name='Arial', size=12, bold=True)
    rs['B1'] = '=Datos!B3&" - "&Datos!B5'; rs['B1'].font = BOLD
    rs['A2'] = 'Concepto'; rs['B2'] = 'Param.'
    for i, c in enumerate(MES):
        rs[f'{c}2'] = f'={QC}!$A${10+i}'; rs[f'{c}2'].number_format = 'mmm-yy'
    rs['O2'] = 'Ajuste anual'; rs['P2'] = 'TOTAL AÑO'; rs['Q2'] = 'Computable'
    r = [3]
    def sec(t):
        rs[f'A{r[0]}'] = t; rs[f'A{r[0]}'].font = BOLD
        for c in ['A', 'B'] + MES + ['O', 'P', 'Q']: rs[f'{c}{r[0]}'].fill = SEC
        r[0] += 1
    def line(label, fm=None, ptot='sum', bold=False, fill=None, o=None, inp=False):
        rr = r[0]; rs[f'A{rr}'] = label
        if fm:
            for i, c in enumerate(MES):
                val = fm(c, i)
                if val is not None: rs[f'{c}{rr}'] = val
        if o is not None: rs[f'O{rr}'] = o
        if ptot == 'sum': rs[f'P{rr}'] = f'=SUM(C{rr}:O{rr})'
        elif ptot: rs[f'P{rr}'] = ptot
        for c in MES + ['O', 'P']:
            money(rs[f'{c}{rr}'])
            if inp and c != 'P': rs[f'{c}{rr}'].font = BLUE; rs[f'{c}{rr}'].fill = INP
        if bold or fill:
            for c in ['A'] + MES + ['O', 'P', 'Q']:
                rs[f'{c}{rr}'].font = BOLD
                if fill: rs[f'{c}{rr}'].fill = fill
        r[0] += 1; return rr
    def hdrtxt(row, col):
        t = cl[f'{col}{row}'].value
        return str(t).strip() if t and not is_formula(t) else col
    # ingresos: columnas de la suma de F10
    m = re.match(r'=SUM\(([A-Z]+)10:([A-Z]+)10\)', str(cl['F10'].value).replace('+', ''))
    icols = [L(x) for x in range(CI(m.group(1)), CI(m.group(2)) + 1)] if m else ['B', 'C', 'D']
    sec('INGRESOS')
    ing = []
    for col in icols:
        ing.append(line(f'Ingresos - {hdrtxt(9, col)} (col. {col})', lambda c, i, col=col: f'={QC}!{col}{10+i}'))
    otros = line(f'Otros resultados (hoja {CL} G{K["vbu"]})', None, o=f'={QC}!G{K["vbu"]}')
    ti = line('TOTAL INGRESOS', lambda c, i: f'=SUM({c}{ing[0]}:{c}{otros})', o=f'=SUM(O{ing[0]}:O{otros})', bold=True, fill=TOT)
    sec('COSTO DE VENTAS (mensual estimado por margen; anual con inventario real)')
    m2 = re.match(r'=SUM\(([A-Z]+)40:([A-Z]+)40\)', str(cl[f'G{K["cv"]-2}'].value).replace('+', ''))
    ccols = [L(x) for x in range(CI(m2.group(1)), CI(m2.group(2)) + 1)] if m2 else ['B', 'C']
    ei = rr0 = r[0]
    line('Existencia inicial bienes de cambio', lambda c, i: f'={QC}!$G${K["ei"]}' if i == 0 else f'={MES[i-1]}{rr0+len(ccols)+1}', ptot='=C' + str(rr0))
    comp = []
    for col in ccols:
        comp.append(line(f'Compras - {hdrtxt(26, col)} (col. {col})', lambda c, i, col=col: f'={QC}!{col}{27+i}'))
    ef = r[0]; cmv = ef + 1
    line('Existencia final (mensual estimada / anual real)', lambda c, i: f'={c}{ei}+SUM({c}{comp[0]}:{c}{comp[-1]})-{c}{cmv}', ptot=f'={QC}!G{K["ef"]}')
    line('COSTO DE VENTAS', lambda c, i: f'={c}{ti}/(1+$B${cmv+1})', ptot=f'=P{ei}+SUM(P{comp[0]}:P{comp[-1]})-P{ef}', bold=True,
         o=f'=P{cmv}-SUM(C{cmv}:N{cmv})')
    rs[f'Q{cmv}'] = 'Col. O = diferencia entre lo estimado y el costo real'
    mg = r[0]; rs[f'A{mg}'] = 'Margen sobre costo para el CMV mensual (editable)'; rs[f'B{mg}'] = 0.3
    rs[f'B{mg}'].number_format = '0.0%'; rs[f'B{mg}'].font = Font(name='Arial', size=8, bold=True, color='0000FF')
    rs[f'B{mg}'].fill = PatternFill('solid', fgColor='FFFF00')
    rs[f'B{mg}'].comment = Comment(f'CMV mensual = ingresos / (1 + este %). El total anual usa el inventario real ({CL} G{K["ei"]} y G{K["ef"]}).', 'Claude')
    rs[f'Q{mg}'] = f'=IFERROR("Real del año: "&TEXT((P{ti}-O{ti})/P{cmv}-1,"0%"),"")'; rs[f'Q{mg}'].font = Font(name='Arial', size=8, bold=True, color='C00000')
    r[0] += 1
    rb = line('RESULTADO BRUTO', lambda c, i: f'={c}{ti}-{c}{cmv}', ptot=f'=P{ti}-P{cmv}', bold=True, fill=TOT, o=f'=O{ti}-O{cmv}')
    mb = r[0]; rs[f'A{mb}'] = 'Margen bruto sobre ventas'
    for c in MES + ['P']:
        rs[f'{c}{mb}'] = f'=IFERROR({c}{rb}/{c}{ti},0)'; rs[f'{c}{mb}'].number_format = '0.0%'; rs[f'{c}{mb}'].font = Font(name='Arial', size=8, italic=True, color='808080')
    r[0] += 1
    sec('GASTOS DE LA ACTIVIDAD')
    # detalle de pagos: columnas J..(total-1) filas 11-22, total = col de G27
    gt = re.match(r'=\+?([A-Z]+)11$', str(cl['G27'].value))
    tcol = gt.group(1) if gt else 'X'
    gas = []
    for x in range(CI('J'), CI(tcol)):
        col = L(x)
        if cl[f'{col}10'].value is None and all(cl[f'{col}{11+i}'].value in (None, 0, '') for i in range(12)): continue
        gas.append(line(f'{hdrtxt(10, col)} (col. {col})', lambda c, i, col=col: f'={QC}!{col}{11+i}'))
    gas.append(line(f'Compras y gastos * {hdrtxt(26, "F")} (col. F, Rubro 2)', lambda c, i: f'={QC}!F{27+i}'))
    tg = line('TOTAL GASTOS', lambda c, i: f'=SUM({c}{gas[0]}:{c}{gas[-1]})', bold=True, fill=TOT)
    am = line('Amortizaciones (anual / 12)', lambda c, i: f'={QC}!$F${K["am"]}/12')
    rn = line('RESULTADO NETO 3RA CATEGORÍA', lambda c, i: f'={c}{rb}-{c}{tg}-{c}{am}', ptot=f'=P{rb}-P{tg}-P{am}', bold=True, fill=KEY,
              o=f'=O{rb}-O{tg}-O{am}')
    ac = line('Resultado acumulado', lambda c, i: f'=C{rn}' if i == 0 else f'={MES[i-1]}{r[0]}+{c}{rn}', ptot=None)
    for c in MES: rs[f'{c}{ac}'].font = Font(name='Arial', size=8, italic=True, color='808080')
    sec('DEDUCCIONES GENERALES (importes pagados, Rubro 2 de la hoja del cliente)')
    ded = []
    for x in range(CI('J'), CI('U')):
        col = L(x); h = cl[f'{col}26'].value
        if not h or is_formula(h) or str(h).strip().upper() in ('TOTAL', 'MESES'): continue
        ded.append(line(f'{str(h).strip()} (col. {col})', lambda c, i, col=col: f'={QC}!{col}{27+i}'))
    sec('PAGOS A CUENTA')
    ret = line('Retenciones y percepciones de Ganancias', lambda c, i: f'=SUMIFS(Retenciones!$J:$J,Retenciones!$P:$P,{c}$2)')
    an = line('Anticipos ingresados', None, o='=F711!B53', ptot='sum')
    l25 = line('Imp. créditos y débitos computable (Ley 25413)', None, o='=F711!B54')
    sec('LIQUIDACIÓN ANUAL (hoja F711)')
    for t, f, kk in [('Resultado neto 3ra categoría', '=F711!B22', 0), ('Ajuste por inflación impositivo', '=F711!B23', 0),
                     ('Deducciones generales computables', '=-F711!B33', 0), ('Quebrantos de ejercicios anteriores', '=-F711!B36', 0),
                     ('Deducciones personales', '=-F711!B41', 0), ('GANANCIA NETA SUJETA A IMPUESTO', '=F711!B44', 1),
                     ('IMPUESTO DETERMINADO', '=F711!B45', 1), ('Pagos a cuenta', '=-F711!B56', 0), ('SALDO A PAGAR / (A FAVOR)', '=F711!B57', 1)]:
        rr = r[0]; rs[f'A{rr}'] = t; rs[f'P{rr}'] = f; money(rs[f'P{rr}'])
        if kk: rs[f'A{rr}'].font = BOLD; rs[f'P{rr}'].font = BOLD; rs[f'P{rr}'].fill = KEY
        r[0] += 1
    rr = r[0]; rs[f'A{rr}'] = f'Control: resultado mensual vs hoja {CL} (debe dar 0)'
    rs[f'P{rr}'] = f'=ROUND(P{rn}-({QC}!G{K["qb"]}-{QC}!F{K["qb"]}),2)'; money(rs[f'P{rr}'])
    rs[f'Q{rr}'] = f'=IF(P{rr}=0,"OK","REVISAR")'; rs[f'Q{rr}'].font = BOLD
    rs.column_dimensions['A'].width = 48; rs.column_dimensions['B'].width = 7
    for c in MES + ['O', 'P', 'Q']: rs.column_dimensions[c].width = 12
    rs.freeze_panes = 'C3'
    K['rs_rn'] = rn; K['rs_ret'] = ret; K['rs_ctrl'] = rr
    log.append(('Resultado', 'Rehecha: una columna por mes, ajuste anual y total del año, tomando los mismos importes de la hoja del cliente '
                f'(ingresos col. {",".join(icols)}, compras col. {",".join(ccols)}, gastos J:{L(CI(tcol)-1)} y col. F del Rubro 2, amortizaciones F{K["am"]}). '
                f'El costo de ventas mensual se estima con el margen de B{mg}; el anual usa el inventario real. La última fila controla que el resultado coincida con la hoja {CL}.'))


def build_f711(f7, cl, clv, CL, QC, K, wb, log):
    def money(x): x.number_format = NUM
    f7['A1'] = f'IMPUESTO A LAS GANANCIAS - PERSONA HUMANA (orden F.711) - datos de la hoja {CL}'; f7['A1'].font = Font(name='Arial', size=12, bold=True)
    f7['C1'] = 'Período:'; f7['D1'] = '=Datos!B5'; f7['A2'] = '=Datos!B3'; f7['C2'] = 'CUIT:'; f7['D2'] = '=Datos!B7'; f7['D2'].number_format = '0'
    def csec(r, t, hdr=None):
        f7[f'A{r}'] = t
        if hdr:
            for c, h in zip('BCD', hdr):
                if h: f7[f'{c}{r}'] = h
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
    q = QC
    csec(4, '1. RESULTADO DE LA ACTIVIDAD (3ra categoría)', ('Importe', '', ''))
    row(5, 'Ingresos de la actividad', f'={q}!G{K["ti"]}'); row(6, 'Otros resultados', f'={q}!G{K["vbu"]}')
    row(7, 'Total ingresos', '=B5+B6', bold=True)
    row(8, 'Existencia inicial de bienes de cambio', f'={q}!G{K["ei"]}'); row(9, 'Compras del ejercicio', f'={q}!G{K["ei"]+1}')
    row(10, 'Existencia final de bienes de cambio', f'={q}!G{K["ef"]}'); row(11, 'Costo de ventas', '=B8+B9-B10', bold=True)
    row(12, 'RESULTADO BRUTO', '=B7-B11', bold=True, fill=TOT); f7['C12'] = '=IFERROR(B12/B7,0)'; f7['C12'].number_format = '0.0%'; f7['D12'] = 'margen bruto'
    for rr in range(13, 19): pass
    row(13, 'Gastos de la actividad (Rubro 2 col. IV y V)', f'={q}!F{K["cg"]}')
    row(19, 'Total gastos', '=B13', bold=True)
    row(20, 'Amortizaciones', f'={q}!F{K["am"]}'); row(21, 'Resultado venta de bienes de uso', None)
    row(22, 'RESULTADO NETO 3RA CATEGORÍA', '=B12-B19-B20+B21', bold=True, fill=KEY)
    f7['C22'] = (f'=IF(AND(ROUND(B22-Resultado!P{K["rs_rn"]},0)=0,ROUND(B22-({q}!G{K["qb"]}-{q}!F{K["qb"]}),0)=0),'
                 f'"OK vs Resultado y {CL}","DIFERENCIA")'); f7['C22'].font = Font(name='Arial', size=8, bold=True, color='008000')
    aj = wb['AJUSTE xINF']
    ajr = [r for r in range(1, 80) if isinstance(aj.cell(r, 4).value, str) and aj.cell(r, 4).value.strip().upper().startswith('AJUSTE IMPOSIT')]
    gsr = find_label(aj, 'GCIA SUJETA A IMPUESTO', cols=range(2, 6))
    ant = find_label(aj, 'ANTICIPOS PAGADOS', cols=range(2, 6)); l25 = find_label(aj, 'IMP LEY 25413', cols=range(2, 6))
    row(23, 'Ajuste por inflación impositivo (AJUSTE xINF ' + ','.join(f'F{x}' for x in ajr) + ')',
        '=' + '+'.join(f"'AJUSTE xINF'!F{x}" for x in ajr) if ajr else 0)
    row(24, 'RESULTADO NETO AJUSTADO', '=B22+B23', bold=True)
    csec(26, '2. DEDUCCIONES GENERALES (según la hoja del cliente)', ('Importe', '', ''))
    row(27, f'Gastos y deducciones especiales - aportes ({CL} F{K["c"]})', f'={q}!F{K["c"]}')
    row(28, f'Seguro de vida / sepelio ({CL} H{K["f"]})', f'={q}!H{K["f"]}')
    row(29, f'Cuota médico asistencial ({CL} H{K["g"]})', f'={q}!H{K["g"]}')
    row(33, 'Total deducciones generales', '=SUM(B27:B32)', bold=True)
    csec(35, '3. DETERMINACIÓN DEL IMPUESTO', ('Importe', '', ''))
    row(36, f'Quebrantos de ejercicios anteriores ({CL} H{K["l"]})', f'=N({q}!H{K["l"]})')
    row(37, 'Ganancia neta antes de deducciones personales', '=B24-B33-B36', bold=True)
    row(38, f'Ganancia no imponible ({CL} B{K["n"]})', f'=N({q}!B{K["n"]})'); row(39, f'Cargas de familia ({CL} C{K["car"]})', f'=N({q}!C{K["car"]})')
    row(40, f'Deducción especial ({CL} D{K["n"]})', f'=N({q}!D{K["n"]})'); row(41, 'Total deducciones personales', '=SUM(B38:B40)', bold=True)
    row(42, f'Ganancia neta sujeta según hoja {CL} (H{K["ns"]}, sin ajuste por inflación)', f'={q}!H{K["ns"]}')
    row(43, 'Ganancia (quebranto) neta sujeta según este cálculo', '=B37-B41')
    linp = cl[f'L{K["m"]}'].value
    row(44, f'GANANCIA NETA SUJETA A IMPUESTO (la que usa la hoja {CL}: L{K["m"]})', f'={q}!L{K["m"]}', bold=True, fill=KEY)
    f7['C44'] = f'=IF(ROUND(MAX(0,B44)-MAX(0,B43),0)=0,"igual al cálculo","distinta: revisar AJUSTE xINF")'; f7['C44'].font = Font(name='Arial', size=8, bold=True, color='C00000')
    row(45, 'IMPUESTO DETERMINADO', '=' + imp('B44'), bold=True, fill=KEY)
    f7['C45'] = '=IFERROR(VLOOKUP(B44,Datos!$G$13:$J$21,4,TRUE),0)'; f7['C45'].number_format = '0%'; f7['D45'] = 'alícuota marginal'
    f7['A46'] = f'Control: impuesto vs hoja {CL} (H{K["o"]})'; f7['B46'] = f'=ROUND(B45-{q}!H{K["o"]},0)'; money(f7['B46'])
    f7['C46'] = '=IF(B46=0,"OK","REVISAR")'; f7['C46'].font = Font(name='Arial', size=8, bold=True, color='008000')
    csec(51, '4. SALDO DE LA DECLARACIÓN JURADA', ('Importe', '', ''))
    row(52, 'Retenciones y percepciones (hoja Retenciones)', f'=Resultado!P{K["rs_ret"]}')
    row(53, f'Anticipos ingresados (AJUSTE xINF F{ant})' if ant else 'Anticipos ingresados', f"=N('AJUSTE xINF'!F{ant})" if ant else 0, inp=() if ant else ('B',))
    row(54, f'Imp. créditos y débitos computable (AJUSTE xINF F{l25})' if l25 else 'Imp. créditos y débitos computable (Ley 25413)',
        f"=N('AJUSTE xINF'!F{l25})" if l25 else 0, inp=() if l25 else ('B',))
    row(55, 'Saldo a favor de la DDJJ anterior', 0, inp=('B',))
    row(56, 'Total pagos a cuenta', '=SUM(B52:B55)', bold=True)
    row(57, 'SALDO A PAGAR / (A FAVOR)', '=B45-B56', bold=True, fill=KEY); f7['C57'] = '=IF(B57>=0,"a pagar","a favor")'
    row(58, 'Anticipos período siguiente: base (impuesto - retenciones)', '=MAX(0,B45-B52)', None, '=B58*20%'); f7['C58'] = '5 anticipos de'
    # 5. capital afectado (filas dinámicas)
    r = 60
    csec(r, '5. CAPITAL AFECTADO A LA ACTIVIDAD', (None, None, None))
    f7[f'B{r}'] = f'={q}!F{K["b5"]-1}'; f7[f'C{r}'] = f'={q}!G{K["b5"]-1}'
    for c in 'BC': f7[f'{c}{r}'].number_format = 'dd/mm/yyyy'
    f7[f'D{r}'] = 'Nota'
    r += 1
    def label_of(rr, cols='ABCDE'):
        parts = [str(cl[f'{c}{rr}'].value).strip(' .') for c in cols if isinstance(cl[f'{c}{rr}'].value, str) and not is_formula(cl[f'{c}{rr}'].value)]
        return ' - '.join(parts) if parts else f'(fila {rr} sin rótulo)'
    b0 = r
    for rr in range(K['b5'] + 1, K['t5']):
        if cl[f'F{rr}'].value is None and cl[f'G{rr}'].value is None: continue
        row(r, label_of(rr), f'={q}!F{rr}', f'={q}!G{rr}'); r += 1
    row(r, 'Total bienes', f'={q}!F{K["t5"]}', f'={q}!G{K["t5"]}', bold=True); tb = r; r += 1
    for rr in range(K['d6'] + 1, K['t6']):
        if cl[f'F{rr}'].value is None and cl[f'G{rr}'].value is None: continue
        row(r, 'Deuda: ' + label_of(rr, 'A'), f'={q}!F{rr}', f'={q}!G{rr}'); r += 1
    row(r, 'Total deudas', f'={q}!F{K["t6"]}', f'={q}!G{K["t6"]}', bold=True); td = r; r += 1
    row(r, 'CAPITAL AFECTADO', f'=B{tb}-B{td}', f'=C{tb}-C{td}', bold=True, fill=TOT); r += 2
    # 6. patrimonio
    csec(r, '6. PATRIMONIO TOTAL (bienes y deudas)', (None, None, 'Nota'))
    f7[f'B{r}'] = '=B60'; f7[f'C{r}'] = '=C60'
    for c in 'BC': f7[f'{c}{r}'].number_format = 'dd/mm/yyyy'
    r += 1
    for rr in range(K['rb1'] + 1, K['rb1t']):
        if cl[f'Q{rr}'].value is None and cl[f'R{rr}'].value is None: continue
        row(r, label_of(rr, 'JK') if isinstance(cl[f'J{rr}'].value, str) else label_of(rr, 'OP'), f'={q}!Q{rr}', f'={q}!R{rr}'); r += 1
    row(r, 'Total bienes', f'={q}!Q{K["rb1t"]}', f'={q}!R{K["rb1t"]}', bold=True); r += 1
    for rr in range(K['rb2'] + 1, K['rb2t']):
        if cl[f'Q{rr}'].value is None and cl[f'R{rr}'].value is None: continue
        row(r, 'Deuda: ' + (label_of(rr, 'JK') if isinstance(cl[f'J{rr}'].value, str) else label_of(rr, 'OPS')), f'={q}!Q{rr}', f'={q}!R{rr}'); r += 1
    row(r, 'Total deudas', f'={q}!Q{K["rb2t"]}', f'={q}!R{K["rb2t"]}', bold=True); r += 1
    row(r, 'PATRIMONIO NETO', f'={q}!Q{K["r7"]}', f'={q}!R{K["r7"]}', bold=True, fill=TOT); pn = r; r += 2
    # 7. justificación
    csec(r, '7. JUSTIFICACIÓN DE VARIACIONES PATRIMONIALES', ('Importe', '', '')); r += 1
    j0 = r
    row(r, 'Patrimonio neto al inicio', f'=B{pn}'); r += 1
    row(r, 'Ganancia neta del ejercicio', '=B37'); r += 1
    row(r, 'Amortizaciones (no generan salida de fondos)', '=B20'); r += 1
    row(r, 'Ganancias exentas / no gravadas', f'={q}!H{K["gex"]}'); r += 1
    row(r, 'Herencias, legados y donaciones recibidas', f'={q}!H{K["her"]}'); r += 1
    row(r, 'Total que justifica', f'=SUM(B{j0}:B{r-1})', bold=True); tj = r; r += 1
    row(r, 'Patrimonio neto al cierre', f'=C{pn}'); r += 1
    otr = K['mc'] + 1
    row(r, 'Otros conceptos que no justifican', f'={q}!G{otr}'); r += 1
    row(r, 'MONTO CONSUMIDO', f'=B{tj}-B{tj+1}-B{tj+2}', bold=True, fill=KEY)
    f7[f'C{r}'] = f'={q}!G{K["mc"]}'; f7[f'D{r}'] = f'← según hoja {CL} (G{K["mc"]})'; money(f7[f'C{r}'])
    f7.column_dimensions['A'].width = 62
    for c in 'BCD': f7.column_dimensions[c].width = 13
    f7.column_dimensions['D'].width = 26
    f7.freeze_panes = 'A4'
    log.append(('F711', f'Hoja nueva con la liquidación en el orden del F.711, tomando todo de la hoja {CL} y de AJUSTE xINF: resultado de la actividad, '
                'ajuste por inflación, deducciones generales, determinación del impuesto con la escala 2026, saldo de la DDJJ, capital afectado, patrimonio y justificación. '
                f'Controla resultado e impuesto contra {CL}. Los anticipos y Ley 25413 salen de AJUSTE xINF (revisar que sean de este cliente).'))


if __name__ == '__main__':
    k = sys.argv[1]
    log, warn, K = build(k)
    for h, t in log: print('-', h, ':', t[:160])
    print('WARN', warn)
    print('K', K)
