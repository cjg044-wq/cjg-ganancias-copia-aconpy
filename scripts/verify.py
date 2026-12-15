import sys, os, glob, json, subprocess, openpyxl, re, shutil, collections
RECALC = os.environ.get('RECALC_PY') or (glob.glob('/root/.claude/skills/**/xlsx/scripts/recalc.py', recursive=True) + glob.glob('/mnt/skills/**/xlsx/scripts/recalc.py', recursive=True) + [''])[0]
key=sys.argv[1]; CFG=json.load(open(os.environ.get('CLIENTES_JSON','clientes.json')))[key]
out=CFG['out']; rc=os.path.join(os.path.dirname(CFG['out']),'rc_'+key+'.xlsx')
shutil.copy(out, rc)
r=subprocess.run([sys.executable,RECALC,rc,'600'],capture_output=True,text=True)
res=json.loads(r.stdout[r.stdout.index('{'):])
o0=openpyxl.load_workbook(CFG.get('src_cmp',CFG['src']),data_only=True)
ren={'Ventas Hol':'Ventas','Compras Hol':'Compras',CFG.get('renombrar_hoja','~'):CFG['hoja']}
newerr=[]
for k,vv in res.get('error_summary',{}).items():
    for loc in vv.get('locations',[]):
        sh,a=loc.rsplit('!',1); so=ren.get(sh,sh)
        ov=o0[so][a].value if so in o0.sheetnames else None
        if not (isinstance(ov,str) and ov.startswith('#')): newerr.append((loc,k))
print('recalc',res.get('status'),'total',res.get('total_errors'),'NUEVOS:',len(newerr),newerr[:20])
o=openpyxl.load_workbook(CFG.get('src_cmp',CFG['src']),data_only=True); n=openpyxl.load_workbook(rc,data_only=True)
CL=CFG.get('renombrar_hoja',CFG['hoja'])
def cmp(so,sn,rows,cols,tol=1):
    d=[]
    for rr in rows:
        for cc in cols:
            a=o[so].cell(rr,cc).value; b=n[sn].cell(rr,cc).value
            if isinstance(a,(int,float)) and not isinstance(a,bool):
                if not isinstance(b,(int,float)) or abs(a-b)>tol: d.append((n[sn].cell(rr,cc).coordinate,round(a,2),b if not isinstance(b,float) else round(b,2)))
    return d
if CFG.get('modo')=='pj': d=[]
else: d=cmp(CFG['hoja'],CL,range(9,57),range(2,31)); print('cliente r9-56 diffs',len(d),d[:25])
d=[] if CFG.get('modo')=='pj' else cmp(CFG['hoja'],CL,range(57,200),range(2,20)); print('cliente r57+ diffs',len(d),d[:25])
d=cmp('IVA-IIBB-CEI','IVA-IIBB-CEI',range(1,372),range(1,21)); print('IVA diffs',len(d),d[:30])
if 'RESULTADO 2' in o.sheetnames:
    d=cmp('RESULTADO 2','RESULTADO 2',range(1,100),range(2,20)); print('RESULTADO 2 diffs',len(d),d[:25])
if CFG.get('modo')=='pj' and 'DDJJ Ganancias PJ' in n.sheetnames:
    p=n['DDJJ Ganancias PJ']
    for row in p.iter_rows(min_col=1,max_col=1):
        a=row[0]
        if isinstance(a.value,str) and p.cell(a.row,16).value not in (None,''): print('  PJ',a.value[:50],p.cell(a.row,16).value)
    rs=None
elif CFG.get('modo')=='pj': rs=None
else:
  rs=n['Resultado']
for row in (rs.iter_rows() if rs is not None else []):
    for c in row:
        if isinstance(c.value,str) and c.value in('OK','REVISAR'): print('Resultado',c.coordinate,c.value, rs.cell(c.row,16).value)
if 'F711' in n.sheetnames:
  f=n['F711']
  print('F711 C22',f['C22'].value,'B22',f['B22'].value,'B44',f['B44'].value,'B45',f['B45'].value,'B46',f['B46'].value,f['C46'].value,'C44',f['C44'].value,'B57',f['B57'].value)
m=n['IVA mensual']; iv=n['IVA-IIBB-CEI']; dd=[]
for b in range(12):
    deb=iv[f'F{11+30*b}'].value; cre=iv[f'E{17+30*b}'].value
    jm=m[f'J{5+b}'].value; zm=m[f'Z{5+b}'].value
    def nz(x): return x if isinstance(x,(int,float)) else 0
    if abs(nz(deb)-nz(jm))>1 or abs(nz(cre)-nz(zm))>1: dd.append((b+1,round(nz(deb)),round(nz(jm)),round(nz(cre)),round(nz(zm))))
print('IVA mensual vs bloques (mes, deb bloque, deb mensual, cred bloque, cred mensual):',dd)
