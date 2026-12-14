import sys, pickle
from openpyxl import load_workbook
wb=load_workbook(sys.argv[1],data_only=True); ws=wb['1.12 PLAN DE MEJORA']; w2=wb['1.2 INDICADORES']
C=list(range(3,13))  # C..L = 2026..2035
row=lambda r:[ws.cell(r,c).value or 0 for c in C]
rate=ws['C6'].value
d={k:row(r) for k,r in dict(F81=81,I82=82,A83=83,I84=84,IVA=85,S86=86,D89=89,L90=90,CP91=91,LP92=92,R93=93,T94=94,FAC=79,
   CxC101=101,CxC102=102,COB103=103,P104=104,T105=105,CxC106=106,P107=107,AP17=17).items()}
p18=[w2.cell(18,c).value or 0 for c in range(3,14)]   # C..M = 2025..2035
p26=[w2.cell(26,c).value or 0 for c in range(3,14)]
p23=[w2.cell(23,c).value or 0 for c in range(4,14)]
ke=w2['D6'].value; tc=w2['D8'].value
def npv(r,fl): return fl[0]+sum(v/(1+r)**i for i,v in enumerate(fl[1:],1))
def irr(fl):
    lo,hi=-0.9,5
    f=lambda r:npv(r,fl)
    if f(lo)*f(hi)>0: return None
    for _ in range(200):
        m=(lo+hi)/2
        if f(lo)*f(m)<=0: hi=m
        else: lo=m
    return m
def esc(aporte, cob, pre):
    n=10; out={k:[0]*n for k in 'fondos ahorro ahiva acum pre deuda caja int serv flujo dscr res mayor'.split()}
    prev=0
    for i in range(n):
        ap=aporte[i]; mayor=cob*d['COB103'][i]+pre*d['P107'][i]
        f=prev+ap; ah=rate*min(max(0,f),d['CP91'][i]+d['LP92'][i]); ahv=ah*d['IVA'][i]
        acum=f+mayor+ah+ahv
        prep=min(d['L90'][i],max(0,f-d['CP91'][i]))/d['L90'][i] if d['L90'][i] else 0
        out['fondos'][i]=f; out['ahorro'][i]=ah; out['ahiva'][i]=ahv; out['acum'][i]=acum
        out['deuda'][i]=max(0,d['D89'][i]-acum); out['caja'][i]=max(0,acum-d['D89'][i])
        out['int'][i]=d['I82'][i]+d['I84'][i]-ah
        s=max(0,d['S86'][i]-ah-ahv-prep*d['A83'][i]); out['serv'][i]=s
        fl=d['F81'][i]+mayor; out['flujo'][i]=fl; out['dscr'][i]=None if s<1 else fl/s
        out['res'][i]=d['R93'][i]+pre*(d['P104'][i]-d['T105'][i])+ah+ahv
        out['mayor'][i]=mayor; prev=acum
    cap=[]; s=0
    for i in range(n): s+= -p23[i]+aporte[i]; cap.append(s)
    out['cap']=cap
    out['dc']=[out['deuda'][i]/cap[i] if cap[i] else 0 for i in range(n)]
    out['end']=[out['deuda'][i]/(out['deuda'][i]+cap[i]) if cap[i] else 0 for i in range(n)]
    adj= -cob*(d['CxC101'][9]-d['CxC102'][9]) + pre*d['CxC106'][9]
    proj=[p18[0]]+[p18[i+1]+out['mayor'][i] for i in range(n)]; proj[-1]+=adj
    acc=[p26[0]]+[p26[i+1]-aporte[i] for i in range(n)]; acc[-1]+=out['acum'][9]+adj
    out['van']=npv(tc,proj); out['tir']=irr(proj); out['vana']=npv(ke,acc); out['tira']=irr(acc)
    return out
if __name__=="__main__":
    AP=d['AP17']
    pub={'Actual':(25,30,45,71),'1':(26,31,46,72),'2':(27,32,47,73),'3':(28,33,48,74)}
    defs={'Actual':([0]*10,0,0),'1':(AP,0,0),'2':(AP,1,0),'3':(AP,1,1)}
    mx=0
    for k,(rd,rdeu,ri,rv) in pub.items():
        o=esc(*defs[k])
        for i,c in enumerate(C):
            for key,r in (('dscr',rd),('deuda',rdeu),('int',ri)):
                pv=ws.cell(r,c).value; mv=o[key][i]
                if isinstance(pv,(int,float)) and mv is not None: mx=max(mx,abs(pv-mv))
        print(k,'VAN',round(o['van']),ws.cell(rv,4).value,'TIR',o['tir'],ws.cell(rv,5).value,'VANa',round(o['vana']),ws.cell(rv,8).value,'TIRa',o['tira'],ws.cell(rv,9).value)
    print('max diff dscr/deuda/int',mx)
