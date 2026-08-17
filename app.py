"""Reconciliação de Vasilhame v1.2 — Viveiros Monterosa × Serviroad"""
import streamlit as st, pdfplumber, openpyxl, re, io
from openpyxl.styles import PatternFill, Font, Alignment
from collections import defaultdict
from datetime import datetime

st.set_page_config(page_title="Reconciliação Vasilhame",page_icon="📦",layout="wide",initial_sidebar_state="collapsed")
st.markdown("""<style>
.mh{background:linear-gradient(135deg,#1F4E79,#2E75B6);padding:2rem 2.5rem;border-radius:12px;margin-bottom:2rem}
.mh h1{color:white;margin:0;font-size:1.9rem}.mh p{color:#c9dff5;margin:.3rem 0 0}
.mc{border-radius:10px;padding:1rem 1.2rem;text-align:center;border:1px solid #e0e0e0}
.ok{background:#C6EFCE;border-color:#70AD47}.err{background:#FFC7CE;border-color:#f00}
.warn{background:#FFEB9C;border-color:#fc0}.mc h2{font-size:2.2rem;margin:0}
.mc p{font-size:.85rem;margin:.2rem 0 0;color:#444}
</style>""",unsafe_allow_html=True)

def pn(s):
    if not s or str(s).strip() in ('','-','None'): return 0
    try: return int(float(str(s).replace(' ','')))
    except: return 0

def norm_cmr(raw):
    raw=str(raw); lc=re.findall(r'\d{7,}',raw)
    if lc:
        for sp in re.findall(r'(?<=[/,])(\d{2,4})(?=[/,]|$)',raw):
            e=lc[0][:-len(sp)]+sp
            if len(e)>=7: lc.append(e)
    return list(dict.fromkeys(lc+[m for m in re.findall(r'(?<![0-9])\d{5,6}(?![0-9])',raw)]))

def cmr_match(a,b):
    if not a or not b: return False
    if a==b: return True
    if abs(len(a)-len(b))>1:
        lng,sht=(a,b) if len(a)>len(b) else (b,a)
        return len(sht)>=4 and lng.endswith(sht)
    if len(a)==len(b): return sum(x!=y for x,y in zip(a,b))==1
    lng,sht=(a,b) if len(a)>len(b) else (b,a)
    return any(lng[:i]+lng[i+1:]==sht for i in range(len(lng)))

def datedist(a,b):
    for fa,fb in [('%d.%m.%Y','%d/%m/%Y'),('%d/%m/%Y','%d.%m.%Y'),('%d.%m.%Y','%d.%m.%Y'),('%d/%m/%Y','%d/%m/%Y')]:
        try: return abs((datetime.strptime(a,fa)-datetime.strptime(b,fb)).days)
        except: pass
    return 99

# Serviroad columns — FIX: xL now (668,730) captures ext.33 values at x≈677-685 previously missed
SX={'date':(0,70),'act':(127,172),'adr':(172,284),'cmr':(284,415),
    'tL':(415,455),'tU':(455,510),'bL':(590,633),'bU':(633,668),
    'xL':(668,730),'xU':(730,769),'yL':(769,807),'yU':(807,842)}
def sc(x):
    for k,(lo,hi) in SX.items():
        if lo<=x<hi: return k

# IDU columns
IX={'date':(0,80),'doc':(80,130),'dsc':(130,213),'xpd':(213,270),
    't6':(310,435),'pt':(435,478),'e33':(478,513),'e66':(513,548)}
def ic(x):
    for k,(lo,hi) in IX.items():
        if lo<=x<hi: return k

def extract_srv(f):
    rows=[]
    with pdfplumber.open(f) as pdf:
        for pg,page in enumerate(pdf.pages,1):
            words=sorted(page.extract_words(),key=lambda w:(w['top'],w['x0']))
            anchors=[w for w in words if 0<=w['x0']<70 and re.match(r'\d{2}/\d{2}/\d{4}',w['text'])]
            for i,aw in enumerate(anchors):
                top=aw['top']; re2=anchors[i+1]['top']-.5 if i+1<len(anchors) else top+40
                rw=[w for w in words if top-.5<=w['top']<=re2]; cols={}
                for w in rw:
                    c=sc(w['x0'])
                    if c: cols.setdefault(c,[]).append(w['text'])
                ds=aw['text']; act=' '.join(cols.get('act',[])); cmr=' '.join(cols.get('cmr',[]))
                if any(s in cmr for s in ['Saldo','Total','Praceta','14:','Pag.']): continue
                def gv(c): return pn(''.join(cols.get(c,[])))
                isL=act.strip().upper()=='LOAD'; isU='UNLOAD' in act.upper() or 'TRANSFER' in act.upper()
                if isL:   t,b,x,y=gv('tL'),gv('bL'),gv('xL'),gv('yL')
                elif isU: t,b,x,y=gv('tU'),gv('bU'),gv('xU'),gv('yU')
                else:     t,b,x,y=0,0,0,0
                rows.append({'date':ds,'act':act.strip(),'adr':' '.join(cols.get('adr',[])),
                             'cmr_raw':cmr,'cmrs':norm_cmr(cmr),'t6':t,'bn':b,'e33':x,'e66':y,
                             'isL':isL,'isU':isU,'is_internal':'Serviroad' in ' '.join(cols.get('adr',[])),'pg':pg})
    return rows

def extract_idu(f):
    rows=[]
    with pdfplumber.open(f) as pdf:
        for pg,page in enumerate(pdf.pages,1):
            words=sorted(page.extract_words(),key=lambda w:(w['top'],w['x0']))
            anchors=[w for w in words if 0<=w['x0']<80 and re.match(r'\d{2}\.\d{2}\.\d{4}',w['text'])]
            for i,aw in enumerate(anchors):
                top=aw['top']; re2=anchors[i+1]['top']-.5 if i+1<len(anchors) else top+40
                rw=[w for w in words if top-.5<=w['top']<=re2]; cols={}
                for w in rw:
                    c=ic(w['x0'])
                    if c: cols.setdefault(c,[]).append(w['text'])
                ds=aw['text']; dsc=' '.join(cols.get('dsc',[]))
                if any(s in dsc for s in ['Página','Análise','Data','Cliente','Nr.','Total','CC c/','Expedição','Saldo']): continue
                def gv(c): return pn(''.join(cols.get(c,[])))
                rows.append({'date':ds,'doc':''.join(cols.get('doc',[])),
                             'dsc':dsc,'xpd':' '.join(cols.get('xpd',[])),
                             't6':gv('t6'),'pt':gv('pt'),'e33':gv('e33'),'e66':gv('e66'),'pg':pg})
    return rows

def reconcile(idu_file,srv_file):
    srv=extract_srv(srv_file); idu=extract_idu(idu_file)
    srv_load=[r for r in srv if r['isL']]; srv_unl=[r for r in srv if r['isU']]
    sidx=defaultdict(list)
    for r in srv:
        for c in r['cmrs']: sidx[c].append(r)

    # Corrections
    factura_cmrs={c for r in idu if 'N/Factura' in r['dsc'] for c in norm_cmr(r['doc'])}
    corr=defaultdict(lambda:{'t6':0,'pt':0,'e33':0,'e66':0}); orphan_corr=[]
    for r in idu:
        if 'Correção' not in r['dsc']: continue
        known=[c for c in (norm_cmr(r['xpd']) or []) if c in factura_cmrs]
        if known:
            for c in known:
                for k in ['t6','pt','e33','e66']: corr[c][k]+=r[k]
        else: orphan_corr.append(r)

    def net_vals(r,ec=None):
        dc=norm_cmr(r['doc']); c=dc[0] if dc else ''; cr=corr[c]; ec=ec or {}
        return (abs(r['t6']+cr['t6']+ec.get('t6',0)),abs(r['pt']+cr['pt']+ec.get('pt',0)),
                abs(r['e33']+cr['e33']+ec.get('e33',0)),abs(r['e66']+cr['e66']+ec.get('e66',0)))

    def try_orphan(ir,sr):
        bv=net_vals(ir)
        if not any([sr['t6']-bv[0],sr['bn']-bv[1],sr['e33']-bv[2],sr['e66']-bv[3]]): return None
        for oc in orphan_corr:
            if datedist(oc['date'],ir['date'])<=2:
                ec={'t6':oc['t6'],'pt':oc['pt'],'e33':oc['e33'],'e66':oc['e66']}
                nv=net_vals(ir,ec=ec)
                if sr['t6']==nv[0] and sr['bn']==nv[1] and sr['e33']==nv[2] and sr['e66']==nv[3]: return ec
        return None

    def find_load(ir):
        cmrs=norm_cmr(ir['doc'])
        for c in cmrs:
            hits=[r for r in sidx.get(c,[]) if r['isL']]
            if hits: return hits[0],'exato'
        for c in cmrs:
            for sc_,srows in sidx.items():
                if len(sc_)<len(c) and c.endswith(sc_):
                    hits=[r for r in srows if r['isL']]
                    if hits: return hits[0],'sufixo'
        it6,ipt,_,_=net_vals(ir)
        for c in cmrs:
            for sc_,srows in sidx.items():
                if cmr_match(c,sc_) and c!=sc_:
                    for sr in srows:
                        if sr['isL'] and sr['t6']==it6 and sr['bn']==ipt: return sr,'aprox'
        return None,'none'  # no val+data fallback for LOADs

    srv_to_idu=defaultdict(list); unmatched_idu=[]; used_srv=set()
    for r in idu:
        if 'N/Factura' not in r['dsc']: continue
        sr,mt=find_load(r)
        if sr:
            is_combined='/' in sr['cmr_raw'] and len(norm_cmr(sr['cmr_raw']))>1
            if id(sr) not in used_srv or is_combined:
                srv_to_idu[id(sr)].append((r,mt)); used_srv.add(id(sr))
        else: unmatched_idu.append(r)

    load_matches=[{'srv':sr,'idu_list':srv_to_idu.get(id(sr),[])} for sr in srv_load]
    load_matches+=[{'srv':None,'idu_list':[(r,'none')]} for r in unmatched_idu]

    # FIX pt1: internal LOADs → negative IDU Devoluções
    matched_neg=set()
    for m in load_matches:
        sr=m['srv']
        if not sr or not sr['is_internal'] or m['idu_list']: continue
        for r in idu:
            if id(r) in matched_neg: continue
            if 'Devolução' not in r['dsc'] and 'N/Factura' not in r['dsc']: continue
            if r['t6']>=0 and r['pt']>=0: continue
            if abs(r['t6'])==sr['t6'] and datedist(r['date'],sr['date'])<=3:
                m['idu_list'].append((r,'interno')); matched_neg.add(id(r)); break

    matched_dev=set(); unl_matches=[]
    for sr in srv_unl:
        best=None; bmt='none'
        for r in idu:
            if id(r) in matched_dev: continue
            if 'Devolução' not in r['dsc'] and 'Transfer' not in r['xpd']: continue
            if r['t6']<=0 and r['pt']<=0 and r['e33']<=0 and r['e66']<=0: continue
            search=r['xpd'] if r['xpd'].strip() else r['doc']
            for c in norm_cmr(search):
                for sc_ in sr['cmrs']:
                    if c==sc_ or cmr_match(c,sc_): best=r; bmt='exato'; break
                if best: break
            if best: break
        if not best:
            for r in idu:
                if id(r) in matched_dev: continue
                if 'Devolução' not in r['dsc']: continue
                if r['t6']<=0 and r['pt']<=0: continue
                if abs(r['t6'])==sr['t6'] and abs(r['pt'])==sr['bn'] and datedist(r['date'],sr['date'])<=3:
                    best=r; bmt='val+data'; break
        if best: matched_dev.add(id(best))
        unl_matches.append({'srv':sr,'idu':best,'mtype':bmt})

    doc_seen=defaultdict(list)
    for r in idu:
        if 'N/Factura' in r['dsc']:
            for c in norm_cmr(r['doc']): doc_seen[c].append(r)
    duplicates={c:rls for c,rls in doc_seen.items() if len(rls)>1}
    return load_matches,unl_matches,duplicates,net_vals,try_orphan,srv_load,srv_unl

def build_excel(load_matches,unl_matches,duplicates,net_vals,try_orphan):
    F={'hdr':PatternFill('solid',start_color='1F4E79'),'ok':PatternFill('solid',start_color='C6EFCE'),
       'dif':PatternFill('solid',start_color='FFEB9C'),'err':PatternFill('solid',start_color='FFC7CE'),
       'mis':PatternFill('solid',start_color='FCE4D6'),'dup':PatternFill('solid',start_color='E2EFDA'),
       'nr':PatternFill('solid',start_color='DDEBF7'),'int':PatternFill('solid',start_color='EAF2FF')}
    FH=Font(bold=True,color='FFFFFF',name='Arial',size=10)
    FB=Font(name='Arial',size=9); FBB=Font(bold=True,name='Arial',size=9)

    def hdr(ws,row,cols,h=28):
        ws.row_dimensions[row].height=h
        for ci,v in enumerate(cols,1):
            c=ws.cell(row,ci,v); c.fill=F['hdr']; c.font=FH
            c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)

    def wr(ws,ri,vals,fill=None,bold=False):
        for ci,v in enumerate(vals,1):
            c=ws.cell(ri,ci,('' if v==0 else v))
            if fill: c.fill=fill
            c.font=FBB if bold else FB; c.alignment=Alignment(vertical='center')

    wb=openpyxl.Workbook(); ws=wb.active; ws.title='Cargas (LOAD)'
    hdr(ws,1,['Data SRV','CMR Serviroad','Destino',
               'TAG6\nSRV','TAG6\nIDU','Δ TAG6','Bandejas\nSRV','Bnd\nIDU','Δ Bnd',
               'Ext.33\nSRV','E33\nIDU','Δ E33','Ext.66\nSRV','E66\nIDU','Δ E66',
               'Data IDU','CMR IDU','Match','Estado','Observações'])
    ri=2
    for m in sorted(load_matches,key=lambda m:m['srv']['date'] if m['srv'] else m['idu_list'][0][0]['date']):
        sr=m['srv']; il=m['idu_list']
        sd=sr['date'] if sr else ''; scmr=sr['cmr_raw'] if sr else ''; sadr=sr['adr'] if sr else ''
        st6=sr['t6'] if sr else 0; sbn=sr['bn'] if sr else 0; se33=sr['e33'] if sr else 0; se66=sr['e66'] if sr else 0
        if il:
            it6=ipt=ie33=ie66=0
            for r,_ in il:
                oc=try_orphan(r,sr) if sr else None; v=net_vals(r,ec=oc)
                it6+=v[0]; ipt+=v[1]; ie33+=v[2]; ie66+=v[3]
            idu_d=', '.join(sorted(set(r['date'] for r,_ in il))); idu_c=', '.join(r['doc'] for r,_ in il)
            mts=set(mt for _,mt in il)
            mtype=('interno' if 'interno' in mts else 'aprox' if 'aprox' in mts else 'sufixo' if 'sufixo' in mts else 'exato')
        else: it6=ipt=ie33=ie66=0; idu_d=idu_c=mtype=''
        dt6=st6-it6; dbn=sbn-ipt; de33=se33-ie33; de66=se66-ie66
        dup_flag=any(c in duplicates for r,_ in il for c in norm_cmr(r['doc'])) if il else False
        if dup_flag: state='DUPLICADO IDU'; fl=F['dup']; obs='CMR duplicado no IDU — vasilhame contado 2 vezes'
        elif not sr: state='IDU s/ Serviroad'; fl=F['mis']; obs='N/Factura IDU sem LOAD Serviroad — verificar CMR'
        elif not il:
            state='N/Factura em falta'; fl=F['err']
            obs='LOAD interno Serviroad — verificar Devolução negativa IDU' if sr['is_internal'] else 'LOAD Serviroad sem N/Factura IDU'
        elif mtype=='interno':
            fl=F['int'] if not any([dt6,dbn,de33,de66]) else F['dif']
            state='Interno OK' if not any([dt6,dbn,de33,de66]) else 'Interno c/ Dif.'
            obs='LOAD interno matched com Devolução negativa IDU'
        elif any([dt6,dbn,de33,de66]):
            state='Diferença'; fl=F['nr'] if mtype!='exato' else F['dif']
            parts=[f'TAG6:{dt6:+d}']*bool(dt6)+[f'Bnd:{dbn:+d}']*bool(dbn)+[f'E33:{de33:+d}']*bool(de33)+[f'E66:{de66:+d}']*bool(de66)
            obs=('[CMR aprox] ' if mtype!='exato' else '')+', '.join(parts)
        else: state='OK'; fl=F['ok']; obs='[CMR aprox — confirmar]' if mtype!='exato' else ''
        wr(ws,ri,[sd,scmr,sadr,st6,it6,dt6 if (sr and il) else '',sbn,ipt,dbn if (sr and il) else '',
                  se33,ie33,de33 if (sr and il) else '',se66,ie66,de66 if (sr and il) else '',
                  idu_d,idu_c,mtype,state,obs],fill=fl); ri+=1
    for col,w in zip('ABCDEFGHIJKLMNOPQRST',[11,26,28,6,6,6,8,8,7,7,7,6,7,7,6,11,22,10,18,55]):
        ws.column_dimensions[col].width=w
    ws.freeze_panes='A2'

    ws2=wb.create_sheet('Devoluções (UNLOAD)')
    hdr(ws2,1,['Data SRV','CMR Serviroad','Origem','TAG6\nSRV','TAG6\nIDU','Δ TAG6',
                'Bandejas\nSRV','Bnd\nIDU','Δ Bnd','Ext.33\nSRV','E33\nIDU','Δ E33',
                'Ext.66\nSRV','E66\nIDU','Δ E66','Data IDU','Ref IDU','Match','Estado','Observações'])
    ri=2
    for m in unl_matches:
        sr=m['srv']; r=m['idu']; mt=m['mtype']
        st6,sbn,se33,se66=sr['t6'],sr['bn'],sr['e33'],sr['e66']
        if r: it6,ipt,ie33,ie66=abs(r['t6']),abs(r['pt']),abs(r['e33']),abs(r['e66']); idu_d=r['date']; idu_ref=r['xpd'] or r['doc']
        else: it6=ipt=ie33=ie66=0; idu_d=idu_ref=''
        dt6=st6-it6; dbn=sbn-ipt; de33=se33-ie33; de66=se66-ie66
        if not r:
            state='DEVOLUÇÃO EM FALTA'; fl=F['err']
            qtd=', '.join(filter(None,[f'{st6} TAG6' if st6 else '',f'{sbn} Bnd' if sbn else '',f'{se33} E33' if se33 else '',f'{se66} E66' if se66 else '']))
            obs=f'Lançar Devolução IDU: {qtd}'
        elif any([dt6,dbn,de33,de66]):
            state='Diferença'; fl=F['dif']
            parts=[f'TAG6:{dt6:+d}']*bool(dt6)+[f'Bnd:{dbn:+d}']*bool(dbn)+[f'E33:{de33:+d}']*bool(de33)+[f'E66:{de66:+d}']*bool(de66)
            obs=(f'[{mt}] ' if mt!='exato' else '')+', '.join(parts)
        else: state='OK'; fl=F['ok']; obs=f'[{mt}]' if mt!='exato' else ''
        wr(ws2,ri,[sr['date'],sr['cmr_raw'],sr['adr'],st6,it6,dt6 if r else '',sbn,ipt,dbn if r else '',
                   se33,ie33,de33 if r else '',se66,ie66,de66 if r else '',idu_d,idu_ref,mt,state,obs],fill=fl); ri+=1
    for col,w in zip('ABCDEFGHIJKLMNOPQRST',[11,14,28,6,6,6,9,9,7,7,7,6,7,7,6,11,22,10,18,55]):
        ws2.column_dimensions[col].width=w
    ws2.freeze_panes='A2'

    ws3=wb.create_sheet('Erros e Diferenças')
    hdr(ws3,1,['#','Tipo de Erro','Data SRV','CMR','Destino / Origem','Δ TAG6','Δ Bandejas','Δ Ext.33','Δ Ext.66','Detalhe / Ação Recomendada'])
    ri=2; n=0
    def erow(tipo,date,cmr,dest,d6,db,d33,d66,det,fl):
        nonlocal ri,n; n+=1; wr(ws3,ri,[n,tipo,date,cmr,dest,d6 or '',db or '',d33 or '',d66 or '',det],fill=fl); ri+=1

    for m in unl_matches:
        if not m['idu']:
            sr=m['srv']
            qtd=', '.join(filter(None,[f'{sr["t6"]} TAG6' if sr['t6'] else '',f'{sr["bn"]} Bnd' if sr['bn'] else '',f'{sr["e33"]} E33' if sr['e33'] else '',f'{sr["e66"]} E66' if sr['e66'] else '']))
            erow('DEVOLUÇÃO EM FALTA',sr['date'],sr['cmr_raw'],sr['adr'],sr['t6'],sr['bn'],sr['e33'],sr['e66'],f'Lançar Devolução IDU: {qtd}',F['err'])
    for m in load_matches:
        if not m['srv']:
            r=m['idu_list'][0][0]; erow('IDU S/ SERVIROAD',r['date'],r['doc'],'','','','','',f'N/Factura IDU (pág.{r["pg"]}) sem LOAD Serviroad — verificar CMR',F['mis'])
    for m in load_matches:
        if m['srv'] and not m['idu_list'] and not m['srv']['is_internal']:
            sr=m['srv']; erow('N/FACTURA EM FALTA',sr['date'],sr['cmr_raw'],sr['adr'],sr['t6'],sr['bn'],sr['e33'],sr['e66'],'LOAD Serviroad sem N/Factura IDU',F['err'])
    for c,rls in sorted(duplicates.items()):
        erow('CMR DUPLICADO IDU','',c,'(ver datas)','','','','',f"CMR {c}: {len(rls)} entradas IDU ({', '.join(r['date'] for r in rls)})",F['dup'])
    for m in load_matches:
        if m['srv'] and m['idu_list']:
            sr=m['srv']; it6=ipt=ie33=ie66=0
            for r,_ in m['idu_list']:
                oc=try_orphan(r,sr); v=net_vals(r,ec=oc); it6+=v[0]; ipt+=v[1]; ie33+=v[2]; ie66+=v[3]
            dt6=sr['t6']-it6; dbn=sr['bn']-ipt; de33=sr['e33']-ie33; de66=sr['e66']-ie66
            if any([dt6,dbn,de33,de66]):
                dup_c=any(c in duplicates for r,_ in m['idu_list'] for c in norm_cmr(r['doc']))
                erow('DUPLICADO IDU' if dup_c else 'DIFERENÇA CARGA',sr['date'],sr['cmr_raw'],sr['adr'],
                     dt6 or '',dbn or '',de33 or '',de66 or '',f"SRV=({sr['t6']},{sr['bn']},{sr['e33']},{sr['e66']}) IDU=({it6},{ipt},{ie33},{ie66})",
                     F['dup'] if dup_c else F['dif'])
    for m in unl_matches:
        if m['idu']:
            sr=m['srv']; r=m['idu']
            dt6=sr['t6']-abs(r['t6']); dbn=sr['bn']-abs(r['pt']); de33=sr['e33']-abs(r['e33']); de66=sr['e66']-abs(r['e66'])
            if any([dt6,dbn,de33,de66]):
                erow('DIFERENÇA DEVOLUÇÃO',sr['date'],sr['cmr_raw'],sr['adr'],dt6 or '',dbn or '',de33 or '',de66 or '',
                     f"SRV=({sr['t6']},{sr['bn']},{sr['e33']},{sr['e66']}) IDU=({abs(r['t6'])},{abs(r['pt'])},{abs(r['e33'])},{abs(r['e66'])})",F['dif'])
    for col,w in zip('ABCDEFGHIJ',[4,24,11,20,30,8,10,8,8,65]): ws3.column_dimensions[col].width=w
    ws3.freeze_panes='A2'

    ws4=wb.create_sheet('Legenda'); ws4['A1']='Reconciliação Vasilhame — Viveiros Monterosa × Serviroad  v1.2'
    ws4['A1'].font=Font(bold=True,size=12,name='Arial',color='1F4E79'); ws4.merge_cells('A1:D1')
    for i,(fl,cor,nome,desc) in enumerate([(F['ok'],'VERDE','OK','Correspondência correta — valores IDU e Serviroad coincidem'),
        (F['dif'],'AMARELO','DIFERENÇA','Valores divergem — ver colunas Δ'),
        (F['nr'],'AZUL CLARO','NEAR/SUFIXO','Match por CMR aproximado — confirmar se é o mesmo'),
        (F['int'],'AZUL MUITO CLARO','INTERNO','LOAD interno Serviroad matched com Devolução negativa IDU'),
        (F['err'],'VERMELHO','ERRO','Entrada em falta: Devolução ou N/Factura não lançada'),
        (F['mis'],'LARANJA','IDU s/ Serviroad','N/Factura IDU sem LOAD Serviroad — verificar CMR'),
        (F['dup'],'VERDE CLARO','DUPLICADO','Mesmo CMR lançado 2+ vezes no IDU')],3):
        ws4.cell(i,1,' ').fill=fl; ws4.cell(i,2,cor).font=Font(bold=True,name='Arial',size=10)
        ws4.cell(i,3,nome).font=Font(bold=True,name='Arial',size=10); ws4.cell(i,4,desc).font=Font(name='Arial',size=10)
    for col,w in [('A',4),('B',18),('C',18),('D',68)]: ws4.column_dimensions[col].width=w

    buf=io.BytesIO(); wb.save(buf); buf.seek(0); return buf,n

# ── UI ──────────────────────────────────────────────────────────────────
st.markdown('<div class="mh"><h1>📦 Reconciliação de Vasilhame</h1><p>Viveiros Monterosa × Serviroad &nbsp;|&nbsp; v1.2</p></div>',unsafe_allow_html=True)
st.markdown("Faça upload dos dois PDFs — o sistema compara automaticamente e gera um Excel com os resultados.")

c1,c2=st.columns(2,gap="large")
with c1:
    st.markdown("#### 📄 Saldo IDU *(sistema interno)*")
    st.caption("Análise Detalhada de Vasilhame — exportado do IDU")
    idu_file=st.file_uploader("",type=["pdf"],key="idu",label_visibility="collapsed")
    if idu_file: st.success(f"✅ {idu_file.name}")
with c2:
    st.markdown("#### 📄 Saldo Serviroad *(transportadora)*")
    st.caption("Lista Detalhada Embalagens por Endereço — emitido pela Serviroad")
    srv_file=st.file_uploader("",type=["pdf"],key="srv",label_visibility="collapsed")
    if srv_file: st.success(f"✅ {srv_file.name}")

st.divider()

if idu_file and srv_file:
    if st.button("🔄  Reconciliar agora",type="primary",use_container_width=True):
        with st.spinner("A ler e comparar os dois PDFs…"):
            try:
                prog=st.progress(0,"A extrair Serviroad…"); idu_file.seek(0); srv_file.seek(0)
                prog.progress(20,"A extrair IDU…")
                lm,um,dups,nv_fn,orp_fn,sl,su=reconcile(idu_file,srv_file)
                prog.progress(70,"A gerar Excel…")
                buf,n_err=build_excel(lm,um,dups,nv_fn,orp_fn)
                prog.progress(100,"Concluído!"); prog.empty()

                st.markdown("### Resultados")
                nd=sum(1 for m in um if not m['idu'])
                ni=sum(1 for m in lm if not m['srv'])
                ns=sum(1 for m in lm if m['srv'] and not m['idu_list'] and not m['srv']['is_internal'])
                ndp=len(dups); nok=sum(1 for m in um if m['idu'])

                cols=st.columns(5)
                for col,val,lbl,cls in zip(cols,[len(sl)-ns,nok,nd,ni+ns,ndp],
                    ['Cargas reconciliadas','Devoluções OK','Devoluções em falta','N/Facturas sem par','CMRs duplicados'],
                    ['ok','ok','err' if nd else 'ok','warn' if (ni+ns) else 'ok','warn' if ndp else 'ok']):
                    col.markdown(f'<div class="mc {cls}"><h2>{val}</h2><p>{lbl}</p></div>',unsafe_allow_html=True)

                st.markdown("<br>",unsafe_allow_html=True)
                missing=[m for m in um if not m['idu']]
                if missing:
                    with st.expander(f"🔴 {len(missing)} Devoluções em falta",expanded=True):
                        import pandas as pd
                        st.dataframe(pd.DataFrame([{'Data':m['srv']['date'],'CMR':m['srv']['cmr_raw'],
                            'Origem':m['srv']['adr'],'TAG6':m['srv']['t6'] or '','Bandejas':m['srv']['bn'] or '',
                            'Ext.33':m['srv']['e33'] or '','Ext.66':m['srv']['e66'] or ''} for m in missing]),
                            use_container_width=True,hide_index=True)
                no_srv=[m['idu_list'][0][0] for m in lm if not m['srv']]
                if no_srv:
                    with st.expander(f"🟠 {len(no_srv)} N/Facturas IDU sem LOAD Serviroad"):
                        import pandas as pd
                        st.dataframe(pd.DataFrame([{'Data':r['date'],'CMR IDU':r['doc'],
                            'TAG6':abs(r['t6']),'Bandejas':abs(r['pt'])} for r in no_srv]),
                            use_container_width=True,hide_index=True)

                st.markdown("---")
                st.markdown(f"**{n_err} ocorrências** na folha *Erros e Diferenças*.")
                st.download_button("📥  Descarregar Excel de Reconciliação",data=buf,
                    file_name=f"Reconciliacao_Vasilhame_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True)
            except Exception as e:
                st.error(f"**Erro:** {e}")
                import traceback
                with st.expander("Detalhe técnico"): st.code(traceback.format_exc())
else:
    st.info("⬆️  Faça upload dos dois PDFs acima para iniciar a reconciliação.")

st.markdown("---")
st.caption("Viveiros Monterosa — Reconciliação de Vasilhame v1.2  |  Python + Streamlit")
