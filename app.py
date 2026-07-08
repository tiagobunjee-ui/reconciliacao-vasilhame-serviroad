"""
Reconciliação de Vasilhame — Viveiros Monterosa × Serviroad
Aplicação Streamlit para reconciliação automática de saldos de embalagens.
"""

import streamlit as st
import pdfplumber
import openpyxl
import re
import io
import zipfile
from openpyxl.styles import PatternFill, Font, Alignment
from collections import defaultdict
from datetime import datetime

# ─────────────────────────────────────────────
# CONFIGURAÇÃO DA PÁGINA
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Reconciliação Vasilhame",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #1F4E79 0%, #2E75B6 100%);
        padding: 2rem 2.5rem;
        border-radius: 12px;
        margin-bottom: 2rem;
        color: white;
    }
    .main-header h1 { color: white; margin: 0; font-size: 1.9rem; }
    .main-header p  { color: #c9dff5; margin: 0.3rem 0 0 0; font-size: 1rem; }
    .metric-card {
        border-radius: 10px;
        padding: 1rem 1.2rem;
        text-align: center;
        border: 1px solid #e0e0e0;
    }
    .metric-ok    { background: #C6EFCE; border-color: #70AD47; }
    .metric-err   { background: #FFC7CE; border-color: #FF0000; }
    .metric-warn  { background: #FFEB9C; border-color: #FFBF00; }
    .metric-info  { background: #DDEBF7; border-color: #2E75B6; }
    .metric-card h2 { font-size: 2.2rem; margin: 0; }
    .metric-card p  { font-size: 0.85rem; margin: 0.2rem 0 0 0; color: #444; }
    .upload-box {
        border: 2px dashed #2E75B6;
        border-radius: 10px;
        padding: 1rem;
        background: #f0f6ff;
    }
    div[data-testid="stDownloadButton"] button {
        background-color: #1F4E79 !important;
        color: white !important;
        font-size: 1.1rem !important;
        padding: 0.6rem 2rem !important;
        border-radius: 8px !important;
    }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# FUNÇÕES DE RECONCILIAÇÃO
# ─────────────────────────────────────────────

def pn(s):
    if not s or str(s).strip() in ('', '-', 'None'): return 0
    try: return int(float(str(s).replace(' ', '')))
    except: return 0

def norm_cmr(raw):
    raw = str(raw)
    long_cmrs = re.findall(r'\d{7,}', raw)
    if long_cmrs:
        for sp in re.findall(r'(?<=[/,])(\d{2,4})(?=[/,]|$)', raw):
            exp = long_cmrs[0][:-len(sp)] + sp
            if len(exp) >= 7: long_cmrs.append(exp)
    short5 = [m for m in re.findall(r'(?<![0-9])\d{5,6}(?![0-9])', raw)]
    return list(dict.fromkeys(long_cmrs + short5))

def cmr_match(a, b):
    if not a or not b: return False
    if a == b: return True
    if abs(len(a) - len(b)) > 1:
        lng, sht = (a, b) if len(a) > len(b) else (b, a)
        return len(sht) >= 4 and lng.endswith(sht)
    if len(a) == len(b): return sum(x != y for x, y in zip(a, b)) == 1
    lng, sht = (a, b) if len(a) > len(b) else (b, a)
    return any(lng[:i] + lng[i+1:] == sht for i in range(len(lng)))

def datedist(d_idu, d_srv):
    try:
        return abs((datetime.strptime(d_idu, '%d.%m.%Y') -
                    datetime.strptime(d_srv, '%d/%m/%Y')).days)
    except: return 99

# Serviroad column x-ranges
SX = {
    'date': (0,70), 'act': (127,172), 'adr': (172,284), 'cmr': (284,415),
    'tL': (415,455), 'tU': (455,510), 'bL': (590,633), 'bU': (633,686),
    'xL': (686,724), 'xU': (724,769), 'yL': (769,807), 'yU': (807,842)
}
def _sc(x):
    for k, (lo, hi) in SX.items():
        if lo <= x < hi: return k

# IDU column x-ranges
IX = {
    'date': (0,80), 'doc': (80,130), 'dsc': (130,213), 'xpd': (213,270),
    't6': (310,435), 'pt': (435,478), 'e33': (478,513), 'e66': (513,548)
}
def _ic(x):
    for k, (lo, hi) in IX.items():
        if lo <= x < hi: return k


def extract_srv(fileobj):
    """
    Extrai movimentos do PDF Serviroad usando ancoragem por data.
    Linhas com endereço a 2 linhas têm um spread vertical de ~9pt entre a data
    e os valores numéricos das colunas direitas (Ext.33, Ext.66). A abordagem
    anterior por bucket de 3pt perdia esses valores. Aqui usamos a data como
    âncora e recolhemos todos os words até à data seguinte.
    """
    rows = []
    with pdfplumber.open(fileobj) as pdf:
        for pg, page in enumerate(pdf.pages, 1):
            words = sorted(page.extract_words(), key=lambda w: (w['top'], w['x0']))

            # Identify row anchors: words that look like dates in the date column
            anchors = [w for w in words
                       if 0 <= w['x0'] < 70 and re.match(r'\d{2}/\d{2}/\d{4}', w['text'])]

            for i, aw in enumerate(anchors):
                top = aw['top']
                # Row spans from this date to just before the next date
                row_end = anchors[i + 1]['top'] - 0.5 if i + 1 < len(anchors) else top + 40

                # Collect ALL words in this row's vertical band
                row_words = [w for w in words if top - 0.5 <= w['top'] <= row_end]

                cols = {}
                for w in row_words:
                    c = _sc(w['x0'])
                    if c: cols.setdefault(c, []).append(w['text'])

                ds  = aw['text']
                act = ' '.join(cols.get('act', []))
                cmr = ' '.join(cols.get('cmr', []))

                if any(s in cmr for s in ['Saldo', 'Total', 'Praceta', '14:4', 'Pag.']):
                    continue

                def gv(c): return pn(''.join(cols.get(c, [])))
                isL = act.strip().upper() == 'LOAD'
                isU = 'UNLOAD' in act.upper() or 'TRANSFER' in act.upper()

                if isL:   t, b, x, y = gv('tL'), gv('bL'), gv('xL'), gv('yL')
                elif isU: t, b, x, y = gv('tU'), gv('bU'), gv('xU'), gv('yU')
                else:     t, b, x, y = 0, 0, 0, 0

                rows.append({
                    'date': ds, 'act': act.strip(),
                    'adr': ' '.join(cols.get('adr', [])),
                    'cmr_raw': cmr, 'cmrs': norm_cmr(cmr),
                    't6': t, 'bn': b, 'e33': x, 'e66': y,
                    'isL': isL, 'isU': isU, 'pg': pg,
                    'combined': ('/' in cmr and len(norm_cmr(cmr)) > 1)
                })
    return rows


def extract_idu(fileobj):
    """
    Extrai movimentos do PDF IDU usando ancoragem por data (mesmo princípio).
    """
    rows = []
    with pdfplumber.open(fileobj) as pdf:
        for pg, page in enumerate(pdf.pages, 1):
            words = sorted(page.extract_words(), key=lambda w: (w['top'], w['x0']))

            anchors = [w for w in words
                       if 0 <= w['x0'] < 80 and re.match(r'\d{2}\.\d{2}\.\d{4}', w['text'])]

            for i, aw in enumerate(anchors):
                top = aw['top']
                row_end = anchors[i + 1]['top'] - 0.5 if i + 1 < len(anchors) else top + 40

                row_words = [w for w in words if top - 0.5 <= w['top'] <= row_end]

                cols = {}
                for w in row_words:
                    c = _ic(w['x0'])
                    if c: cols.setdefault(c, []).append(w['text'])

                ds  = aw['text']
                dsc = ' '.join(cols.get('dsc', []))
                skip = ['Página', 'Análise', 'Data', 'Cliente', 'Nr.', 'Total',
                        'CC c/', 'Expedição', 'Saldo']
                if any(s in dsc for s in skip): continue

                def gv(c): return pn(''.join(cols.get(c, [])))
                rows.append({
                    'date': ds, 'doc': ''.join(cols.get('doc', [])),
                    'dsc': dsc, 'xpd': ' '.join(cols.get('xpd', [])),
                    't6': gv('t6'), 'pt': gv('pt'),
                    'e33': gv('e33'), 'e66': gv('e66'), 'pg': pg
                })
    return rows


def reconcile(idu_file, srv_file):
    """Core reconciliation engine. Returns match data and summary stats."""
    srv = extract_srv(srv_file)
    idu = extract_idu(idu_file)

    srv_load = [r for r in srv if r['isL']]
    srv_unl  = [r for r in srv if r['isU']]

    # CMR index
    sidx = defaultdict(list)
    for r in srv:
        for c in r['cmrs']: sidx[c].append(r)

    # Corrections
    corr = defaultdict(lambda: {'t6': 0, 'pt': 0, 'e33': 0, 'e66': 0})
    for r in idu:
        if 'Correção' in r['dsc']:
            for c in (norm_cmr(r['xpd']) or norm_cmr(r['doc'])):
                for k in ['t6', 'pt', 'e33', 'e66']: corr[c][k] += r[k]

    def net_vals(r):
        doc_c = norm_cmr(r['doc']); c = doc_c[0] if doc_c else ''
        cr = corr[c]
        return (abs(r['t6']+cr['t6']), abs(r['pt']+cr['pt']),
                abs(r['e33']+cr['e33']), abs(r['e66']+cr['e66']))

    def find_load(idu_row):
        cmrs = norm_cmr(idu_row['doc'])
        it6, ipt, _, _ = net_vals(idu_row)
        for c in cmrs:
            hits = [r for r in sidx.get(c, []) if r['isL']]
            if hits: return hits[0], 'exato'
        for c in cmrs:
            for sc_, srows in sidx.items():
                if len(sc_) < len(c) and c.endswith(sc_):
                    hits = [r for r in srows if r['isL']]
                    if hits: return hits[0], 'sufixo'
        for c in cmrs:
            for sc_, srows in sidx.items():
                if cmr_match(c, sc_) and c != sc_:
                    for sr in srows:
                        if sr['isL'] and sr['t6'] == it6 and sr['bn'] == ipt:
                            return sr, 'aprox'
        for sr in srv_load:
            if sr['t6'] == it6 and sr['bn'] == ipt and it6 > 0 and datedist(idu_row['date'], sr['date']) <= 4:
                return sr, 'val+data'
        return None, 'none'

    # Load matching
    srv_to_idu = defaultdict(list)
    unmatched_idu = []
    for r in idu:
        if 'N/Factura' not in r['dsc']: continue
        sr, mt = find_load(r)
        if sr: srv_to_idu[id(sr)].append((r, mt))
        else: unmatched_idu.append(r)

    load_matches = []
    for sr in srv_load:
        il = srv_to_idu.get(id(sr), [])
        load_matches.append({'srv': sr, 'idu_list': il})
    for r in unmatched_idu:
        load_matches.append({'srv': None, 'idu_list': [(r, 'none')]})

    # Unload matching
    matched_dev = set()
    unl_matches = []
    for sr in srv_unl:
        best = None; bmt = 'none'
        for r in idu:
            if id(r) in matched_dev: continue
            if 'Devolução' not in r['dsc'] and 'Transfer' not in r['xpd']: continue
            if r['t6'] <= 0 and r['pt'] <= 0 and r['e33'] <= 0 and r['e66'] <= 0: continue
            search = r['xpd'] if r['xpd'].strip() else r['doc']
            for c in norm_cmr(search):
                for sc_ in sr['cmrs']:
                    if c == sc_ or cmr_match(c, sc_): best = r; bmt = 'exato'; break
                if best: break
            if best: break
        if not best:
            for r in idu:
                if id(r) in matched_dev: continue
                if 'Devolução' not in r['dsc']: continue
                if r['t6'] <= 0 and r['pt'] <= 0: continue
                if (abs(r['t6']) == sr['t6'] and abs(r['pt']) == sr['bn'] and
                        datedist(r['date'], sr['date']) <= 3):
                    best = r; bmt = 'val+data'; break
        if best: matched_dev.add(id(best))
        unl_matches.append({'srv': sr, 'idu': best, 'mtype': bmt})

    # Duplicates
    doc_seen = defaultdict(list)
    for r in idu:
        if 'N/Factura' in r['dsc']:
            for c in norm_cmr(r['doc']): doc_seen[c].append(r)
    duplicates = {c: rls for c, rls in doc_seen.items() if len(rls) > 1}

    return load_matches, unl_matches, duplicates, net_vals, srv_load, srv_unl


def build_excel(load_matches, unl_matches, duplicates, net_vals):
    """Build the Excel workbook and return as BytesIO."""
    F = {
        'hdr': PatternFill('solid', start_color='1F4E79'),
        'ok':  PatternFill('solid', start_color='C6EFCE'),
        'dif': PatternFill('solid', start_color='FFEB9C'),
        'err': PatternFill('solid', start_color='FFC7CE'),
        'mis': PatternFill('solid', start_color='FCE4D6'),
        'dup': PatternFill('solid', start_color='E2EFDA'),
        'nr':  PatternFill('solid', start_color='DDEBF7'),
    }
    FH  = Font(bold=True, color='FFFFFF', name='Arial', size=10)
    FB  = Font(name='Arial', size=9)
    FBB = Font(bold=True, name='Arial', size=9)

    def hdr(ws, row, cols, h=28):
        ws.row_dimensions[row].height = h
        for ci, v in enumerate(cols, 1):
            c = ws.cell(row, ci, v); c.fill = F['hdr']; c.font = FH
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    def wr(ws, ri, vals, fill=None, bold=False):
        for ci, v in enumerate(vals, 1):
            c = ws.cell(ri, ci, ('' if v == 0 else v))
            if fill: c.fill = fill
            c.font = FBB if bold else FB
            c.alignment = Alignment(vertical='center')

    wb = openpyxl.Workbook()

    # ── Sheet 1: Cargas ──────────────────────────────────────────────────
    ws = wb.active; ws.title = 'Cargas (LOAD)'
    hdr(ws, 1, ['Data SRV', 'CMR Serviroad', 'Destino',
                'TAG6\nSRV', 'TAG6\nIDU', 'Δ TAG6',
                'Bandejas\nSRV', 'Bnd\nIDU', 'Δ Bnd',
                'Ext.33\nSRV', 'E33\nIDU', 'Δ E33',
                'Ext.66\nSRV', 'E66\nIDU', 'Δ E66',
                'Data IDU', 'CMR IDU', 'Match', 'Estado', 'Observações'])
    ri = 2
    for m in sorted(load_matches, key=lambda m: m['srv']['date'] if m['srv'] else m['idu_list'][0][0]['date']):
        sr = m['srv']; il = m['idu_list']
        sd = sr['date'] if sr else ''
        scmr = sr['cmr_raw'] if sr else ''
        sadr = sr['adr'] if sr else ''
        st6 = sr['t6'] if sr else 0; sbn = sr['bn'] if sr else 0
        se33 = sr['e33'] if sr else 0; se66 = sr['e66'] if sr else 0
        if il:
            it6 = ipt = ie33 = ie66 = 0
            for r, _ in il:
                v = net_vals(r); it6 += v[0]; ipt += v[1]; ie33 += v[2]; ie66 += v[3]
            idu_d = ', '.join(sorted(set(r['date'] for r, _ in il)))
            idu_c = ', '.join(r['doc'] for r, _ in il)
            mts = set(mt for _, mt in il)
            mtype = ('aprox' if 'aprox' in mts else
                     ('sufixo' if 'sufixo' in mts else
                      ('val+data' if 'val+data' in mts else 'exato')))
        else:
            it6 = ipt = ie33 = ie66 = 0; idu_d = idu_c = mtype = ''
        dt6 = st6 - it6; dbn = sbn - ipt; de33 = se33 - ie33; de66 = se66 - ie66
        dup_flag = any(c in duplicates for r, _ in il for c in norm_cmr(r['doc'])) if il else False
        if dup_flag:
            state = 'DUPLICADO IDU'; fl = F['dup']
            obs = 'CMR duplicado no IDU — vasilhame possivelmente contado 2 vezes'
        elif not sr:
            state = 'IDU s/ Serviroad'; fl = F['mis']
            obs = 'N/Factura IDU sem LOAD Serviroad — possível duplicado ou CMR muito errado'
        elif not il:
            is_depot = 'Serviroad' in sadr
            state = 'N/Factura em falta'; fl = F['err']
            obs = ('LOAD para depósito interno Serviroad — ver Devolução negativa IDU'
                   if is_depot else 'LOAD Serviroad sem N/Factura IDU')
        elif any([dt6, dbn, de33, de66]):
            state = 'Diferença'
            fl = F['nr'] if mtype != 'exato' else F['dif']
            parts = ([f'TAG6:{dt6:+d}'] * bool(dt6) + [f'Bnd:{dbn:+d}'] * bool(dbn) +
                     [f'E33:{de33:+d}'] * bool(de33) + [f'E66:{de66:+d}'] * bool(de66))
            obs = ('[CMR aprox] ' if mtype != 'exato' else '') + ', '.join(parts)
        else:
            state = 'OK'; fl = F['ok']
            obs = '[CMR aprox — confirmar]' if mtype != 'exato' else ''
        wr(ws, ri, [sd, scmr, sadr,
                    st6, it6, dt6 if (sr and il) else '',
                    sbn, ipt, dbn if (sr and il) else '',
                    se33, ie33, de33 if (sr and il) else '',
                    se66, ie66, de66 if (sr and il) else '',
                    idu_d, idu_c, mtype, state, obs], fill=fl)
        ri += 1
    for col, w in zip('ABCDEFGHIJKLMNOPQRST',
                      [11,26,28,6,6,6,8,8,7,7,7,6,7,7,6,11,22,10,18,55]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'

    # ── Sheet 2: Devoluções ──────────────────────────────────────────────
    ws2 = wb.create_sheet('Devoluções (UNLOAD)')
    hdr(ws2, 1, ['Data SRV', 'CMR Serviroad', 'Origem',
                 'TAG6\nSRV', 'TAG6\nIDU', 'Δ TAG6',
                 'Bandejas\nSRV', 'Bnd\nIDU', 'Δ Bnd',
                 'Ext.33\nSRV', 'E33\nIDU', 'Δ E33',
                 'Ext.66\nSRV', 'E66\nIDU', 'Δ E66',
                 'Data IDU', 'Ref IDU', 'Match', 'Estado', 'Observações'])
    ri = 2
    for m in unl_matches:
        sr = m['srv']; r = m['idu']; mt = m['mtype']
        st6, sbn, se33, se66 = sr['t6'], sr['bn'], sr['e33'], sr['e66']
        if r:
            it6, ipt, ie33, ie66 = abs(r['t6']), abs(r['pt']), abs(r['e33']), abs(r['e66'])
            idu_d = r['date']; idu_ref = r['xpd'] or r['doc']
        else:
            it6 = ipt = ie33 = ie66 = 0; idu_d = idu_ref = ''
        dt6 = st6 - it6; dbn = sbn - ipt; de33 = se33 - ie33; de66 = se66 - ie66
        if not r:
            state = 'DEVOLUÇÃO EM FALTA'; fl = F['err']
            qtd = ', '.join(filter(None, [
                f'{sr["t6"]} TAG6' if sr['t6'] else '',
                f'{sr["bn"]} Bandejas' if sr['bn'] else '',
                f'{sr["e33"]} Ext.33' if sr['e33'] else '',
                f'{sr["e66"]} Ext.66' if sr['e66'] else '']))
            obs = f'Lançar Devolução no IDU: {qtd}'
        elif any([dt6, dbn, de33, de66]):
            state = 'Diferença'; fl = F['dif']
            parts = ([f'TAG6:{dt6:+d}'] * bool(dt6) + [f'Bnd:{dbn:+d}'] * bool(dbn) +
                     [f'E33:{de33:+d}'] * bool(de33) + [f'E66:{de66:+d}'] * bool(de66))
            obs = (f'[{mt}] ' if mt != 'exato' else '') + ', '.join(parts)
        else:
            state = 'OK'; fl = F['ok']
            obs = f'[{mt}]' if mt != 'exato' else ''
        wr(ws2, ri, [sr['date'], sr['cmr_raw'], sr['adr'],
                     st6, it6, dt6 if r else '',
                     sbn, ipt, dbn if r else '',
                     se33, ie33, de33 if r else '',
                     se66, ie66, de66 if r else '',
                     idu_d, idu_ref, mt, state, obs], fill=fl)
        ri += 1
    for col, w in zip('ABCDEFGHIJKLMNOPQRST',
                      [11,14,28,6,6,6,9,9,7,7,7,6,7,7,6,11,22,10,18,55]):
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = 'A2'

    # ── Sheet 3: Erros e Diferenças ──────────────────────────────────────
    ws3 = wb.create_sheet('Erros e Diferenças')
    hdr(ws3, 1, ['#', 'Tipo de Erro', 'Data SRV', 'CMR', 'Destino / Origem',
                 'Δ TAG6', 'Δ Bandejas', 'Δ Ext.33', 'Δ Ext.66',
                 'Detalhe / Ação Recomendada'])
    ri = 2; n = 0

    def erow(tipo, date, cmr, dest, dt6, dbn, de33, de66, det, fl):
        nonlocal ri, n; n += 1
        wr(ws3, ri, [n, tipo, date, cmr, dest,
                     dt6 or '', dbn or '', de33 or '', de66 or '', det], fill=fl)
        ri += 1

    for m in unl_matches:
        if not m['idu']:
            sr = m['srv']
            qtd = ', '.join(filter(None, [
                f'{sr["t6"]} TAG6' if sr['t6'] else '',
                f'{sr["bn"]} Bandejas' if sr['bn'] else '',
                f'{sr["e33"]} Ext.33' if sr['e33'] else '',
                f'{sr["e66"]} Ext.66' if sr['e66'] else '']))
            erow('DEVOLUÇÃO EM FALTA', sr['date'], sr['cmr_raw'], sr['adr'],
                 sr['t6'], sr['bn'], sr['e33'], sr['e66'],
                 f'Lançar Devolução IDU: {qtd}', F['err'])

    for m in load_matches:
        if not m['srv']:
            r = m['idu_list'][0][0]
            erow('IDU S/ SERVIROAD', r['date'], r['doc'], '',
                 '', '', '', '',
                 f'N/Factura IDU (pág.{r["pg"]}) sem LOAD Serviroad — verificar duplicado',
                 F['mis'])

    for m in load_matches:
        if m['srv'] and not m['idu_list']:
            sr = m['srv']
            note = ('LOAD interno Serviroad — ver Devolução negativa IDU'
                    if 'Serviroad' in sr['adr']
                    else 'LOAD Serviroad sem N/Factura IDU — verificar lançamento')
            erow('N/FACTURA EM FALTA', sr['date'], sr['cmr_raw'], sr['adr'],
                 sr['t6'], sr['bn'], sr['e33'], sr['e66'], note, F['err'])

    for c, rls in sorted(duplicates.items()):
        erow('CMR DUPLICADO IDU', '', c, '(ver datas)', '', '', '', '',
             f"CMR {c}: {len(rls)} entradas IDU ({', '.join(r['date'] for r in rls)}) — vasilhame contado em duplicado",
             F['dup'])

    for m in load_matches:
        if m['srv'] and m['idu_list']:
            sr = m['srv']; it6 = ipt = ie33 = ie66 = 0
            for r, _ in m['idu_list']:
                v = net_vals(r); it6 += v[0]; ipt += v[1]; ie33 += v[2]; ie66 += v[3]
            dt6 = sr['t6'] - it6; dbn = sr['bn'] - ipt
            de33 = sr['e33'] - ie33; de66 = sr['e66'] - ie66
            if any([dt6, dbn, de33, de66]):
                dup_c = any(c in duplicates for r, _ in m['idu_list']
                            for c in norm_cmr(r['doc']))
                mts = set(mt for _, mt in m['idu_list'])
                note = f"SRV=({sr['t6']},{sr['bn']},{sr['e33']},{sr['e66']}) IDU=({it6},{ipt},{ie33},{ie66})"
                if dup_c: note = 'CMR duplicado — ' + note
                erow('DUPLICADO IDU' if dup_c else 'DIFERENÇA CARGA',
                     sr['date'], sr['cmr_raw'], sr['adr'],
                     dt6 or '', dbn or '', de33 or '', de66 or '', note,
                     F['dup'] if dup_c else F['dif'])

    for m in unl_matches:
        if m['idu']:
            sr = m['srv']; r = m['idu']
            dt6 = sr['t6'] - abs(r['t6']); dbn = sr['bn'] - abs(r['pt'])
            de33 = sr['e33'] - abs(r['e33']); de66 = sr['e66'] - abs(r['e66'])
            if any([dt6, dbn, de33, de66]):
                erow('DIFERENÇA DEVOLUÇÃO', sr['date'], sr['cmr_raw'], sr['adr'],
                     dt6 or '', dbn or '', de33 or '', de66 or '',
                     f"SRV=({sr['t6']},{sr['bn']},{sr['e33']},{sr['e66']}) IDU=({abs(r['t6'])},{abs(r['pt'])},{abs(r['e33'])},{abs(r['e66'])})",
                     F['dif'])

    for col, w in zip('ABCDEFGHIJ', [4, 24, 11, 20, 30, 8, 10, 8, 8, 65]):
        ws3.column_dimensions[col].width = w
    ws3.freeze_panes = 'A2'

    # ── Sheet 4: Legenda ─────────────────────────────────────────────────
    ws4 = wb.create_sheet('Legenda')
    ws4['A1'] = 'Reconciliação Vasilhame — Viveiros Monterosa × Serviroad'
    ws4['A1'].font = Font(bold=True, size=12, name='Arial', color='1F4E79')
    ws4.merge_cells('A1:D1')
    leg = [
        (F['ok'],  'VERDE',       'OK',             'Correspondência correta — valores IDU e Serviroad coincidem'),
        (F['dif'], 'AMARELO',     'DIFERENÇA',      'Valores divergem — ver colunas Δ; confirmar qual versão é a correta'),
        (F['nr'],  'AZUL CLARO',  'NEAR/SUFIXO',    'Match por CMR aproximado ou sufixo curto — confirmar se é o mesmo movimento'),
        (F['err'], 'VERMELHO',    'ERRO',            'Entrada em falta: Devolução ou N/Factura não lançada no IDU'),
        (F['mis'], 'LARANJA',     'IDU s/ Serviroad','N/Factura IDU sem LOAD Serviroad — possível duplicado ou CMR com erro grave'),
        (F['dup'], 'VERDE CLARO', 'DUPLICADO',       'Mesmo CMR lançado 2+ vezes no IDU — vasilhame contabilizado a dobrar'),
    ]
    for i, (fl, cor, nome, desc) in enumerate(leg, 3):
        ws4.cell(i, 1, ' ').fill = fl
        ws4.cell(i, 2, cor).font = Font(bold=True, name='Arial', size=10)
        ws4.cell(i, 3, nome).font = Font(bold=True, name='Arial', size=10)
        ws4.cell(i, 4, desc).font = Font(name='Arial', size=10)
    for col, w in [('A',4),('B',14),('C',18),('D',68)]:
        ws4.column_dimensions[col].width = w
    ws4.row_dimensions[1].height = 22

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, n


# ─────────────────────────────────────────────
# INTERFACE STREAMLIT
# ─────────────────────────────────────────────

st.markdown("""
<div class="main-header">
  <h1>📦 Reconciliação de Vasilhame</h1>
  <p>Viveiros Monterosa × Serviroad &nbsp;|&nbsp; Comparação automática de saldos de embalagens</p>
</div>
""", unsafe_allow_html=True)

st.markdown("""
Faça upload dos dois PDFs de saldo — o sistema compara automaticamente todos os movimentos,
identifica erros e gera um Excel com os resultados.
""")

# ── Upload area ───────────────────────────────
col1, col2 = st.columns(2, gap="large")

with col1:
    st.markdown("#### 📄 Saldo IDU *(sistema interno)*")
    st.caption("Análise Detalhada de Vasilhame — extraído do IDU")
    idu_file = st.file_uploader("", type=["pdf"], key="idu",
                                label_visibility="collapsed")
    if idu_file:
        st.success(f"✅ {idu_file.name}")

with col2:
    st.markdown("#### 📄 Saldo Serviroad *(transportadora)*")
    st.caption("Lista Detalhada Embalagens por Endereço — emitido pela Serviroad")
    srv_file = st.file_uploader("", type=["pdf"], key="srv",
                                label_visibility="collapsed")
    if srv_file:
        st.success(f"✅ {srv_file.name}")

st.divider()

# ── Action button ─────────────────────────────
if idu_file and srv_file:
    if st.button("🔄  Reconciliar agora", type="primary", use_container_width=True):
        with st.spinner("A ler e comparar os dois PDFs…"):
            try:
                progress = st.progress(0, text="A extrair Serviroad…")
                # reset file position
                idu_file.seek(0); srv_file.seek(0)

                progress.progress(20, text="A extrair IDU…")
                load_matches, unl_matches, duplicates, net_vals_fn, srv_load, srv_unl = \
                    reconcile(idu_file, srv_file)

                progress.progress(70, text="A gerar Excel…")
                excel_buf, n_erros = build_excel(load_matches, unl_matches,
                                                 duplicates, net_vals_fn)
                progress.progress(100, text="Concluído!")
                progress.empty()

                # ── Metrics ──────────────────────────────
                st.markdown("### Resultados")

                n_load_ok     = sum(1 for m in load_matches if m['srv'] and m['idu_list'] and
                                    not any(m['srv']['t6']-sum(net_vals_fn(r)[0] for r,_ in m['idu_list']) for _ in [1]))
                n_dev_falta   = sum(1 for m in unl_matches if not m['idu'])
                n_idu_sem_srv = sum(1 for m in load_matches if not m['srv'])
                n_srv_sem_idu = sum(1 for m in load_matches if m['srv'] and not m['idu_list']
                                    and 'Serviroad' not in m['srv']['adr'])
                n_dups        = len(duplicates)
                n_ok_unl      = sum(1 for m in unl_matches if m['idu'])

                c1, c2, c3, c4, c5 = st.columns(5)
                with c1:
                    st.markdown(f"""<div class="metric-card metric-ok">
                        <h2>{len(srv_load) - n_srv_sem_idu}</h2>
                        <p>Cargas reconciliadas</p></div>""", unsafe_allow_html=True)
                with c2:
                    st.markdown(f"""<div class="metric-card metric-ok">
                        <h2>{n_ok_unl}</h2>
                        <p>Devoluções OK</p></div>""", unsafe_allow_html=True)
                with c3:
                    cl = 'metric-err' if n_dev_falta else 'metric-ok'
                    st.markdown(f"""<div class="metric-card {cl}">
                        <h2>{n_dev_falta}</h2>
                        <p>Devoluções em falta</p></div>""", unsafe_allow_html=True)
                with c4:
                    cl = 'metric-warn' if (n_idu_sem_srv + n_srv_sem_idu) else 'metric-ok'
                    st.markdown(f"""<div class="metric-card {cl}">
                        <h2>{n_idu_sem_srv + n_srv_sem_idu}</h2>
                        <p>N/Facturas sem par</p></div>""", unsafe_allow_html=True)
                with c5:
                    cl = 'metric-warn' if n_dups else 'metric-ok'
                    st.markdown(f"""<div class="metric-card {cl}">
                        <h2>{n_dups}</h2>
                        <p>CMRs duplicados</p></div>""", unsafe_allow_html=True)

                st.markdown("<br>", unsafe_allow_html=True)

                # ── Missing devoluções detail ─────────────
                missing_devol = [m for m in unl_matches if not m['idu']]
                if missing_devol:
                    with st.expander(f"🔴 {len(missing_devol)} Devoluções em falta no IDU", expanded=True):
                        st.markdown("Estes UNLOADs estão registados na Serviroad mas **não têm Devolução correspondente no IDU**:")
                        rows = []
                        for m in missing_devol:
                            sr = m['srv']
                            rows.append({
                                'Data': sr['date'],
                                'CMR': sr['cmr_raw'],
                                'Origem': sr['adr'],
                                'TAG6': sr['t6'] or '',
                                'Bandejas': sr['bn'] or '',
                                'Ext.33': sr['e33'] or '',
                                'Ext.66': sr['e66'] or '',
                            })
                        import pandas as pd
                        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

                # ── IDU sem Serviroad detail ──────────────
                idu_sem_srv = [m['idu_list'][0][0] for m in load_matches if not m['srv']]
                if idu_sem_srv:
                    with st.expander(f"🟠 {len(idu_sem_srv)} N/Facturas IDU sem LOAD Serviroad"):
                        st.markdown("Possíveis duplicados ou CMRs com erro grave (>1 dígito):")
                        rows = [{'Data': r['date'], 'CMR IDU': r['doc'],
                                 'TAG6': abs(r['t6']), 'Bandejas': abs(r['pt'])} for r in idu_sem_srv]
                        import pandas as pd
                        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

                # ── Download ──────────────────────────────
                st.markdown("---")
                st.markdown(f"**{n_erros} ocorrências** listadas na folha *Erros e Diferenças* do Excel.")

                hoje = datetime.now().strftime('%Y%m%d')
                st.download_button(
                    label="📥  Descarregar Excel de Reconciliação",
                    data=excel_buf,
                    file_name=f"Reconciliacao_Vasilhame_{hoje}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

            except Exception as e:
                st.error(f"**Erro durante o processamento:** {e}")
                st.info("Verifique se os ficheiros correspondem ao formato correto: "
                        "IDU = 'Análise Detalhada de Vasilhame', "
                        "Serviroad = 'Lista Detalhada Embalagens por Endereço'.")
                import traceback
                with st.expander("Detalhe técnico do erro"):
                    st.code(traceback.format_exc())
else:
    st.info("⬆️  Faça upload dos dois PDFs acima para iniciar a reconciliação.")

# ── Footer ─────────────────────────────────────
st.markdown("---")
st.caption("Viveiros Monterosa — Reconciliação de Vasilhame v1.0  |  Desenvolvido com Python + Streamlit")
