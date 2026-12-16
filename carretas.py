"""Carretas da Troncal: cruza 'Rotas transporte' (aba Troncal) com 'Chegadas ao centro' (JMS).
ID da viagem = 'Número da tarefa' (coluna AF do export). Estando na coluna, a carreta está em processamento;
pedidos mãe únicos recebidos x 'Pedidos mãe' da planilha: bate = Concluída, falta = Em andamento; fora da coluna = Em trânsito."""
import pandas as pd, openpyxl, re
MAP = {}

def _s(v):
    if hasattr(v, 'strftime'): return v.strftime('%d/%m %H:%M')
    v = '' if v is None else str(v).strip()
    m = re.match(r'^(\d{4})-(\d\d)-(\d\d)[ T](\d\d:\d\d)', v)
    return f'{m[3]}/{m[2]} {m[4]}' if m else v

def read_rotas(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = next((w for w in wb.worksheets if 'troncal' in w.title.lower()), wb.worksheets[0])
    out, on = [], False
    for r in ws.iter_rows(values_only=True):
        if not on:
            if r and _s(r[0]).upper().startswith('ID'): on = True
            continue
        if not r or not _s(r[0]) or _s(r[0]).lower().startswith('total'): break
        sit = _s(r[7]).split('/')[0].strip()
        out.append({'id': _s(r[0]), 'placa': _s(r[1]), 'transp': _s(r[2]), 'rota': _s(r[3]), 'origem': _s(r[4]),
                    'prev': _s(r[6]), 'sit': sit, 'mae': int(r[8] or 0), 'pecas': int(r[9] or 0)})
    return out

def read_plan(path):
    """Abas Troncal e Secundária de um 'Rotas transporte': linhas do plano (tp, chegada da Situação 'Chegou dd/mm HH:MM')."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        if not ('troncal' in ws.title.lower() or '干线' in ws.title): continue
        tp = 'Secundária' if ('secund' in ws.title.lower() or 'supl' in ws.title.lower() or '支线' in ws.title) else 'Troncal'
        on = False
        for r in ws.iter_rows(values_only=True):
            if not on:
                if r and _s(r[0]).upper().startswith('ID'): on = True
                continue
            if not r or not _s(r[0]) or _s(r[0]).lower().startswith('total'): break
            raw = '' if r[7] is None else str(r[7])
            m = re.search(r'(\d\d/\d\d \d\d:\d\d)', raw)
            out.append({'tp': tp, 'id': _s(r[0]), 'placa': _s(r[1]), 'transp': _s(r[2]), 'rota': _s(r[3]), 'origem': _s(r[4]),
                        'prev': _s(r[6]), 'chk': m[1] if m else '', 'sit': raw.split(' / ')[0].strip() if not m else 'Chegou', 'mae': int(r[8] or 0)})
    return out

def _ft(v):
    v = '' if v is None else str(v)
    return f'{v[8:10]}/{v[5:7]} {v[11:16]}' if len(v) >= 16 else ''

def _first(df, key, cols):
    df = df.sort_values('_t').drop_duplicates(key, keep='first')
    return {k: tuple(r) for k, r in zip(df[key], df[cols].values.tolist())}

def fluxo(trucks, lote_xlsx, carr_xlsx):
    """Fluxo por ID de viagem: Chegada -> Lote -> Carregamento  ou  Chegada -> Carregamento (casa pelo pedido mãe).
    Para cada pedido recebido guarda t['fl'][i] = [lote, hora lote, lote carregamento, hora carreg., digitalizador, tarefa carreg.]"""
    rd = lambda p, cs: pd.read_excel(p, dtype=str, usecols=lambda c: str(c).strip().lower() in cs).fillna('')
    L = rd(lote_xlsx, {'número de pedido jms', 'número do lote', 'tempo de digitalização'})
    L.columns = ['p', 'lote', '_t'] if list(L.columns)[:3] == ['Número de pedido JMS', 'Número do lote', 'Tempo de digitalização'] else list(L.columns)
    C = rd(carr_xlsx, {'número de pedido jms', 'número do lote', 'tempo de digitalização', 'digitalizador', 'número da tarefa'})
    C = C.rename(columns={'Número de pedido JMS': 'p', 'Número do lote': 'lote', 'Tempo de digitalização': '_t', 'Digitalizador': 'dig', 'Número da tarefa': 'tar'})
    L = L.rename(columns={'Número de pedido JMS': 'p', 'Número do lote': 'lote', 'Tempo de digitalização': '_t'})
    for X in (L, C): X['p'] = X['p'].str.strip(); X['b'] = X['p'].str.split('-').str[0]
    brc = set(C[C['p'].str.upper().str.startswith('BR')]['p'])          # lotes bipados no carregamento
    Lp = L[~L['p'].str.upper().str.startswith('BR') & (L['p'] != '')]
    Cp = C[~C['p'].str.upper().str.startswith('BR') & (C['p'] != '')]
    lm = _first(Lp, 'b', ['lote', '_t'])
    cm = _first(Cp, 'b', ['lote', '_t', 'dig', 'tar'])
    for t in trucks:
        fl = []
        for x in t.get('peds', []):
            l = lm.get(x[0], ('', '')); c = cm.get(x[0])
            if c is None and l[0] in brc: c = (l[0], '', '', '')      # lote carregado (sem bipe do pedido)
            c = c or ('', '', '', '')
            fl.append([l[0], _ft(l[1]), c[0], _ft(c[1]), c[2], c[3]])
        t['fl'] = fl
        t['nl'] = sum(1 for f in fl if f[0]); t['nc'] = sum(1 for f in fl if f[2] or f[3])
    return trucks

def build(rotas_xlsx, chegadas_xlsx):
    trucks = read_rotas(rotas_xlsx)
    hdr = pd.read_excel(chegadas_xlsx, nrows=0).columns.tolist()
    ped_c = next(c for c in hdr if str(c).strip().lower() == 'número de pedido jms')
    tar_c = next((c for c in hdr if str(c).strip().lower() == 'número da tarefa'), None)
    af = hdr[31] if len(hdr) > 31 else None          # coluna AF
    if tar_c is None or (af is not None and str(af).strip().lower() != 'número da tarefa' and tar_c != af):
        print('aviso: coluna AF =', af, '| usando', tar_c or af)
    tar_c = tar_c or af
    tm_c = next((c for c in hdr if str(c).strip().lower() == 'tempo de digitalização'), None)
    ex_c = {k: next((c for c in hdr if str(c).strip().lower() == k), None) for k in ('digitalizador', 'unidade de destino', 'base remetente')}
    d = pd.read_excel(chegadas_xlsx, dtype=str, usecols=[c for c in [ped_c, tar_c, tm_c, *ex_c.values()] if c])
    d = d.fillna('')
    d['t'] = d[tar_c].str.strip()
    p = d[ped_c].str.strip()
    mae = d[~p.str.contains('-') & ~p.str.upper().str.startswith('BR') & (p != '')]
    global MAP
    MAP = dict(zip(mae[ped_c].str.strip(), mae['t']))   # pedido mãe -> ID da viagem (qualquer carreta)
    nb = d[~p.str.upper().str.startswith('BR') & (p != '')]
    base = nb[ped_c].str.strip().str.split('-').str[0]
    tasks = nb.assign(b=base)[lambda x: x['t'] != ''].groupby('b')['t'].agg(lambda x: sorted(set(x)))   # pedido -> todos os IDs de recebimento (mãe e filhos)
    ids = {t['id'] for t in trucks}
    for t in trucks:
        a = d[d['t'] == t['id']]; m = mae[mae['t'] == t['id']]
        rec = int(m[ped_c].str.strip().nunique())
        t['rec'] = rec; t['linhas'] = int(len(a))
        # detalhe dos pedidos mãe recebidos (para consulta no painel): [pedido, data/hora, digitalizador, base destino, base remetente]
        mm = m.sort_values(tm_c) if tm_c else m
        mm = mm.drop_duplicates(ped_c, keep='first').iloc[::-1]
        g = lambda k: mm[ex_c[k]].str.strip().tolist() if ex_c[k] else [''] * len(mm)
        t['peds'] = [list(x) for x in zip(mm[ped_c].str.strip(), mm[tm_c].str[:19] if tm_c else [''] * len(mm), g('digitalizador'), g('unidade de destino'), g('base remetente'))]
        for x in t['peds']: x.append([i for i in tasks.get(x[0], []) if i != t['id']])
        t['dup'] = sum(1 for x in t['peds'] if x[5])
        if tm_c and len(a): f = lambda x: x[8:10] + '/' + x[5:7] + ' ' + x[11:16]; t['ini'] = f(a[tm_c].min()); t['fim'] = f(a[tm_c].max())
        if len(a) == 0: t['status'] = 'Em trânsito' if 'chegou' not in t['sit'].lower() else 'Chegou · sem bipes'
        elif rec >= t['mae']: t['status'] = 'Concluída'
        else: t['status'] = 'Em andamento'
    return trucks

if __name__ == '__main__':
    import sys, json
    for t in build(sys.argv[1], sys.argv[2]): print(json.dumps(t, ensure_ascii=False))
