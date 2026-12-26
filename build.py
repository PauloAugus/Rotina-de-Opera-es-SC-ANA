"""Gera index.html (dados embutidos) a partir do relatório 'inserido em lote' do JMS.

uso: python3 build.py <inserido_em_lote.xlsx> <referencias.xlsx> <saida index.html> "<rótulo, ex.: JMS · PA ANA · 02/12/2026>" "<atualizado, ex.: 02/12/2026 às 12h40>" [metas.csv]

referencias.xlsx: abas 'base' (Nome do destino do lote | Código de dois segmentos) e 'Distribuição de bases'.
--rotas=<Rotas transporte.xlsx> --chegadas=<Chegadas ao centro.xlsx> --chegadas-em="texto" (opcional): painel Carretas da Troncal.
--viagens=<json id->{chk,deslacre}> (opcional): status das carretas pela Consulta de Viagens (deslacre -> processamento/concluída; sem deslacre com check-in -> aguardando deslacre; sem ambos -> em trânsito).
--plano=<planilhas Rotas transporte de dezembro, separadas por vírgula> (opcional) e --jms-viagens=<txt ID status chegada deslacre> para o módulo Planejamento.
--rotas-ant=<Rotas transporte do dia anterior> (opcional): inclui na lista as carretas pendentes ou não concluídas do dia anterior (marcadas, fora da meta).
--excluir-ids=ID1,ID2 (opcional): tira da lista de carretas e da meta os IDs já processados em outro dia.
--lote-amplo=<lote 06-07.xlsx> --carregamento=<Digitalização de carregamento.xlsx> (opcional): módulo Fluxo (chegada → lote → carregamento).
--dia=AAAA-MM-DD (opcional): restringe o painel ao dia.
--meta-dia=N --meta-rotulo="texto" (opcional): meta total do dia (Troncal do Planejamento).
metas.csv (opcional): colunas 'codigo;meta' (meta por base, pelo Código de dois segmentos).
"""
import sys, json, gzip, base64, csv
from pathlib import Path
import pandas as pd

opts = {a.split('=', 1)[0]: a.split('=', 1)[1] for a in sys.argv[1:] if a.startswith('--') and '=' in a}
pos = [a for a in sys.argv[1:] if not (a.startswith('--') and '=' in a)]
lote, ref, out, label, upd = pos[:5]
metas = pos[5] if len(pos) > 5 else None
meta_dia = float(opts.get('--meta-dia', 0))
meta_rot = opts.get('--meta-rotulo', '')

COLS = ['Número de pedido JMS', 'Número do lote', 'Tempo de digitalização', 'Digitalizador', 'Base Destino', 'Nome do cliente', 'Peso Faturado']
ALIAS = {'Unidade de destino': 'Base Destino'}
want = {c.lower() for c in COLS} | {'nome do cliente', 'unidade de destino'}
d = pd.read_excel(lote, dtype=str, usecols=lambda c: str(c).strip().lower() in want)
d = d.rename(columns=ALIAS)
if opts.get('--dia') and not opts.get('--janela-multidia'):   # só o dia do relatório (exports de janela ampla); ex.: --dia=2026-12-07
    d = d[d['Tempo de digitalização'].fillna('').str[:10] == opts['--dia']]
# exporta do JMS traz também lotes (BR...) e pedidos filhos (com "-"): fica só pedido mãe (as repetições são mantidas, como na planilha-modelo)
ped = d['Número de pedido JMS'].fillna('').str.strip()
d = d[~ped.str.contains('-') & ~ped.str.upper().str.startswith('BR') & (ped != '')]
cli = d.filter(regex='(?i)^nome do cliente$').bfill(axis=1).iloc[:, 0]
d = d.loc[:, ~(d.columns.str.lower() == 'nome do cliente')]
d['Nome do cliente'] = cli
d = d[[c for c in COLS]].fillna('')
d['Peso Faturado'] = pd.to_numeric(d['Peso Faturado'], errors='coerce').fillna(0)
head = ['Número de pedido JMS', 'Número do lote', 'Tempo de digitalização', 'Digitalizador', 'Base Destino', 'Nome do cliente', 'Peso Faturado']
rows = [head]
codes = {}
if metas:
    for r in csv.DictReader(open(metas, encoding='utf-8-sig'), delimiter=';'):
        codes[int(r['codigo'])] = float(r['meta'].replace(',', '.'))
if codes:
    head.append('meta')
    b = pd.read_excel(ref, sheet_name='base', dtype=str)
    key = lambda s: ''.join(str(s).split()).upper()
    bm = {key(n): int(c) for n, c in zip(b.iloc[:, 0], b.iloc[:, 1])}
    d['meta'] = d['Base Destino'].map(lambda s: codes.get(bm.get(key(s)), 0))
rows += d.values.tolist()

sheets = {'inserido em lote': rows}
x = pd.ExcelFile(ref)
for sh in x.sheet_names:
    if sh.strip().lower() == 'base' or 'distribui' in sh.lower():
        df = x.parse(sh, header=None, dtype=object).where(lambda t: t.notna(), None)
        sheets[sh] = df.values.tolist()
trucks = []
if opts.get('--rotas') and opts.get('--chegadas'):
    sys.path.insert(0, str(Path(__file__).parent))
    import carretas
    def _proc(trucks):
        if opts.get('--lote-amplo') and opts.get('--carregamento'):
            carretas.fluxo(trucks, opts['--lote-amplo'], opts['--carregamento'])
        if opts.get('--viagens'):
            import json as _j
            V = _j.load(open(opts['--viagens'], encoding='utf-8'))
            for t in trucks:
                v = V.get(t['id'])
                if not v: continue
                _f = lambda h: (h[8:10] + '/' + h[5:7] + ' ' + h[11:16]) if len(h) >= 16 else ''; t['chk'] = _f(v.get('chegada') or v.get('chk') or ''); t['desl'] = _f(v.get('deslacre') or '')
                if t['desl']: t['status'] = 'Concluída' if t['rec'] >= t['mae'] else 'Em processamento'
                elif v.get('chegada') or v.get('chk'): t['status'] = 'Aguardando deslacre'
                else: t['status'] = 'Em trânsito'
        return trucks
    trucks = _proc(carretas.build(opts['--rotas'], opts['--chegadas']))
    if opts.get('--rotas-ant'):   # pendentes / não concluídas do dia anterior entram na lista (fora da meta do dia)
        _ids = {t['id'] for t in trucks}
        for _fp in [x.strip() for x in opts['--rotas-ant'].split(',') if x.strip()]:
            for t in _proc(carretas.build(_fp, opts['--chegadas'])):
                if t['id'] not in _ids and t['status'] != 'Concluída':
                    t['ant'] = True; trucks.append(t); _ids.add(t['id'])
    if opts.get('--plano') and opts.get('--jms-viagens') and opts.get('--dia'):   # viagens atrasadas "Em trânsito" (previsão vencida, ainda sem chegada) de dias anteriores entram na lista (fora da meta)
        import re as _rl
        _st = {}
        for _ln in open(opts['--jms-viagens'], encoding='utf-8'):
            _m = _rl.match(r'(\S+) (Em Trânsito|\S+)(.*)$', _ln.strip())
            if _m: _st[_m[1]] = (_m[2], _m[3].split()[0] if _m[3].split() else '-')
        _ag = opts.get('--agora') or ''
        _key = lambda h: (h[3:5], h[0:2], h[6:11]) if len(h) >= 11 else None
        _ids = {t['id'] for t in trucks}; _late = []
        for _fp in [x.strip() for x in opts['--plano'].split(',') if x.strip()]:
            _mm = _rl.search(r'(\d\d)-(\d\d)-(\d\d)\.xlsx$', _fp)
            if not _mm or ('20' + _mm[3] + '-' + _mm[2] + '-' + _mm[1]) >= opts['--dia']: continue
            for t in carretas.build(_fp, opts['--chegadas']):
                _s = _st.get(t['id'])
                if t['id'] in _ids or not _s or _s[0] != 'Em Trânsito' or _s[1] != '-': continue
                if _ag and _key(t['prev']) and _key(_ag) and _key(t['prev']) >= _key(_ag): continue
                t['ant'] = True; t['atrasada'] = True; _late.append(t); _ids.add(t['id'])
        if _late:
            for t in _proc(_late): t['status'] = 'Em trânsito'
            trucks.extend(_late)
    ex = {x.strip() for x in opts.get('--excluir-ids', '').split(',') if x.strip()}
    if ex:
        meta_dia -= sum(t['mae'] for t in trucks if t['id'] in ex)   # carretas já processadas em outro dia saem da meta
        trucks = [t for t in trucks if t['id'] not in ex]
    print('carretas:', [(t['id'], t['status'], t['rec'], t['mae']) for t in trucks])
viag = None
if trucks and getattr(carretas, 'MAP', None):
    tl = sorted({v for v in carretas.MAP.values() if v})
    ix = {t: i for i, t in enumerate(tl)}
    viag = {'t': tl, 'v': [ix.get(carretas.MAP.get(str(p).strip(), ''), -1) for p in d['Número de pedido JMS']]}   # alinhado às linhas de 'inserido em lote'
lotp = None
if opts.get('--criacao'):
    cr = pd.read_excel(opts['--criacao'], dtype=str)
    cr = cr.drop_duplicates('Número da saca').set_index('Número da saca')
    pe = d['Número de pedido JMS'].astype(str)
    m = d[~pe.str.contains('-') & ~pe.str.startswith('BR')]          # só pedidos mãe (sem filhos '-' e sem lotes 'BR')
    g = m.groupby('Número do lote').agg(n=('Número de pedido JMS', 'size'), ini=('Tempo de digitalização', 'min'), fim=('Tempo de digitalização', 'max')).reset_index()
    ok = g['Número do lote'].isin(cr.index)
    rowsl = []
    for _, r in g[ok].iterrows():
        c = cr.loc[r['Número do lote']]
        rowsl.append([r['Número do lote'], str(c['Nome do destino do lote']), str(c['Código de dois segmentos']), int(r['n']), str(r['ini'])[11:16], str(r['fim'])[11:16], (lambda h: h[8:10] + '/' + h[5:7] + ' ' + h[11:16])(str(c['Horário de criação'])), str(c['Criado por'])])
    lotp = {'rows': rowsl, 'semReg': int((~ok).sum()), 'semRegN': int(g[~ok]['n'].sum()), 'totLotes': int(len(g)), 'rot': opts.get('--criacao-rotulo', '')}
plan = []
if opts.get('--plano'):
    import re as _re, sys as _sy
    _sy.path.insert(0, str(Path(__file__).parent))
    import carretas as _c
    for fp in [x.strip() for x in opts['--plano'].split(',') if x.strip()]:
        m = _re.search(r'(\d\d)-(\d\d)-\d\d\.xlsx$', fp)
        plan.append({'d': (m[1] + '/' + m[2]) if m else '', 'rows': _c.read_plan(fp)})
if plan and opts.get('--jms-viagens'):
    _f = lambda h: (h[3:5] + '/' + h[0:2] + ' ' + h[6:11]) if len(h) >= 11 else ''
    _v = {}
    import re as _re2
    for _ln in open(opts['--jms-viagens'], encoding='utf-8'):
        _m = _re2.match(r'(\S+) (Em Trânsito|\S+)(.*)$', _ln.strip())
        if _m:
            _t = _re2.findall(r'\d\d-\d\d \d\d:\d\d|-(?= |$)', _m[3])
            _v[_m[1]] = (_m[2], _f(_t[0]) if len(_t) > 0 and _t[0] != '-' else '', _f(_t[1]) if len(_t) > 1 and _t[1] != '-' else '')
    for _d in plan:
        for _r in _d['rows']:
            if _r['id'] in _v:
                _st, _chk, _dsl = _v[_r['id']]
                _r['sit'] = _st; _r['desl'] = _dsl
                _r['chk'] = _chk or (_dsl if _st == 'Concluído' else '')
                if not _chk and _dsl and _st == 'Concluído': _r['proc'] = 1   # só deslacre no sistema: mostra Processado
saidas = {}
if opts.get('--saidas'):
    import json as _s
    for k, lst in _s.load(open(opts['--saidas'], encoding='utf-8')).items():
        saidas[k] = [[i, h[8:10] + '/' + h[5:7] + ' ' + h[11:16]] for i, h in lst]
payload = json.dumps({'plan': plan, 'lotp': lotp, 'saidas': saidas, 'saidasRot': opts.get('--saidas-rotulo', ''), 'viag': viag, 'trucks': trucks, 'trucksAt': opts.get('--chegadas-em', ''), 'agora': opts.get('--agora') or __import__('datetime').datetime.now(__import__('zoneinfo').ZoneInfo('America/Sao_Paulo')).strftime('%d/%m %H:%M'), 'label': label, 'updated': upd, 'metaDia': meta_dia, 'metaRot': meta_rot, 'sheets': sheets}, ensure_ascii=False, separators=(',', ':'), default=str)
b64 = base64.b64encode(gzip.compress(payload.encode('utf-8'), 9)).decode()
tpl = (Path(__file__).parent / 'template.html').read_text(encoding='utf-8')
Path(out).write_text(tpl.replace('__EMBED__', b64), encoding='utf-8')
print('ok', len(rows) - 1, 'linhas ->', out, round(len(b64) / 1024), 'KB de dados')
