"""Gera index.html (dados embutidos) a partir do relatório 'inserido em lote' do JMS.

uso: python3 build.py <inserido_em_lote.xlsx> <referencias.xlsx> <saida index.html> "<rótulo, ex.: JMS · PA ANA · 02/12/2026>" "<atualizado, ex.: 02/12/2026 às 12h40>" [metas.csv]

referencias.xlsx: abas 'base' (Nome do destino do lote | Código de dois segmentos) e 'Distribuição de bases'.
metas.csv (opcional): colunas 'codigo;meta' (meta por base, pelo Código de dois segmentos).
"""
import sys, json, gzip, base64, csv
from pathlib import Path
import pandas as pd

lote, ref, out, label, upd = sys.argv[1:6]
metas = sys.argv[6] if len(sys.argv) > 6 else None

COLS = ['Número de pedido JMS', 'Número do lote', 'Tempo de digitalização', 'Digitalizador', 'Base Destino', 'Nome do cliente', 'Peso Faturado']
d = pd.read_excel(lote, dtype=str)
# o JMS repete "Nome do cliente"/"Nome do Cliente": junta os dois
low = {c.lower(): c for c in d.columns[::-1]}
cli = d.filter(regex='(?i)^nome do cliente$').bfill(axis=1).iloc[:, 0] if d.filter(regex='(?i)^nome do cliente$').shape[1] else ''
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
payload = json.dumps({'label': label, 'updated': upd, 'sheets': sheets}, ensure_ascii=False, separators=(',', ':'), default=str)
b64 = base64.b64encode(gzip.compress(payload.encode('utf-8'), 9)).decode()
tpl = (Path(__file__).parent / 'template.html').read_text(encoding='utf-8')
Path(out).write_text(tpl.replace('__EMBED__', b64), encoding='utf-8')
print('ok', len(rows) - 1, 'linhas ->', out, round(len(b64) / 1024), 'KB de dados')
