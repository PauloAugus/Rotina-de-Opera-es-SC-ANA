"""Meta do dia = soma dos Pedidos mãe das viagens da aba Troncal da planilha "Rotas transporte ... dd-mm-aa.xlsx".
uso: python3 meta_dia.py <pasta_ou_arquivo> [dd-mm-aa]   (sem data: pega o arquivo mais recente pelo nome)
imprime: <meta>|<rótulo>"""
import sys, re, glob, os
import openpyxl
p = sys.argv[1]
fs = [p] if p.lower().endswith('.xlsx') else glob.glob(os.path.join(p, '**', '*.xlsx'), recursive=True)
def dt(f):
    m = re.search(r'(\d{2})-(\d{2})-(\d{2})', os.path.basename(f))
    return (m.group(3), m.group(2), m.group(1)) if m else ('', '', '')
if len(sys.argv) > 2:
    fs = [f for f in fs if sys.argv[2] in os.path.basename(f)]
f = sorted(fs, key=dt)[-1]
ws = [w for w in openpyxl.load_workbook(f, data_only=True) if 'tronc' in w.title.lower()][0]
tot = 0
for r in ws.iter_rows(min_row=6, values_only=True):
    if r[0] and str(r[0]).startswith('Total'):
        break
    if r[0] and isinstance(r[8], (int, float)):
        tot += r[8]
d, m, a = dt(f)[2], dt(f)[1], dt(f)[0]
print(f"{int(tot)}|Troncal do dia {d}/{m} (Rotas transporte)")
