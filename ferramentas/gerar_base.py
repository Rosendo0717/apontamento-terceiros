"""Gera o base.json do Entressafra a partir da planilha de programação (.xlsx ou .xlsb).
Uso: python3 ferramentas/gerar_base.py planilha.xlsb base.json
Colunas reconhecidas (aba Tabela_Tarefas1 ou a primeira): MODALIDADE, Nomes_dos_recursos, ÁREA, SUB-ÁREA (ou SUB_ÁREA),
DESCRIÇÃO_SERVIÇO, LOCAL_INSTALAÇÃO, Descrição_local_de_instalação, Trabalho (opcional) e a ordem: OM (ou qualquer coluna com "ORDEM")."""
import re, json, sys, unicodedata
src, out = sys.argv[1], sys.argv[2]

def ler(path):
    if path.lower().endswith('.xlsb'):
        from pyxlsb import open_workbook
        with open_workbook(path) as wb:
            nome = 'Tabela_Tarefas1' if 'Tabela_Tarefas1' in wb.sheets else wb.sheets[0]
            with wb.get_sheet(nome) as ws:
                return [[c.v for c in r] for r in ws.rows()]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb['Tabela_Tarefas1'] if 'Tabela_Tarefas1' in wb.sheetnames else wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]

rows = ler(src)
norm = lambda h: unicodedata.normalize('NFKD', str(h or '')).encode('ascii', 'ignore').decode().upper().replace('-', '_').replace(' ', '_').strip()
H = [norm(h) for h in rows[0]]
col = lambda *ns: next((i for n in ns for i, h in enumerate(H) if h == n), None)
I = dict(mod=col('MODALIDADE'), rec=col('NOMES_DOS_RECURSOS'), area=col('AREA'), sub=col('SUB_AREA'), desc=col('DESCRICAO_SERVICO'),
         loc=col('LOCAL_INSTALACAO'), dloc=col('DESCRICAO_LOCAL_DE_INSTALACAO'), trab=col('TRABALHO'),
         om=col('OM') if col('OM') is not None else next((i for i, h in enumerate(H) if 'ORDEM' in h), None))
faltam = [k for k in ('mod', 'rec', 'area', 'sub', 'desc') if I[k] is None]
if faltam: sys.exit('Colunas não encontradas: ' + ', '.join(faltam) + '\nCabeçalho: ' + ', '.join(H))

def hrs(s):
    m = re.match(r'\s*([\d.,]+)', str(s or '')); return float(m.group(1).replace(',', '.')) if m else 0
def txt(r, k):
    i = I[k]; v = r[i] if i is not None and i < len(r) else None
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return str(v).strip() if v not in (None, '') else ''

G = {}
for r in rows[1:]:
    rec, mod = txt(r, 'rec'), txt(r, 'mod')
    if not rec or rec.lower().startswith('cancelad') or mod.startswith('0.'): continue
    ordem = re.sub(r'\D', '', txt(r, 'om'))
    if not re.fullmatch(r'\d{8}', ordem): ordem = ''
    for part in rec.split(';'):
        m = re.match(r'(.+?)\[(\d+)\]$', part.strip()); nome, q = (m.group(1).strip(), int(m.group(2))) if m else (part.strip(), 1)
        md = mod or re.split(r'\[', nome)[0]
        k = (md, nome, txt(r, 'area') or '(sem área)', txt(r, 'sub') or '(sem sub-área)', txt(r, 'desc'), txt(r, 'loc'), ordem)
        g = G.setdefault(k, {'q': q, 'n': 0, 'h': 0, 'dl': txt(r, 'dloc')}); g['q'] = max(g['q'], q); g['n'] += 1
        g['h'] += hrs(r[I['trab']]) if I['trab'] is not None else 0
D = {}; L = lambda s: D.setdefault(s, len(D))
lin = [[L(k[0]), L(k[1]), L(k[2]), L(k[3]), k[4], k[5], k[6], g['q'], g['n'], round(g['h'], 2), g['dl']] for k, g in sorted(G.items())]
json.dump({'v': 1, 'd': list(D), 's': lin}, open(out, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
print('serviços', len(lin), '| com ordem', sum(1 for x in lin if x[6]), '| ordens distintas', len({x[6] for x in lin if x[6]}))
