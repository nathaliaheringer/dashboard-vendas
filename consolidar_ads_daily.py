#!/usr/bin/env python3
"""
Consolida os anúncios do Meta (buscados pelo MCP ads_get_ad_entities nesta sessão)
no dashboard-vendas/ads_daily.csv, com MERGE (preserva o histórico).

Mapa de campanhas AUTOMÁTICO (16/dez/2026): não existe mais lista fixa de
campaign_ids. O script lê, no transcript da sessão, a última chamada
level=campaign (ads_get_ad_entities com fields id,name,amount_spent e filtro
amount_spent > 0 no período) e usa os nomes que vierem dela. Toda campanha com
gasto no período precisa ter tido os anúncios buscados (level=ad); se faltar
alguma, ou se a soma dos anúncios não bater com o gasto da campanha, o script
ABORTA sem gravar nada e diz qual campanha falta.

Uso (na rotina diária, depois dos fetches):
    python3 consolidar_ads_daily.py --since 2026-12-01 --until 2026-12-16
--since/--until = mesmo período das chamadas ao MCP (padrão: dia 01 do mês até hoje).
Só as linhas de ads_daily.csv dentro desse período são substituídas.

O gerador (gerar_dados_nh.py) cadastra sozinho as campanhas novas que encontrar
no ads_daily.csv e nas abas DADOS — ver o bloco AUTO-CADASTRO.
"""
import json, re, csv, glob, os, shutil, sys, argparse
from collections import defaultdict
from datetime import datetime

PROJ = '/Users/guilhermebasso/Documents/Claude/Projects/NH'
OUT = f'{PROJ}/dashboard-vendas/ads_daily.csv'
SESS_DIR = '/Users/guilhermebasso/.claude/projects/-Users-guilhermebasso-Documents-Claude-Projects-NH'

ap = argparse.ArgumentParser()
_t = datetime.now()
ap.add_argument('--since', default=_t.strftime('%Y-%m-01'))
ap.add_argument('--until', default=_t.strftime('%Y-%m-%d'))
ap.add_argument('--transcript', default=None, help='jsonl da sessão (padrão: o mais recente)')
ap.add_argument('--dry-run', action='store_true')
a = ap.parse_args()

T = a.transcript or max(glob.glob(f'{SESS_DIR}/*.jsonl'), key=os.path.getmtime)

def money(v):
    if isinstance(v, dict): v = v.get('value', '0')
    if v in (None, '', 'Not available'): return 0.0
    s = str(v)
    if ',' in s and '.' in s: s = s.replace('.', '').replace(',', '.')
    elif ',' in s: s = s.replace(',', '.')
    try: return float(re.sub(r'[^\d.\-]', '', s) or 0)
    except: return 0.0
def num(v):
    try: return int(re.sub(r'[^\d]', '', str(v)) or 0)
    except: return 0
def iso(d):
    d = str(d or '')
    if re.match(r'\d{4}-\d{2}-\d{2}$', d): return d
    M = {'janeiro':1,'fevereiro':2,'março':3,'abril':4,'maio':5,'junho':6,'julho':7,
         'agosto':8,'setembro':9,'outubro':10,'novembro':11,'dezembro':12}
    m = re.match(r'(\d+)\s+de\s+(\w+)\s+de\s+(\d{4})', d, re.I)
    return f"{m.group(3)}-{M.get(m.group(2).lower(),0):02d}-{int(m.group(1)):02d}" if m else ''

# 1) Lê todos os resultados de ads_get_ad_entities do transcript
ads = {}            # (date, ad_id) -> ad   (último vence; transcript repete resultados)
catalog = None      # última resposta level=campaign: {id: (name, spend)}
for line in open(T, encoding='utf-8'):
    try: m = json.loads(line)
    except: continue
    cont = m.get('message', {}).get('content', [])
    if not isinstance(cont, list): continue
    for b in cont:
        if not isinstance(b, dict) or b.get('type') != 'tool_result': continue
        c = b.get('content')
        texts = [c] if isinstance(c, str) else [x.get('text', '') for x in (c or []) if isinstance(x, dict)]
        for t in texts:
            try: d = json.loads(t)
            except: continue
            if not isinstance(d, dict) or 'ad_entities' not in d: continue
            try: ents = json.loads(d['ad_entities']) if isinstance(d['ad_entities'], str) else d['ad_entities']
            except: continue
            if ents and all('campaign_id' not in e and 'date_start' not in e for e in ents):
                catalog = {e['id']: (e.get('name', ''), money(e.get('amount_spent'))) for e in ents}
                continue
            for e in ents:
                ds = iso(e.get('date_start'))
                if e.get('campaign_id') and ds and a.since <= ds <= a.until:
                    ads[(ds, e['id'])] = e

if not catalog:
    sys.exit('❌ Nenhuma chamada level=campaign encontrada no transcript. Faça primeiro:\n'
             '   ads_get_ad_entities level=campaign fields=[id,name,amount_spent] '
             'filtering=[amount_spent GREATER_THAN 0] time_range=período')

CAMP_MAP = {cid: nm for cid, (nm, sp) in catalog.items()}
print(f'[catálogo] {len(CAMP_MAP)} campanha(s) com gasto em {a.since}..{a.until} (da chamada level=campaign)')

# 2) Confere: toda campanha com gasto tem anúncios e a soma bate
by_camp = defaultdict(float)
for e in ads.values():
    if e['campaign_id'] in CAMP_MAP: by_camp[e['campaign_id']] += money(e.get('amount_spent'))
erros = []
for cid, (nm, sp) in catalog.items():
    got = by_camp.get(cid, 0.0)
    # O Meta é ao vivo: entre a chamada level=campaign e as level=ad o gasto de HOJE
    # continua subindo. Até 2% (mín. R$1) de diferença é drift do dia, não erro.
    diff = abs(got - sp)
    ok = got > 0 and diff <= max(1.0, sp * 0.02)
    tag = '✓' if diff <= 0.05 else ('≈' if ok else '✗')
    print(f"  {tag} {nm[:70]:70}  campanha R${sp:9.2f}  anúncios R${got:9.2f}"
          + ('  (drift do dia corrente)' if tag == '≈' else ''))
    if not ok:
        erros.append(f'{cid} {nm}: ' + ('sem anúncios buscados (falta a chamada level=ad)' if got == 0
                                         else f'soma dos anúncios {got:.2f} != {sp:.2f}'))
if erros:
    print('\n❌ ABORTADO — nada foi gravado:'); [print('   -', x) for x in erros]
    sys.exit(2)

# 3) Monta as linhas novas
new = []
for e in ads.values():
    cid = e['campaign_id']
    if cid not in CAMP_MAP: continue
    sp = money(e.get('amount_spent')); imp = num(e.get('impressions')); cl = num(e.get('clicks')); rc = num(e.get('reach'))
    if sp == 0 and imp == 0: continue
    new.append({'Day': iso(e['date_start']), 'Campaign name': CAMP_MAP[cid], 'Ad name': e.get('name', ''),
        'Amount Spent': round(sp, 2), 'Impressions': imp, 'Reach': rc,
        'Frequency': round(imp / rc, 2) if rc else 0,
        'CPM (Cost per 1,000 Impressions)': round(sp / imp * 1000, 2) if imp else 0,
        'Link Clicks': cl, 'CPC (Cost per Link Click)': round(sp / cl, 2) if cl else 0,
        'CTR (Link Click-Through Rate)': round(cl / imp * 100, 2) if imp else 0})

# 4) MERGE: troca só o período, mantém o resto
old = list(csv.DictReader(open(OUT, encoding='utf-8')))
fields = list(old[0].keys())
keep = [r for r in old if not (a.since <= r['Day'] <= a.until)]
novas_camps = sorted({r['Campaign name'] for r in new} - {r['Campaign name'] for r in old})
print(f'\nperíodo {a.since}..{a.until}: {len(old) - len(keep)} → {len(new)} linhas | fora do período: {len(keep)} intactas')
if novas_camps:
    print(f'[novas no ads_daily.csv] {len(novas_camps)}:'); [print('   +', c) for c in novas_camps]
if a.dry_run: sys.exit(0)
shutil.copy(OUT, OUT + '.bak.' + _t.strftime('%Y%m%d-%H%M'))
rows = sorted(keep + new, key=lambda x: (x['Day'], x['Campaign name'], x['Ad name']))
with open(OUT, 'w', encoding='utf-8', newline='') as f:
    w = csv.DictWriter(f, fieldnames=fields); w.writeheader(); w.writerows(rows)
print(f'✅ ads_daily.csv gravado: {len(rows)} linhas (backup .bak.{_t:%Y%m%d-%H%M})')
