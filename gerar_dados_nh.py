#!/usr/bin/env python3
"""
Gerador de dados.json para dashboard NH
Versão final baseada em v8 (sessão 27aa9ba3)

PERÍODO: DETECTADO AUTOMATICAMENTE — sempre o mês corrente do sistema.
Quando vira o mês, o dashboard automaticamente passa a mostrar apenas
os dados do novo mês — sem precisar editar este arquivo.

Fontes (todas auto-detectadas em dashboard-vendas/):
  Hubla:   .xlsx que contém faturas pagas no mês corrente
  Leads:   export-leads-*.csv mais recente
  RE Ads:  *DADOS RE*.csv
  PSI Ads: *DADOS PSI08*.csv
  IFE Ads: *DADOS IFE*.csv (opcional — lançamento Imersão Funções Executivas)
  Hotmart: CSV com coluna 'Nome do Produtor'
  Ads:     CSV com coluna 'Ad name'
  INSTA:   hardcoded

Correção v8: PSI/RE inclui linhas onde produto aparece em OB; usa Valor total (tot).
"""
import json, openpyxl, csv, time, re, glob, os
import calendar
from datetime import datetime
from collections import defaultdict

BASE_DATA = '/Users/guilhermebasso/Documents/Claude/Projects/NH/dashboard-vendas'
BASE_OUT  = '/Users/guilhermebasso/Documents/Claude/Projects/NH'

# ── PERÍODO: detecta automaticamente o mês corrente ──────────────
# PERIOD_*: mês corrente — usado para totais, KPIs, semanas, products_paid
# HIST_*:   janela histórica ampla — usada para o daily[] (permite ver
#           meses anteriores via seletor de datas no dashboard)
_now = datetime.now()
PERIOD_YEAR   = _now.year
PERIOD_MONTH  = _now.month
PERIOD_START  = datetime(PERIOD_YEAR, PERIOD_MONTH, 1)
DAYS_MONTH    = calendar.monthrange(PERIOD_YEAR, PERIOD_MONTH)[1]
DAYS_ELAPSED  = min(_now.day, DAYS_MONTH)
PERIOD_END    = datetime(PERIOD_YEAR, PERIOD_MONTH, DAYS_ELAPSED, 23, 59, 59)

# Histórico: começo do ano até hoje (mantém maio, abril, etc. acessíveis via calendário)
HIST_START = datetime(PERIOD_YEAR, 1, 1)
HIST_END   = PERIOD_END

_MES_PT = ['janeiro','fevereiro','março','abril','maio','junho',
           'julho','agosto','setembro','outubro','novembro','dezembro']
_MES_ABBR = ['jan','fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez']
MES_ABBR = _MES_ABBR[PERIOD_MONTH-1]
PERIOD_LABEL = f"01 a {DAYS_ELAPSED} de {_MES_PT[PERIOD_MONTH-1]} de {PERIOD_YEAR}"

print(f"\n📅 Mês corrente (totais e KPIs): {PERIOD_LABEL}")
print(f"   {PERIOD_START.strftime('%Y-%m-%d')} → {PERIOD_END.strftime('%Y-%m-%d')} "
      f"({DAYS_ELAPSED}/{DAYS_MONTH} dias)")
print(f"📊 Histórico no daily[] (calendário): {HIST_START.strftime('%Y-%m-%d')} → {HIST_END.strftime('%Y-%m-%d')}\n")

# ── helpers ──────────────────────────────────────────────────────
def dedup(s):
    if not s or str(s).lower() in ('none','nan',''): return ''
    s = str(s).strip()
    for sp in range(max(1,len(s)//2-4), min(len(s), len(s)//2+5)):
        if sp < len(s) and s[sp]==' ':
            a,b=s[:sp],s[sp+1:]
            if a==b: return a
    return s

def classify_orig(src, med, cont=''):
    """Canal de venda a partir de UTM Origem (src) e UTM Mídia (med),
    ambos já normalizados (lower, sem espaço). Instagram é subdividido
    por mídia: bio / stories / direct (DM); sem mídia conhecida → orgânico.

    IMPORTANTE: só cai em 'sem origem' quando a UTM Origem está REALMENTE
    vazia. Qualquer outra origem real e não-mapeada (ex.: 'themembers',
    'google', 'youtube', 'tiktok', 'email'…) vira seu PRÓPRIO canal
    automaticamente — assim um canal novo aparece no gráfico sozinho, sem
    precisar editar este arquivo. Ver ORIG_NICE/orig_label p/ o rótulo."""
    if not src: return 'sem origem'                 # UTM Origem vazia de fato
    if 'facebook' in src or src=='facebookads': return 'facebook ads'
    if 'instagram' in src or 'bio' in src:
        if 'stories' in med: return 'instagram_stories'
        if 'direct' in med:  return 'instagram_direct'
        if 'bio' in med:     return 'instagram_bio'
        return 'instagram'
    # UTM Conteúdo distingue as AÇÕES dentro do mesmo canal (ex.: WhatsApp
    # grupos-alunas / grupos-imersoes / imersoes / alunas; Gaio reels-manifesto /
    # carrossel_artigo). Vira sub-canal "canal:conteudo", rotulado por orig_label
    # como "WhatsApp — Grupos Alunas". Pedido da usuária em 21/set/2026.
    cslug = re.sub(r'\s+', '-', str(cont or '').strip().lower())
    if cslug in ('none','null','{{ad.name}}'): cslug = ''
    if 'whatsapp' in src:
        # Recuperação de carrinho abandonado pelo WhatsApp (UTM Conteúdo
        # 'carrinho-abandonado', mídia whatsapp-individual) → fatia própria.
        if 'carrinho' in cslug: return 'whatsapp_carrinho'
        return 'whatsapp:'+cslug if cslug else 'whatsapp'
    return src+':'+cslug if cslug else src   # origem não-mapeada → canal próprio (dinâmico), por ação

def parse_dt(s):
    s=str(s).strip()
    for fmt in ('%d/%m/%Y %H:%M:%S','%d/%m/%Y %H:%M','%d/%m/%Y','%Y-%m-%d %H:%M:%S','%Y-%m-%d'):
        try: return datetime.strptime(s[:len(fmt)].strip(),fmt)
        except:
            try: return datetime.strptime(s[:10].strip(),fmt)
            except: pass
    return None

def parse_day_col(s):
    """Parse 'Day' column do Meta Ads CSV. Aceita 'YYYY-MM-DD', 'DD/MM' ou 'DD/MM/YYYY'."""
    s=str(s).strip()
    if '-' in s and len(s) >= 10:   # YYYY-MM-DD
        return parse_dt(s)
    if '/' in s:
        parts=s.split('/')
        if len(parts)==2:
            try: return datetime(PERIOD_YEAR,int(parts[1]),int(parts[0]))
            except: pass
        return parse_dt(s)
    return None

def n(s):
    if s is None: return 0.0
    s=str(s).strip().strip('"')
    if not s or s in ('-','None',''): return 0.0
    if ',' in s and '.' in s: s=s.replace('.','').replace(',','.')
    elif ',' in s: s=s.replace(',','.')
    try: return float(s)
    except: return 0.0

def r2(v): return round(float(v or 0),2)
def r0(v): return int(round(float(v or 0)))
def sdiv(a,b,d=0): return r2(a/b) if b else d

REGION_MAP = {
    'AC':'Norte','AM':'Norte','AP':'Norte','PA':'Norte','RO':'Norte','RR':'Norte','TO':'Norte',
    'AL':'Nordeste','BA':'Nordeste','CE':'Nordeste','MA':'Nordeste','PB':'Nordeste',
    'PE':'Nordeste','PI':'Nordeste','RN':'Nordeste','SE':'Nordeste',
    'ES':'Sudeste','MG':'Sudeste','RJ':'Sudeste','SP':'Sudeste',
    'PR':'Sul','RS':'Sul','SC':'Sul',
    'DF':'Centro-Oeste','GO':'Centro-Oeste','MS':'Centro-Oeste','MT':'Centro-Oeste',
}

def is_re_prod(p):  return 'Regulando' in str(p)
def is_psi_prod(p): return ('Psi' in str(p) or 'PSI' in str(p)) and 'Regulando' not in str(p)
# Funil IFE: principal = "Imersão de Funções Executivas na Clínica Infantil". O
# padrão é estrito de propósito — "Gravação Imersão Funções Executivas..." (sem
# o "de") é order bump do funil, não principal. Workshop de Funções Executivas
# (WFE) é outra oferta e fica fora.
def is_ife_prod(p): return 'Imersão de Funções Executivas' in str(p)
def is_ife_row(prod, ob):
    """Fatura pertence ao funil IFE: Imersão como principal ou OB, ou a Gravação
    da Imersão vendida sozinha."""
    return is_ife_prod(prod) or is_ife_prod(ob) or 'Gravação Imersão Funções Executivas' in str(prod)

# ── STEP 1: Hubla XLSX — processa TODOS os XLSXs do diretório ──
# Por quê: o daily[] do dashboard precisa de dias de meses anteriores também
# (acessíveis via seletor de calendário). Cada XLSX cobre um mês diferente.
_hubla_files = sorted(glob.glob(f'{BASE_DATA}/*.xlsx'),
                       key=lambda p: os.path.getmtime(p))
if not _hubla_files:
    raise SystemExit(f"❌ Nenhum .xlsx encontrado em {BASE_DATA}")

# Combinar todas as linhas de TODOS os XLSXs Hubla numa lista única
all_rows = []
header_ref = None
for _f in _hubla_files:
    try:
        _wb = openpyxl.load_workbook(_f, read_only=True)
        _ws = _wb.active
        _hdr = [str(c.value) for c in _ws[1]]
        if 'Data de pagamento' not in _hdr or 'Status da fatura' not in _hdr:
            _wb.close(); continue
        if header_ref is None:
            header_ref = _hdr
        # Reordena cada row para usar o header_ref
        if _hdr == header_ref:
            for _r in _ws.iter_rows(min_row=2, values_only=True):
                all_rows.append(_r)
        else:
            # Mapeia índices entre headers (caso diferentes)
            _idx_map = [_hdr.index(c) if c in _hdr else -1 for c in header_ref]
            for _r in _ws.iter_rows(min_row=2, values_only=True):
                all_rows.append(tuple(_r[i] if i >= 0 else None for i in _idx_map))
        _wb.close()
        print(f"[Hubla] {os.path.basename(_f)} carregado")
    except Exception as _e:
        print(f"[Hubla] {os.path.basename(_f)} pulado: {_e}")

# Dedup por "ID da fatura": dois exports podem cobrir o MESMO mês com janelas
# diferentes (ex.: 01–03/ago e 01–04/ago). Sem dedup a mesma fatura entra duas
# vezes em faturamento, contagem de faturas, itens, donut e daily[]. Os arquivos
# vêm ordenados por mtime crescente, então a ÚLTIMA ocorrência (export mais
# recente) prevalece — é a que tem status/valores mais atualizados.
_id_ix = header_ref.index('ID da fatura') if header_ref and 'ID da fatura' in header_ref else -1
if _id_ix >= 0:
    _dedup = {}
    _n_dup = 0
    for _i, _r in enumerate(all_rows):
        _k = _r[_id_ix]
        if _k in (None, ''):
            _dedup[f'__sem_id_{_i}__'] = _r   # sem ID: mantém todas
            continue
        if _k in _dedup:
            _n_dup += 1
        _dedup[_k] = _r
    if _n_dup:
        print(f"[Hubla] {_n_dup} fatura(s) repetida(s) entre exports — mantida a versão mais recente "
              f"({len(all_rows)} linhas → {len(_dedup)} faturas únicas)")
    all_rows = list(_dedup.values())
else:
    print("[Hubla] ⚠️  Coluna 'ID da fatura' ausente — dedup entre exports NÃO aplicado")

# Cria um objeto "ws" virtual com todas as linhas
class _VirtualWS:
    def __init__(self, rows, header):
        self._rows = rows
        self._header = header
    def iter_rows(self, min_row=2, values_only=True):
        return iter(self._rows)
    def __getitem__(self, key):
        if key == 1:
            return [type('C',(),{'value':h})() for h in self._header]
ws = _VirtualWS(all_rows, header_ref)
H = header_ref
def ci(nm):
    try: return H.index(nm)
    except: return -1

# Alias de UTM Campanha: campanhas renomeadas no Meta cujo UTM antigo ainda
# aparece em faturas da Hubla. Mapeia o nome antigo → nome canônico atual p/
# que vendas+anúncios atribuam à campanha certa. (Estáticos]-CBO foi renomeada
# p/ [Melhores Criativos]-CBO; sem isso suas vendas ficavam órfãs.)
CAMP_ALIAS = {
    '[RE] [Compra] [Frio] [Melhores Criativos] [Estáticos] - CBO': '[RE] [Compra] [Frio] [Melhores Criativos] - CBO',
}

# ── FONTE ÚNICA das campanhas ────────────────────────────────────
# Antes esta lista vivia duplicada em 3 lugares (CAMP_META no STEP 10,
# CAMP_UTM_MAP no STEP 7 e RE_FREQ/PSI_FREQ no STEP 5). Uma campanha nova
# precisava ser adicionada nos 3 — e quando faltava em algum, ela sumia da aba
# Campanhas mesmo tendo spend e vendas. Agora só existe AQUI; os outros três
# são derivados abaixo. Para cadastrar uma campanha nova, adicione uma linha
# neste dict (e o campaign_id no CAMP_MAP do consolidador do ads_daily.csv).
# 'freq' = frequência estimada, usada só quando não há reach real do Meta MCP.
CAMP_META = {
    "[PSI08] [Compra] [Frio] - ABO":                                {"prod":"PSI","aud":"Frio","creat":"Misto","obj":"sales","status":"PAUSED","freq":1.48},
    "[PSI08] [Compra] [Quente] [Teste Criativos] [Estáticos] - ABO":{"prod":"PSI","aud":"Quente","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.65},
    "[PSI08] [Initiate Checkout] [Frio] [ADV+] - ABO":              {"prod":"PSI","aud":"Frio","creat":"ADV+","obj":"sales","status":"PAUSED","freq":1.19},
    "[RE] [Compra] [Quente] [Validação] [Estáticos] - ABO":         {"prod":"RE","aud":"Quente","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.33},
    "[RE] [Compra] [Quente] [Validação] [Vídeos] - ABO":            {"prod":"RE","aud":"Quente","creat":"Vídeos","obj":"sales","status":"ACTIVE","freq":1.25},
    "[RE] [Compra] [Frio] [Validação] [Vídeos] - ABO":              {"prod":"RE","aud":"Frio","creat":"Vídeos","obj":"sales","status":"ACTIVE","freq":1.35},
    "[RE] [Compra] [Frio] [Validação] [Estáticos] - ABO":           {"prod":"RE","aud":"Frio","creat":"Estáticos","obj":"sales","status":"ACTIVE","freq":1.85},
    "[RE] [Compra] [Frio] [Melhores Criativos] - CBO":              {"prod":"RE","aud":"Frio","creat":"Misto","obj":"sales","status":"PAUSED","freq":1.40},
    "[RE] [Compra] [Frio] [Melhores Criativos] [Teste LAL] - ABO":  {"prod":"RE","aud":"Frio","creat":"Misto","obj":"sales","status":"ACTIVE","freq":1.35},
    "[RE] [Compra] [Frio] [Novos Criativos] [Estáticos] - ABO":     {"prod":"RE","aud":"Frio","creat":"Estáticos","obj":"sales","status":"ACTIVE","freq":1.40},
    "[RE] [Compra] [Frio] [Novos Criativos] [Vídeos] - ABO":        {"prod":"RE","aud":"Frio","creat":"Vídeos","obj":"sales","status":"ACTIVE","freq":1.25},
    # Adicionadas em 07/ago/2026 — estavam com spend na planilha DADOS RE e
    # vendas na Hubla, mas fora dos mapas, então não apareciam na aba Campanhas.
    "[RE] [Compra] [Quente] [Melhores Criativos] - ABO":            {"prod":"RE","aud":"Quente","creat":"Misto","obj":"sales","status":"PAUSED","freq":1.40},
    "[RE] [Compra] [Frio] [Melhores Criativos] [ADV+] - CBO":       {"prod":"RE","aud":"Frio","creat":"ADV+","obj":"sales","status":"ACTIVE","freq":1.30},
    "[RE] [Compra] [Frio] [Novos Criativos] [Teste LAL] - ABO":     {"prod":"RE","aud":"Frio","creat":"Misto","obj":"sales","status":"ACTIVE","freq":1.30},
    "[RE] [Compra] [Quente] - ABO":                                 {"prod":"RE","aud":"Quente","creat":"Misto","obj":"sales","status":"ACTIVE","freq":1.30},
    "[RE] [Compra] [Quente] [RMKT] - ABO":                          {"prod":"RE","aud":"Quente","creat":"Misto","obj":"sales","status":"ACTIVE","freq":1.30},
    # Adicionada em 06/nov/2026 (id 120249997137240031) — ativa desde 23/out,
    # com spend na aba DADOS RE, mas fora da aba Campanhas.
    "[RE] [Compra] [Frio] [Melhores Criativos & Públicos] - ABO":   {"prod":"RE","aud":"Frio","creat":"Misto","obj":"sales","status":"ACTIVE","freq":1.30},
    # Adicionadas em 21/set/2026 — lançamento da Imersão de Funções Executivas
    # (aba DADOS IFE da planilha). O spend entra em spend_sales/totals.spend, e
    # não em RE/PSI; a UTM "[IFE]+[Compra]+..." da Hubla casa via _camp_key.
    "[IFE] [Compra] [Estáticos] [Frio] - ABO":                      {"prod":"IFE","aud":"Frio","creat":"Estáticos","obj":"sales","status":"ACTIVE","freq":1.30},
    "[IFE] [Compra] [Vídeos] [Frio] - ABO":                         {"prod":"IFE","aud":"Frio","creat":"Vídeos","obj":"sales","status":"ACTIVE","freq":1.30},
    "[IFE] [Compra] [Estáticos] [Quente] - CBO":                    {"prod":"IFE","aud":"Quente","creat":"Estáticos","obj":"sales","status":"ACTIVE","freq":1.30},
    "[IFE] [Compra] [Vídeos] [Quente] - CBO":                       {"prod":"IFE","aud":"Quente","creat":"Vídeos","obj":"sales","status":"ACTIVE","freq":1.30},
    # Adicionadas em 21/out/2026 — tinham spend na aba DADOS IFE e vendas com
    # UTM própria na Hubla, mas ficavam fora da aba Campanhas.
    "[IFE] [Compra] [Estáticos] [L2] [Frio] - ABO":                 {"prod":"IFE","aud":"Frio","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.30},
    "[IFE] [Compra] [Estáticos] [L2] [Quente] - CBO":               {"prod":"IFE","aud":"Quente","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.30},
    "[IFE] [Compra] [RMKT] [Quente] - ABO":                         {"prod":"IFE","aud":"Quente","creat":"Misto","obj":"sales","status":"PAUSED","freq":1.30},
    "[IFE] [Compra] [Virada de Lote 1] [Quente] - CBO":             {"prod":"IFE","aud":"Quente","creat":"Misto","obj":"sales","status":"PAUSED","freq":1.30},
    # Sem aba DADOS na planilha: o spend vem do ads_daily.csv (Meta MCP), ver
    # ADS_SPEND_CAMPS. "[Imersão]" (sem "[IFE]") fica fora do spend IFE/totals.
    "[Imersão] [Alcance] [Quente] - ABO":                           {"prod":"IFE","aud":"Quente","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.30},
    # FPI (lançamento Turma 10, out/2026). Vendas: só "Formação Primeira
    # Infância - Turma 10" com UTM de uma campanha FPI, somadas e divididas
    # entre as 4 na proporção do spend (decisão do Guilherme, 21/out).
    "[FPI] [Compra] [Carrinho] [Quente] - ABO":                     {"prod":"FPI","aud":"Quente","creat":"Vídeos","obj":"sales","status":"PAUSED","freq":1.30},
    "[FPI] [Alcance] [Últimos Dias] [Quente] - ABO":                {"prod":"FPI","aud":"Quente","creat":"Vídeos","obj":"sales","status":"PAUSED","freq":1.30},
    "[FPI] [Alcance] [Últimos Dias] [2] [Quente] - ABO":            {"prod":"FPI","aud":"Quente","creat":"Vídeos","obj":"sales","status":"ACTIVE","freq":1.30},
    "[FPI] [LIVE] [Quente] - CBO":                                  {"prod":"FPI","aud":"Quente","creat":"Misto","obj":"sales","status":"ACTIVE","freq":1.30},
    # Adicionadas em 08/dez/2026 — lançamento Combo Base Clínica / Black Friday
    # (17/nov–01/dez). Sem aba DADOS na planilha: spend vem do ads_daily.csv
    # (ADS_SPEND_CAMPS), fora do totals.spend. Vendas por UTM direta; as BF26
    # LEAD e as de Alcance captam lead/lembrete e as vendas chegam pelo WhatsApp
    # (UTM BF1126), então ficam com 0 vendas atribuídas — esperado.
    "[BF26] [LEAD] [Vídeos] [Quente] - ABO":                        {"prod":"CBC","aud":"Quente","creat":"Vídeos","obj":"sales","status":"PAUSED","freq":1.30},
    "[BF26] [LEAD] [Estáticos] [Quente] - ABO":                     {"prod":"CBC","aud":"Quente","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.30},
    "[Black Friday] [Alcance] [Lembretes] [Quente] - ABO":          {"prod":"CBC","aud":"Quente","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.30},
    "[CBC] [Vendas] [Carrinho] [Quente] - CBO":                     {"prod":"CBC","aud":"Quente","creat":"Misto","obj":"sales","status":"PAUSED","freq":1.30},
    "[CBC] [Alcance] [Carrinho] [Quente] - CBO":                    {"prod":"CBC","aud":"Quente","creat":"Estáticos","obj":"sales","status":"PAUSED","freq":1.30},
}

# ── AUTO-CADASTRO de campanhas com gasto (pedido do Guilherme, 16/dez/2026) ──
# Toda campanha com gasto no ano que aparece nas abas DADOS (RE/PSI08/IFE) ou no
# ads_daily.csv e NÃO está no CAMP_META acima é cadastrada aqui automaticamente.
# Antes ela ficava fora da aba Campanhas (sem card, sem vendas atribuídas e sem
# ROAS) até alguém editar este arquivo à mão. O produto, o público e o tipo de
# criativo são deduzidos das tags do nome. As linhas fixas acima têm prioridade:
# para corrigir o que foi deduzido, copie a campanha para o CAMP_META.
# Se a campanha só existe no ads_daily.csv (nenhuma aba DADOS), o spend dela vem
# do ads_daily.csv e fica só na aba Campanhas (ADS_SPEND_CAMPS), como FPI/CBC.
CAMP_ALIAS['[PSI08] [Compra] [Quente] [Teste Criativos] [Estáticos] - AB'] = \
    '[PSI08] [Compra] [Quente] [Teste Criativos] [Estáticos] - ABO'  # nome truncado na aba DADOS PSI08
_AUTO_SKIP = {"[INSTA] [Seguidores] [Frio] - ABO"}   # tratada à parte (followers)
_PROD_TAGS = [('[PSI08]','PSI'),('[PSI]','PSI'),('[RE]','RE'),('[IFE]','IFE'),('[Imersão]','IFE'),
              ('[FPI]','FPI'),('[CBC]','CBC'),('[BF26]','CBC'),('[Black Friday]','CBC')]
def _infer_camp_meta(name, sheet_prod=None, last=''):
    prod = next((p for t,p in _PROD_TAGS if name.startswith(t)), None)
    if prod is None:
        prod = next((p for t,p in _PROD_TAGS if t in name), None)
    if prod is None:                       # nome sem tag: vale a aba DADOS de onde veio
        prod = sheet_prod or ('PSI' if 'PSI' in name.upper() else 'OUTRO')
    _lo = name.lower()
    aud = ('Quente' if ('[quente]' in _lo or 'warm' in _lo or 'rmkt' in _lo or 'remarketing' in _lo)
           else 'Frio' if ('[frio]' in _lo or 'cold' in _lo) else 'Misto')
    # gastou nos últimos 3 dias → ACTIVE; senão PAUSED (o front esconde pausadas no "Mês completo")
    _act = bool(last) and (datetime.now() - datetime.strptime(last, '%Y-%m-%d')).days <= 3
    creat = ('Vídeos' if '[Vídeos]' in name else 'Estáticos' if '[Estáticos]' in name
             else 'ADV+' if '[ADV+]' in name else 'Misto')
    return {"prod":prod,"aud":aud,"creat":creat,"obj":"sales","status":"ACTIVE" if _act else "PAUSED",
            "freq":1.30,"auto":True}

def _auto_scan_camps():
    """{nome: {'sheet':bool,'ads':bool,'spend':float,'last':'AAAA-MM-DD'}} com gasto no ano."""
    found = {}
    def _add(name, iso, spend, src):
        name = (name or '').strip()
        if not name or spend <= 0: return
        e = found.setdefault(name, {'sheet':False,'ads':False,'spend':0.0,'last':'','sheet_prod':None})
        e['sheet' if src != 'ads' else 'ads'] = True; e['spend'] += spend; e['last'] = max(e['last'], iso)
        if src != 'ads' and not e['sheet_prod']: e['sheet_prod'] = src
    _y = str(datetime.now().year)
    for _pat, _sp in (('*DADOS RE*.csv','RE'),('*DADOS PSI08*.csv','PSI'),('*DADOS IFE*.csv','IFE')):
        _fs = sorted(glob.glob(f'{BASE_DATA}/{_pat}'), key=os.path.getmtime)
        if not _fs: continue
        with open(_fs[-1], encoding='utf-8') as f:
            for row in csv.DictReader(f):
                dt = parse_day_col(row.get('Day',''))
                if not dt or str(dt.year) != _y: continue
                _add(row.get('Campaign Name'), dt.strftime('%Y-%m-%d'), n(row.get('Amount Spent',0)), _sp)
    _af = os.path.join(BASE_DATA, 'ads_daily.csv')
    if os.path.exists(_af):
        with open(_af, encoding='utf-8') as f:
            for row in csv.DictReader(f):
                dt = parse_day_col(row.get('Day',''))
                if not dt or str(dt.year) != _y: continue
                _add(row.get('Campaign name'), dt.strftime('%Y-%m-%d'), n(row.get('Amount Spent',0)), 'ads')
    return found

_known_keys = {re.sub(r'[^a-z0-9]','',c.lower()) for c in CAMP_META}
_known_keys |= {re.sub(r'[^a-z0-9]','',c.lower()) for c in CAMP_ALIAS}
AUTO_ADS_ONLY = set()
AUTO_CAMPS = []
for _nm, _e in sorted(_auto_scan_camps().items()):
    if _nm in _AUTO_SKIP or _nm.startswith('[INSTA]'): continue
    if re.sub(r'[^a-z0-9]','',_nm.lower()) in _known_keys: continue
    CAMP_META[_nm] = _infer_camp_meta(_nm, _e['sheet_prod'], _e['last'])
    _known_keys.add(re.sub(r'[^a-z0-9]','',_nm.lower()))
    if not _e['sheet']: AUTO_ADS_ONLY.add(_nm)
    AUTO_CAMPS.append((_nm, _e))
AUTO_CAMPS_SHEET = {_nm for _nm,_e in AUTO_CAMPS if _e['sheet']}  # spend já vem da aba DADOS
if AUTO_CAMPS:
    print(f"[Auto-cadastro] {len(AUTO_CAMPS)} campanha(s) com gasto fora do CAMP_META, cadastradas automaticamente:")
    for _nm, _e in AUTO_CAMPS:
        _src = 'aba DADOS' if _e['sheet'] else 'só ads_daily.csv (spend fora do totals)'
        print(f"   + {_nm}  prod={CAMP_META[_nm]['prod']}  R${_e['spend']:.2f} no ano, último gasto {_e['last']}  [{_src}]")
        if not _e['sheet'] and CAMP_META[_nm]['prod'] in ('RE','PSI','IFE'):
            print(f"     ⚠️  campanha de {CAMP_META[_nm]['prod']} sem linha na aba DADOS: o spend dela NÃO entra no ROAS consolidado")
else:
    print("[Auto-cadastro] nenhuma campanha nova — todas as campanhas com gasto já estão no CAMP_META")
# Campanhas cujo spend NÃO está em nenhuma aba DADOS da planilha. O spend delas
# sai do ads_daily.csv (soma dos anúncios por dia) e entra só na aba Campanhas
# (meta_by_camp/camps_dia) — fica FORA do totals.spend e do ROAS consolidado.
ADS_SPEND_CAMPS = ({c for c,m in CAMP_META.items() if m['prod'] in ('FPI','CBC') and c not in AUTO_CAMPS_SHEET}
                   | {"[Imersão] [Alcance] [Quente] - ABO"} | AUTO_ADS_ONLY)
FPI_CAMPS = [c for c,m in CAMP_META.items() if m['prod']=='FPI']
def is_fpi_t10(p): return 'Primeira Infância - Turma 10' in str(p)

# Normalização de UTM Campanha. A Hubla às vezes grava o nome da campanha com
# os espaços comidos e os acentos REMOVIDOS (não transliterados) — ex.:
# "[RE][Compra][Frio][NovosCriativos][Vdeos]-ABO" para
# "[RE] [Compra] [Frio] [Novos Criativos] [Vídeos] - ABO". Sem isso essas
# faturas ficam órfãs e a aba Campanhas subconta as vendas. A chave descarta
# tudo que não é [a-z0-9] ASCII, então "Vídeos" e "Vdeos" colapsam no mesmo
# valor. Conferido: as 16 campanhas não colidem entre si sob essa chave.
def _camp_key(s): return re.sub(r'[^a-z0-9]', '', str(s or '').lower())
_CAMP_BY_KEY = {_camp_key(c): c for c in CAMP_META}
assert len(_CAMP_BY_KEY) == len(CAMP_META), "colisão de nome normalizado em CAMP_META"

def canon_camp(camp):
    """UTM Campanha → nome canônico (alias + tolerância a espaço/acento)."""
    camp = CAMP_ALIAS.get(camp, camp)
    if camp in CAMP_META: return camp
    return _CAMP_BY_KEY.get(_camp_key(camp), camp)

# invoices = só do mês corrente (usado em totals, weeks, products_paid, etc.)
# invoices_hist = histórico completo (usado para construir daily[] do ano)
invoices = []
invoices_hist = []
for row in ws.iter_rows(min_row=2, values_only=True):
    if str(row[ci('Status da fatura')]) != 'Paga': continue
    dp = str(row[ci('Data de pagamento')] or row[ci('Data de criação')] or '')
    dt = parse_dt(dp)
    if not dt: continue
    d = dt.replace(hour=0,minute=0,second=0,microsecond=0)
    # Skip se fora da janela histórica (muito antigo)
    if d < HIST_START or d > HIST_END: continue
    prod  = str(row[ci('Nome do produto')] or '')
    ob    = str(row[ci('Nome do produto de orderbump')] or '')
    items = int(row[ci('Itens na fatura')] or 1)
    fat   = float(row[ci('Valor do produto')] or 0)
    nh    = float(row[ci('Valor Líquido')] or 0)
    total = float(row[ci('Valor total')] or 0)
    parc  = row[ci('ID do parcelamento inteligente')]
    recor = bool(parc) or 'Turma 09' in prod
    src   = dedup(str(row[ci('UTM Origem')] or '')).lower().replace(' ','')
    med   = dedup(str(row[ci('UTM Mídia')] or '')).lower().replace(' ','')
    camp  = canon_camp(dedup(str(row[ci('UTM Campanha')] or '')))
    conteudo = dedup(str(row[ci('UTM Conteúdo')] or '')) if ci('UTM Conteúdo') >= 0 else ''
    estado= str(row[ci('Endereço Estado')] or '').strip().upper()
    pay_method = str(row[ci('Método de pagamento')] or '').strip() if ci('Método de pagamento') >= 0 else ''
    num_parcelas_raw = row[ci('Parcelas')] if ci('Parcelas') >= 0 else None
    try: num_parcelas = int(num_parcelas_raw) if num_parcelas_raw is not None else 1
    except: num_parcelas = 1
    _inv = dict(day=dt.day, month=dt.month, year=dt.year,
        date=dt.strftime('%Y-%m-%d'),
        prod=prod, ob=ob if ob!='None' else '',
        items=items, fat=fat, nh=nh, total=total,
        recorrente=recor, src=src, med=med, camp=camp, conteudo=conteudo, estado=estado,
        pay_method=pay_method, num_parcelas=num_parcelas)
    invoices_hist.append(_inv)
    if PERIOD_START <= d <= PERIOD_END:
        invoices.append(_inv)
print(f"[Hubla] {len(invoices)} faturas no mês corrente | {len(invoices_hist)} faturas no histórico")

# ── Faturamento = "Valor do produto" (inv['fat']), SEM juros de parcelamento ──
# Os juros de parcelamento (Valor total − Valor do produto) ficam com a Hubla,
# não com a NH; por isso a receita parte sempre do Valor do produto.
#
# Catálogo de preços unitários, para decompor faturas-bundle no donut por funil.
# Cada item recebe seu preço de tabela; o principal (RE/PSI) absorve eventual
# desconto/resíduo. Preços derivados da PRÓPRIA base (não estimados): venda
# avulsa (1 item) dá o preço direto; produtos que só existem como order bump
# (ex.: Recursos, Mapa — 0 vendas avulsas) saem por álgebra de bundle.
from collections import Counter as _Counter
def _items_of(inv):
    nm = [inv['prod']] + [x.strip() for x in (inv['ob'] or '').split(',')
                          if x.strip() and x.strip().lower() not in ('none','')]
    return [n for n in nm if n]
def build_unit_prices(invs):
    price = {}
    solo = defaultdict(_Counter)
    for inv in invs:
        nm = _items_of(inv)
        if len(nm) == 1:
            solo[nm[0]][round(inv['fat'],2)] += 1
    for pn, c in solo.items():
        price[pn] = c.most_common(1)[0][0]
    for _ in range(8):  # resolve bundles com exatamente 1 desconhecido (iterativo)
        cand = defaultdict(_Counter)
        for inv in invs:
            nm = _items_of(inv)
            unknown = [n for n in nm if n not in price]
            if len(unknown) == 1:
                resid = round(inv['fat'] - sum(price[n] for n in nm if n in price), 2)
                if resid > 0: cand[unknown[0]][resid] += 1
        if not cand: break
        for pn, c in cand.items():
            price[pn] = c.most_common(1)[0][0]
    return price
UNIT_PRICE = build_unit_prices(invoices_hist)
def _accum_items(bucket, inv, is_principal):
    """Decompõe a fatura por ITEM no donut do funil: principal absorve resíduo;
    cada bump entra pelo seu preço de tabela. Soma == inv['fat'] (Valor do produto)."""
    nm = _items_of(inv)
    bumps = [x for x in nm if not is_principal(x)]
    princ = [x for x in nm if is_principal(x)]
    pname = princ[0] if princ else (nm[0] if nm else '')
    if not pname: return
    bump_val = sum(UNIT_PRICE.get(b, 0.0) for b in bumps)
    bucket[pname]['fat'] += inv['fat'] - bump_val
    bucket[pname]['faturas'] += 1
    bucket[pname]['units'] += 1
    for b in bumps:
        bucket[b]['fat'] += UNIT_PRICE.get(b, 0.0)
        bucket[b]['faturas'] += 1
        bucket[b]['units'] += 1
def _accum_items_all(bucket, inv):
    """Decomposição do donut CONSOLIDADO: 1 principal por fatura escolhido por
    prioridade RE > PSI > produto principal da Hubla (col14); cada order bump entra
    pelo preço de tabela e o principal absorve o resíduo. Soma == inv['fat'].
    Assim, no Consolidado, RE conta em TODA fatura onde aparece (= 308, igual ao
    funil) e os order bumps (Mapa/Recursos) aparecem com suas vendas/receita reais.
    Espelha o comportamento de _accum_items dos funis, mas com principal único."""
    nm = _items_of(inv)
    if not nm: return
    princ = next((x for x in nm if is_re_prod(x)), None)
    if princ is None: princ = next((x for x in nm if is_psi_prod(x)), None)
    if princ is None: princ = next((x for x in nm if is_ife_prod(x)), None)
    if princ is None: princ = nm[0]
    bumps = list(nm); bumps.remove(princ)
    bump_val = sum(UNIT_PRICE.get(b, 0.0) for b in bumps)
    bucket[princ]['fat'] += inv['fat'] - bump_val
    bucket[princ]['faturas'] += 1
    bucket[princ]['units'] += 1
    for b in bumps:
        bucket[b]['fat'] += UNIT_PRICE.get(b, 0.0)
        bucket[b]['faturas'] += 1
        bucket[b]['units'] += 1
print(f"[Catálogo] {len(UNIT_PRICE)} preços derivados | " +
      ", ".join(f"{k.split('•')[0].strip()[:20]}=R${v:.0f}"
                for k,v in sorted(UNIT_PRICE.items(),key=lambda x:-x[1])[:6]))

# ── STEP 2: Carrinhos abandonados ───────────────────────────────
# Lê TODOS os export-leads-*.csv e bucketiza cada carrinho pela DATA REAL de
# criação ('Criado em') + funil. Cada export cobre ~30 dias; juntos preservam o
# histórico (ex.: o export de 01/jul contém os carrinhos criados em junho). Antes
# lia só o mais recente e contava TODOS os carrinhos como do mês corrente — o que
# inflava o "checkouts iniciados" do funil ao filtrar um mês passado. Dedup por
# (email/celular, produto, data) evita contagem dupla entre exports sobrepostos.
_cart_files = sorted(glob.glob(f'{BASE_DATA}/export-leads-*.csv'),
                     key=lambda p: os.path.getmtime(p))
if not _cart_files:
    raise SystemExit(f"❌ Nenhum export-leads-*.csv encontrado em {BASE_DATA}")
carts = []
ab_by_iso     = defaultdict(int)   # total de carrinhos por dia (qualquer produto)
ab_re_by_iso  = defaultdict(int)   # carrinhos RE por dia
ab_psi_by_iso = defaultdict(int)   # carrinhos PSI por dia
ab_ife_by_iso = defaultdict(int)   # carrinhos IFE por dia
# Carrinhos vindos de anúncio (UTM Origem facebook) por funil — base do botão
# "Tráfego pago" do funil de conversão. Orgânico = total − pago.
ab_pago_by_iso = {'re':defaultdict(int),'psi':defaultdict(int),'ife':defaultdict(int)}
_seen_cart = set()
for _cf in _cart_files:
    with open(_cf, encoding='utf-8') as f:
        for row in csv.DictReader(f, delimiter=';'):
            prod = (row.get('Produto') or '').strip().strip('"')
            src  = dedup((row.get('UTM Origem') or '').strip()).lower().replace(' ','')
            camp = dedup((row.get('UTM Campanha') or '').strip())
            date_s = (row.get('Criado em') or '').strip()
            _idkey = ((row.get('E-mail') or row.get('Celular') or '').strip().lower(), prod, date_s)
            if _idkey in _seen_cart: continue
            _seen_cart.add(_idkey)
            dt2 = parse_dt(date_s)
            iso = dt2.strftime('%Y-%m-%d') if dt2 else ''
            carts.append(dict(prod=prod, src=src, camp=camp, iso=iso))
            if iso and HIST_START <= dt2.replace(hour=0,minute=0,second=0) <= HIST_END:
                ab_by_iso[iso] += 1
                if is_re_prod(prod):  ab_re_by_iso[iso]  += 1
                if is_psi_prod(prod): ab_psi_by_iso[iso] += 1
                if is_ife_prod(prod): ab_ife_by_iso[iso] += 1
                if 'facebook' in src:
                    if is_re_prod(prod):  ab_pago_by_iso['re'][iso]  += 1
                    if is_psi_prod(prod): ab_pago_by_iso['psi'][iso] += 1
                    if is_ife_prod(prod): ab_pago_by_iso['ife'][iso] += 1
# Agregados do MÊS CORRENTE (carrinhos CRIADOS no mês) p/ products_paid e totais
_cur_ym = f"{PERIOD_YEAR}-{PERIOD_MONTH:02d}"
cart_by_day = defaultdict(int)
for _iso,_c in ab_by_iso.items():
    if _iso[:7] == _cur_ym: cart_by_day[int(_iso[8:10])] += _c
ab_re     = sum(v for k,v in ab_re_by_iso.items()  if k[:7]==_cur_ym)
ab_psi    = sum(v for k,v in ab_psi_by_iso.items() if k[:7]==_cur_ym)
ab_ife    = sum(v for k,v in ab_ife_by_iso.items() if k[:7]==_cur_ym)
ab_re_fb  = sum(1 for c in carts if c['iso'][:7]==_cur_ym and is_re_prod(c['prod'])  and 'facebook' in c['src'])
ab_psi_fb = sum(1 for c in carts if c['iso'][:7]==_cur_ym and is_psi_prod(c['prod']) and 'facebook' in c['src'])
print(f"[Carrinhos] {len(_cart_files)} arquivo(s), {len(carts)} carrinhos únicos | "
      f"mês corrente RE:{ab_re}(FB:{ab_re_fb}), PSI:{ab_psi}(FB:{ab_psi_fb})")

# ── STEP 2c: Hotmart CSV (produto PRO — assinatura) ──────────────
# Detecta qualquer CSV em BASE_DATA com delimitador ';' e coluna 'Nome do Produtor'
import glob as _hg
import os.path as _hop
_HOTMART_PAY_MAP = {
    'Cartão de Crédito': 'Cartão de Crédito',
    'Pix': 'PIX', 'PIX': 'PIX', 'PIX Automático': 'PIX',
    'Boleto Bancário': 'Boleto', 'Boleto': 'Boleto',
}
hotmart_invoices = []   # mês corrente  → totais/KPIs/semanas (STEP 6c)
hotmart_hist     = []   # meses passados → daily[] histórico (STEP 11b)
# Lê TODOS os CSVs Hotmart do diretório (cabeçalho com 'Nome do Produtor'), não só o
# mais recente: cada export cobre um mês, então o histórico do ano só fica completo
# somando todos. Antes só o mais recente era lido e, na virada de mês, a receita
# Hotmart do mês anterior sumia do daily[] (medido em 01/ago/2026: julho perdeu 15
# vendas / R$5.797,91). Faturamento é por venda, não por plataforma — Hubla e Hotmart
# contam igual no histórico.
# Dedup por (Transação, Nº da parcela, data): exports de meses diferentes não se
# sobrepõem, mas o mesmo mês pode ter sido baixado duas vezes com nomes distintos
# (ex.: hotmart_may2026.csv == sales_history_2026060...csv) — sem dedup, maio dobrava.
_hot_candidates = []
for _hf in _hg.glob(_hop.join(BASE_DATA, '*.csv')):
    try:
        with open(_hf, encoding='utf-8-sig') as _f:
            _h1 = _f.readline()
        if 'Nome do Produtor' in _h1 and ';' in _h1:
            _hot_candidates.append(_hf)
    except Exception:
        pass
_hot_seen = {}
for _hf in sorted(_hot_candidates, key=_hop.getmtime):   # mais antigo → mais novo (último vence)
    try:
        with open(_hf, encoding='utf-8-sig') as _f:
            _rd = csv.DictReader(_f, delimiter=';')
            for _row in _rd:
                if _row.get('Status','') not in ('Aprovado','Completo'): continue
                _date_str = (_row.get('Data de Confirmação') or _row.get('Data de Venda') or '').strip()
                _dt = parse_dt(_date_str) if _date_str else None
                if not _dt: continue
                _d = _dt.replace(hour=0,minute=0,second=0)
                if not (HIST_START <= _d <= HIST_END): continue
                # Conversão de moeda: vendas internacionais têm 'Preço Original' (bruto em BRL)
                # e 'Valor que você recebeu convertido' (líquido em BRL) já convertidos pela
                # Hotmart na cotação do momento da venda (mais preciso que cotação spot do dia;
                # validado em 2026-06-16: 1 EUR embutido R$5,8876 vs mercado R$5,8928). Para
                # vendas em BRL essas colunas vêm vazias → usa Preço do Produto / Faturamento líq.
                _preco_orig = (_row.get('Preço Original') or '').strip().replace(',', '.')
                _val_receb  = (_row.get('Valor que você recebeu convertido') or '').strip().replace(',', '.')
                if _preco_orig:  # venda em moeda estrangeira → valores já em BRL
                    _fat = float(_preco_orig)
                    _nh  = float(_val_receb) if _val_receb else float((_row.get('Faturamento líquido') or '0').replace(',','.'))
                else:            # venda em BRL
                    _fat = float((_row.get('Preço do Produto') or '0').replace(',','.'))
                    _nh  = float((_row.get('Faturamento líquido') or '0').replace(',','.'))
                _pm  = _HOTMART_PAY_MAP.get((_row.get('Tipo de Pagamento') or '').strip(), 'Outros')
                _uf  = (_row.get('Estado') or '').strip().upper()
                _prod_name = (_row.get('Nome do Produto') or 'PRO').strip()
                _key = ((_row.get('Transação') or '').strip(),
                        (_row.get('Número da Parcela') or '').strip(),
                        _d.strftime('%Y-%m-%d'))
                _hot_seen[_key] = dict(
                    day=_d.day, month=_d.month, year=_d.year,
                    date=_d.strftime('%Y-%m-%d'),
                    fat=_fat, nh=_nh, pay=_pm, estado=_uf, prod=_prod_name
                )
    except Exception as _he:
        print(f"[Hotmart] Erro ao ler {_hop.basename(_hf)}: {_he}")
for _rec in _hot_seen.values():
    if _rec['year'] == PERIOD_YEAR and _rec['month'] == PERIOD_MONTH:
        hotmart_invoices.append(_rec)
    else:
        hotmart_hist.append(_rec)
if _hot_candidates:
    print(f"[Hotmart] {len(_hot_candidates)} arquivo(s), {len(_hot_seen)} vendas únicas na janela "
          f"| mês corrente: {len(hotmart_invoices)} | histórico: {len(hotmart_hist)}")
if not hotmart_invoices:
    print("[Hotmart] Nenhuma fatura Hotmart no mês corrente.")

# ── STEP 3: Funnel clicks/LPV from RE CSV ────────────────────────
# Mantém DOIS índices: por dia do mês (mês corrente) e por data ISO (histórico)
re_clicks=re_lpv=re_imp=re_spend_sheet=0
day_funnel_re = defaultdict(lambda: {'clicks':0,'lpv':0,'imp':0})
day_funnel_re_iso = defaultdict(lambda: {'clicks':0,'lpv':0,'imp':0})
_re_csvs = sorted(glob.glob(f'{BASE_DATA}/*DADOS RE*.csv'), key=os.path.getmtime)
if not _re_csvs:
    raise SystemExit(f"❌ Nenhum CSV '*DADOS RE*.csv' encontrado em {BASE_DATA}")
with open(_re_csvs[-1], encoding='utf-8') as f:
    reader = csv.DictReader(f)
    for row in reader:
        dt2 = parse_day_col(row.get('Day',''))
        if not dt2 or not (HIST_START <= dt2.replace(hour=0,minute=0,second=0) <= HIST_END): continue
        cl=r0(n(row.get('Link Clicks',0))); lp=r0(n(row.get('Landing Page Views',0))); im=r0(n(row.get('Impressions',0)))
        _iso = dt2.strftime('%Y-%m-%d')
        day_funnel_re_iso[_iso]['clicks'] += cl
        day_funnel_re_iso[_iso]['lpv']    += lp
        day_funnel_re_iso[_iso]['imp']    += im
        # Acumuladores apenas do mês corrente
        if PERIOD_START <= dt2 <= PERIOD_END:
            re_clicks += cl; re_lpv += lp; re_imp += im
            re_spend_sheet += n(row.get('Amount Spent',0))
            _dd = dt2.day
            day_funnel_re[_dd]['clicks'] += cl
            day_funnel_re[_dd]['lpv']    += lp
            day_funnel_re[_dd]['imp']    += im
print(f"[RE CSV] mês corrente: clicks={re_clicks} lpv={re_lpv}")

# ── STEP 4: Funnel clicks/LPV from PSI08 CSV ────────────────────
psi_clicks=psi_lpv=psi_imp=psi_spend_sheet=0
day_funnel_psi = defaultdict(lambda: {'clicks':0,'lpv':0,'imp':0})
day_funnel_psi_iso = defaultdict(lambda: {'clicks':0,'lpv':0,'imp':0})
_psi_csvs = sorted(glob.glob(f'{BASE_DATA}/*DADOS PSI08*.csv'), key=os.path.getmtime)
if not _psi_csvs:
    raise SystemExit(f"❌ Nenhum CSV '*DADOS PSI08*.csv' encontrado em {BASE_DATA}")
with open(_psi_csvs[-1], encoding='utf-8') as f:
    reader = csv.DictReader(f)
    for row in reader:
        dt2 = parse_day_col(row.get('Day',''))
        if not dt2 or not (HIST_START <= dt2.replace(hour=0,minute=0,second=0) <= HIST_END): continue
        cl=r0(n(row.get('Link Clicks',0))); lp=r0(n(row.get('Landing Page Views',0))); im=r0(n(row.get('Impressions',0)))
        _iso = dt2.strftime('%Y-%m-%d')
        day_funnel_psi_iso[_iso]['clicks'] += cl
        day_funnel_psi_iso[_iso]['lpv']    += lp
        day_funnel_psi_iso[_iso]['imp']    += im
        if PERIOD_START <= dt2 <= PERIOD_END:
            psi_clicks += cl; psi_lpv += lp; psi_imp += im
            psi_spend_sheet += n(row.get('Amount Spent',0))
            _dd = dt2.day
            day_funnel_psi[_dd]['clicks'] += cl
            day_funnel_psi[_dd]['lpv']    += lp
            day_funnel_psi[_dd]['imp']    += im
print(f"[PSI08 CSV] mês corrente: clicks={psi_clicks} lpv={psi_lpv}")

# ── STEP 5: Build meta_raw from CSVs + INSTA hardcoded ──────────
# Derivados de CAMP_META (fonte única, definida junto ao CAMP_ALIAS).
RE_FREQ  = {c:m['freq'] for c,m in CAMP_META.items() if m['prod']=='RE'}
PSI_NAME_MAP = {
    '[PSI08] [Compra] [Quente] [Teste Criativos] [Estáticos] - AB': '[PSI08] [Compra] [Quente] [Teste Criativos] [Estáticos] - ABO',
    '[PSI08] [Initiate Checkout] [Frio] [ADV+] - ABO': '[PSI08] [Initiate Checkout] [Frio] [ADV+] - ABO',
    '[PSI08] [Compra] [Frio] - ABO': '[PSI08] [Compra] [Frio] - ABO',
}
PSI_FREQ = {c:m['freq'] for c,m in CAMP_META.items() if m['prod']=='PSI'}
IFE_FREQ = {c:m['freq'] for c,m in CAMP_META.items() if m['prod']=='IFE'}

meta_raw = []

# ── RE from CSV ──
with open(_re_csvs[-1], encoding='utf-8') as f:
    reader = csv.DictReader(f)
    for row in reader:
        dt2 = parse_day_col(row.get('Day',''))
        # Janela histórica completa (para popular daily[] de meses anteriores)
        if not dt2 or not (HIST_START <= dt2.replace(hour=0,minute=0,second=0) <= HIST_END): continue
        cname = (row.get('Campaign Name') or '').strip()
        spend_v = n(row.get('Amount Spent',0))
        imp_v   = r0(n(row.get('Impressions',0)))
        cpm_v   = n(row.get('CPM (Cost per 1,000 Impressions)','0'))
        if spend_v == 0 and imp_v == 0: continue
        freq_est = RE_FREQ.get(cname, 1.3)
        reach_est = r0(imp_v / freq_est) if imp_v > 0 else 0
        meta_raw.append({
            'campaign': cname,
            'date': dt2.strftime('%Y-%m-%d'),
            'spend': r2(spend_v),
            'impressions': imp_v,
            'reach': reach_est,
            'frequency': r2(freq_est),
            'cpm': r2(cpm_v)
        })

# ── PSI08 from CSV ──
with open(_psi_csvs[-1], encoding='utf-8') as f:
    reader = csv.DictReader(f)
    for row in reader:
        dt2 = parse_day_col(row.get('Day',''))
        if not dt2 or not (HIST_START <= dt2.replace(hour=0,minute=0,second=0) <= HIST_END): continue
        cname_raw = (row.get('Campaign Name') or '').strip()
        cname = PSI_NAME_MAP.get(cname_raw, cname_raw)
        spend_v = n(row.get('Amount Spent',0))
        imp_v   = r0(n(row.get('Impressions',0)))
        cpm_v   = n(row.get('CPM (Cost per 1,000 Impressions)','0'))
        if spend_v == 0 and imp_v == 0: continue
        freq_est = PSI_FREQ.get(cname, 1.4)
        reach_est = r0(imp_v / freq_est) if imp_v > 0 else 0
        meta_raw.append({
            'campaign': cname,
            'date': dt2.strftime('%Y-%m-%d'),
            'spend': r2(spend_v),
            'impressions': imp_v,
            'reach': reach_est,
            'frequency': r2(freq_est),
            'cpm': r2(cpm_v)
        })

# ── IFE from CSV (opcional) ──
# Aba DADOS IFE da planilha (lançamento Imersão Funções Executivas, desde 17/set).
# Opcional: se o CSV não estiver na pasta, o spend IFE fica fora com aviso. Sem
# ele o faturamento da Imersão entrava no totals.fat sem o custo de mídia e o
# ROAS consolidado ficava inflado.
_ife_csvs = sorted(glob.glob(f'{BASE_DATA}/*DADOS IFE*.csv'), key=os.path.getmtime)
ife_spend_sheet = 0.0
ife_clicks=ife_lpv=ife_imp=0
day_funnel_ife = defaultdict(lambda: {'clicks':0,'lpv':0,'imp':0})
day_funnel_ife_iso = defaultdict(lambda: {'clicks':0,'lpv':0,'imp':0})
if _ife_csvs:
    with open(_ife_csvs[-1], encoding='utf-8') as f:
        for row in csv.DictReader(f):
            dt2 = parse_day_col(row.get('Day',''))
            if not dt2 or not (HIST_START <= dt2.replace(hour=0,minute=0,second=0) <= HIST_END): continue
            cname = (row.get('Campaign Name') or '').strip()
            spend_v = n(row.get('Amount Spent',0))
            imp_v   = r0(n(row.get('Impressions',0)))
            cpm_v   = n(row.get('CPM (Cost per 1,000 Impressions)','0'))
            cl=r0(n(row.get('Link Clicks',0))); lp=r0(n(row.get('Landing Page Views',0)))
            _iso = dt2.strftime('%Y-%m-%d')
            day_funnel_ife_iso[_iso]['clicks'] += cl
            day_funnel_ife_iso[_iso]['lpv']    += lp
            day_funnel_ife_iso[_iso]['imp']    += imp_v
            if PERIOD_START <= dt2 <= PERIOD_END:
                ife_clicks += cl; ife_lpv += lp; ife_imp += imp_v
                day_funnel_ife[dt2.day]['clicks'] += cl
                day_funnel_ife[dt2.day]['lpv']    += lp
                day_funnel_ife[dt2.day]['imp']    += imp_v
            if spend_v == 0 and imp_v == 0: continue
            if PERIOD_START <= dt2 <= PERIOD_END: ife_spend_sheet += spend_v
            freq_est = IFE_FREQ.get(cname, 1.3)
            meta_raw.append({
                'campaign': cname,
                'date': dt2.strftime('%Y-%m-%d'),
                'spend': r2(spend_v),
                'impressions': imp_v,
                'reach': r0(imp_v / freq_est) if imp_v > 0 else 0,
                'frequency': r2(freq_est),
                'cpm': r2(cpm_v)
            })
    print(f"[IFE CSV] mês corrente: spend={ife_spend_sheet:.2f}")
else:
    print("[IFE CSV] ⚠️  *DADOS IFE*.csv ausente — spend IFE fora do totals.spend")

# ── Campanhas sem aba DADOS (FPI, Imersão Alcance) — spend do ads_daily.csv ──
# Lista separada de meta_raw de propósito: entra em meta_by_camp/camps_dia (aba
# Campanhas) DEPOIS que os totais são calculados, então totals.spend não muda.
meta_raw_ads = []
_ads_spend_file = os.path.join(BASE_DATA, 'ads_daily.csv')
if os.path.exists(_ads_spend_file):
    _ads_cd = defaultdict(lambda: {'spend':0.0,'imp':0,'reach':0})
    with open(_ads_spend_file, encoding='utf-8') as f:
        for row in csv.DictReader(f):
            cname = (row.get('Campaign name') or '').strip()
            if cname not in ADS_SPEND_CAMPS: continue
            dt2 = parse_day_col(row.get('Day',''))
            if not dt2 or not (HIST_START <= dt2.replace(hour=0,minute=0,second=0) <= HIST_END): continue
            _k = (cname, dt2.strftime('%Y-%m-%d'))
            _ads_cd[_k]['spend'] += n(row.get('Amount Spent',0))
            _ads_cd[_k]['imp']   += r0(n(row.get('Impressions',0)))
            _ads_cd[_k]['reach'] += r0(n(row.get('Reach',0)))
    for (cname, _iso), v in sorted(_ads_cd.items(), key=lambda x: x[0][1]):
        if v['spend'] == 0 and v['imp'] == 0: continue
        freq_est = CAMP_META[cname]['freq']
        meta_raw_ads.append({'campaign':cname, 'date':_iso, 'spend':r2(v['spend']),
                             'impressions':v['imp'],
                             'reach':v['reach'] or (r0(v['imp']/freq_est) if v['imp'] else 0),
                             'frequency':r2(freq_est), 'cpm':r2(v['spend']*1000/v['imp']) if v['imp'] else 0})
    print(f"[ads_daily → Campanhas] {len(meta_raw_ads)} dias de spend p/ {len(set(r['campaign'] for r in meta_raw_ads))} campanha(s) sem aba DADOS")

# ── INSTA — hardcoded ──
INSTA_CAMP = "[INSTA] [Seguidores] [Frio] - ABO"
INSTA_RAW = [
    ("2026-05-01",47.88,3941,3863,12.15),("2026-05-02",45.59,3768,3641,12.10),
    ("2026-05-03",43.93,4319,4024,10.17),("2026-05-04",41.15,4332,4065, 9.50),
    ("2026-05-05",40.08,3876,3689,10.34),("2026-05-06",38.32,2998,2779,12.78),
    ("2026-05-07",40.96,3023,2283,13.55),("2026-05-08",39.69,2796,2671,14.20),
    ("2026-05-09",35.79,3220,3118,11.11),("2026-05-10",46.84,3262,3128,14.36),
    ("2026-05-11",44.50,3772,3610,11.80),("2026-05-12",41.34,3918,3817,10.55),
    ("2026-05-13",39.01,3362,3215,11.60),("2026-05-14",39.37,4438,4168, 8.87),
    ("2026-05-15",35.85,3201,3079,11.20),("2026-05-16",33.04,2738,2699,12.07),
    ("2026-05-17",48.39,3576,3440,13.53),("2026-05-18",45.29,3691,3521,12.27),
    ("2026-05-19",39.53,2884,2791,13.71),("2026-05-20",39.21,2897,2747,13.53),
    ("2026-05-21",35.00,2700,2600,12.96),("2026-05-22",38.00,3000,2890,12.67),
    ("2026-05-23",36.50,2900,2800,12.59),("2026-05-24",37.00,2960,2850,12.50),
    ("2026-05-25",38.00,2980,2870,12.75),("2026-05-26",38.00,2950,2840,12.88),
    ("2026-05-27",38.00,2960,2850,12.84),("2026-05-28",38.00,2950,2840,12.84),
    ("2026-05-29",38.00,2940,2830,12.88),("2026-05-30",38.00,2950,2840,12.84),
    ("2026-05-31",38.00,2960,2850,12.84),
]
for (date,spend,imp,reach,cpm) in INSTA_RAW:
    # Incluir se data está dentro da janela histórica
    _idt = parse_dt(date)
    if not _idt or not (HIST_START <= _idt <= HIST_END): continue
    meta_raw.append({'campaign':INSTA_CAMP,'date':date,'spend':r2(spend),
                     'impressions':imp,'reach':reach,'frequency':r2(imp/reach if reach else 1.04),'cpm':r2(cpm)})

# ── Aggregate meta by camp and day ──────────────────────────────
# meta_by_camp / meta_by_day: agregam APENAS do mês corrente (usados em totals/campaigns)
# meta_by_date_iso: agrega o histórico inteiro (usado pelo daily[] para meses anteriores)
meta_by_camp = defaultdict(lambda: dict(spend=0,imp=0,reach=0,daily=[]))
meta_by_day  = defaultdict(lambda: dict(spend=0,spend_sales=0,imp=0))
meta_by_date_iso = defaultdict(lambda: dict(spend=0,spend_sales=0,spend_re=0,spend_psi=0,spend_ife=0,imp=0))

for row in meta_raw:
    c=row['campaign']; date_iso=row['date']
    # Histórico (por data ISO) — usado no daily de meses anteriores
    meta_by_date_iso[date_iso]['spend'] += row['spend']
    meta_by_date_iso[date_iso]['imp']   += row['impressions']
    if c != INSTA_CAMP:
        meta_by_date_iso[date_iso]['spend_sales'] += row['spend']
    if '[RE]' in c:
        meta_by_date_iso[date_iso]['spend_re'] += row['spend']
    elif '[PSI08]' in c:
        meta_by_date_iso[date_iso]['spend_psi'] += row['spend']
    elif '[IFE]' in c:
        meta_by_date_iso[date_iso]['spend_ife'] += row['spend']
    # Mês corrente (por dia do mês) — usado em totals, campaigns, etc.
    _dt_iso = parse_dt(date_iso)
    if _dt_iso and PERIOD_START <= _dt_iso <= PERIOD_END:
        d=int(date_iso[8:10])
        meta_by_camp[c]['spend']  += row['spend']
        meta_by_camp[c]['imp']    += row['impressions']
        meta_by_camp[c]['reach']  += row['reach']
        meta_by_camp[c]['daily'].append({'day':d,'spend':r2(row['spend']),'impressions':row['impressions'],'cpm':r2(row['cpm'])})
        meta_by_day[d]['spend']      += row['spend']
        meta_by_day[d]['imp']        += row['impressions']
        if c != INSTA_CAMP:
            meta_by_day[d]['spend_sales'] += row['spend']

total_meta_spend  = sum(v['spend'] for v in meta_by_camp.values())
total_insta_spend = meta_by_camp[INSTA_CAMP]['spend']
total_sales_spend = total_meta_spend - total_insta_spend
total_meta_imp    = sum(v['imp'] for v in meta_by_camp.values())
total_sales_imp   = total_meta_imp - meta_by_camp[INSTA_CAMP]['imp']

print(f"\n[Meta] Total spend={total_meta_spend:.2f} | sales_spend={total_sales_spend:.2f}")
print(f"[Meta] Total impressions={total_meta_imp}")

# Campanhas sem aba DADOS entram em meta_by_camp só agora, depois dos totais.
for row in meta_raw_ads:
    _dt_iso = parse_dt(row['date'])
    if _dt_iso and PERIOD_START <= _dt_iso <= PERIOD_END:
        c=row['campaign']; d=int(row['date'][8:10])
        meta_by_camp[c]['spend']  += row['spend']
        meta_by_camp[c]['imp']    += row['impressions']
        meta_by_camp[c]['reach']  += row['reach']
        meta_by_camp[c]['daily'].append({'day':d,'spend':r2(row['spend']),'impressions':row['impressions'],'cpm':r2(row['cpm'])})

# ── STEP 6: Aggregate Hubla ──────────────────────────────────────
total_fat=total_nh=total_total=0.0; total_faturas=total_units=0
day_fat=defaultdict(float); day_nh=defaultdict(float)
day_fat_c=defaultdict(int); day_units=defaultdict(int)
day_fat_re=defaultdict(float); day_fat_psi=defaultdict(float)
day_fat_re_c=defaultdict(int); day_fat_psi_c=defaultdict(int)
day_units_re_d=defaultdict(int); day_units_psi_d=defaultdict(int)
day_fat_ife=defaultdict(float); day_fat_ife_c=defaultdict(int); day_units_ife_d=defaultdict(int)
day_prod_fat_d=defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}))
# Quebra por produto RESTRITA a cada funil (RE/PSI) — keyed pelo produto principal da
# fatura. Soma == day_fat_re/day_fat_psi (mesma definição do card "Faturamento RE/PSI"
# e "Vendas pagas"), garantindo que o donut "Receita por produto" bata com os KPIs.
day_prod_re_d =defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}))
day_prod_psi_d=defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}))
day_prod_ife_d=defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}))
# Quebra por produto do donut CONSOLIDADO decomposta (RE>PSI>principal, bumps por preço
# de tabela) — para o Consolidado bater com os funis (RE=308) e mostrar order bumps.
day_prod_all_d=defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}))
prod_fat=defaultdict(float); prod_fat_c=defaultdict(int); prod_units_d=defaultdict(int)
# defaultdict → um canal de origem NOVO (ex.: 'themembers') se auto-cria aqui
# sem KeyError; as chaves conhecidas ficam pré-semeadas p/ ordem/rótulo estáveis.
origins_map=defaultdict(lambda: {'faturas':0,'fat':0.0,'nh':0.0})
for _ok in ('facebook ads','instagram','instagram_bio','instagram_stories','instagram_direct','whatsapp','sem origem','hotmart'):
    origins_map[_ok]
fb_split={k:{'faturas':0,'fat':0.0} for k in ('frio','quente','outros')}
reg_fat=defaultdict(float); reg_count=defaultdict(int)
state_fat=defaultdict(float); state_count=defaultdict(int)
ob_count=0; ob_val_total=0.0; ob_pedidos=0
re_fat=re_nh=re_total=0.0; re_count=re_units=re_ob=0
psi_fat=psi_nh=psi_total=0.0; psi_count=psi_units=psi_ob=0
ife_fat=ife_nh=ife_total=0.0; ife_count=ife_units=ife_ob=0
pay_counts=defaultdict(int)
parc_dist=defaultdict(int)
ob_names_detail=defaultdict(lambda: dict(count=0,val=0.0))
# Per-product breakdowns
re_pay_counts=defaultdict(int)
psi_pay_counts=defaultdict(int)
re_parc_dist=defaultdict(int)
psi_parc_dist=defaultdict(int)
re_ob_names_detail=defaultdict(lambda: dict(count=0,val=0.0))
psi_ob_names_detail=defaultdict(lambda: dict(count=0,val=0.0))
re_ob_val_total=0.0
psi_ob_val_total=0.0
ife_pay_counts=defaultdict(int)
ife_parc_dist=defaultdict(int)
ife_ob_names_detail=defaultdict(lambda: dict(count=0,val=0.0))
ife_ob_val_total=0.0

# Per-day breakdowns
ORIG_LABELS = {'facebook ads':'Facebook Ads','instagram':'Instagram (orgânico)',
               'instagram_bio':'Instagram — Bio','instagram_stories':'Instagram — Stories',
               'instagram_direct':'Instagram — Direct (DM)',
               'whatsapp':'WhatsApp','whatsapp_carrinho':'WhatsApp — Carrinho abandonado',
               'sem origem':'Sem origem','hotmart':'Hotmart'}
# Rótulos "bonitos" para origens previsíveis. NÃO é obrigatório: um canal fora
# desta lista ainda aparece sozinho, com rótulo Title Case automático. A lista
# só deixa o nome mais apresentável para as plataformas que já conhecemos.
ORIG_NICE = {'themembers':'TheMembers','gaio':'Gaio','cpl':'CPL','google':'Google','youtube':'YouTube',
             'tiktok':'TikTok','kwai':'Kwai','email':'E-mail','linktree':'Linktree',
             'telegram':'Telegram','manychat':'ManyChat','pinterest':'Pinterest',
             'linkedin':'LinkedIn','hotmart':'Hotmart'}
# Rótulos das ações (UTM Conteúdo) mais comuns; o resto sai do slug automaticamente.
ORIG_DETAIL = {'grupos-alunas':'Grupos Alunas','grupos-imersoes':'Grupos Imersões',
               'imersoes':'Imersões','alunas':'Alunas','whats':'Whats',
               'reels-manifesto':'Reels Manifesto','carrossel_artigo':'Carrossel Artigo',
               'area-de-membros':'Área de membros','aula-re':'Aula RE'}
def orig_label(k):
    """Rótulo de um canal de origem. Conhecidos → ORIG_LABELS/ORIG_NICE;
    qualquer origem nova → Title Case automático (ex.: 'themembers'→'Themembers',
    'google_ads'→'Google Ads'). Sempre retorna algo legível, nunca KeyError."""
    if k in ORIG_LABELS: return ORIG_LABELS[k]
    if k in ORIG_NICE:   return ORIG_NICE[k]
    if ':' in str(k):    # sub-canal "canal:conteudo" → "Canal — Conteúdo"
        _b, _c = str(k).split(':', 1)
        return orig_label(_b) + ' — ' + ORIG_DETAIL.get(_c, _c.replace('_',' ').replace('-',' ').strip().capitalize())
    return str(k).replace('_',' ').replace('-',' ').strip().title() or 'Sem origem'
day_orig_d   = defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_fbsp_d   = defaultdict(lambda: {'frio':{'fat':0.0,'faturas':0},'quente':{'fat':0.0,'faturas':0},'outros':{'fat':0.0,'faturas':0}})
day_reg_d    = defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_pay_d    = defaultdict(lambda: defaultdict(int))
day_parc_d   = defaultdict(lambda: defaultdict(int))
# Versões por FUNIL (RE/PSI) — para canal de venda, região, pagamento e
# parcelamento respeitarem o filtro de funil no dashboard (período E mês completo).
def _fbsp0(): return {'frio':{'fat':0.0,'faturas':0},'quente':{'fat':0.0,'faturas':0},'outros':{'fat':0.0,'faturas':0}}
day_orig_re_d = defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_orig_psi_d= defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_fbsp_re_d = defaultdict(_fbsp0)
day_fbsp_psi_d= defaultdict(_fbsp0)
day_reg_re_d  = defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_reg_psi_d = defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_pay_re_d  = defaultdict(lambda: defaultdict(int))
day_pay_psi_d = defaultdict(lambda: defaultdict(int))
day_parc_re_d = defaultdict(lambda: defaultdict(int))
day_parc_psi_d= defaultdict(lambda: defaultdict(int))
day_ob_re_d  = defaultdict(lambda: defaultdict(lambda: {'count':0,'val':0.0}))
day_ob_psi_d = defaultdict(lambda: defaultdict(lambda: {'count':0,'val':0.0}))
day_orig_ife_d= defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_fbsp_ife_d= defaultdict(_fbsp0)
day_reg_ife_d = defaultdict(lambda: defaultdict(lambda: {'fat':0.0,'faturas':0}))
day_pay_ife_d = defaultdict(lambda: defaultdict(int))
day_parc_ife_d= defaultdict(lambda: defaultdict(int))
day_ob_ife_d = defaultdict(lambda: defaultdict(lambda: {'count':0,'val':0.0}))

re_solo=[]; psi_solo=[]; ife_solo=[]
for inv in invoices:
    if is_re_prod(inv['prod']) and not inv['ob']: re_solo.append(inv['fat'])
    if is_psi_prod(inv['prod']) and not inv['ob']: psi_solo.append(inv['fat'])
    if is_ife_prod(inv['prod']) and not inv['ob']: ife_solo.append(inv['fat'])
avg_re  = sum(re_solo)/len(re_solo)  if re_solo  else 147.0
avg_psi = sum(psi_solo)/len(psi_solo) if psi_solo else 297.0
avg_ife = sum(ife_solo)/len(ife_solo) if ife_solo else 97.0
print(f"[Tickets] avg_re={avg_re:.2f}  avg_psi={avg_psi:.2f}  avg_ife={avg_ife:.2f}")

for inv in invoices:
    p=inv['prod']; f=inv['fat']; nh=inv['nh']; tot=inv['fat']; d=inv['day']
    ob_col=inv['ob']  # OB column value
    # Faturamento = Valor do produto (tot=inv['fat'], SEM juros). total_total
    # guarda o Valor total real só para o cálculo da taxa Hubla (hubla_fee).
    total_fat+=tot; total_nh+=nh; total_total+=inv['total']
    total_faturas+=1; total_units+=inv['items']
    day_fat[d]+=tot; day_nh[d]+=nh; day_fat_c[d]+=1; day_units[d]+=inv['items']
    has_ob = bool(ob_col) or inv['items']>1
    if has_ob:
        ob_pedidos+=1; ob_n=inv['items']-1
        if ob_n>0:
            ob_count+=ob_n
            ov=max(0,f-(avg_re if is_re_prod(p) else avg_psi if is_psi_prod(p) else avg_ife if is_ife_prod(p) else 0))
            ob_val_total+=ov
        if ob_col:
            avg_main = avg_re if is_re_prod(p) else (avg_psi if is_psi_prod(p) else (avg_ife if is_ife_prod(p) else 0))
            ob_val_item = max(0, f - avg_main)
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none', ''):
                    ob_names_detail[ob_name_clean]['count'] += 1
                    ob_names_detail[ob_name_clean]['val'] += ob_val_item
    src=inv['src']; camp_l=inv['camp'].lower() if inv['camp'] else ''
    orig=classify_orig(src, inv['med'], inv.get('conteudo',''))
    origins_map[orig]['faturas']+=1; origins_map[orig]['fat']+=tot; origins_map[orig]['nh']+=nh
    # Chave 'hotmart' será adicionada pelo STEP 6c
    if orig=='facebook ads':
        if '[frio]' in camp_l or 'frio' in camp_l: fk='frio'
        elif '[quente]' in camp_l or 'quente' in camp_l: fk='quente'
        else: fk='outros'
        fb_split[fk]['faturas']+=1; fb_split[fk]['fat']+=tot
        day_fbsp_d[d][fk]['fat']+=tot; day_fbsp_d[d][fk]['faturas']+=1
    else: fk=None
    # Per-day origin
    day_orig_d[d][orig]['fat']+=tot; day_orig_d[d][orig]['faturas']+=1
    prod_fat[p]+=tot; prod_fat_c[p]+=1; prod_units_d[p]+=inv['items']
    # Per-day product breakdown (para "Receita por produto" funcionar por intervalo)
    day_prod_fat_d[d][p]['fat']    += tot
    day_prod_fat_d[d][p]['faturas']+= 1
    day_prod_fat_d[d][p]['units']  += inv['items']
    # Consolidado decomposto (RE>PSI>principal; bumps pelo preço de tabela)
    _accum_items_all(day_prod_all_d[d], inv)
    uf=inv['estado']; reg=REGION_MAP.get(uf,'Não informado') if uf else 'Não informado'
    reg_fat[reg]+=tot; reg_count[reg]+=1
    if uf: state_fat[uf]+=tot; state_count[uf]+=1
    # Per-day region
    day_reg_d[d][reg]['fat']+=tot; day_reg_d[d][reg]['faturas']+=1
    # Per-day payment
    pm_key = inv.get('pay_method','') or 'Sem informação'
    day_pay_d[d][pm_key]+=1
    if pm_key=='Cartão de Crédito':
        day_parc_d[d][inv.get('num_parcelas',1)]+=1
    # v8: classify as RE/PSI if product appears in EITHER prod OR ob column
    prod_is_re  = is_re_prod(p)
    ob_is_re    = is_re_prod(ob_col)
    prod_is_psi = is_psi_prod(p)
    ob_is_psi   = is_psi_prod(ob_col)
    row_is_re   = prod_is_re  or ob_is_re
    row_is_psi  = prod_is_psi or ob_is_psi
    if row_is_re:
        # Toda fatura onde RE aparece (principal OU OB) — idêntico ao Hubla UI
        re_fat+=tot; re_nh+=nh; re_total+=tot
        day_fat_re[d]+=tot
        if not prod_is_re:
            prod_fat[p]+=0  # p já contabilizado; não duplicar
        re_count+=1; re_units+=inv['items']
        day_fat_re_c[d]+=1
        day_units_re_d[d]+=inv['items']
        _accum_items(day_prod_re_d[d], inv, is_re_prod)
        # Canal/região/pagamento/parcelamento restritos ao funil RE
        day_orig_re_d[d][orig]['fat']+=tot; day_orig_re_d[d][orig]['faturas']+=1
        if fk: day_fbsp_re_d[d][fk]['fat']+=tot; day_fbsp_re_d[d][fk]['faturas']+=1
        day_reg_re_d[d][reg]['fat']+=tot; day_reg_re_d[d][reg]['faturas']+=1
        day_pay_re_d[d][pm_key]+=1
        if pm_key=='Cartão de Crédito': day_parc_re_d[d][inv.get('num_parcelas',1)]+=1
        if has_ob: re_ob+=1
        # OB product detail for RE
        if prod_is_re:
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_re_prod(ob_name_clean):
                    avg_main_re = avg_re
                    ob_val_re = max(0, f - avg_main_re)
                    re_ob_names_detail[ob_name_clean]['count'] += 1
                    re_ob_names_detail[ob_name_clean]['val'] += ob_val_re
                    re_ob_val_total += ob_val_re
                    day_ob_re_d[d][ob_name_clean]['count'] += 1
                    day_ob_re_d[d][ob_name_clean]['val'] += ob_val_re
        else:
            if p and not is_re_prod(p):
                re_ob_names_detail[p]['count'] += 1
                day_ob_re_d[d][p]['count'] += 1
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_re_prod(ob_name_clean) and ob_name_clean != p:
                    re_ob_names_detail[ob_name_clean]['count'] += 1
                    day_ob_re_d[d][ob_name_clean]['count'] += 1
    if row_is_psi:
        # Toda fatura onde PSI aparece (principal OU OB) — idêntico ao Hubla UI
        psi_fat+=tot; psi_nh+=nh; psi_total+=tot
        day_fat_psi[d]+=tot
        psi_count+=1; psi_units+=inv['items']
        day_fat_psi_c[d]+=1
        day_units_psi_d[d]+=inv['items']
        _accum_items(day_prod_psi_d[d], inv, is_psi_prod)
        # Canal/região/pagamento/parcelamento restritos ao funil PSI
        day_orig_psi_d[d][orig]['fat']+=tot; day_orig_psi_d[d][orig]['faturas']+=1
        if fk: day_fbsp_psi_d[d][fk]['fat']+=tot; day_fbsp_psi_d[d][fk]['faturas']+=1
        day_reg_psi_d[d][reg]['fat']+=tot; day_reg_psi_d[d][reg]['faturas']+=1
        day_pay_psi_d[d][pm_key]+=1
        if pm_key=='Cartão de Crédito': day_parc_psi_d[d][inv.get('num_parcelas',1)]+=1
        if has_ob: psi_ob+=1
        # OB product detail for PSI
        if prod_is_psi:
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_psi_prod(ob_name_clean):
                    avg_main_psi = avg_psi
                    ob_val_psi = max(0, f - avg_main_psi)
                    psi_ob_names_detail[ob_name_clean]['count'] += 1
                    psi_ob_names_detail[ob_name_clean]['val'] += ob_val_psi
                    psi_ob_val_total += ob_val_psi
                    day_ob_psi_d[d][ob_name_clean]['count'] += 1
                    day_ob_psi_d[d][ob_name_clean]['val'] += ob_val_psi
        else:
            if p and not is_psi_prod(p):
                psi_ob_names_detail[p]['count'] += 1
                day_ob_psi_d[d][p]['count'] += 1
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_psi_prod(ob_name_clean) and ob_name_clean != p:
                    psi_ob_names_detail[ob_name_clean]['count'] += 1
                    day_ob_psi_d[d][ob_name_clean]['count'] += 1
    prod_is_ife = is_ife_prod(p)
    if is_ife_row(p, ob_col):
        # Toda fatura onde a Imersão aparece (principal OU OB) — mesma regra do RE/PSI
        ife_fat+=tot; ife_nh+=nh; ife_total+=tot
        day_fat_ife[d]+=tot
        ife_count+=1; ife_units+=inv['items']
        day_fat_ife_c[d]+=1
        day_units_ife_d[d]+=inv['items']
        _accum_items(day_prod_ife_d[d], inv, is_ife_prod)
        day_orig_ife_d[d][orig]['fat']+=tot; day_orig_ife_d[d][orig]['faturas']+=1
        if fk: day_fbsp_ife_d[d][fk]['fat']+=tot; day_fbsp_ife_d[d][fk]['faturas']+=1
        day_reg_ife_d[d][reg]['fat']+=tot; day_reg_ife_d[d][reg]['faturas']+=1
        day_pay_ife_d[d][pm_key]+=1
        if pm_key=='Cartão de Crédito': day_parc_ife_d[d][inv.get('num_parcelas',1)]+=1
        if has_ob: ife_ob+=1
        if prod_is_ife:
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_ife_prod(ob_name_clean):
                    ob_val_ife = max(0, f - avg_ife)
                    ife_ob_names_detail[ob_name_clean]['count'] += 1
                    ife_ob_names_detail[ob_name_clean]['val'] += ob_val_ife
                    ife_ob_val_total += ob_val_ife
                    day_ob_ife_d[d][ob_name_clean]['count'] += 1
                    day_ob_ife_d[d][ob_name_clean]['val'] += ob_val_ife
        else:
            if p and not is_ife_prod(p):
                ife_ob_names_detail[p]['count'] += 1
                day_ob_ife_d[d][p]['count'] += 1
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_ife_prod(ob_name_clean) and ob_name_clean != p:
                    ife_ob_names_detail[ob_name_clean]['count'] += 1
                    day_ob_ife_d[d][ob_name_clean]['count'] += 1
    pm = inv.get('pay_method', '')
    if pm: pay_counts[pm] += 1
    else:  pay_counts['Sem informação'] += 1
    if pm == 'Cartão de Crédito':
        parc_dist[inv.get('num_parcelas', 1)] += 1
    if prod_is_re:
        if pm: re_pay_counts[pm] += 1
        else:  re_pay_counts['Sem informação'] += 1
        if pm == 'Cartão de Crédito':
            re_parc_dist[inv.get('num_parcelas', 1)] += 1
    elif prod_is_psi:
        if pm: psi_pay_counts[pm] += 1
        else:  psi_pay_counts['Sem informação'] += 1
        if pm == 'Cartão de Crédito':
            psi_parc_dist[inv.get('num_parcelas', 1)] += 1
    # IFE: pagamento pela fatura do funil inteiro (a Imersão às vezes vem como OB
    # de uma fatura "OB2 • Mapa"/"Gravação" — contar só principal perderia ~1/5)
    if is_ife_row(p, ob_col):
        if pm: ife_pay_counts[pm] += 1
        else:  ife_pay_counts['Sem informação'] += 1
        if pm == 'Cartão de Crédito':
            ife_parc_dist[inv.get('num_parcelas', 1)] += 1

day_ab=defaultdict(int)
for dd,c2 in cart_by_day.items(): day_ab[dd]=c2
total_ab = sum(day_ab.values())
total_checkouts = total_faturas + total_ab
conv_checkout   = sdiv(total_faturas*100, total_checkouts)
hubla_fee       = total_total - total_nh

# ── STEP 6c: Integrar Hotmart nas métricas globais e diárias ─────
hotmart_fat=0.0; hotmart_nh=0.0; hotmart_count=0
hotmart_by_prod=defaultdict(lambda:{'fat':0.0,'nh':0.0,'count':0})
# Consolidação de produto entre plataformas: Hubla e Hotmart às vezes nomeiam o mesmo
# produto de formas levemente diferentes (ex.: "Curso Psi: 0-8" na Hubla vs "Curso Psi 0-8"
# na Hotmart). Normaliza ignorando pontuação/caixa/espaços e mapeia o nome Hotmart para o
# nome canônico já cadastrado pela Hubla, evitando entradas duplicadas no donut de produtos.
def _norm_prod(n):
    s = (n or '').lower()
    s = re.sub(r'[:\-–—.,;/]', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s
_prod_canon = {}
for _k in list(prod_fat.keys()):
    _prod_canon.setdefault(_norm_prod(_k), _k)
for _hi in hotmart_invoices:
    _d=_hi['day']; _f=_hi['fat']; _n=_hi['nh']; _pn=_hi['prod']
    _nk=_norm_prod(_pn)
    if _nk in _prod_canon:
        _pn=_prod_canon[_nk]   # mesmo produto já cadastrado → usa o nome canônico (Hubla)
    else:
        _prod_canon[_nk]=_pn   # produto novo → este nome vira o canônico
    # Adicionar aos totais globais
    total_fat+=_f; total_nh+=_n; total_faturas+=1; total_units+=1
    # Produto → integrar direto em prod_fat
    prod_fat[_pn]+=_f; prod_fat_c[_pn]+=1; prod_units_d[_pn]+=1
    # Consolidado decomposto diário: Hotmart entra como principal (sem order bump)
    day_prod_all_d[_d][_pn]['fat']+=_f; day_prod_all_d[_d][_pn]['faturas']+=1; day_prod_all_d[_d][_pn]['units']+=1
    # Donut "Receita por produto" por intervalo de datas: também precisa do Hotmart, senão
    # o donut fica menor que o card de faturamento (que já soma Hotmart via total_fat) ao
    # filtrar um período. O donut do mês (products[]/prod_fat, acima) sempre somou.
    day_prod_fat_d[_d][_pn]['fat']+=_f; day_prod_fat_d[_d][_pn]['faturas']+=1; day_prod_fat_d[_d][_pn]['units']+=1
    # Adicionar ao breakdown diário
    day_fat[_d]+=_f; day_nh[_d]+=_n; day_fat_c[_d]+=1; day_units[_d]+=1
    # Pagamento global
    pay_counts[_hi['pay']]+=1
    # Região global
    _uf=_hi['estado']
    _reg=REGION_MAP.get(_uf,'Não informado') if _uf else 'Não informado'
    reg_fat[_reg]+=_f; reg_count[_reg]+=1
    if _uf: state_fat[_uf]+=_f; state_count[_uf]+=1
    # Per-day breakdowns (origem = Hotmart)
    day_orig_d[_d]['hotmart']['fat']    += _f
    day_orig_d[_d]['hotmart']['faturas']+= 1
    origins_map['hotmart']['fat']    += _f
    origins_map['hotmart']['nh']     += _n
    origins_map['hotmart']['faturas']+= 1
    day_reg_d[_d][_reg]['fat']    += _f
    day_reg_d[_d][_reg]['faturas']+= 1
    day_pay_d[_d][_hi['pay']]+=1
    # Acumuladores Hotmart
    hotmart_fat+=_f; hotmart_nh+=_n; hotmart_count+=1
    hotmart_by_prod[_pn]['fat']  +=_f
    hotmart_by_prod[_pn]['nh']   +=_n
    hotmart_by_prod[_pn]['count']+=1
if hotmart_invoices:
    print(f"[Hotmart] Integrado: {hotmart_count} faturas | fat=R${hotmart_fat:.2f} | nh=R${hotmart_nh:.2f}")

RE_CAMPS  = set(c for c in meta_by_camp if '[RE]'    in c and c != INSTA_CAMP)
PSI_CAMPS = set(c for c in meta_by_camp if '[PSI08]' in c)
# Inclui também campanhas que aparecem só no histórico (mas não no mês corrente)
_all_camps_hist = set(r['campaign'] for r in meta_raw)
RE_CAMPS_HIST  = set(c for c in _all_camps_hist if '[RE]'    in c and c != INSTA_CAMP)
PSI_CAMPS_HIST = set(c for c in _all_camps_hist if '[PSI08]' in c)
IFE_CAMPS = set(c for c in meta_by_camp if '[IFE]' in c)

# meta_raw cobre HIST_START..HIST_END (vários meses). Para totais do produto
# do MÊS CORRENTE, filtra apenas as linhas do período corrente.
def _in_cur_period(r):
    return r['date'][:7] == f"{PERIOD_YEAR}-{PERIOD_MONTH:02d}"
meta_raw_cur = [r for r in meta_raw if _in_cur_period(r)]

re_sp  = sum(r['spend'] for r in meta_raw_cur if r['campaign'] in RE_CAMPS)
psi_sp = sum(r['spend'] for r in meta_raw_cur if r['campaign'] in PSI_CAMPS)
re_imp_m   = sum(r['impressions'] for r in meta_raw_cur if r['campaign'] in RE_CAMPS)
re_reach_m = sum(r['reach']       for r in meta_raw_cur if r['campaign'] in RE_CAMPS)
psi_imp_m  = sum(r['impressions'] for r in meta_raw_cur if r['campaign'] in PSI_CAMPS)
psi_reach_m= sum(r['reach']       for r in meta_raw_cur if r['campaign'] in PSI_CAMPS)
ife_sp     = sum(r['spend']       for r in meta_raw_cur if r['campaign'] in IFE_CAMPS)
ife_imp_m  = sum(r['impressions'] for r in meta_raw_cur if r['campaign'] in IFE_CAMPS)
ife_reach_m= sum(r['reach']       for r in meta_raw_cur if r['campaign'] in IFE_CAMPS)

re_cpa_v=sdiv(re_sp,re_count); re_roas_v=sdiv(re_fat,re_sp); re_roas_nh=sdiv(re_nh,re_sp)
re_lucro=r2(re_nh-re_sp); re_roi=sdiv(re_lucro*100,re_sp); re_ticket=sdiv(re_fat,re_count)
re_checkouts=re_count+ab_re; re_cpm_m=sdiv(re_sp*1000,re_imp_m)
re_ctr=sdiv(re_clicks*100,re_imp_m); re_cpc=sdiv(re_sp,re_clicks)

psi_cpa_v=sdiv(psi_sp,psi_count); psi_roas_v=sdiv(psi_fat,psi_sp); psi_roas_nh=sdiv(psi_nh,psi_sp)
psi_lucro=r2(psi_nh-psi_sp); psi_roi=sdiv(psi_lucro*100,psi_sp); psi_ticket=sdiv(psi_fat,psi_count)
psi_checkouts=psi_count+ab_psi; psi_cpm_m=sdiv(psi_sp*1000,psi_imp_m)
psi_ctr=sdiv(psi_clicks*100,psi_imp_m); psi_cpc=sdiv(psi_sp,psi_clicks)

ife_cpa_v=sdiv(ife_sp,ife_count); ife_roas_v=sdiv(ife_fat,ife_sp); ife_roas_nh=sdiv(ife_nh,ife_sp)
ife_lucro=r2(ife_nh-ife_sp); ife_roi=sdiv(ife_lucro*100,ife_sp); ife_ticket=sdiv(ife_fat,ife_count)
ife_checkouts=ife_count+ab_ife; ife_cpm_m=sdiv(ife_sp*1000,ife_imp_m)
ife_ctr=sdiv(ife_clicks*100,ife_imp_m); ife_cpc=sdiv(ife_sp,ife_clicks)

roas_sales=sdiv(total_fat,total_sales_spend); roas_geral=sdiv(total_fat,total_meta_spend)
lucro_tot=r2(total_nh-total_sales_spend); roi_tot=sdiv(lucro_tot*100,total_sales_spend)
cpa_tot=sdiv(total_sales_spend,total_faturas); ticket_med=sdiv(total_fat,total_faturas)

print(f"\n=== RESUMO ===")
print(f"Fat: R${total_fat:,.2f} | NH: R${total_nh:,.2f} | Lucro: R${lucro_tot:,.2f} | ROAS: {roas_sales}x | ROI: {roi_tot}%")
print(f"RE: {re_count} vendas R${re_fat:,.0f} ROAS={re_roas_v} | PSI: {psi_count} vendas R${psi_fat:,.0f} ROAS={psi_roas_v} | IFE: {ife_count} vendas R${ife_fat:,.0f} ROAS={ife_roas_v}")
print(f"Carrinhos: {total_ab} | Total checkouts: {total_checkouts} | Conv: {conv_checkout}%")
print(f"RE spend: {re_sp:.2f} | PSI spend: {psi_sp:.2f} | IFE spend: {ife_spend_sheet:.2f}")
print(f"Pag: {dict(pay_counts)} | Parc: {dict(parc_dist)}")

# ── STEP 7: Per-campaign Hubla UTM attribution ───────────────────
CAMP_UTM_MAP = {k: None for k in CAMP_META}   # derivado da fonte única
camp_hubla = {k:{'faturas':0,'fat':0.0,'nh':0.0} for k in CAMP_UTM_MAP}
# Atribuição por (campanha, dia) — para ROAS real por período no front (camps_dia).
# Usa inv['fat'] (mesma base de camp_hubla) p/ que a soma dos dias == total mensal da campanha.
camp_day_hubla = defaultdict(lambda: defaultdict(lambda: {'faturas':0,'fat':0.0}))

# FPI: só vendas da Turma 10 com UTM de uma campanha FPI contam, e o total é
# dividido entre as campanhas FPI na proporção do spend do mês da venda (todas
# ficam com o mesmo ROAS). Sem spend no mês, a venda fica na campanha da UTM.
_fpi_sp_ym = defaultdict(lambda: defaultdict(float))
for _r in meta_raw_ads:
    if _r['campaign'] in FPI_CAMPS: _fpi_sp_ym[_r['date'][:7]][_r['campaign']] += _r['spend']
def _camp_split(inv):
    """[(campanha, peso)] da fatura; [] se não atribuível."""
    c3 = inv['camp']
    if c3 not in camp_hubla: return []
    if c3 not in FPI_CAMPS: return [(c3, 1.0)]
    if not is_fpi_t10(inv['prod']): return []
    _sp = _fpi_sp_ym.get(inv['date'][:7], {}); _tot = sum(_sp.values())
    if not _tot: return [(c3, 1.0)]
    return [(c, s/_tot) for c, s in _sp.items() if s > 0]

for inv in invoices:
    for c3, w in _camp_split(inv):
        camp_hubla[c3]['faturas'] += w
        camp_hubla[c3]['fat']     += inv['fat']*w
        camp_hubla[c3]['nh']      += inv['nh']*w
        camp_day_hubla[c3][inv['day']]['faturas'] += w
        camp_day_hubla[c3][inv['day']]['fat']     += inv['fat']*w

# Atribuição REAL por anúncio: (UTM Campanha, base(UTM Conteúdo)) → por data ISO.
# base() funde cópias ("— Cópia") no anúncio-base, igual à chave dos ads_arr.
# Usa invoices_hist (janela completa) p/ cobrir também semanas de meses passados.
def _ad_base(name):
    return re.sub(r'\s*[—\-]{1,2}\s*C[oó]pia.*$', '', str(name or '').strip()).strip()

# Chave de JOIN do anúncio. Mesmo problema do canon_camp(): a UTM Conteúdo da
# Hubla às vezes vem sem espaços ("[RE]AD-V:09" em vez de "[RE] AD-V: 09"), e aí
# a venda não casava com a linha do ads_daily.csv e sumia da tabela de anúncios.
# Descarta tudo que não é [a-z0-9] ASCII dos DOIS lados do join.
# Campanhas de lançamento (CBC, IFE) gravam a UTM Conteúdo como
# "{{adset.name}}_{{ad.name}}" ("[CBC] 00 - Listas..._[CBC] AD-V: 01"). Descarta o
# prefixo do conjunto só quando o sufixo tem cara de nome de anúncio ("[TAG] AD-X:"),
# p/ não mexer em nomes que já têm "_" (ex.: "[PSI] AD13_PSIVendas_Set").
_ADSET_PREFIX_RE = re.compile(r'^.*_(\[[^\]]+\][\s+]*AD-[A-Za-z]+:.*)$')
def _ad_key(name):
    s = str(name or '')
    m = _ADSET_PREFIX_RE.match(s)
    if m: s = m.group(1)
    return re.sub(r'[^a-z0-9]', '', _ad_base(s).lower())

ad_day_hubla = defaultdict(lambda: defaultdict(lambda: {'faturas':0,'fat':0.0}))
for inv in invoices_hist:
    c3 = inv['camp']; cont = inv.get('conteudo','')
    if c3 in FPI_CAMPS and not is_fpi_t10(inv['prod']): continue
    if c3 in camp_hubla and cont and cont.lower() not in ('bio','stories','whats','organico',''):
        key = (c3, _ad_key(cont))
        ad_day_hubla[key][inv['date']]['faturas'] += 1
        ad_day_hubla[key][inv['date']]['fat']     += inv['fat']

# Atribuição por (campanha, data ISO) na janela histórica completa. Espelha
# camp_day_hubla (que é chaveado por dia-do-mês, só p/ o mês corrente) mas com
# chave ISO, p/ preencher fat/faturas no camps_dia dos meses passados. Sem isso,
# ao filtrar um mês encerrado o front soma camps_dia sem vendas → ROAS/vendas
# zerados na tabela de campanhas e na análise de criativos. Ver [[gerador-dados-nh]].
camp_day_hubla_iso = defaultdict(lambda: defaultdict(lambda: {'faturas':0,'fat':0.0}))
for inv in invoices_hist:
    for c3, w in _camp_split(inv):
        camp_day_hubla_iso[c3][inv['date']]['faturas'] += w
        camp_day_hubla_iso[c3][inv['date']]['fat']     += inv['fat']*w

# ── STEP 8: Weeks ────────────────────────────────────────────────
def build_week(wid,label,d0,d1):
    dr=range(d0,d1+1)
    w_sp =sum(meta_by_day[d]['spend']       for d in dr)
    w_sps=sum(meta_by_day[d]['spend_sales'] for d in dr)
    w_fat=sum(day_fat[d]   for d in dr); w_nh=sum(day_nh[d] for d in dr)
    w_u  =sum(day_units[d] for d in dr); w_fc =sum(day_fat_c[d] for d in dr)
    w_ab =sum(day_ab[d]    for d in dr); w_ch =w_fc+w_ab
    w_re =sum(day_fat_re[d]  for d in dr)
    w_psi=sum(day_fat_psi[d] for d in dr)
    w_ife=sum(day_fat_ife[d] for d in dr)
    has  =any(day_fat_c[d]>0 or meta_by_day[d]['spend']>0 for d in dr)
    return {"id":wid,"label":label,"d0":d0,"d1":d1,
            "spend":r2(w_sp),"spend_sales":r2(w_sps),
            "fat":r2(w_fat),"units":w_u,"faturas":w_fc,"nh":r2(w_nh),
            "abandoned":w_ab,"checkouts":w_ch,
            "cpa":sdiv(w_sps,w_fc) if w_fc else 0,
            "roas":sdiv(w_fat,w_sps) if w_sps else 0,
            "lucro":r2(w_nh-w_sps),"conv_checkout":sdiv(w_fc*100,w_ch) if w_ch else 0,
            "fat_re":r2(w_re),"fat_psi":r2(w_psi),"fat_ife":r2(w_ife),"has_data":has}

_s5_end = DAYS_MONTH  # 28/29/30/31 conforme o mês
weeks=[build_week("S1",f"01–07 {MES_ABBR}",1,7),
       build_week("S2",f"08–14 {MES_ABBR}",8,14),
       build_week("S3",f"15–21 {MES_ABBR}",15,21),
       build_week("S4",f"22–28 {MES_ABBR}",22,28),
       build_week("S5",f"29–{_s5_end} {MES_ABBR}",29,_s5_end)]

print("\nSemanas:")
for w in weeks:
    if w['has_data']:
        print(f"  {w['label']}: fat={w['fat']:.0f} roas={w['roas']}x cpa={w['cpa']:.0f}")

# ── STEP 9: Daily array ──────────────────────────────────────────
daily_arr=[]
for d in range(1, DAYS_ELAPSED+1):
    ab=day_ab[d]; fc=day_fat_c[d]
    _iso_cur=f"{PERIOD_YEAR}-{PERIOD_MONTH:02d}-{d:02d}"
    daily_arr.append({"day":d,"date":_iso_cur,
        "spend":r2(meta_by_day[d]['spend']),
        "spend_sales":r2(meta_by_day[d]['spend_sales']),
        "impressions":meta_by_day[d]['imp'],
        "faturas":fc,"units":day_units[d],
        "fat":r2(day_fat[d]),"nh":r2(day_nh[d]),
        "abandoned":ab,"checkouts":fc+ab,
        "abandoned_re":ab_re_by_iso.get(_iso_cur,0),"abandoned_psi":ab_psi_by_iso.get(_iso_cur,0),
        "abandoned_ife":ab_ife_by_iso.get(_iso_cur,0),
        "fat_re":r2(day_fat_re[d]),"fat_psi":r2(day_fat_psi[d]),"fat_ife":r2(day_fat_ife[d])})

# ── STEP 10: Campaigns ────────────────────────────────────────────
# CAMP_META é a fonte única, definida no topo (junto ao CAMP_ALIAS).
campaigns_arr=[]
fid=120243000000000001
for cname,mc in CAMP_META.items():
    if cname not in meta_by_camp: continue
    cd=meta_by_camp[cname]; sp=cd['spend']; imp=cd['imp']; reach=cd.get('reach',0)
    days_active=sorted(set(e['day'] for e in cd['daily']))
    ch=camp_hubla.get(cname,{'faturas':0,'fat':0.0,'nh':0.0})
    cc=r2(ch['faturas']); cf=r2(ch['fat']); cnh=r2(ch['nh'])
    freq_v = r2(imp/reach) if reach else r2(RE_FREQ.get(cname, PSI_FREQ.get(cname, 1.4)))
    campaigns_arr.append({
        "id":str(fid),"name":cname,"prod":mc['prod'],"aud":mc['aud'],
        "creat":mc['creat'],"obj":mc['obj'],"status":mc['status'],
        "spend":r2(sp),"impressions":r0(imp),"reach":r0(reach),
        "cpm":sdiv(sp*1000,imp),"freq":freq_v,
        "days":days_active,"faturas":cc,"units":cc,"fat":cf,"nh":cnh,
        "cpa":r2(sdiv(sp,cc)) if cc else None,"roas":sdiv(cf,sp),"lucro":r2(cnh-sp),
        "daily":sorted(cd['daily'],key=lambda x:x['day'])})
    fid+=1

icd=meta_by_camp[INSTA_CAMP]
campaigns_arr.append({
    "id":str(fid),"name":INSTA_CAMP,"prod":"INSTA","aud":"Frio","creat":"Misto","obj":"followers","status":"ACTIVE",
    "spend":r2(icd['spend']),"impressions":r0(icd['imp']),"reach":r0(icd['reach']),
    "cpm":r2(sdiv(icd['spend']*1000,icd['imp'])),"freq":r2(sdiv(icd['imp'],icd['reach'])),
    "days":sorted(set(e['day'] for e in icd['daily'])),"faturas":0,"units":0,"fat":0,"nh":0,
    "cpa":None,"roas":0,"lucro":r2(-icd['spend']),
    "daily":sorted(icd['daily'],key=lambda x:x['day'])})

# Campanhas SEM atividade no mês corrente mas COM atividade na janela histórica
# (ex.: pausadas ao virar o mês). Emitidas com hist_only=True e números do mês
# corrente zerados. O front só as inclui ao filtrar um período (usa camps_dia p/
# ROAS/vendas reais); no "Mês completo" elas são ocultadas. Sem isso, ao filtrar
# um mês encerrado a tabela de campanhas e a análise de criativos ficariam
# INCOMPLETAS (faltando campanhas ativas só naquele mês). Ver [[gerador-dados-nh]].
_emitted = {c4['name'] for c4 in campaigns_arr}
_hist_active = set(r['campaign'] for r in meta_raw + meta_raw_ads) | set(camp_day_hubla_iso.keys())
for cname, mc in CAMP_META.items():
    if cname in _emitted or cname not in _hist_active: continue
    fid += 1
    campaigns_arr.append({
        "id":str(fid),"name":cname,"prod":mc['prod'],"aud":mc['aud'],
        "creat":mc['creat'],"obj":mc['obj'],"status":mc['status'],
        "spend":0,"impressions":0,"reach":0,"cpm":0,
        "freq":r2(RE_FREQ.get(cname, PSI_FREQ.get(cname, 1.4))),
        "days":[],"faturas":0,"units":0,"fat":0,"nh":0,
        "cpa":None,"roas":0,"lucro":0,"daily":[],"hist_only":True})

print("\nCampanhas (atribuição Hubla):")
for c4 in campaigns_arr:
    if c4['obj']!='followers':
        print(f"  {c4['name'][:55]}: {c4['faturas']} vendas R${c4['fat']:.0f} ROAS={c4['roas']} spend={c4['spend']:.0f}")

# ── STEP 11: Enriquecer daily_arr ────────────────────────────────
REG_ORDER = ['Sudeste','Sul','Nordeste','Centro-Oeste','Norte','Não informado']
def _emit_orig(dd): return [{"name":orig_label(k),"fat":r2(v['fat']),"faturas":v['faturas']}
                            for k,v in dd.items() if v['fat']>0 or v['faturas']>0]
def _emit_fb(dd):   return {k:{"fat":r2(v['fat']),"faturas":v['faturas']} for k,v in dd.items()}
def _emit_reg(dd):  return [{"name":k,"fat":r2(dd.get(k,{}).get('fat',0)),"faturas":dd.get(k,{}).get('faturas',0)}
                            for k in REG_ORDER if dd.get(k,{}).get('fat',0)>0]
def _emit_pay(dd):  return [{"method":k,"count":v} for k,v in sorted(dd.items(),key=lambda x:-x[1]) if v>0]
def _emit_parc(dd): return [{"n":k,"count":v} for k,v in sorted(dd.items()) if v>0]
for _entry in daily_arr:
    _d = _entry['day']
    _entry['spend_re']   = r2(sum(r['spend'] for r in meta_raw_cur if r['campaign'] in RE_CAMPS  and int(r['date'][8:10])==_d))
    _entry['spend_psi']  = r2(sum(r['spend'] for r in meta_raw_cur if r['campaign'] in PSI_CAMPS and int(r['date'][8:10])==_d))
    _entry['faturas_re'] = day_fat_re_c[_d]
    _entry['faturas_psi']= day_fat_psi_c[_d]
    _entry['units_re']   = day_units_re_d[_d]
    _entry['units_psi']  = day_units_psi_d[_d]
    _entry['spend_ife']  = r2(sum(r['spend'] for r in meta_raw_cur if r['campaign'] in IFE_CAMPS and int(r['date'][8:10])==_d))
    _entry['faturas_ife']= day_fat_ife_c[_d]
    _entry['units_ife']  = day_units_ife_d[_d]
    _entry['prods_dia_ife'] = [{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                               for pn,pv in sorted(day_prod_ife_d[_d].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0]
    _entry['funnel_clicks_ife'] = day_funnel_ife[_d]['clicks']
    _entry['funnel_lpv_ife']    = day_funnel_ife[_d]['lpv']
    _entry['funnel_imp_ife']    = day_funnel_ife[_d]['imp']
    _entry['origins_ife']   = _emit_orig(day_orig_ife_d[_d])
    _entry['fb_split_ife']  = _emit_fb(day_fbsp_ife_d[_d])
    _entry['regioes_ife']   = _emit_reg(day_reg_ife_d[_d])
    _entry['pay_dist_ife']  = _emit_pay(day_pay_ife_d[_d])
    _entry['parc_dist_ife'] = _emit_parc(day_parc_ife_d[_d])
    _entry['ob_detail_ife'] = [{"name":k,"count":v['count'],"val":r2(v['val'])}
                               for k,v in sorted(day_ob_ife_d[_d].items(),key=lambda x:-x[1]['count']) if v['count']>0]
    # Produtos individuais do dia (para "Receita por produto" funcionar por intervalo)
    _entry['prods_dia']  = [{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                            for pn,pv in sorted(day_prod_fat_d[_d].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0]
    # Consolidado decomposto (RE/PSI como principal em toda fatura + order bumps)
    _entry['prods_dia_all'] = [{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                               for pn,pv in sorted(day_prod_all_d[_d].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0]
    # Quebra por produto restrita ao funil (donut "Receita por produto" filtrado por RE/PSI)
    _entry['prods_dia_re']  = [{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                               for pn,pv in sorted(day_prod_re_d[_d].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0]
    _entry['prods_dia_psi'] = [{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                               for pn,pv in sorted(day_prod_psi_d[_d].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0]
    # Campanhas Meta do dia (para Campanhas e Seguidores funcionarem por intervalo)
    _camp_day = defaultdict(lambda: {'spend':0.0,'imp':0,'reach':0})
    for _mr in meta_raw + meta_raw_ads:
        if int(_mr['date'][8:10]) == _d and _mr['date'][:7] == f"{PERIOD_YEAR}-{PERIOD_MONTH:02d}":
            _camp_day[_mr['campaign']]['spend'] += _mr['spend']
            _camp_day[_mr['campaign']]['imp']   += _mr['impressions']
            _camp_day[_mr['campaign']]['reach'] += _mr['reach']
    _entry['camps_dia']  = [{"name":cn,"spend":r2(cv['spend']),"impressions":r0(cv['imp']),"reach":r0(cv['reach']),
                             "fat":r2(camp_day_hubla.get(cn,{}).get(_d,{}).get('fat',0.0)),
                             "faturas":r2(camp_day_hubla.get(cn,{}).get(_d,{}).get('faturas',0))}
                            for cn,cv in _camp_day.items() if cv['spend']>0 or cv['imp']>0]
    # Funil por produto
    _entry['funnel_clicks_re']  = day_funnel_re[_d]['clicks']
    _entry['funnel_lpv_re']     = day_funnel_re[_d]['lpv']
    _entry['funnel_imp_re']     = day_funnel_re[_d]['imp']
    _entry['funnel_clicks_psi'] = day_funnel_psi[_d]['clicks']
    _entry['funnel_lpv_psi']    = day_funnel_psi[_d]['lpv']
    _entry['funnel_imp_psi']    = day_funnel_psi[_d]['imp']
    # Origem (canal de venda)
    _entry['origins'] = [{"name":orig_label(k),"fat":r2(v['fat']),"faturas":v['faturas']}
                         for k,v in day_orig_d[_d].items() if v['fat']>0 or v['faturas']>0]
    _entry['fb_split'] = {k:{"fat":r2(v['fat']),"faturas":v['faturas']} for k,v in day_fbsp_d[_d].items()}
    # Região
    _entry['regioes'] = [{"name":k,"fat":r2(day_reg_d[_d].get(k,{}).get('fat',0)),
                          "faturas":day_reg_d[_d].get(k,{}).get('faturas',0)}
                         for k in REG_ORDER if day_reg_d[_d].get(k,{}).get('fat',0)>0]
    # Pagamento e parcelamento
    _entry['pay_dist']  = [{"method":k,"count":v} for k,v in sorted(day_pay_d[_d].items(),key=lambda x:-x[1]) if v>0]
    _entry['parc_dist'] = [{"n":k,"count":v} for k,v in sorted(day_parc_d[_d].items()) if v>0]
    # Versões por funil (canal/região/pagamento/parcelamento respeitam o filtro RE/PSI)
    _entry['origins_re']   = _emit_orig(day_orig_re_d[_d]);  _entry['origins_psi']   = _emit_orig(day_orig_psi_d[_d])
    _entry['fb_split_re']  = _emit_fb(day_fbsp_re_d[_d]);    _entry['fb_split_psi']  = _emit_fb(day_fbsp_psi_d[_d])
    _entry['regioes_re']   = _emit_reg(day_reg_re_d[_d]);    _entry['regioes_psi']   = _emit_reg(day_reg_psi_d[_d])
    _entry['pay_dist_re']  = _emit_pay(day_pay_re_d[_d]);    _entry['pay_dist_psi']  = _emit_pay(day_pay_psi_d[_d])
    _entry['parc_dist_re'] = _emit_parc(day_parc_re_d[_d]);  _entry['parc_dist_psi'] = _emit_parc(day_parc_psi_d[_d])
    # OBs por produto
    _entry['ob_detail_re']  = [{"name":k,"count":v['count'],"val":r2(v['val'])}
                               for k,v in sorted(day_ob_re_d[_d].items(),key=lambda x:-x[1]['count']) if v['count']>0]
    _entry['ob_detail_psi'] = [{"name":k,"count":v['count'],"val":r2(v['val'])}
                               for k,v in sorted(day_ob_psi_d[_d].items(),key=lambda x:-x[1]['count']) if v['count']>0]
    # Tag para o dashboard saber que este é mês corrente (vs histórico)
    _entry['mes_corrente'] = True

# ── STEP 11a: Vendas do tráfego pago por funil e dia ─────────────
# Pago = canal 'facebook ads' (UTM Origem facebook/facebookads). Todo o resto é
# orgânico, inclusive a recuperação de carrinho pelo WhatsApp e as vendas sem
# UTM. O front deriva o orgânico como total − pago.
pago_by_iso = defaultdict(lambda: {f:{'fat':0.0,'faturas':0} for f in ('re','psi','ife')})
for inv in invoices_hist:
    if classify_orig(inv['src'], inv['med'], inv.get('conteudo','')) != 'facebook ads': continue
    _pb = pago_by_iso[inv['date']]
    if is_re_prod(inv['prod'])  or is_re_prod(inv['ob']):  _pb['re']['fat']  += inv['fat']; _pb['re']['faturas']  += 1
    if is_psi_prod(inv['prod']) or is_psi_prod(inv['ob']): _pb['psi']['fat'] += inv['fat']; _pb['psi']['faturas'] += 1
    if is_ife_row(inv['prod'], inv['ob']):                 _pb['ife']['fat'] += inv['fat']; _pb['ife']['faturas'] += 1
def _pago_fields(iso):
    _pb = pago_by_iso.get(iso)
    out = {}
    for f in ('re','psi','ife'):
        out['fat_pago_'+f]       = r2(_pb[f]['fat']) if _pb else 0.0
        out['faturas_pago_'+f]   = _pb[f]['faturas'] if _pb else 0
        out['abandoned_pago_'+f] = ab_pago_by_iso[f].get(iso, 0)
    return out
for _entry in daily_arr:
    _entry.update(_pago_fields(_entry['date']))

# ── STEP 11b: Prepender dias do histórico (meses anteriores) ────
# Para cada fatura de meses != mês corrente, agrega por (date) e adiciona ao daily_arr
# Os campos detalhados (origins, pay_dist, etc.) ficam vazios — só fat/nh/faturas estão
hist_invoices = [i for i in invoices_hist if not (i['year']==PERIOD_YEAR and i['month']==PERIOD_MONTH)]
hist_by_date = defaultdict(lambda: {
    'fat':0.0,'nh':0.0,'total':0.0,'faturas':0,'units':0,
    'fat_re':0.0,'fat_psi':0.0,'faturas_re':0,'faturas_psi':0,
    'units_re':0,'units_psi':0,
    'origins':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'fb_split':{'frio':{'fat':0.0,'faturas':0},'quente':{'fat':0.0,'faturas':0},'outros':{'fat':0.0,'faturas':0}},
    'regioes':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'pay_dist':defaultdict(int),
    'parc_dist':defaultdict(int),
    'ob_re':defaultdict(lambda: {'count':0,'val':0.0}),
    'ob_psi':defaultdict(lambda: {'count':0,'val':0.0}),
    'prods':defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}),
    'prods_all':defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}),
    'prods_re':defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}),
    'prods_psi':defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}),
    'origins_re':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'origins_psi':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'fb_split_re':{'frio':{'fat':0.0,'faturas':0},'quente':{'fat':0.0,'faturas':0},'outros':{'fat':0.0,'faturas':0}},
    'fb_split_psi':{'frio':{'fat':0.0,'faturas':0},'quente':{'fat':0.0,'faturas':0},'outros':{'fat':0.0,'faturas':0}},
    'regioes_re':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'regioes_psi':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'pay_dist_re':defaultdict(int),  'pay_dist_psi':defaultdict(int),
    'parc_dist_re':defaultdict(int), 'parc_dist_psi':defaultdict(int),
    'fat_ife':0.0,'faturas_ife':0,'units_ife':0,
    'ob_ife':defaultdict(lambda: {'count':0,'val':0.0}),
    'prods_ife':defaultdict(lambda: {'fat':0.0,'faturas':0,'units':0}),
    'origins_ife':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'fb_split_ife':{'frio':{'fat':0.0,'faturas':0},'quente':{'fat':0.0,'faturas':0},'outros':{'fat':0.0,'faturas':0}},
    'regioes_ife':defaultdict(lambda: {'fat':0.0,'faturas':0}),
    'pay_dist_ife':defaultdict(int), 'parc_dist_ife':defaultdict(int),
})

# Precisa de avg_re/avg_psi para estimar valor de OB (recalcular no histórico)
_re_solo_hist  = [i['fat'] for i in hist_invoices if is_re_prod(i['prod']) and not i['ob']]
_psi_solo_hist = [i['fat'] for i in hist_invoices if is_psi_prod(i['prod']) and not i['ob']]
_avg_re_hist  = sum(_re_solo_hist)/len(_re_solo_hist)   if _re_solo_hist  else 147.0
_avg_psi_hist = sum(_psi_solo_hist)/len(_psi_solo_hist) if _psi_solo_hist else 297.0
_ife_solo_hist = [i['fat'] for i in hist_invoices if is_ife_prod(i['prod']) and not i['ob']]
_avg_ife_hist = sum(_ife_solo_hist)/len(_ife_solo_hist) if _ife_solo_hist else 97.0

for inv in hist_invoices:
    p,ob_col,tot,nh,f = inv['prod'],inv['ob'],inv['fat'],inv['nh'],inv['fat']
    _hd = hist_by_date[inv['date']]
    _hd['fat']+=tot; _hd['nh']+=nh; _hd['total']+=inv['total']
    _hd['faturas']+=1; _hd['units']+=inv['items']
    prod_is_re  = is_re_prod(p);  ob_is_re  = is_re_prod(ob_col)
    prod_is_psi = is_psi_prod(p); ob_is_psi = is_psi_prod(ob_col)
    _is_re  = prod_is_re  or ob_is_re
    _is_psi = prod_is_psi or ob_is_psi
    if _is_re:
        _hd['fat_re']+=tot; _hd['faturas_re']+=1; _hd['units_re']+=inv['items']
        _accum_items(_hd['prods_re'], inv, is_re_prod)
    if _is_psi:
        _hd['fat_psi']+=tot; _hd['faturas_psi']+=1; _hd['units_psi']+=inv['items']
        _accum_items(_hd['prods_psi'], inv, is_psi_prod)
    _is_ife = is_ife_row(p, ob_col)
    if _is_ife:
        _hd['fat_ife']+=tot; _hd['faturas_ife']+=1; _hd['units_ife']+=inv['items']
        _accum_items(_hd['prods_ife'], inv, is_ife_prod)
        if is_ife_prod(p):
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_ife_prod(ob_name_clean):
                    _hd['ob_ife'][ob_name_clean]['count'] += 1
                    _hd['ob_ife'][ob_name_clean]['val']   += max(0, f - _avg_ife_hist)
        else:
            if p and not is_ife_prod(p):
                _hd['ob_ife'][p]['count'] += 1
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_ife_prod(ob_name_clean) and ob_name_clean != p:
                    _hd['ob_ife'][ob_name_clean]['count'] += 1
    # Produto individual
    _hd['prods'][p]['fat']    += tot
    _hd['prods'][p]['faturas']+= 1
    _hd['prods'][p]['units']  += inv['items']
    # Consolidado decomposto (RE>PSI>principal; bumps pelo preço de tabela)
    _accum_items_all(_hd['prods_all'], inv)
    # OB detail RE
    if _is_re:
        if prod_is_re:
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_re_prod(ob_name_clean):
                    ob_val = max(0, f - _avg_re_hist)
                    _hd['ob_re'][ob_name_clean]['count'] += 1
                    _hd['ob_re'][ob_name_clean]['val']   += ob_val
        else:  # RE como OB
            if p and not is_re_prod(p):
                _hd['ob_re'][p]['count'] += 1
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_re_prod(ob_name_clean) and ob_name_clean != p:
                    _hd['ob_re'][ob_name_clean]['count'] += 1
    # OB detail PSI
    if _is_psi:
        if prod_is_psi:
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_psi_prod(ob_name_clean):
                    ob_val = max(0, f - _avg_psi_hist)
                    _hd['ob_psi'][ob_name_clean]['count'] += 1
                    _hd['ob_psi'][ob_name_clean]['val']   += ob_val
        else:
            if p and not is_psi_prod(p):
                _hd['ob_psi'][p]['count'] += 1
            for ob_name_part in ob_col.split(','):
                ob_name_clean = ob_name_part.strip()
                if ob_name_clean and ob_name_clean.lower() not in ('none','') and not is_psi_prod(ob_name_clean) and ob_name_clean != p:
                    _hd['ob_psi'][ob_name_clean]['count'] += 1
    # Origem
    src = inv['src']
    orig = classify_orig(src, inv['med'], inv.get('conteudo',''))
    _hd['origins'][orig]['fat']+=tot; _hd['origins'][orig]['faturas']+=1
    if orig=='facebook ads':
        cl = inv['camp'].lower() if inv['camp'] else ''
        fk = 'frio' if 'frio' in cl else 'quente' if 'quente' in cl else 'outros'
        _hd['fb_split'][fk]['fat']+=tot; _hd['fb_split'][fk]['faturas']+=1
    # Região
    uf=inv['estado']
    reg=REGION_MAP.get(uf,'Não informado') if uf else 'Não informado'
    _hd['regioes'][reg]['fat']+=tot; _hd['regioes'][reg]['faturas']+=1
    # Pagamento
    pm = inv['pay_method'] or 'Sem informação'
    _hd['pay_dist'][pm]+=1
    if pm=='Cartão de Crédito':
        _hd['parc_dist'][inv['num_parcelas']]+=1
    # Versões por funil (canal/região/pagamento/parcelamento)
    if _is_re:
        _hd['origins_re'][orig]['fat']+=tot; _hd['origins_re'][orig]['faturas']+=1
        if orig=='facebook ads': _hd['fb_split_re'][fk]['fat']+=tot; _hd['fb_split_re'][fk]['faturas']+=1
        _hd['regioes_re'][reg]['fat']+=tot; _hd['regioes_re'][reg]['faturas']+=1
        _hd['pay_dist_re'][pm]+=1
        if pm=='Cartão de Crédito': _hd['parc_dist_re'][inv['num_parcelas']]+=1
    if _is_psi:
        _hd['origins_psi'][orig]['fat']+=tot; _hd['origins_psi'][orig]['faturas']+=1
        if orig=='facebook ads': _hd['fb_split_psi'][fk]['fat']+=tot; _hd['fb_split_psi'][fk]['faturas']+=1
        _hd['regioes_psi'][reg]['fat']+=tot; _hd['regioes_psi'][reg]['faturas']+=1
        _hd['pay_dist_psi'][pm]+=1
        if pm=='Cartão de Crédito': _hd['parc_dist_psi'][inv['num_parcelas']]+=1
    if _is_ife:
        _hd['origins_ife'][orig]['fat']+=tot; _hd['origins_ife'][orig]['faturas']+=1
        if orig=='facebook ads': _hd['fb_split_ife'][fk]['fat']+=tot; _hd['fb_split_ife'][fk]['faturas']+=1
        _hd['regioes_ife'][reg]['fat']+=tot; _hd['regioes_ife'][reg]['faturas']+=1
        _hd['pay_dist_ife'][pm]+=1
        if pm=='Cartão de Crédito': _hd['parc_dist_ife'][inv['num_parcelas']]+=1

# Hotmart dos meses passados → mesmo tratamento que recebe no mês corrente (STEP 6c):
# entra em faturamento/faturas/unidades, produto, canal 'hotmart', região e pagamento.
# NÃO entra em fat_re/fat_psi nem nos recortes por funil, igual ao mês corrente — esses
# recortes são de campanha Meta, e a venda Hotmart não tem UTM de anúncio. Assim o ROAS
# (fat_re ÷ spend_re) continua comparando o mesmo universo em qualquer mês.
for _hi in hotmart_hist:
    _hd = hist_by_date[_hi['date']]
    _f = _hi['fat']; _n = _hi['nh']
    _pn = _hi['prod']
    _nk = _norm_prod(_pn)
    if _nk in _prod_canon: _pn = _prod_canon[_nk]   # nome canônico (Hubla) se já existir
    else: _prod_canon[_nk] = _pn
    _hd['fat'] += _f; _hd['nh'] += _n; _hd['total'] += _f
    _hd['faturas'] += 1; _hd['units'] += 1
    _hd['prods'][_pn]['fat'] += _f
    _hd['prods'][_pn]['faturas'] += 1
    _hd['prods'][_pn]['units'] += 1
    _hd['prods_all'][_pn]['fat'] += _f
    _hd['prods_all'][_pn]['faturas'] += 1
    _hd['prods_all'][_pn]['units'] += 1
    _hd['origins']['hotmart']['fat'] += _f
    _hd['origins']['hotmart']['faturas'] += 1
    _uf = _hi['estado']
    _reg = REGION_MAP.get(_uf, 'Não informado') if _uf else 'Não informado'
    _hd['regioes'][_reg]['fat'] += _f
    _hd['regioes'][_reg]['faturas'] += 1
    _hd['pay_dist'][_hi['pay']] += 1
if hotmart_hist:
    print(f"[Hotmart] Histórico integrado ao daily[]: {len(hotmart_hist)} vendas | "
          f"fat=R${sum(h['fat'] for h in hotmart_hist):.2f}")

# Garantir que TODOS os dias com qualquer dado (vendas OU spend Meta) estejam em hist_by_date
# Inclui também os dias que só têm spend de campanhas sem aba DADOS (meta_raw_ads):
# sem isso, um dia sem venda e sem spend RE/PSI/IFE (ex.: 21–22/nov, BF26 rodando)
# sumia do daily[] e o spend dessas campanhas no camps_dia ficava subcontado.
for _iso in set(meta_by_date_iso) | {r['date'] for r in meta_raw_ads}:
    _dt_iso = parse_dt(_iso)
    if _dt_iso and (_dt_iso.year != PERIOD_YEAR or _dt_iso.month != PERIOD_MONTH):
        _ = hist_by_date[_iso]  # cria entrada vazia se não houver vendas naquele dia

# Constrói entradas do histórico e PREPENDE ao daily_arr
hist_entries = []
for date_str, h in sorted(hist_by_date.items()):
    y,m,dd = [int(x) for x in date_str.split('-')]
    # Métricas Meta Ads do dia
    _mt = meta_by_date_iso.get(date_str, {'spend':0,'spend_sales':0,'spend_re':0,'spend_psi':0,'spend_ife':0,'imp':0})
    # Funil RE/PSI do dia (clicks/LPV/imp da planilha de controle)
    _fre = day_funnel_re_iso.get(date_str, {'clicks':0,'lpv':0,'imp':0})
    _fps = day_funnel_psi_iso.get(date_str, {'clicks':0,'lpv':0,'imp':0})
    _fif = day_funnel_ife_iso.get(date_str, {'clicks':0,'lpv':0,'imp':0})
    hist_entries.append({
        "day":dd, "month":m, "year":y, "date":date_str,
        "spend":r2(_mt['spend']), "spend_sales":r2(_mt['spend_sales']),
        "impressions":r0(_mt['imp']),
        "faturas":h['faturas'], "units":h['units'],
        "fat":r2(h['fat']), "nh":r2(h['nh']),
        "abandoned":ab_by_iso.get(date_str,0),
        "checkouts":h['faturas']+ab_by_iso.get(date_str,0),
        "abandoned_re":ab_re_by_iso.get(date_str,0),
        "abandoned_psi":ab_psi_by_iso.get(date_str,0),
        "fat_re":r2(h['fat_re']), "fat_psi":r2(h['fat_psi']),
        "spend_re":r2(_mt['spend_re']), "spend_psi":r2(_mt['spend_psi']),
        "faturas_re":h['faturas_re'], "faturas_psi":h['faturas_psi'],
        "units_re":h['units_re'], "units_psi":h['units_psi'],
        "funnel_clicks_re":_fre['clicks'],"funnel_lpv_re":_fre['lpv'],"funnel_imp_re":_fre['imp'],
        "funnel_clicks_psi":_fps['clicks'],"funnel_lpv_psi":_fps['lpv'],"funnel_imp_psi":_fps['imp'],
        "abandoned_ife":ab_ife_by_iso.get(date_str,0),
        "fat_ife":r2(h['fat_ife']), "spend_ife":r2(_mt['spend_ife']),
        "faturas_ife":h['faturas_ife'], "units_ife":h['units_ife'],
        "funnel_clicks_ife":_fif['clicks'],"funnel_lpv_ife":_fif['lpv'],"funnel_imp_ife":_fif['imp'],
        "ob_detail_ife":[{"name":k,"count":v['count'],"val":r2(v['val'])}
                         for k,v in sorted(h['ob_ife'].items(),key=lambda x:-x[1]['count']) if v['count']>0],
        "prods_dia_ife":[{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                         for pn,pv in sorted(h['prods_ife'].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0],
        "origins_ife":_emit_orig(h['origins_ife']), "fb_split_ife":_emit_fb(h['fb_split_ife']),
        "regioes_ife":_emit_reg(h['regioes_ife']), "pay_dist_ife":_emit_pay(h['pay_dist_ife']),
        "parc_dist_ife":_emit_parc(h['parc_dist_ife']),
        "origins":[{"name":orig_label(k),"fat":r2(v['fat']),"faturas":v['faturas']}
                   for k,v in h['origins'].items() if v['fat']>0],
        "fb_split":{k:{"fat":r2(v['fat']),"faturas":v['faturas']} for k,v in h['fb_split'].items()},
        "regioes":[{"name":k,"fat":r2(h['regioes'][k]['fat']),"faturas":h['regioes'][k]['faturas']}
                   for k in REG_ORDER if h['regioes'].get(k,{}).get('fat',0)>0],
        "pay_dist":[{"method":k,"count":v} for k,v in sorted(h['pay_dist'].items(),key=lambda x:-x[1]) if v>0],
        "parc_dist":[{"n":k,"count":v} for k,v in sorted(h['parc_dist'].items()) if v>0],
        "ob_detail_re":[{"name":k,"count":v['count'],"val":r2(v['val'])}
                        for k,v in sorted(h['ob_re'].items(),key=lambda x:-x[1]['count']) if v['count']>0],
        "ob_detail_psi":[{"name":k,"count":v['count'],"val":r2(v['val'])}
                         for k,v in sorted(h['ob_psi'].items(),key=lambda x:-x[1]['count']) if v['count']>0],
        "prods_dia":[{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                     for pn,pv in sorted(h['prods'].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0],
        "prods_dia_all":[{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                     for pn,pv in sorted(h['prods_all'].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0],
        "prods_dia_re":[{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                        for pn,pv in sorted(h['prods_re'].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0],
        "prods_dia_psi":[{"name":pn,"fat":r2(pv['fat']),"faturas":pv['faturas'],"units":pv['units']}
                         for pn,pv in sorted(h['prods_psi'].items(),key=lambda x:-x[1]['fat']) if pv['fat']>0],
        "origins_re":_emit_orig(h['origins_re']),   "origins_psi":_emit_orig(h['origins_psi']),
        "fb_split_re":_emit_fb(h['fb_split_re']),    "fb_split_psi":_emit_fb(h['fb_split_psi']),
        "regioes_re":_emit_reg(h['regioes_re']),     "regioes_psi":_emit_reg(h['regioes_psi']),
        "pay_dist_re":_emit_pay(h['pay_dist_re']),   "pay_dist_psi":_emit_pay(h['pay_dist_psi']),
        "parc_dist_re":_emit_parc(h['parc_dist_re']),"parc_dist_psi":_emit_parc(h['parc_dist_psi']),
        "camps_dia":[{"name":mr['campaign'],"spend":r2(mr['spend']),
                      "impressions":r0(mr['impressions']),"reach":r0(mr['reach']),
                      "fat":r2(camp_day_hubla_iso.get(mr['campaign'],{}).get(date_str,{}).get('fat',0.0)),
                      "faturas":r2(camp_day_hubla_iso.get(mr['campaign'],{}).get(date_str,{}).get('faturas',0))}
                     for mr in meta_raw + meta_raw_ads if mr['date']==date_str],
        "mes_corrente":False,
        **_pago_fields(date_str),
    })

# Adiciona month/year aos entries do mês corrente também
for _entry in daily_arr:
    _entry['month'] = PERIOD_MONTH
    _entry['year']  = PERIOD_YEAR

# Prepende histórico ao daily_arr e reordena por data
daily_arr = hist_entries + daily_arr
daily_arr.sort(key=lambda x: x['date'])
print(f"[Daily] {len(daily_arr)} dias no array (histórico + mês corrente)")

def prod_week_rows(day_fat_d, day_c_d, camp_set, nh_ratio=0.94):
    rows=[]
    for wid,label,d0,d1 in [("S1",f"01–07 {MES_ABBR}",1,7),
                            ("S2",f"08–14 {MES_ABBR}",8,14),
                            ("S3",f"15–21 {MES_ABBR}",15,21),
                            ("S4",f"22–28 {MES_ABBR}",22,28),
                            ("S5",f"29–{DAYS_MONTH} {MES_ABBR}",29,DAYS_MONTH)]:
        wf=sum(day_fat_d[d] for d in range(d0,d1+1))
        wc=sum(day_c_d[d]   for d in range(d0,d1+1))
        ws=sum(r['spend'] for r in meta_raw_cur if r['campaign'] in camp_set and d0<=int(r['date'][8:10])<=d1)
        w_nh=r2(wf*nh_ratio)
        w_lucro=r2(w_nh-ws)
        w_imp=r0(sum(r['impressions'] for r in meta_raw_cur if r['campaign'] in camp_set and d0<=int(r['date'][8:10])<=d1))
        rows.append({"id":wid,"label":label,"d0":d0,"d1":d1,"spend":r2(ws),"fat":r2(wf),
                     "faturas":wc,"nh":w_nh,"lucro":w_lucro,"impressions":w_imp,
                     "has_data":wf>0 or ws>0})
    return rows

re_benchmarks={
    "ticket":147,"ctr":{"bom":0.8,"media":0.5,"gargalo":0.5},
    "connect":{"bom":90,"media":80,"gargalo":80},"initiate":{"bom":7.5,"media":5,"gargalo":5},
    "pagamento":{"bom":55,"media":45,"gargalo":45},"conversao":{"bom":5.0,"media":3.0,"gargalo":3.0}
}
# IFE: ticket baixo (ticket médio real do funil), parâmetros de funil iguais aos do RE.
ife_benchmarks={
    "ticket":round(ife_ticket) if ife_ticket else 97,"ctr":{"bom":0.8,"media":0.5,"gargalo":0.5},
    "connect":{"bom":90,"media":80,"gargalo":80},"initiate":{"bom":7.5,"media":5,"gargalo":5},
    "pagamento":{"bom":55,"media":45,"gargalo":45},"conversao":{"bom":5.0,"media":3.0,"gargalo":3.0}
}
psi_benchmarks={
    "ticket":297,"ctr":{"bom":0.8,"media":0.5,"gargalo":0.5},
    "connect":{"bom":90,"media":80,"gargalo":80},"initiate":{"bom":7.5,"media":5,"gargalo":5},
    "pagamento":{"bom":55,"media":45,"gargalo":45},"conversao":{"bom":5.0,"media":3.0,"gargalo":3.0}
}

# ── Per-product OB detail arrays ──────────────────────────────────
re_ob_detail_arr  = sorted([{"name":k,"count":v['count'],"val":r2(v['val'])} for k,v in re_ob_names_detail.items()], key=lambda x:-x['val'])
psi_ob_detail_arr = sorted([{"name":k,"count":v['count'],"val":r2(v['val'])} for k,v in psi_ob_names_detail.items()], key=lambda x:-x['val'])
ife_ob_detail_arr = sorted([{"name":k,"count":v['count'],"val":r2(v['val'])} for k,v in ife_ob_names_detail.items()], key=lambda x:-x['val'])

# ── Per-product payment/installment arrays ────────────────────────
def mk_pay_dist(counts, total):
    if not total: return []
    return [{"method":k,"count":v,"pct":r2(v/total*100)} for k,v in sorted(counts.items(),key=lambda x:-x[1])]

def mk_parc_arr(dist, cc_total):
    if not cc_total: return []
    return [{"n":k,"count":v,"pct":r2(v/cc_total*100)} for k,v in sorted(dist.items())]

re_pay_main_total  = sum(re_pay_counts.values())  or 1
psi_pay_main_total = sum(psi_pay_counts.values()) or 1
re_pay_dist   = mk_pay_dist(re_pay_counts,  re_pay_main_total)
psi_pay_dist  = mk_pay_dist(psi_pay_counts, psi_pay_main_total)
re_parc_arr   = mk_parc_arr(re_parc_dist,   re_pay_counts.get('Cartão de Crédito', 0))
psi_parc_arr  = mk_parc_arr(psi_parc_dist,  psi_pay_counts.get('Cartão de Crédito', 0))
ife_pay_dist  = mk_pay_dist(ife_pay_counts, sum(ife_pay_counts.values()) or 1)
ife_parc_arr  = mk_parc_arr(ife_parc_dist,  ife_pay_counts.get('Cartão de Crédito', 0))

products_paid={
    "RE":{"code":"RE","spend":r2(re_sp),"impressions":r0(re_imp_m),"reach":r0(re_reach_m),
          "faturas":re_count,"units":re_units,"fat":r2(re_fat),"nh":r2(re_nh),"total":r2(re_total),"ob":re_ob,
          "cpa":re_cpa_v,"roas":re_roas_v,"roas_nh":re_roas_nh,"lucro":re_lucro,"roi":re_roi,
          "ticket":re_ticket,"cpm":r2(re_cpm_m),"abandoned":ab_re,"checkouts":re_checkouts,"compras":re_count,
          "funnel_clicks":re_clicks,"funnel_lpv":re_lpv,"funnel_ctr":re_ctr,"funnel_cpc":re_cpc,
          "funnel_source":"planilha","conv_checkout":sdiv(re_count*100,re_checkouts),
          "weeks":prod_week_rows(day_fat_re,day_fat_re_c,RE_CAMPS,nh_ratio=(re_nh/re_fat if re_fat else 0.94)),
          "benchmarks":re_benchmarks,
          "pay_dist":re_pay_dist,"parc_dist":re_parc_arr,
          "ob_val":r2(re_ob_val_total),"ob_detail":re_ob_detail_arr},
    "PSI":{"code":"PSI","spend":r2(psi_sp),"impressions":r0(psi_imp_m),"reach":r0(psi_reach_m),
           "faturas":psi_count,"units":psi_units,"fat":r2(psi_fat),"nh":r2(psi_nh),"total":r2(psi_total),"ob":psi_ob,
           "cpa":psi_cpa_v,"roas":psi_roas_v,"roas_nh":psi_roas_nh,"lucro":psi_lucro,"roi":psi_roi,
           "ticket":psi_ticket,"cpm":r2(psi_cpm_m),"abandoned":ab_psi,"checkouts":psi_checkouts,"compras":psi_count,
           "funnel_clicks":psi_clicks,"funnel_lpv":psi_lpv,"funnel_ctr":psi_ctr,"funnel_cpc":psi_cpc,
           "funnel_source":"planilha","conv_checkout":sdiv(psi_count*100,psi_checkouts),
           "weeks":prod_week_rows(day_fat_psi,day_fat_psi_c,PSI_CAMPS,nh_ratio=(psi_nh/psi_fat if psi_fat else 0.94)),
           "benchmarks":psi_benchmarks,
           "pay_dist":psi_pay_dist,"parc_dist":psi_parc_arr,
           "ob_val":r2(psi_ob_val_total),"ob_detail":psi_ob_detail_arr},
    "IFE":{"code":"IFE","spend":r2(ife_sp),"impressions":r0(ife_imp_m),"reach":r0(ife_reach_m),
           "faturas":ife_count,"units":ife_units,"fat":r2(ife_fat),"nh":r2(ife_nh),"total":r2(ife_total),"ob":ife_ob,
           "cpa":ife_cpa_v,"roas":ife_roas_v,"roas_nh":ife_roas_nh,"lucro":ife_lucro,"roi":ife_roi,
           "ticket":ife_ticket,"cpm":r2(ife_cpm_m),"abandoned":ab_ife,"checkouts":ife_checkouts,"compras":ife_count,
           "funnel_clicks":ife_clicks,"funnel_lpv":ife_lpv,"funnel_ctr":ife_ctr,"funnel_cpc":ife_cpc,
           "funnel_source":"planilha" if _ife_csvs else "estimado","conv_checkout":sdiv(ife_count*100,ife_checkouts),
           "weeks":prod_week_rows(day_fat_ife,day_fat_ife_c,IFE_CAMPS,nh_ratio=(ife_nh/ife_fat if ife_fat else 0.94)),
           "benchmarks":ife_benchmarks,
           "pay_dist":ife_pay_dist,"parc_dist":ife_parc_arr,
           "ob_val":r2(ife_ob_val_total),"ob_detail":ife_ob_detail_arr}
}

# ── STEP 12: Origins, products, regions ──────────────────────────
def _orig_entry(key):
    v=origins_map[key]
    return {"name":orig_label(key),"faturas":v['faturas'],
            "fat":r2(v['fat']),"nh":r2(v['nh'])}
# Facebook primeiro; depois Instagram subdividido (Bio/Stories/Direct/orgânico,
# só os que tiveram venda no mês); WhatsApp; em seguida QUALQUER canal novo
# (origem real não-mapeada, ex.: TheMembers) — automático, ordenado por
# faturamento; por fim Hotmart e Sem origem como baldes finais.
_KNOWN_ORIG = {'facebook ads','instagram_bio','instagram_stories',
               'instagram_direct','instagram','whatsapp','whatsapp_carrinho','hotmart','sem origem'}
origins_arr=[_orig_entry('facebook ads')]
for _igk in ('instagram_bio','instagram_stories','instagram_direct','instagram'):
    if origins_map[_igk]['faturas']>0 or origins_map[_igk]['fat']>0:
        origins_arr.append(_orig_entry(_igk))
if origins_map['whatsapp']['faturas']>0 or origins_map['whatsapp']['fat']>0:
    origins_arr.append(_orig_entry('whatsapp'))   # WhatsApp sem UTM Conteúdo
# ações do WhatsApp (UTM Conteúdo), maior receita primeiro
for _wk in sorted([k for k,v in origins_map.items() if k.startswith('whatsapp:') and (v['fat']>0 or v['faturas']>0)],
                  key=lambda k:-origins_map[k]['fat']):
    origins_arr.append(_orig_entry(_wk))
if origins_map['whatsapp_carrinho']['faturas']>0 or origins_map['whatsapp_carrinho']['fat']>0:
    origins_arr.append(_orig_entry('whatsapp_carrinho'))
# canais NOVOS detectados na base (aparecem sozinhos, sem editar o gerador)
_extra_orig=[k for k,v in origins_map.items()
             if k not in _KNOWN_ORIG and not k.startswith('whatsapp:') and (v['fat']>0 or v['faturas']>0)]
# agrupa as ações do mesmo canal (gaio:*, themembers:*) e ordena canal → ação por receita
_base_fat=defaultdict(float)
for _k in _extra_orig: _base_fat[_k.split(':')[0]] += origins_map[_k]['fat']
_extra_orig.sort(key=lambda k:(-_base_fat[k.split(':')[0]], k.split(':')[0], -origins_map[k]['fat']))
for _k in _extra_orig:
    origins_arr.append(_orig_entry(_k))
if _extra_orig:
    print(f"[Canais] {len(_extra_orig)} canal(is) novo(s) detectado(s) na base: "
          + ', '.join(f"{orig_label(k)} (R${origins_map[k]['fat']:,.0f}, {origins_map[k]['faturas']}v)" for k in _extra_orig))
origins_arr += [_orig_entry('hotmart'),_orig_entry('sem origem')]
products_arr=[{"name":p,"faturas":prod_fat_c[p],"fat":r2(prod_fat[p]),"units":prod_units_d[p],
               "recorrente":('Turma 09' in p),
               "plataforma": "hotmart" if p in hotmart_by_prod and p not in [k for k in prod_fat if prod_fat[k]>0 and k not in hotmart_by_prod] else "hubla"}
              for p in sorted(prod_fat,key=lambda x:-prod_fat[x])]

reg_order=['Sudeste','Sul','Nordeste','Centro-Oeste','Norte','Não informado']
regioes_arr=[{"name":r,"faturas":reg_count[r],"fat":r2(reg_fat[r])} for r in reg_order if reg_count[r]>0]
estados_arr=[{"uf":s,"faturas":state_count[s],"fat":r2(state_fat[s])}
             for s in sorted(state_fat,key=lambda x:-state_fat[x])]

# ── STEP 13: Followers ─────────────────────────────────────────
icd2=meta_by_camp[INSTA_CAMP]
followers_obj={
    "id":"120241138795630031","name":INSTA_CAMP,
    "spend":r2(icd2['spend']),"impressions":r0(icd2['imp']),"reach":r0(icd2['reach']),
    "cpm":r2(sdiv(icd2['spend']*1000,icd2['imp'])),"freq":r2(sdiv(icd2['imp'],icd2['reach'])),
    "days":DAYS_ELAPSED,"pct_invest":r2(icd2['spend']/total_meta_spend*100),
    "cost_per_1k_reach":r2(icd2['spend']/icd2['reach']*1000) if icd2['reach'] else 0,
    "daily":sorted(icd2['daily'],key=lambda x:x['day']),
    "weeks":[{"id":w["id"],"label":w["label"],
              "spend":r2(sum(r['spend'] for r in meta_raw_cur if r['campaign']==INSTA_CAMP and w['d0']<=int(r['date'][8:10])<=w['d1'])),
              "impressions":r0(sum(r['impressions'] for r in meta_raw_cur if r['campaign']==INSTA_CAMP and w['d0']<=int(r['date'][8:10])<=w['d1'])),
              "has_data":any(r['campaign']==INSTA_CAMP and w['d0']<=int(r['date'][8:10])<=w['d1'] for r in meta_raw_cur)}
             for w in weeks]
}

# ── STEP 14: Payment & installments ──────────────────────────────
payment_dist=[{"method":k,"count":v,"pct":r2(v/total_faturas*100)} for k,v in sorted(pay_counts.items(),key=lambda x:-x[1])]
parc_arr=[{"n":k,"count":v,"pct":r2(v/pay_counts.get('Cartão de Crédito',1)*100)} for k,v in sorted(parc_dist.items())]

# ── STEP 15: OB detail ────────────────────────────────────────────
ob_detail_arr=sorted([{"name":k,"count":v['count'],"val":r2(v['val'])} for k,v in ob_names_detail.items()],key=lambda x:-x['val'])

# ── STEP 16: Insights ─────────────────────────────────────────────
def camp_label(name):
    parts = re.findall(r'\[([^\]]+)\]', name)
    if len(parts) >= 2:
        prod_tag = parts[0]
        attrs = [p for p in parts[1:] if p.lower() not in ('compra','validação','teste criativos','initiate checkout','abo')]
        return f"{prod_tag} · {' · '.join(attrs)}" if attrs else f"{prod_tag} · {parts[1]}"
    return name.split(' - ')[0].strip()

w4 = next((w for w in weeks if w['id']=='S4'), None)
w3 = next((w for w in weeks if w['id']=='S3'), None)
w2 = next((w for w in weeks if w['id']=='S2'), None)

# Dias com dados em S4 (dinâmico)
s4_end_day   = min(DAYS_ELAPSED, 28)
s4_days      = max(0, s4_end_day - 21)
s4_range_str = f"22–{s4_end_day}/{MES_ABBR}" if s4_days > 0 else f"22–28/{MES_ABBR}"

re_cpm_atual = r2(sdiv(re_sp * 1000, re_imp_m))

best_camp = max((c5 for c5 in campaigns_arr if c5['status']=='ACTIVE' and c5['obj']=='sales' and c5['faturas']>0),
                key=lambda x: x['roas'], default=None)
worst_freq_camp = max((c5 for c5 in campaigns_arr if c5['status']=='ACTIVE' and c5['obj']=='sales' and c5['spend']>500),
                      key=lambda x: x['freq'], default=None)

insights = []

# 1. Tendência S3→S4
if w3 and w4 and w3['faturas'] > 0 and w4['fat'] > 0:
    if w4['roas'] >= 5.0:
        insights.append({
            "level":"positivo","icon":"star","tag":"MELHOR SEMANA",
            "title":f"Semana 4 ({s4_range_str}): ROAS {w4['roas']:.1f}x e CPA R${w4['cpa']:.0f} — performance crescente",
            "body": f"Os {s4_days} dias de {s4_range_str} já entregaram R${w4['fat']:,.0f} com R${w4['spend_sales']:,.0f} investidos (ROAS {w4['roas']:.1f}x). CPA caiu de R${w3['cpa']:.0f} (S3) para R${w4['cpa']:.0f} — eficiência crescente. Sinal para aumentar orçamento gradualmente: +15–20% a cada 2–3 dias enquanto ROAS ≥ 4x."
        })
    else:
        insights.append({
            "level":"positivo","icon":"trending-up","tag":"BOM RITMO",
            "title":f"Semana 4 ({s4_range_str}): ROAS {w4['roas']:.1f}x e {w4['faturas']} vendas em {s4_days} dias",
            "body": f"Dias {s4_range_str}: R${w4['fat']:,.0f} faturados com R${w4['spend_sales']:,.0f} investidos. CPA R${w4['cpa']:.0f}. Se mantiver o ritmo, semana completa estimada em ~R${int(w4['fat']/max(s4_days,1)*7):,}."
        })

# 2. Melhor campanha ativa
if best_camp and best_camp['roas'] >= 2.0:
    lbl = camp_label(best_camp['name'])
    freq_alert = " Frequência ainda controlada." if best_camp['freq'] < 1.6 else f" Atenção: freq {best_camp['freq']:.2f} — monitorar saturação."
    insights.append({
        "level":"positivo","icon":"star","tag":"ESCALAR AGORA",
        "title":f"{lbl}: ROAS {best_camp['roas']:.2f}x — candidata ao escalonamento",
        "body": f"R${best_camp['spend']:,.0f} investidos geraram R${best_camp['fat']:,.0f} ({best_camp['faturas']} vendas) com ROAS {best_camp['roas']:.2f}x.{freq_alert} Aumentar 15-20% do orçamento a cada 2-3 dias enquanto ROAS ≥ 3x."
    })

# 3. Saturação de frequência
if worst_freq_camp and worst_freq_camp.get('freq',0) >= 1.6:
    c5 = worst_freq_camp
    insights.append({
        "level":"atencao","icon":"image","tag":"SATURAÇÃO",
        "title":f"Freq {c5['freq']:.2f} em '{camp_label(c5['name'])}' — renovar criativos",
        "body": f"Com R${c5['spend']:,.0f} investidos e freq {c5['freq']:.2f} (limiar ≥ 1.5), CTR tende a cair e CPM a subir. Preparar 3-5 novos criativos e substituir antes que a performance caia."
    })

# 4. RE vs PSI comparativo
if re_count > 0 and psi_count > 0:
    if re_roas_v > psi_roas_v:
        insights.append({
            "level":"info","icon":"funnel","tag":"PORTFÓLIO",
            "title":f"RE lidera: ROAS {re_roas_v:.2f}x vs PSI {psi_roas_v:.2f}x — priorizar alocação no RE",
            "body": f"Regulando as Emoções gerou R${re_fat:,.0f} ({re_count} vendas, ticket R${re_ticket:.0f}) vs PSI08 R${psi_fat:,.0f} ({psi_count} vendas, ticket R${psi_ticket:.0f}). Dado o ROAS superior do RE, concentrar escala no RE enquanto testa novas campanhas PSI."
        })
    else:
        insights.append({
            "level":"info","icon":"funnel","tag":"PORTFÓLIO",
            "title":f"PSI lidera com ROAS {psi_roas_v:.2f}x — avaliar reabertura de campanhas",
            "body": f"PSI08: R${psi_fat:,.0f} em {psi_count} vendas (ticket R${psi_ticket:.0f}). RE: R${re_fat:,.0f} em {re_count} vendas (ticket R${re_ticket:.0f}). Considerar reabertura de campanhas PSI com novos criativos."
        })

# 5. PSI parado com ROAS comprovado
if psi_roas_v >= 2.0 and psi_count > 0:
    any_psi_active = any(c5['status']=='ACTIVE' and c5['prod']=='PSI' for c5 in campaigns_arr)
    if not any_psi_active:
        insights.append({
            "level":"atencao","icon":"dollar","tag":"PSI — REATIVAR",
            "title":f"PSI parado com ROAS {psi_roas_v:.2f}x comprovado — reativar para ampliar faturamento",
            "body": f"O PSI08 gerou R${psi_fat:,.0f} com ROAS {psi_roas_v:.2f}x e ticket médio de R${psi_ticket:.0f}. Reativar com R$30-50/dia, novos criativos e verificação de UTMs."
        })

# 6. OB performance
if ob_count > 0 and ob_val_total > 0:
    ob_rate = sdiv(ob_count * 100, total_faturas)
    ob_fat_pct = sdiv(ob_val_total * 100, total_fat)
    insights.append({
        "level":"positivo","icon":"plus","tag":"ORDER BUMP",
        "title":f"Order Bumps adicionam +{ob_fat_pct:.0f}% ao faturamento — {ob_count} compras complementares",
        "body": f"{ob_count} order bumps aceitos em {total_faturas} faturas ({ob_rate:.1f}% de adesão), adicionando R${ob_val_total:,.0f} ao faturamento."
    })

# 7. Carrinho abandonado
if total_ab > 0:
    conv_cart = sdiv(total_faturas * 100, total_checkouts)
    cart_loss = r2(total_ab * ticket_med)
    insights.append({
        "level":"atencao","icon":"cart","tag":"RECUPERAÇÃO",
        "title":f"{total_ab} carrinhos abandonados — R${cart_loss:,.0f} em receita potencial",
        "body": f"Taxa de conversão do checkout: {conv_cart:.1f}% ({total_faturas} compras / {total_checkouts} checkouts). Sequência de WhatsApp + e-mail em 1h-24h pode recuperar 15-30% dos leads."
    })

# 8. CPM
if re_cpm_atual > 25:
    insights.append({
        "level":"atencao","icon":"trending-down","tag":"CPM ALTO",
        "title":f"CPM médio do RE em R${re_cpm_atual:.0f} — eficiência de entrega abaixo do ideal",
        "body": f"CPM acima de R$25 indica competição no leilão ou fadiga criativa. Testar criativos novos, revisar públicos."
    })
elif re_cpm_atual < 20:
    insights.append({
        "level":"positivo","icon":"cash","tag":"CPM EFICIENTE",
        "title":f"CPM médio do RE em R${re_cpm_atual:.0f} — custo de entrega eficiente",
        "body": f"CPM abaixo de R$20 indica boa relevância. Aproveitar para escalar 15-20%/semana."
    })

# 9. Margem
margem = sdiv(total_nh * 100, total_fat)
insights.append({
    "level":"info","icon":"profit","tag":"MARGEM",
    "title":f"Margem líquida (após Hubla): {margem:.1f}% — R${total_nh:,.0f} de {total_faturas} vendas",
    "body": f"De R${total_fat:,.0f} faturados, R${total_nh:,.0f} chega líquido (margem {margem:.1f}%). Com R${total_sales_spend:,.0f} em mídia, o lucro operacional é R${lucro_tot:,.0f} (ROI {roi_tot:.0f}%). Para cada R$1 investido, retornam R${roas_sales:.2f}."
})

print(f"\n[Insights] {len(insights)} gerados")
for ins in insights:
    print(f"  [{ins['level'].upper():8s}] {ins['title'][:70]}")

# ── STEP 16b: Anúncios (ad-level CSV — opcional) ─────────────────
# Detecta qualquer CSV em BASE_DATA que contenha a coluna 'Ad name'
import glob as _glob, os as _os
ads_arr = []
_ad_files = sorted(_glob.glob(_os.path.join(BASE_DATA, '*.csv')))
_AD_COLS_EN = {'ad name','ad_name'}
_AD_FILE = None
for _af in _ad_files:
    try:
        with open(_af, encoding='utf-8') as _f:
            _hdr = [h.strip().lower() for h in _f.readline().split(',')]
        if any(h in _AD_COLS_EN for h in _hdr):
            _AD_FILE = _af; break
    except: pass

if _AD_FILE:
    print(f"[Anúncios] Arquivo detectado: {_os.path.basename(_AD_FILE)}")
    # _has_day_col: True quando o CSV tem coluna Day (permite breakdown diário)
    with open(_AD_FILE, encoding='utf-8') as _f:
        _hdr_check = [h.strip().lower() for h in _f.readline().split(',')]
    _has_day_col = 'day' in _hdr_check

    def _base_name(name):
        return re.sub(r'\s*[—\-]{1,2}\s*C[oó]pia.*$', '', str(name).strip()).strip()

    # Map: (camp, ad_base) → {totals, daily:[]}
    _ads_map = defaultdict(lambda: {'spend':0.0,'impressions':0,'clicks':0,'lpv':0,
                                     'reach':0,'cpm_x_imp':0.0,'names':set(),'daily':[]})
    with open(_AD_FILE, encoding='utf-8') as _f:
        _rd = csv.DictReader(_f)
        for _row in _rd:
            _ad_name  = (_row.get('Ad name') or _row.get('Ad Name') or _row.get('ad name') or '').strip()
            _camp_name = (_row.get('Campaign name') or _row.get('Campaign Name') or '').strip()
            if not _ad_name: continue
            # NÃO renomear para _ad_base: isso sobrescreveria a função _ad_base()
            # usada pelo _ad_key() no join com ad_day_hubla mais abaixo.
            _abase = _base_name(_ad_name)
            _key = (_camp_name, _abase)
            _sp  = n(_row.get('Amount Spent','0'))
            _imp = r0(n(_row.get('Impressions','0')))
            _cl  = r0(n(_row.get('Link Clicks','0')))
            _lp  = r0(n(_row.get('Landing Page Views','0')))
            _rc  = r0(n(_row.get('Reach','0')))
            _cpm = n(_row.get('CPM (Cost per 1,000 Impressions)','0'))
            _date_iso = ''
            if _has_day_col:
                _dt2 = parse_day_col((_row.get('Day') or _row.get('day') or ''))
                if _dt2: _date_iso = _dt2.strftime('%Y-%m-%d')
                # Filtra pela janela histórica (não pelo mês corrente!)
                if _dt2 and not (HIST_START <= _dt2.replace(hour=0,minute=0,second=0) <= HIST_END):
                    continue
            _ads_map[_key]['spend']       += _sp
            _ads_map[_key]['impressions'] += _imp
            _ads_map[_key]['clicks']      += _cl
            _ads_map[_key]['lpv']         += _lp
            _ads_map[_key]['reach']       += _rc
            _ads_map[_key]['cpm_x_imp']   += _cpm * _imp
            _ads_map[_key]['names'].add(_ad_name)
            if _date_iso:
                _ads_map[_key]['daily'].append({
                    'date':_date_iso,'spend':r2(_sp),'impressions':_imp,
                    'clicks':_cl,'lpv':_lp,'reach':_rc,'cpm':r2(_cpm),
                })

    for (_camp, _aname), _v in sorted(_ads_map.items(), key=lambda x: -x[1]['spend']):
        _sp  = r2(_v['spend']); _imp = _v['impressions']
        _rc  = _v['reach'];     _cl  = _v['clicks']; _lp = _v['lpv']
        _cpm = r2(_v['cpm_x_imp']/_imp) if _imp else 0
        _freq = r2(_imp/_rc) if _rc else 0
        _ctr  = r2(_cl/_imp*100) if _imp else 0
        _cpc  = r2(_sp/_cl)      if _cl  else 0
        _lpvr = r2(_lp/_cl*100)  if _cl  else 0
        _copies = len(_v['names']) - 1
        # Consolida daily por data (cópias fundidas geram >1 entrada/data) e
        # anexa a receita/vendas REAIS atribuídas por UTM de anúncio (ad_day_hubla).
        _adh = ad_day_hubla.get((_camp, _ad_key(_aname)), {})
        _byd = {}
        for _e in _v['daily']:
            _k = _e['date']
            if _k not in _byd: _byd[_k] = {'spend':0.0,'impressions':0,'clicks':0,'lpv':0,'reach':0,'cpm_x_imp':0.0}
            _byd[_k]['spend']      += _e['spend'];       _byd[_k]['impressions'] += _e['impressions']
            _byd[_k]['clicks']     += _e['clicks'];      _byd[_k]['lpv']         += _e['lpv']
            _byd[_k]['reach']      += _e['reach'];       _byd[_k]['cpm_x_imp']   += _e['cpm']*_e['impressions']
        # União das datas: mídia (_byd) + datas que só têm VENDA (_adh). Um anúncio
        # pode vender num dia em que não veiculou — a pessoa clica num dia e paga
        # no outro, e a data da fatura é a do pagamento. Percorrer só _byd descartava
        # essas vendas do array diário (o total do anúncio, somado de _adh, já as
        # tinha), então a tabela filtrada por período mostrava menos vendas que a
        # aba Campanhas. Dias só-venda entram com mídia zerada.
        _ZERO = {'spend':0.0,'impressions':0,'clicks':0,'lpv':0,'reach':0,'cpm_x_imp':0.0}
        _daily = []
        for _k in sorted(set(_byd) | set(_adh)):
            _eb = _byd.get(_k, _ZERO); _di = _adh.get(_k, {})
            _daily.append({'date':_k,'spend':r2(_eb['spend']),'impressions':_eb['impressions'],
                'clicks':_eb['clicks'],'lpv':_eb['lpv'],'reach':_eb['reach'],
                'cpm':r2(_eb['cpm_x_imp']/_eb['impressions']) if _eb['impressions'] else 0,
                'fat':r2(_di.get('fat',0.0)),'faturas':_di.get('faturas',0)})
        # Totais reais do anúncio (mesma janela do spend acumulado = histórica)
        _fat = r2(sum(vv['fat'] for vv in _adh.values()))
        _fc  = sum(vv['faturas'] for vv in _adh.values())
        _roas = r2(_fat/_sp) if _sp else 0
        ads_arr.append({
            "campaign":    _camp,  "name": _aname,
            "spend":       _sp,    "impressions": _imp,
            "reach":       _rc,    "freq": _freq,
            "cpm":         _cpm,   "clicks": _cl,
            "ctr":         _ctr,   "cpc": _cpc,
            "lpv":         _lp,    "lpv_rate": _lpvr,
            "fat":         _fat,   "faturas": _fc, "roas": _roas,
            "merged":      _copies > 0,
            "copies_count":_copies,
            # Daily breakdown (1 entrada/data, com fat/faturas reais) — filtro por período
            "daily":       _daily,
        })
    print(f"[Anúncios] {len(ads_arr)} anúncios únicos | "
          f"{sum(len(a['daily']) for a in ads_arr)} registros diários")
else:
    print("[Anúncios] Nenhum CSV com coluna 'Ad name' encontrado — ads: []")

# ── STEP 17: Assemble JSON ────────────────────────────────────────
ob_by_prod = {}
for p5 in products_arr:
    key = 'RE' if is_re_prod(p5['name']) else ('PSI' if is_psi_prod(p5['name']) else 'OUTROS')
    ob_by_prod.setdefault(key,[]).append(p5)

out = {
    "period": {
        "start": PERIOD_START.strftime('%Y-%m-%d'), "end": PERIOD_END.strftime('%Y-%m-%d'),
        "label": PERIOD_LABEL,
        "days_elapsed": DAYS_ELAPSED, "days_month": DAYS_MONTH
    },
    "_v": int(time.time()*1000),
    "totals": {
        "spend":         r2(total_meta_spend),
        "spend_sales":   r2(total_sales_spend),
        "spend_insta":   r2(total_insta_spend),
        "impressions":   r0(total_meta_imp),
        "impressions_sales": r0(total_sales_imp),
        "fat":           r2(total_fat),
        "total":         r2(total_total),
        "nh":            r2(total_nh),
        "hubla_fee":     r2(hubla_fee),
        "faturas":       total_faturas,
        "units":         total_units,
        "abandoned":     total_ab,
        "checkouts":     total_checkouts,
        "ob_count":      ob_count,
        "ob_val":        r2(ob_val_total),
        "fat_with_ob":   ob_pedidos,
        "cpa":           r2(cpa_tot),
        "roas":          r2(roas_geral),
        "roas_sales":    r2(roas_sales),
        "lucro":         r2(lucro_tot),
        "roi":           r2(roi_tot),
        "ticket":        r2(ticket_med),
        "conv_checkout": r2(conv_checkout),
    },
    "daily":         daily_arr,
    "weeks":         weeks,
    "products_paid": products_paid,
    "campaigns":     campaigns_arr,
    "ads":           ads_arr,
    "followers":     followers_obj,
    "origins":       origins_arr,
    "products":      products_arr,
    "regioes":       regioes_arr,
    "estados":       estados_arr,
    "payment_dist":  payment_dist,
    "parc_dist":     parc_arr,
    "ob_detail":     ob_detail_arr,
    "insights":      insights,
    "fb_split":      fb_split,
}

# ── STEP 17b: Auto-validação ─────────────────────────────────────
# Verifica consistência antes de salvar. Se algo crítico estiver errado,
# aborta com sys.exit() para evitar publicar dados quebrados.
import sys

validation = {
    "period_label": PERIOD_LABEL,
    "period_start": PERIOD_START.strftime('%Y-%m-%d'),
    "period_end":   PERIOD_END.strftime('%Y-%m-%d'),
    "generated_at": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
    "checks": [],
    "warnings": [],
}

def vcheck(name, ok, expected=None, got=None, critical=False):
    validation["checks"].append({
        "name": name, "ok": bool(ok),
        "expected": expected, "got": got, "critical": critical
    })
    icon = "✓" if ok else ("❌" if critical else "⚠️")
    detail = ""
    if expected is not None or got is not None:
        detail = f" (esperado={expected}, obtido={got})"
    print(f"  {icon} {name}{detail}")
    return ok

print("\n🔍 Auto-validação:")

# 1. Período válido
vcheck("Período cobre mês corrente",
       PERIOD_START.month == PERIOD_MONTH and PERIOD_START.year == PERIOD_YEAR,
       critical=True)

# 2. Faturas do mês corrente coincidem com invoices
hubla_re = sum(1 for i in invoices if is_re_prod(i['prod']) or is_re_prod(i['ob']))
hubla_psi= sum(1 for i in invoices if is_psi_prod(i['prod']) or is_psi_prod(i['ob']))
vcheck(f"Faturas RE (XLSX → JSON)", re_count == hubla_re,
       expected=hubla_re, got=re_count, critical=True)
vcheck(f"Faturas PSI (XLSX → JSON)", psi_count == hubla_psi,
       expected=hubla_psi, got=psi_count, critical=True)

# 3. Faturamento RE/PSI bate com soma do Valor do produto das invoices (sem juros)
hubla_re_fat  = round(sum(i['fat'] for i in invoices if is_re_prod(i['prod']) or is_re_prod(i['ob'])), 2)
hubla_psi_fat = round(sum(i['fat'] for i in invoices if is_psi_prod(i['prod']) or is_psi_prod(i['ob'])), 2)
vcheck(f"Faturamento RE bruto", abs(round(re_fat,2) - hubla_re_fat) < 0.01,
       expected=hubla_re_fat, got=round(re_fat,2), critical=True)
vcheck(f"Faturamento PSI bruto", abs(round(psi_fat,2) - hubla_psi_fat) < 0.01,
       expected=hubla_psi_fat, got=round(psi_fat,2), critical=True)
hubla_ife     = sum(1 for i in invoices if is_ife_row(i['prod'], i['ob']))
hubla_ife_fat = round(sum(i['fat'] for i in invoices if is_ife_row(i['prod'], i['ob'])), 2)
vcheck(f"Faturas IFE (XLSX → JSON)", ife_count == hubla_ife,
       expected=hubla_ife, got=ife_count, critical=True)
vcheck(f"Faturamento IFE bruto", abs(round(ife_fat,2) - hubla_ife_fat) < 0.01,
       expected=hubla_ife_fat, got=round(ife_fat,2), critical=True)

# 4. Daily array não está vazio (a menos que seja dia 1 com 0 dados — ok)
vcheck(f"daily[] tem entradas", len(daily_arr) > 0)

# 5. Mês corrente está representado no daily[] mesmo que com 0 dados
days_cur = [d for d in daily_arr if d.get('year')==PERIOD_YEAR and d.get('month')==PERIOD_MONTH]
if not days_cur and DAYS_ELAPSED > 0:
    validation["warnings"].append(
        f"daily[] não tem dias do mês corrente (PERIOD={PERIOD_LABEL}). "
        "Pode ser dia 1 sem vendas — não é erro crítico.")

# 6. Sanity check: totals batem com soma do daily do mês corrente
day_fat_cur = sum(d.get('fat',0) for d in days_cur)
diff_fat = abs(day_fat_cur - total_fat)
vcheck(f"Soma daily[mês] == totals.fat",
       diff_fat < 1.0,  # tolerância R$1 por arredondamentos
       expected=round(total_fat,2), got=round(day_fat_cur,2))

# 7. ads_daily.csv presente? (não crítico — dashboard funciona sem)
if not ads_arr:
    validation["warnings"].append(
        "ads_daily.csv ausente ou vazio. Tabela de anúncios mostrará "
        "instruções de export até o CSV ser provido. Dashboard funciona normalmente.")
    print("  ⚠️  ads_daily.csv não encontrado — tabela de anúncios ficará vazia")

# 8. Spend total RE/PSI > 0 quando há vendas
if re_count > 0 and re_sp == 0:
    validation["warnings"].append(
        f"RE tem {re_count} vendas mas spend=0. Confira se DADOS RE.csv tem dados do mês corrente.")
    print(f"  ⚠️  RE: {re_count} vendas mas spend=0 — confira DADOS RE.csv")
if psi_count > 0 and psi_sp == 0:
    validation["warnings"].append(
        f"PSI tem {psi_count} vendas mas spend=0. Confira se DADOS PSI08.csv tem dados do mês corrente.")
    print(f"  ⚠️  PSI: {psi_count} vendas mas spend=0 — confira DADOS PSI08.csv")

# Aborta se algum check CRÍTICO falhou
critical_failed = [c for c in validation["checks"] if c["critical"] and not c["ok"]]
if critical_failed:
    print(f"\n❌ ABORTADO: {len(critical_failed)} check(s) crítico(s) falharam:")
    for c in critical_failed:
        print(f"   - {c['name']}: esperado={c['expected']}, obtido={c['got']}")
    print("\nO dados.json NÃO foi salvo para evitar publicar dados quebrados.")
    print("Verifique os relatórios em dashboard-vendas/ e rode de novo.\n")
    sys.exit(2)

if validation["warnings"]:
    print(f"\n⚠️  {len(validation['warnings'])} aviso(s) não-crítico(s):")
    for w in validation["warnings"]:
        print(f"   - {w}")

out["_validation"] = validation

out_path = f'{BASE_OUT}/dados.json'
with open(out_path,'w',encoding='utf-8') as f:
    json.dump(out,f,ensure_ascii=False,indent=1)
print(f"\n✅ Salvo: {out_path} ({len(json.dumps(out)):,} bytes)")
print(f"   {len([c for c in validation['checks'] if c['ok']])}/{len(validation['checks'])} checks OK")
