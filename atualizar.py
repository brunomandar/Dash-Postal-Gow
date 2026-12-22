#!/usr/bin/env python3
"""Atualiza o Painel Operação Postal Gow a partir da base mais recente.
Uso:  python atualizar.py  [entrada/ARQUIVO.xlsx]  [--forcar]
      Sem arquivo: usa o .xlsx mais recente da pasta entrada/.
Gera dados/ultima.json e dados/dados.js (lido pelo dashboard.html) só com a ÚLTIMA atualização.
Sem corte D-1: usa todas as OS da base.
Horário da atualização, nesta ordem:
  1) aba 'Lista Claro' ("Painel atualizado em DD/MM/AAAA HHhMM"), se existir;
  2) nome do arquivo, ex.: "Painel Postal 03-12 13h50.xlsx" (DD-MM e HHhMM);
  3) horário do computador (com aviso).
Se a base for mais antiga que a já carregada, nada é alterado (use --forcar para substituir)."""
import sys, re, json, glob, os, unicodedata
import pandas as pd, numpy as np, openpyxl
AQUI = os.path.dirname(os.path.abspath(__file__))
CAMPOS = ['r','cx','c','h','p','s','k','nf','nd','a','i','pe','ne','pzs','pzn','mrf']
def norm(s): return re.sub(r'\s+',' ',unicodedata.normalize('NFKD',str(s)).encode('ascii','ignore').decode()).strip().lower()
def col(d,*nomes,obrig=True):
    m={norm(c):c for c in d.columns}
    for n in nomes:
        if norm(n) in m: return m[norm(n)]
    if obrig: raise KeyError(f'Coluna não encontrada: {nomes}')
    return None
def item_padrao(x,cfg):
    """Traduz o valor da coluna de item para TV Box / Chip / Controle remoto.
    1) mapa do config.json (sem diferenciar maiúsculas/acentos); 2) palavras-chave."""
    if x is None or (isinstance(x,float) and np.isnan(x)): return 'Sem item'
    s=str(x).strip(); n=norm(s)
    mapa={norm(k):v for k,v in cfg['itens'].items()}
    if n in mapa: return mapa[n]
    tem_chip='chip' in n; tem_ctrl='controle' in n
    if tem_chip and tem_ctrl: return 'Chip'            # "Chip e controle remoto" juntos (decisão 03/12)
    if tem_ctrl: return 'Controle remoto'
    if tem_chip: return 'Chip'
    if 'box' in n: return 'TV Box'
    return s
def carimbo(xlsx):
    # 1) aba Lista Claro
    try:
        wb=openpyxl.load_workbook(xlsx,read_only=True,data_only=True)
        if 'Lista Claro' in wb.sheetnames:
            for r in wb['Lista Claro'].iter_rows(values_only=True):
                for c in r:
                    if isinstance(c,str):
                        m=re.search(r'atualizado em (\d\d)/(\d\d)/(\d{4}) (\d\d)h(\d\d)',c)
                        if m: return pd.Timestamp(f'{m[3]}-{m[2]}-{m[1]} {m[4]}:{m[5]}')
    except Exception: pass
    # 2) nome do arquivo: DD-MM (ou DD-MM-AAAA) e HHhMM
    nome=os.path.basename(xlsx)
    dt=re.search(r'(\d{1,2})[-_.](\d{1,2})(?:[-_.](\d{4}))?',nome)
    hr=re.search(r'(\d{1,2})\s*h\s*(\d{2})',nome,re.I)
    if dt and hr:
        ano=int(dt[3]) if dt[3] else pd.Timestamp.now().year
        try: return pd.Timestamp(year=ano,month=int(dt[2]),day=int(dt[1]),hour=int(hr[1]),minute=int(hr[2]))
        except ValueError: pass
    # 3) computador
    print('Aviso: horário não encontrado (aba Lista Claro ou nome do arquivo com DD-MM e HHhMM); usando o horário do computador.')
    return pd.Timestamp.now().floor('min')
def main(xlsx):
    cfg=json.load(open(os.path.join(AQUI,'config.json'),encoding='utf-8'))
    ts=carimbo(xlsx)
    d=pd.read_excel(xlsx,sheet_name='Analítico')
    C=dict(os=col(d,'OS'),ent=col(d,'Dia de entrada','Dia de entrada (até 20h59 no dia; depois, próximo dia útil de segunda a sábado)'),exp=col(d,'Data expedida','Data expedição','Expedição'),dev=col(d,'Data entrega','Entrega'),
           at=col(d,'Data ativação','Data ativaçao','Ativação'),cl=col(d,'Classificação'),
           aj=col(d,'Ativação ajustada pela lista da Claro',obrig=False),a1=col(d,'Ativação.1',obrig=False),
           eleg=col(d,'Elegibilidade para ativação',obrig=False),
           np=col(d,'Entregue no prazo objetivo?'),mr=col(d,'Em transito no prazo ?',obrig=False),
           lim=col(d,'Limite objetivo (chegada + MR)',obrig=False),
           pz=col(d,'Prazo de entrega (dias úteis da chegada à entrega)'),
           item=col(d,'Item','Serviço','Família do painel',obrig=False))
    if not C['mr'] and not C['lim']: raise KeyError('Coluna não encontrada: Em transito no prazo ? / Limite objetivo (chegada + MR)')
    # Aceita data com horário (colunas Expedição/Entrega/Ativação): o painel usa só o dia
    for k in('ent','exp','dev','at'): d[C[k]]=pd.to_datetime(d[C[k]],errors='coerce',dayfirst=True).dt.normalize()
    print('Colunas de data: expedição "%s" | entrega "%s" | ativação "%s"'%(C['exp'],C['dev'],C['at']))
    d=d[d[C['ent']].notna()].copy()
    d['item']=d[C['item']].map(lambda x:item_padrao(x,cfg)) if C['item'] else 'TV Box'
    if C['item']:
        brutos=d.groupby(d[C['item']].fillna('(vazio)').astype(str).str.strip())['item'].agg(['first','size'])
        print('Itens na base (coluna "%s"):'%C['item'])
        for v,(it,n) in brutos.iterrows(): print(f'    {v!r:40} -> {it:16} {n} OS')
    cl=d[C['cl']].astype(str)
    # Status de ativação: coluna ajustada pela lista da Claro quando preenchida; senão "Ativação.1"
    vazio=pd.Series('',index=d.index)
    aj=d[C['aj']].fillna('').astype(str) if C['aj'] else vazio
    a1=d[C['a1']].fillna('').astype(str) if C['a1'] else vazio
    st=aj.where(aj.str.strip()!='',a1)
    eleg=d[C['eleg']].fillna('').astype(str) if C['eleg'] else vazio
    ok=cl!='Cancelado'; semexp=d[C['exp']].isna(); tres=semexp&d[C['dev']].notna()
    sev=semexp&cl.isin(['Em trânsito - fora do prazo','Em trânsito - dentro do prazo','Insucesso na entrega'])
    # Regras: OS sem data de expedição contam como expedidas (30/11); trânsito fora do prazo pelo prazo MR;
    # Baixa de OS = OS com "Data ativação" preenchida (coluna W, decisão de 03/12)
    d['r']=ok; d['cx']=~ok
    d['c']=cl.str.startswith('Em processamento')&~tres
    d['h']=ok&~d['c']; d['p']=cl.str.startswith('Em trânsito'); d['s']=cl=='Insucesso na entrega'
    d['k']=d[C['dev']].notna(); d['nf']=d['k']&(d[C['np']]=='Não'); d['nd']=d['k']&(d[C['np']]=='Sim')
    d['a']=d[C['at']].notna()
    d['i']=~d['a']&(st=='Insucesso / improdutivas')
    d['pe']=~d['a']&st.str.startswith('Pendente')
    d['ne']=~d['a']&(st.str.startswith('Não elegível')|eleg.str.startswith('Não elegível'))
    pz=pd.to_numeric(d[C['pz']],errors='coerce'); d['pzs']=np.where(d['k']&pz.notna(),pz,0); d['pzn']=d['k']&pz.notna()
    # Fora do prazo MR: coluna "Em transito no prazo ?" se existir; senão, em trânsito com "Limite objetivo" já vencido na data da atualização
    if C['mr']: d['mrf']=d['p']&(d[C['mr']]=='Fora')
    else: d['mrf']=d['p']&(pd.to_datetime(d[C['lim']],errors='coerce',dayfirst=True).dt.normalize()<ts.normalize())
    d['dia']=d[C['ent']].dt.strftime('%Y-%m-%d')
    coh={}; ser={}; q={}
    for it,x in d.groupby('item'):
        g=x.groupby('dia')[CAMPOS].sum()
        coh[it]={dia:[round(float(v),3) if c=='pzs' else int(v) for c,v in zip(CAMPOS,row)] for dia,row in g.iterrows()}
        e=x[x['r']].groupby('dia').size()
        ed=x[C['dev']].dropna().dt.strftime('%Y-%m-%d').value_counts()
        ac=x[C['at']].dropna().dt.strftime('%Y-%m-%d').value_counts()
        dias=sorted(set(e.index)|set(ed.index)|set(ac.index))
        ser[it]={dd:[int(e.get(dd,0)),int(ed.get(dd,0)),int(ac.get(dd,0))] for dd in dias}
        m=lambda s:int(s[x.index].sum())
        q[it]=dict(sem_exp_transito_insucesso=m(sev),entregues_sem_exp=m(tres),ativ_antes_entrega=int((x[C['at']]<x[C['dev']]).sum()),
                   reemitidas=int(x[C['os']].astype(str).str.contains('-X').sum()),duplicadas=int(x[C['os']].duplicated().sum()),
                   mr_fora=int(x['mrf'].sum()),contratual_fora=int((x[C['cl']]=='Em trânsito - fora do prazo').sum()))
    out=dict(gerado_em=ts.strftime('%Y-%m-%d %H:%M'),base=os.path.basename(xlsx),total_os=int(len(d)),
             ultima_entrada=d[C['ent']].max().strftime('%Y-%m-%d'),campos=CAMPOS,itens=sorted(coh),coh=coh,ser=ser,q=q)
    # Só a última atualização fica no painel
    pasta=os.path.join(AQUI,'dados'); os.makedirs(pasta,exist_ok=True)
    atual=os.path.join(pasta,'ultima.json')
    if os.path.exists(atual) and '--forcar' not in sys.argv:
        ant=json.load(open(atual,encoding='utf-8'))['gerado_em']
        if ant>out['gerado_em']:
            sys.exit(f'Base ({out["gerado_em"]}) é mais antiga que a do painel ({ant}). Nada foi alterado. Use --forcar para substituir.')
    json.dump(out,open(atual,'w',encoding='utf-8'),ensure_ascii=False)
    for f in glob.glob(os.path.join(pasta,'2*.json')): os.remove(f)   # versões antigas, se existirem
    nome=ts.strftime('%Y-%m-%d_%Hh%M')
    with open(os.path.join(pasta,'dados.js'),'w',encoding='utf-8') as f:
        f.write('window.CONFIG='+json.dumps(cfg,ensure_ascii=False)+';\nwindow.DADOS='+json.dumps({nome:out},ensure_ascii=False)+';')
    T={c:sum(v[i] for it in coh for v in coh[it].values()) for i,c in enumerate(CAMPOS)}
    por_item=', '.join(f'{it} {sum(v[0]+v[1] for v in coh[it].values())}' for it in sorted(coh))
    print(f'OK  atualização {ts.strftime("%d/%m/%Y %Hh%M")}  |  {len(d)} OS  |  {por_item}')
    print(f'    recebidas {T["r"]}  expedidas {T["h"]}  entregues {T["k"]}  baixa {T["a"]}  improdutivas {T["i"]}  pendentes {T["pe"]}  insucessos {T["s"]}')
    print(f'    em trânsito fora do prazo (MR) {T["mrf"]}  (fonte: {"coluna Em transito no prazo ?" if C["mr"] else "Limite objetivo (chegada + MR)"})')
def escolher_base(args):
    """Usa o arquivo informado se for .xlsx; senão pega o .xlsx mais recente da pasta entrada/."""
    if args and args[0].lower().endswith(('.xlsx','.xlsm')) and os.path.isfile(args[0]): return args[0]
    if args: print(f'Aviso: "{args[0]}" não é uma base .xlsx; usando a mais recente da pasta entrada.')
    bases=[f for f in glob.glob(os.path.join(AQUI,'entrada','*.xls*')) if not os.path.basename(f).startswith('~$')]
    if not bases: sys.exit('Nenhuma base .xlsx encontrada na pasta entrada.')
    return max(bases,key=os.path.getmtime)
if __name__=='__main__':
    args=[a for a in sys.argv[1:] if not a.startswith('--')]
    base=escolher_base(args)
    print(f'Base: {os.path.basename(base)}')
    main(base)
