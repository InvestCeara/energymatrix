#!/usr/bin/env python3
"""
SIGA — Atualização automática do painel (v1.0)
================================================
Baixa o CSV "siga-empreendimentos-geracao.csv" do Portal de Dados Abertos da
ANEEL, calcula o mês novo com as MESMAS regras do atualizar_dados.py (v5) e
acrescenta esse mês ao histórico que já está em siga_data.json.

Não precisa mais da planilha "BD_SIGA BI SRI - CLAUDE.xlsx".

Regras:
  - Um ponto por mês no histórico. Se o mês do arquivo da ANEEL já estiver no
    siga_data.json, nada é alterado.
  - Travas de segurança: se o arquivo vier incompleto ou com números absurdos,
    o script para com erro e o siga_data.json NÃO é alterado.
  - Cada CSV baixado fica guardado, compactado, em dados/siga_AAAA-MM-DD.csv.gz.

Uso:
  python atualizar_automatico.py --ultimo-arquivo  (usa o CSV mais recente em dados/;
                                                    é o modo usado pelo GitHub)
  python atualizar_automatico.py --csv arquivo.csv (usa um CSV, .csv ou .csv.gz)
  python atualizar_automatico.py                   (tenta baixar da ANEEL; o portal
                                                    bloqueia servidores fora do Brasil)

Dependência: pip install pandas
"""

import gzip, io, json, os, sys, time, urllib.request, urllib.error
from pathlib import Path
import pandas as pd

# ── Fonte ───────────────────────────────────────────────────────────────────
DATASET_ID  = '6d90b77c-c5f5-4d81-bdec-7bc619494bb9'
RECURSO_ID  = '11ec447d-698d-4ab8-977f-b424d5deee6a'   # siga-empreendimentos-geracao.csv
API_RECURSO = f'https://dadosabertos.aneel.gov.br/api/3/action/resource_show?id={RECURSO_ID}'
URL_DIRETA  = (f'https://dadosabertos.aneel.gov.br/dataset/{DATASET_ID}/resource/'
               f'{RECURSO_ID}/download/siga-empreendimentos-geracao.csv')

ARQ_JSON    = Path('siga_data.json')
PASTA_ARQ   = Path('dados')

# ── Colunas do CSV da ANEEL (equivalentes às da planilha antiga) ───────────
C = {
    'data'    : 'DatGeracaoConjuntoDados',   # Data de Referência
    'nome'    : 'NomEmpreendimento',         # Empreendimento
    'uf'      : 'SigUFPrincipal',            # UF
    'fonte'   : 'SigTipoGeracao',            # Fonte
    'fase'    : 'DscFaseUsina',              # Fase
    'origem'  : 'DscOrigemCombustivel',      # Origem
    'tipo'    : 'DscFonteCombustivel',       # Tipo
    'pot_out' : 'MdaPotenciaOutorgadaKw',    # Potência Outorgada (kW)
    'pot_fisc': 'MdaPotenciaFiscalizadaKw',  # Potência Fiscalizada (kW)
    'muni'    : 'DscMuninicpios',            # Município (s)
}

# ── Regras (iguais às do atualizar_dados.py v5) ───────────────────────────
ORIGENS_RENOVAVEIS = {'Solar', 'Eólica', 'Hídrica', 'Biomassa'}
FASES_OPERACAO     = ['Operação']
FASES_PIPELINE     = ['Construção', 'Construção não iniciada']
TOP_MUNICIPIOS     = 15

NOME_UF = {
    'AC':'Acre','AL':'Alagoas','AM':'Amazonas','AP':'Amapá','BA':'Bahia',
    'CE':'Ceará','DF':'Distrito Federal','ES':'Espírito Santo','GO':'Goiás',
    'MA':'Maranhão','MG':'Minas Gerais','MS':'Mato Grosso do Sul',
    'MT':'Mato Grosso','PA':'Pará','PB':'Paraíba','PE':'Pernambuco',
    'PI':'Piauí','PR':'Paraná','RJ':'Rio de Janeiro','RN':'Rio Grande do Norte',
    'RO':'Rondônia','RR':'Roraima','RS':'Rio Grande do Sul','SC':'Santa Catarina',
    'SE':'Sergipe','SP':'São Paulo','TO':'Tocantins',
}

# ── Travas de segurança ─────────────────────────────────────────────────────
MIN_LINHAS          = 15000   # o arquivo de dez/2026 tem ~24,8 mil linhas
MAX_VAR_BRASIL      = 0.10    # capacidade nacional em operação: no máx. ±10% em um mês
MAX_QUEDA_UF        = 0.30    # um estado com mais de 500 MW não pode cair mais de 30%
MIN_MW_UF_CHECAGEM  = 500


class ErroAtualizacao(Exception):
    pass


def log(msg=''):
    print(msg, flush=True)


def r1(v):
    return round(float(v), 1)


# ── Download ────────────────────────────────────────────────────────────────
def _get(url, timeout=120):
    req = urllib.request.Request(url, headers={
        'User-Agent': 'Mozilla/5.0 (painel energymatrix SRI/CE; atualizacao mensal)'})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def baixar_csv():
    urls = []
    try:
        info = json.loads(_get(API_RECURSO, timeout=60))
        url_api = info.get('result', {}).get('url')
        if url_api:
            urls.append(url_api)
            log(f'  Endereço do arquivo informado pela API: {url_api}')
    except Exception as e:
        log(f'  API do portal não respondeu ({type(e).__name__}: {e}); usando o endereço direto.')
    if URL_DIRETA not in urls:
        urls.append(URL_DIRETA)

    ultimo_erro = None
    for url in urls:
        for tentativa in range(1, 4):
            try:
                log(f'  Baixando (tentativa {tentativa}): {url}')
                dados = _get(url, timeout=300)
                log(f'  ✓ {len(dados)/1024/1024:.1f} MB baixados')
                return dados
            except Exception as e:
                ultimo_erro = e
                log(f'    falhou: {type(e).__name__}: {e}')
                time.sleep(10 * tentativa)
    raise ErroAtualizacao(
        'Não foi possível baixar o CSV do Portal de Dados Abertos da ANEEL '
        f'(último erro: {type(ultimo_erro).__name__}: {ultimo_erro}). '
        'Se isso acontecer sempre no GitHub, o portal provavelmente bloqueia '
        'acessos de fora do Brasil.')


# ── Leitura ─────────────────────────────────────────────────────────────────
def ler_csv(conteudo: bytes) -> pd.DataFrame:
    if conteudo[:2] == b'\x1f\x8b':          # arquivo .gz
        conteudo = gzip.decompress(conteudo)
    for enc in ('utf-8-sig', 'latin-1'):
        try:
            df = pd.read_csv(io.BytesIO(conteudo), sep=';', dtype=str, encoding=enc,
                             keep_default_na=False)
            if df.shape[1] > 1:
                break
        except UnicodeDecodeError:
            continue
    else:
        raise ErroAtualizacao('Não consegui ler o CSV (codificação desconhecida).')

    faltando = [c for c in C.values() if c not in df.columns]
    if faltando:
        raise ErroAtualizacao(f'A ANEEL mudou o formato do arquivo. Colunas ausentes: {faltando}')

    for k in ('pot_out', 'pot_fisc'):
        col = C[k]
        df[col] = pd.to_numeric(df[col].str.strip().str.replace('.', '', regex=False)
                                .str.replace(',', '.', regex=False), errors='coerce').fillna(0.0)
    for k in ('uf', 'fase', 'origem', 'tipo', 'fonte', 'muni', 'nome', 'data'):
        df[C[k]] = df[C[k]].astype(str).str.strip()
    return df


# ── Cálculos (mesma lógica do atualizar_dados.py v5) ───────────────────────
def ponto_serie(df_mes, data_iso):
    op  = df_mes[df_mes[C['fase']].isin(FASES_OPERACAO)]
    tot = op[C['pot_fisc']].sum()
    ren = op[op[C['origem']].isin(ORIGENS_RENOVAVEIS)][C['pot_fisc']].sum()
    pipe_mes = df_mes[df_mes[C['fase']].isin(FASES_PIPELINE)]
    return {
        'data'             : data_iso,
        'total_mw'         : r1(tot/1000),
        'pct_renovavel'    : r1(ren/tot*100) if tot > 0 else 0.0,
        'n_empreendimentos': int(len(op)),
        'pipeline_mw'      : r1(pipe_mes[C['pot_out']].sum()/1000),
        'por_tipo'         : {k: r1(v/1000) for k, v in op.groupby(C['tipo'])[C['pot_fisc']].sum().items()},
    }


def agregar_snapshot(df_mes, uf):
    op   = df_mes[df_mes[C['fase']].isin(FASES_OPERACAO)]
    pipe = df_mes[df_mes[C['fase']].isin(FASES_PIPELINE)]

    tot   = op[C['pot_fisc']].sum()
    renov = op[op[C['origem']].isin(ORIGENS_RENOVAVEIS)][C['pot_fisc']].sum()
    pct   = r1(renov/tot*100) if tot > 0 else 0.0

    kpis = {
        'total_mw_operacao'             : r1(tot/1000),
        'total_empreendimentos_operacao': int(len(op)),
        'total_mw_outorgado'            : r1(df_mes[C['pot_out']].sum()/1000),
        'pct_renovavel'                 : pct,
        'pipeline_count'                : int(len(pipe)),
        'pipeline_mw'                   : r1(pipe[C['pot_out']].sum()/1000),
        'renovavel_mw'                  : r1(renov/1000),
        'fossil_mw'                     : r1((tot-renov)/1000),
    }

    by_tipo = (
        op.groupby([C['origem'], C['tipo']])
        .agg(mw=(C['pot_fisc'], lambda x: r1(x.sum()/1000)),
             count=(C['nome'], 'count'),
             fontes=(C['fonte'], lambda x: ', '.join(sorted(x.unique()))))
        .reset_index().sort_values('mw', ascending=False)
    )
    por_tipo = [
        {'origem': row[C['origem']], 'tipo': row[C['tipo']], 'mw': row['mw'],
         'count': int(row['count']), 'fontes': row['fontes'],
         'renovavel': row[C['origem']] in ORIGENS_RENOVAVEIS}
        for _, row in by_tipo.iterrows()
    ]

    by_orig = (
        op.groupby(C['origem'])
        .agg(mw=(C['pot_fisc'], lambda x: r1(x.sum()/1000)),
             count=(C['nome'], 'count'))
        .reset_index().sort_values('mw', ascending=False)
    )
    por_origem = [
        {'origem': row[C['origem']], 'mw': row['mw'], 'count': int(row['count']),
         'renovavel': row[C['origem']] in ORIGENS_RENOVAVEIS}
        for _, row in by_orig.iterrows()
    ]

    by_fase = (
        df_mes.groupby(C['fase'])
        .agg(count=(C['nome'], 'count'),
             mw=(C['pot_out'], lambda x: r1(x.sum()/1000)))
        .reset_index()
    )
    por_fase = [
        {'fase': row[C['fase']], 'count': int(row['count']), 'mw': row['mw']}
        for _, row in by_fase.iterrows()
    ]

    top_mun = (
        op.groupby(C['muni'])[C['pot_fisc']]
        .sum().sort_values(ascending=False).head(TOP_MUNICIPIOS)
    )
    top_municipios = [
        {'municipio': k.replace(f' - {uf}', '').strip(), 'mw': r1(v/1000)}
        for k, v in top_mun.items()
    ]

    pipe_orig = (
        pipe.groupby(C['origem'])
        .agg(count=(C['nome'], 'count'),
             mw=(C['pot_out'], lambda x: r1(x.sum()/1000)))
        .reset_index().sort_values('mw', ascending=False)
    )
    pipeline = [
        {'origem': row[C['origem']], 'count': int(row['count']), 'mw': row['mw'],
         'renovavel': row[C['origem']] in ORIGENS_RENOVAVEIS}
        for _, row in pipe_orig.iterrows()
    ]

    return {
        'kpis': kpis, 'por_tipo': por_tipo, 'por_origem': por_origem,
        'por_fase': por_fase, 'top_municipios': top_municipios, 'pipeline': pipeline,
    }


# ── Atualização do siga_data.json ──────────────────────────────────────────
def atualizar(df, atual):
    datas = sorted(d for d in df[C['data']].unique() if d)
    if len(datas) != 1:
        raise ErroAtualizacao(f'O arquivo tem {len(datas)} datas de referência ({datas[:5]}); esperava 1.')
    data_iso = pd.to_datetime(datas[0]).strftime('%Y-%m-%d')
    mes_novo = data_iso[:7]

    estados = atual.get('estados', {})
    meses_existentes = {s['data'][:7] for e in estados.values() for s in e.get('serie_historica', [])}
    ultima = max((s['data'] for e in estados.values() for s in e.get('serie_historica', [])), default='')

    log(f'  Data de referência do arquivo da ANEEL: {data_iso}')
    log(f'  Último mês no painel: {ultima or "(vazio)"}')
    if mes_novo in meses_existentes:
        log(f'  → O mês {mes_novo} já está no painel. Nada a atualizar.')
        return None, data_iso
    if ultima and data_iso <= ultima:
        log(f'  → O arquivo ({data_iso}) é mais antigo que o painel ({ultima}). Nada a atualizar.')
        return None, data_iso

    if len(df) < MIN_LINHAS:
        raise ErroAtualizacao(f'Arquivo com só {len(df)} linhas (mínimo esperado: {MIN_LINHAS}).')

    ufs_csv = sorted(u for u in df[C['uf']].unique() if u in NOME_UF)
    faltam = sorted(set(estados) - set(ufs_csv))
    if faltam:
        raise ErroAtualizacao(f'Estados que sumiram do arquivo da ANEEL: {faltam}')

    novos = {}
    avisos = []
    for uf in ufs_csv:
        df_uf = df[df[C['uf']] == uf]
        ponto = ponto_serie(df_uf, data_iso)
        snap  = agregar_snapshot(df_uf, uf)
        ant   = estados.get(uf, {})
        serie = list(ant.get('serie_historica', [])) + [ponto]
        serie.sort(key=lambda s: s['data'])

        # trava por estado
        if ant.get('serie_historica'):
            mw_ant = ant['serie_historica'][-1]['total_mw']
            if mw_ant >= MIN_MW_UF_CHECAGEM and ponto['total_mw'] < mw_ant * (1 - MAX_QUEDA_UF):
                raise ErroAtualizacao(
                    f'{uf}: capacidade em operação caiu de {mw_ant} MW para {ponto["total_mw"]} MW '
                    f'(mais de {int(MAX_QUEDA_UF*100)}%). Conferir o arquivo antes de publicar.')
            if mw_ant > 0 and abs(ponto['total_mw'] / mw_ant - 1) > 0.15:
                avisos.append(f'{uf}: {mw_ant} → {ponto["total_mw"]} MW')

        novos[uf] = {
            'uf'               : uf,
            'nome_estado'      : NOME_UF.get(uf, uf),
            'data_referencia'  : data_iso,
            'meses_disponiveis': [s['data'] for s in serie],
            'serie_historica'  : serie,
            'tipos_unicos'     : sorted({t for s in serie for t in s['por_tipo']}),
            **snap,
        }

    # trava nacional
    br_ant = sum(e['serie_historica'][-1]['total_mw'] for e in estados.values() if e.get('serie_historica'))
    br_novo = sum(e['serie_historica'][-1]['total_mw'] for e in novos.values())
    if br_ant > 0:
        var = br_novo / br_ant - 1
        log(f'  Capacidade em operação no Brasil: {br_ant/1000:,.1f} GW → {br_novo/1000:,.1f} GW ({var*100:+.1f}%)')
        if abs(var) > MAX_VAR_BRASIL:
            raise ErroAtualizacao(f'Variação nacional de {var*100:+.1f}% em um mês está fora do limite '
                                  f'de ±{int(MAX_VAR_BRASIL*100)}%. Conferir o arquivo antes de publicar.')
    for a in avisos:
        log(f'  aviso: variação acima de 15% — {a}')

    ufs_meta = [{'uf': uf, 'nome': NOME_UF.get(uf, uf),
                 'meses': len(e['meses_disponiveis']),
                 'data_referencia': e['data_referencia'],
                 'total_mw_operacao': e['kpis']['total_mw_operacao']}
                for uf, e in sorted(novos.items())]
    return {'ufs_disponiveis': ufs_meta, 'estados': novos}, data_iso


def main():
    log('═══════════════════════════════════════════')
    log('  SIGA — Atualização automática do painel')
    log('═══════════════════════════════════════════')

    args = sys.argv[1:]
    try:
        if '--ultimo-arquivo' in args:
            arquivos = sorted(PASTA_ARQ.glob('siga_*.csv.gz'))
            if not arquivos:
                raise ErroAtualizacao('Nenhum arquivo dados/siga_*.csv.gz encontrado.')
            caminho = arquivos[-1]
            log(f'  Usando o arquivo mais recente enviado: {caminho}')
            conteudo = caminho.read_bytes()
        elif '--csv' in args:
            caminho = Path(args[args.index('--csv') + 1])
            log(f'  Usando arquivo local: {caminho}')
            conteudo = caminho.read_bytes()
        else:
            conteudo = baixar_csv()

        df = ler_csv(conteudo)
        log(f'  {len(df):,} linhas lidas'.replace(',', '.'))

        atual = json.loads(ARQ_JSON.read_text(encoding='utf-8')) if ARQ_JSON.exists() else {'estados': {}}
        novo, data_iso = atualizar(df, atual)
        if novo is None:
            return 0

        ARQ_JSON.write_text(json.dumps(novo, ensure_ascii=False, separators=(',', ':')), encoding='utf-8')
        PASTA_ARQ.mkdir(exist_ok=True)
        arq = PASTA_ARQ / f'siga_{data_iso}.csv.gz'
        if not arq.exists():                       # não regrava o arquivo já enviado
            with gzip.open(arq, 'wb', compresslevel=9) as f:
                f.write(conteudo if conteudo[:2] != b'\x1f\x8b' else gzip.decompress(conteudo))

        ce = novo['estados'].get('CE')
        log(f'\n✓ siga_data.json atualizado com o mês {data_iso}')
        if ce:
            k = ce['kpis']
            log(f'  Ceará: {k["total_mw_operacao"]/1000:.2f} GW em operação · {k["pct_renovavel"]}% renovável · '
                f'{k["total_empreendimentos_operacao"]} empreendimentos')
        log(f'  Cópia do CSV guardada em {arq}')

        resumo = os.environ.get('GITHUB_STEP_SUMMARY')
        if resumo and ce:
            with open(resumo, 'a', encoding='utf-8') as f:
                f.write(f'### Painel atualizado com o mês {data_iso}\n\n'
                        f'Ceará: **{k["total_mw_operacao"]/1000:.2f} GW** em operação, '
                        f'**{k["pct_renovavel"]}%** renovável, {k["total_empreendimentos_operacao"]} empreendimentos.\n')
        return 0
    except ErroAtualizacao as e:
        log(f'\n✗ ATUALIZAÇÃO CANCELADA: {e}')
        log('  O siga_data.json não foi alterado.')
        resumo = os.environ.get('GITHUB_STEP_SUMMARY')
        if resumo:
            with open(resumo, 'a', encoding='utf-8') as f:
                f.write(f'### ✗ Atualização cancelada\n\n{e}\n\nO painel continua com os dados anteriores.\n')
        return 1


if __name__ == '__main__':
    sys.exit(main())
