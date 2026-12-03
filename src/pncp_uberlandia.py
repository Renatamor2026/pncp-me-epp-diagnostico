#!/usr/bin/env python3
"""
Baixa e trata dados do PNCP para avaliar a aplicação do tratamento diferenciado
a ME/EPP (LC 123/2006, art. 48) nas contratações do Município de Uberlândia.

USO
    pip install requests pandas
    python pncp_uberlandia.py baixar --inicio 2024-01 --fim 2026-08
    python pncp_uberlandia.py tratar

    Para restringir à Prefeitura (por UASG, sem usar CNPJ):
    python pncp_uberlandia.py unidades            # lista as UASGs encontradas
    python pncp_uberlandia.py baixar --inicio 2024-01 --fim 2026-08 --uasg 123456
    python pncp_uberlandia.py tratar --uasg 123456

    Para trazer a cidade/UF do fornecedor vencedor (consulta a BrasilAPI, fora do PNCP):
    python pncp_uberlandia.py fornecedores
    python pncp_uberlandia.py tratar --uasg 123456   # rode de novo para incorporar à base

    Teste rápido (1 mês) antes de rodar tudo:
    python pncp_uberlandia.py baixar --inicio 2025-03 --fim 2025-03

O download é retomável: cada pedaço fica salvo em dados_pncp/raw/ e, se o
script for interrompido, ao rodar de novo ele pula o que já foi baixado.

FONTES (API pública, sem login)
    Consulta:  https://pncp.gov.br/api/consulta/v1/contratacoes/publicacao
    Itens:     https://pncp.gov.br/pncp-api/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens
    Resultados: .../itens/{n}/resultados
"""
import argparse
import json
import os
import sys
import time
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# --------------------------------------------------------------------------
# Configuração
# --------------------------------------------------------------------------
BASE_CONSULTA = "https://pncp.gov.br/api/consulta/v1"
BASE_PNCP = "https://pncp.gov.br/pncp-api/v1"
IBGE_UBERLANDIA = os.environ.get("PNCP_IBGE", "3170206")  # código IBGE do município (7 dígitos); troque via variável PNCP_IBGE
OUT = Path("dados_pncp")
PAUSA = 0.3  # segundos entre chamadas (seja gentil com a API)
LIMITE_EXCLUSIVA = 80_000  # LC 123, art. 48, I: itens de até R$ 80 mil

# Modalidades com disputa, onde o art. 48 faz sentido (tabela de domínio do PNCP)
PORTE = {1: "ME", 2: "EPP", 3: "Demais", 4: "Não se aplica", 5: "Não informado"}
MODALIDADES = {
    4: "Concorrência - Eletrônica",
    5: "Concorrência - Presencial",
    6: "Pregão - Eletrônico",
    7: "Pregão - Presencial",
    8: "Dispensa de Licitação",
}

# Tabela de domínio "Tipo de Benefício" do PNCP
TIPO_BENEFICIO = {
    1: "Participação exclusiva ME/EPP",
    2: "Subcontratação ME/EPP",
    3: "Cota reservada ME/EPP",
    4: "Sem benefício",
    5: "Não se aplica",
}


def sessao():
    s = requests.Session()
    retry = Retry(total=5, backoff_factor=2,
                  status_forcelist=(429, 500, 502, 503, 504),
                  allowed_methods=("GET",))
    s.mount("https://", HTTPAdapter(max_retries=retry))
    s.headers.update({"accept": "application/json",
                      "User-Agent": "pesquisa-academica-mestrado-gestao-publica"})
    return s


def sessao_externa():
    """Sessão com retentativas mais curtas, para fontes fora do PNCP (ex.: BrasilAPI).
    Evita que uma falha de rede prenda o script em minutos de espera acumulada."""
    s = requests.Session()
    retry = Retry(total=2, backoff_factor=1,
                  status_forcelist=(429, 500, 502, 503, 504),
                  allowed_methods=("GET",))
    s.mount("https://", HTTPAdapter(max_retries=retry))
    s.headers.update({"accept": "application/json",
                      "User-Agent": "pesquisa-academica-mestrado-gestao-publica"})
    return s


def fmt_cnpj(v):
    """Formata um CNPJ de 14 dígitos como XX.XXX.XXX/XXXX-XX para a saída em CSV.
    Sem isso, um CNPJ com zero(s) à esquerda (ex.: 00394460005887) é lido como número
    e perde os zeros ao ser reaberto no Excel/pandas. Deixa outros valores (nomes
    concatenados com '; ', CPF, vazio) como estão."""
    if pd.isna(v):
        return v
    s = str(v)
    if len(s) == 14 and s.isdigit():
        return f"{s[0:2]}.{s[2:5]}.{s[5:8]}/{s[8:12]}-{s[12:14]}"
    return s


def get_json(s, url, params=None):
    """GET que devolve None em 204 (sem conteúdo) e levanta erro nos demais casos."""
    r = s.get(url, params=params, timeout=90)
    if r.status_code == 204:
        return None
    r.raise_for_status()
    return r.json()


def log_erro(msg):
    OUT.mkdir(exist_ok=True)
    with open(OUT / "erros.log", "a", encoding="utf-8") as f:
        f.write(msg + "\n")
    print("  [erro] " + msg, file=sys.stderr)


# --------------------------------------------------------------------------
# 1) BAIXAR
# --------------------------------------------------------------------------
def janelas_mensais(inicio, fim):
    a, m = map(int, inicio.split("-"))
    a2, m2 = map(int, fim.split("-"))
    while (a, m) <= (a2, m2):
        ini = date(a, m, 1)
        prox = date(a + (m == 12), m % 12 + 1, 1)
        yield ini, prox - timedelta(days=1)
        a, m = prox.year, prox.month


def baixar_contratacoes(s, inicio, fim, tam):
    d = OUT / "raw" / "contratacoes"
    d.mkdir(parents=True, exist_ok=True)
    for ini, fi in janelas_mensais(inicio, fim):
        for mod in MODALIDADES:
            f = d / f"{ini:%Y%m}_{mod}.json"
            if f.exists():
                continue
            regs, pag = [], 1
            try:
                while True:
                    js = get_json(s, f"{BASE_CONSULTA}/contratacoes/publicacao", {
                        "dataInicial": f"{ini:%Y%m%d}",
                        "dataFinal": f"{fi:%Y%m%d}",
                        "codigoModalidadeContratacao": mod,
                        "codigoMunicipioIbge": IBGE_UBERLANDIA,
                        "pagina": pag,
                        "tamanhoPagina": tam,
                    })
                    if not js or not js.get("data"):
                        break
                    regs += js["data"]
                    if pag >= js.get("totalPaginas", 1):
                        break
                    pag += 1
                    time.sleep(PAUSA)
            except Exception as e:  # não grava cache se algo falhou
                log_erro(f"contratacoes {ini:%Y-%m} mod={mod}: {e}")
                continue
            f.write_text(json.dumps(regs, ensure_ascii=False), encoding="utf-8")
            print(f"{ini:%Y-%m} | {MODALIDADES[mod]:<28} | {len(regs)} contratações")
            time.sleep(PAUSA)


def listar(s, url, tam):
    """Lê lista (paginada ou não). Para se a API ignorar 'pagina' e repetir dados."""
    out, vistos, pag = [], set(), 1
    while True:
        js = get_json(s, url, {"pagina": pag, "tamanhoPagina": tam})
        lote = js if isinstance(js, list) else (js or {}).get("data", [])
        if not lote:
            break
        novos = [x for x in lote if x.get("numeroItem", id(x)) not in vistos]
        if not novos:
            break
        vistos.update(x.get("numeroItem", id(x)) for x in novos)
        out += novos
        if len(lote) < tam:
            break
        pag += 1
        time.sleep(PAUSA)
    return out


def baixar_itens(s, tam, uasgs=None):
    compras = {}
    for f in (OUT / "raw" / "contratacoes").glob("*.json"):
        for c in json.loads(f.read_text(encoding="utf-8")):
            compras[c["numeroControlePNCP"]] = c
    # só órgãos municipais localizados em Uberlândia (exclui UFU, IFTM, TJ etc.)
    alvo = [c for c in compras.values()
            if c["orgaoEntidade"].get("esferaId") == "M"
            and str(c["unidadeOrgao"].get("codigoIbge")) == IBGE_UBERLANDIA]
    if uasgs:  # restringe às UASGs informadas (sem olhar CNPJ)
        alvo = [c for c in alvo if str(c["unidadeOrgao"].get("codigoUnidade")) in uasgs]
    print(f"\n{len(compras)} contratações baixadas, {len(alvo)} entram na análise"
          + (f" (UASGs: {', '.join(sorted(uasgs))})." if uasgs else " (todos os órgãos municipais)."))

    d = OUT / "raw" / "itens"
    d.mkdir(parents=True, exist_ok=True)
    for i, c in enumerate(alvo, 1):
        cnpj = c["orgaoEntidade"]["cnpj"]
        ano, seq = c["anoCompra"], c["sequencialCompra"]
        f = d / f"{cnpj}_{ano}_{seq}.json"
        if f.exists():
            continue
        try:
            base = f"{BASE_PNCP}/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
            itens = listar(s, base, tam)
            resultados = {}
            for it in itens:
                if it.get("temResultado"):
                    n = it["numeroItem"]
                    js = get_json(s, f"{base}/{n}/resultados")
                    resultados[str(n)] = js if isinstance(js, list) else (js or {}).get("data", [])
                    time.sleep(PAUSA)
        except Exception as e:
            log_erro(f"itens {cnpj}/{ano}/{seq}: {e}")
            continue
        f.write_text(json.dumps({"numeroControlePNCP": c["numeroControlePNCP"],
                                 "itens": itens, "resultados": resultados},
                                ensure_ascii=False), encoding="utf-8")
        if i % 25 == 0:
            print(f"  itens: {i}/{len(alvo)} contratações")
        time.sleep(PAUSA)


BRASILAPI_CNPJ = "https://brasilapi.com.br/api/cnpj/v1/{}"


def coletar_cnpjs_fornecedores():
    """Lê os arquivos de itens já baixados e junta os CNPJs (14 dígitos) de vencedores.
    CPFs (fornecedor pessoa física) são ignorados: não há consulta pública de endereço por CPF."""
    cnpjs = set()
    for f in (OUT / "raw" / "itens").glob("*.json"):
        j = json.loads(f.read_text(encoding="utf-8"))
        for lst in j["resultados"].values():
            for r in lst:
                ni = str(r.get("niFornecedor") or "").strip()
                if len(ni) == 14 and ni.isdigit():
                    cnpjs.add(ni)
    return cnpjs


def baixar_fornecedores(s):
    """Consulta, na BrasilAPI (dados públicos da Receita Federal), o município e a UF
    de cada CNPJ vencedor já presente na base. Fonte externa ao PNCP; por isso é um
    passo à parte, não faz parte do 'baixar'."""
    d = OUT / "raw" / "fornecedores"
    d.mkdir(parents=True, exist_ok=True)
    cnpjs = coletar_cnpjs_fornecedores()
    faltam = [c for c in cnpjs if not (d / f"{c}.json").exists()]
    print(f"{len(cnpjs)} CNPJs de fornecedores distintos encontrados, {len(faltam)} novos a consultar.")
    falhas = 0
    for i, cnpj in enumerate(faltam, 1):
        try:
            js = get_json(s, BRASILAPI_CNPJ.format(cnpj)) or {}
        except Exception as e:
            log_erro(f"fornecedor {cnpj}: {e}")
            falhas += 1
            time.sleep(0.5)
            continue  # não grava cache: este CNPJ é tentado de novo na próxima execução
        (d / f"{cnpj}.json").write_text(json.dumps(js, ensure_ascii=False), encoding="utf-8")
        if i % 50 == 0:
            print(f"  fornecedores: {i}/{len(faltam)}")
        time.sleep(0.5)  # a BrasilAPI não publica limite fixo, mas bloqueia uso abusivo
    print(f"Concluído. {len(faltam) - falhas} consultados, {falhas} falharam"
          + (" (confira dados_pncp/erros.log; rode o comando de novo para tentar essas de novo)." if falhas else "."))


def mapa_fornecedores():
    """Dicionário CNPJ -> (município, UF), a partir do cache já baixado."""
    d = OUT / "raw" / "fornecedores"
    mapa = {}
    if d.exists():
        for f in d.glob("*.json"):
            j = json.loads(f.read_text(encoding="utf-8"))
            mapa[f.stem] = (j.get("municipio"), j.get("uf"))
    return mapa


# --------------------------------------------------------------------------
# 2) TRATAR
# --------------------------------------------------------------------------
AUSENTES = set()


def pick(df, *candidatos, default=None):
    """Pega a primeira coluna existente (a API tem grafias variadas entre endpoints)."""
    for c in candidatos:
        if c in df.columns:
            return df[c]
    AUSENTES.add(candidatos[0])
    return pd.Series(default, index=df.index)


def num(s):
    return pd.to_numeric(s, errors="coerce")


def carregar():
    compras = {}
    for f in (OUT / "raw" / "contratacoes").glob("*.json"):
        for c in json.loads(f.read_text(encoding="utf-8")):
            compras[c["numeroControlePNCP"]] = c
    dfc = pd.json_normalize(list(compras.values()), sep="_")

    rows_i, rows_r = [], []
    for f in (OUT / "raw" / "itens").glob("*.json"):
        j = json.loads(f.read_text(encoding="utf-8"))
        k = j["numeroControlePNCP"]
        rows_i += [{"numeroControlePNCP": k, **it} for it in j["itens"]]
        for n, lst in j["resultados"].items():
            rows_r += [{"numeroControlePNCP": k, "numeroItem": int(n), **r} for r in lst]
    return dfc, pd.json_normalize(rows_i, sep="_"), pd.json_normalize(rows_r, sep="_")


def montar_base(dfc, dfi, dfr, uasgs=None):
    # ---- contratações (nível processo) ----
    c = pd.DataFrame({
        "id_compra": dfc["numeroControlePNCP"],
        "ano": num(pick(dfc, "anoCompra")),
        "numero_pregao": pick(dfc, "numeroCompra"),
        "sequencial_compra": num(pick(dfc, "sequencialCompra")),
        "data_publicacao": pd.to_datetime(pick(dfc, "dataPublicacaoPncp"), errors="coerce"),
        "data_abertura_proposta": pd.to_datetime(pick(dfc, "dataAberturaProposta"), errors="coerce"),
        "data_encerramento_proposta": pd.to_datetime(pick(dfc, "dataEncerramentoProposta"), errors="coerce"),
        "modalidade_id": num(pick(dfc, "modalidadeId")),
        "modalidade": pick(dfc, "modalidadeNome"),
        "modo_disputa": pick(dfc, "modoDisputaNome"),
        "srp": pick(dfc, "srp"),
        "amparo_legal": pick(dfc, "amparoLegal_nome"),
        "objeto": pick(dfc, "objetoCompra"),
        "orgao_cnpj": pick(dfc, "orgaoEntidade_cnpj"),
        "orgao": pick(dfc, "orgaoEntidade_razaosocial", "orgaoEntidade_razaoSocial"),
        "unidade": pick(dfc, "unidadeOrgao_nomeUnidade"),
        "uasg": pick(dfc, "unidadeOrgao_codigoUnidade").astype(str),
        "esfera": pick(dfc, "orgaoEntidade_esferaId"),
        "valor_estimado_compra": num(pick(dfc, "valorTotalEstimado")),
        "valor_homologado_compra": num(pick(dfc, "valorTotalHomologado")),
    })
    # link do processo no portal do PNCP (padrão documentado: app/editais/{cnpj}/{ano}/{sequencial})
    c["link_pncp"] = ("https://pncp.gov.br/app/editais/" + c["orgao_cnpj"].astype(str) + "/"
                      + c["ano"].astype("Int64").astype(str) + "/"
                      + c["sequencial_compra"].astype("Int64").astype(str))
    # formata o CNPJ só na hora de salvar (o link acima já foi montado com os dígitos crus);
    # sem isso, um CNPJ com zero à esquerda vira número e perde os zeros ao reabrir o CSV
    c_saida = c.copy()
    c_saida["orgao_cnpj"] = c_saida["orgao_cnpj"].apply(fmt_cnpj)
    c_saida.to_csv(OUT / "base_compras.csv", index=False, encoding="utf-8-sig")

    # ---- itens ----
    it = pd.DataFrame({
        "id_compra": dfi["numeroControlePNCP"],
        "numero_item": num(pick(dfi, "numeroItem")),
        "descricao_item": pick(dfi, "descricao"),
        "categoria_item": pick(dfi, "materialOuServicoNome"),
        "valor_estimado_item": num(pick(dfi, "valorTotal")),
        "orcamento_sigiloso": pick(dfi, "orcamentoSigiloso", default=False).fillna(False).astype(bool),
        "tipo_beneficio_id": num(pick(dfi, "tipoBeneficio", "tipoBeneficioId")),
        "situacao_item_id": num(pick(dfi, "situacaoCompraItem", "situacaoCompraItemId")),
        "tem_resultado": pick(dfi, "temResultado", default=False).fillna(False).astype(bool),
        # a API não tem uma "data do fracasso/deserto" dedicada; dataAtualizacao do item
        # é a melhor aproximação disponível (data do último registro do item no PNCP)
        "data_atualizacao_item": pd.to_datetime(pick(dfi, "dataAtualizacao"), errors="coerce"),
    })

    # ---- resultados (vencedor do item) ----
    if len(dfr):
        ok = num(pick(dfr, "situacaoCompraItemResultadoId", default=1)).fillna(1) == 1  # ignora cancelados
        dfr = dfr[ok]
        r = pd.DataFrame({
            "id_compra": dfr["numeroControlePNCP"],
            "numero_item": dfr["numeroItem"],
            "fornecedor": pick(dfr, "niFornecedor"),
            "nome_fornecedor": pick(dfr, "nomeRazaoSocialFornecedor"),
            "porte_id": num(pick(dfr, "porteFornecedorId")),
            "valor_homologado": num(pick(dfr, "valorTotalHomologado")),
            # data oficial da homologação do item (campo "dataResultado" do PNCP)
            "data_resultado": pd.to_datetime(pick(dfr, "dataResultado"), errors="coerce"),
        })
        r["venc_meepp"] = r["porte_id"].isin([1, 2])
        r["porte_nome"] = r["porte_id"].map(PORTE)
        # em caso de mais de um vencedor no item, guarda o nome do primeiro e concatena os demais
        agg = (r.groupby(["id_compra", "numero_item"], as_index=False)
                 .agg(n_vencedores=("fornecedor", "nunique"),
                      cnpj_fornecedor_vencedor=("fornecedor", lambda x: "; ".join(sorted(set(x.dropna())))),
                      nome_fornecedor_vencedor=("nome_fornecedor", lambda x: "; ".join(sorted(set(x.dropna())))),
                      venc_meepp=("venc_meepp", "any"),
                      porte_fornecedor_vencedor=("porte_nome", lambda x: "; ".join(sorted(set(x.dropna())))),
                      valor_homologado_item=("valor_homologado", "sum"),
                      data_homologacao=("data_resultado", "min")))
        it = it.merge(agg, on=["id_compra", "numero_item"], how="left")
    else:
        it["n_vencedores"], it["cnpj_fornecedor_vencedor"], it["nome_fornecedor_vencedor"] = 0, pd.NA, pd.NA
        it["venc_meepp"], it["valor_homologado_item"], it["data_homologacao"] = pd.NA, pd.NA, pd.NaT
        it["porte_fornecedor_vencedor"] = pd.NA

    base = it.merge(c[["id_compra", "ano", "numero_pregao", "modalidade_id", "modalidade", "orgao",
                       "unidade", "uasg", "esfera", "srp", "amparo_legal", "link_pncp",
                       "data_abertura_proposta", "data_encerramento_proposta"]],
                    on="id_compra", how="left")
    base = base[base["esfera"] == "M"].copy()  # garante só órgãos municipais
    if uasgs:
        base = base[base["uasg"].isin(uasgs)].copy()

    # ---- variáveis analíticas ----
    base["tipo_beneficio"] = base["tipo_beneficio_id"].map(TIPO_BENEFICIO).fillna("Não informado")
    base["aplicou_exclusiva"] = base["tipo_beneficio_id"].eq(1)
    base["aplicou_beneficio"] = base["tipo_beneficio_id"].isin([1, 3])
    # ELEGÍVEL (definição PROVISÓRIA): item de até R$ 80 mil, orçamento não sigiloso,
    # modalidade com disputa. Exceções do art. 49 (ex.: menos de 3 fornecedores
    # locais/regionais) NÃO estão aqui: exigem leitura do edital/justificativa.
    base["elegivel_exclusiva"] = (
        ~base["orcamento_sigiloso"]
        & (base["valor_estimado_item"] > 0)
        & (base["valor_estimado_item"] <= LIMITE_EXCLUSIVA)
        & base["modalidade_id"].isin([4, 5, 6, 7])
    )
    base["homologado"] = base["situacao_item_id"].eq(2)
    base["deserto"] = base["situacao_item_id"].eq(4)
    base["fracassado"] = base["situacao_item_id"].eq(5)
    base["venc_meepp_se_homologado"] = base["venc_meepp"].where(base["homologado"]).astype("float")
    # data_deserto_ou_fracassado é uma APROXIMAÇÃO (dataAtualizacao do item), não uma data
    # oficial de "declaração de deserto/fracassado" — a API do PNCP não tem esse campo.
    base["data_deserto_ou_fracassado"] = base["data_atualizacao_item"].where(
        base["deserto"] | base["fracassado"])
    # funil da amostra do artigo (números, para filtrar fácil no jamovi):
    # 0 = fora de pregão eletrônico | 1 = pregão eletrônico | 2 = + homologado em 2025
    # 3 = + elegível à exclusividade (amostra final: filtrar etapa_funil_2025 = 3)
    base["ano_homologacao"] = base["data_homologacao"].dt.year.astype("Int64")
    pe = base["modalidade_id"].eq(6)
    h25 = pe & base["homologado"] & base["ano_homologacao"].eq(2025).fillna(False).astype(bool)
    base["etapa_funil_2025"] = (pe.astype(int) + h25.astype(int)
                                + (h25 & base["elegivel_exclusiva"]).astype(int))
    # % do valor do item que foi para ME/EPP: 100% se o vencedor for ME/EPP, 0% caso contrário
    # (regra da aba "Dicionário de variáveis" da planilha de coleta manual)
    base["pct_valor_meepp_item"] = base["venc_meepp"].astype("float") * 100
    base["faixa_valor"] = pd.cut(base["valor_estimado_item"],
                                 [0, 10_000, 20_000, 50_000, 80_000, 200_000, float("inf")],
                                 labels=["até 10 mil", "10-20 mil", "20-50 mil", "50-80 mil",
                                         "80-200 mil", "acima de 200 mil"])
    # cidade/UF do fornecedor vencedor (fonte: BrasilAPI, a partir do CNPJ; ver comando "fornecedores")
    mapa = mapa_fornecedores()
    if mapa:
        def loc(cnpjs):
            if pd.isna(cnpjs):
                return pd.Series([pd.NA, pd.NA])
            partes = [c.strip() for c in str(cnpjs).split(";") if c.strip()]
            if len(partes) == 1 and partes[0] in mapa:
                return pd.Series(mapa[partes[0]])
            return pd.Series([pd.NA, pd.NA])  # mais de um vencedor no item: não dá para atribuir 1 cidade
        base[["cidade_fornecedor", "uf_fornecedor"]] = base["cnpj_fornecedor_vencedor"].apply(loc)
    else:
        base["cidade_fornecedor"], base["uf_fornecedor"] = pd.NA, pd.NA

    # formata o CNPJ só na saída (a busca acima já usou os dígitos crus para casar com o cache)
    base["cnpj_fornecedor_vencedor"] = base["cnpj_fornecedor_vencedor"].apply(
        lambda v: "; ".join(fmt_cnpj(p) for p in str(v).split("; ")) if pd.notna(v) else v)

    base.to_csv(OUT / "base_itens_uberlandia.csv", index=False, encoding="utf-8-sig")
    return base


def tabela(df, por):
    g = df.groupby(por, dropna=False, observed=True)
    t = g.agg(itens=("id_compra", "size"),
              com_exclusiva=("aplicou_exclusiva", "sum"),
              pct_homologado=("homologado", "mean"),
              pct_deserto=("deserto", "mean"),
              pct_fracassado=("fracassado", "mean"),
              pct_venc_meepp=("venc_meepp_se_homologado", "mean"))
    t.insert(2, "aderencia_exclusiva", t["com_exclusiva"] / t["itens"])
    return t.round(3)


def resumos(base):
    e = base[base["elegivel_exclusiva"]]
    saidas = {
        "resumo_aderencia_geral": tabela(e.assign(todos="Uberlândia"), "todos"),
        "resumo_aderencia_por_ano": tabela(e, "ano"),
        "resumo_aderencia_por_orgao": tabela(e, "orgao").sort_values("itens", ascending=False),
        "resumo_aderencia_por_faixa": tabela(e, "faixa_valor"),
        # comparação central: entre ELEGÍVEIS, quem aplicou x quem não aplicou
        "resumo_desfecho_por_aplicacao": tabela(e, "aplicou_exclusiva"),
        "resumo_tipo_beneficio_todos_itens": (base.groupby("tipo_beneficio").size()
                                              .rename("itens").to_frame()),
    }
    for nome, t in saidas.items():
        t.to_csv(OUT / f"{nome}.csv", encoding="utf-8-sig")
        print(f"\n=== {nome} ===\n{t.to_string()}")


DICIONARIO = [
    ("id_compra", "Número de controle PNCP da contratação (CNPJ-1-seq/ano)", "contratações"),
    ("numero_item", "Número do item dentro da contratação", "itens"),
    ("valor_estimado_item", "Valor total estimado do item (R$); base do limite de R$ 80 mil", "itens: valorTotal"),
    ("orcamento_sigiloso", "Orçamento sigiloso (valor estimado indisponível)", "itens"),
    ("modalidade / modalidade_id", "Modalidade da contratação (pregão, concorrência, dispensa)", "contratações"),
    ("tipo_beneficio_id / tipo_beneficio", "1 Exclusiva; 2 Subcontratação; 3 Cota; 4 Sem benefício; 5 Não se aplica", "itens: tipoBeneficio"),
    ("aplicou_exclusiva", "Item marcado como participação exclusiva ME/EPP (tipo 1)", "derivada"),
    ("elegivel_exclusiva", "Item de até R$ 80 mil, orçamento aberto, modalidade com disputa (PROVISÓRIA)", "derivada"),
    ("situacao_item_id", "1 Em andamento; 2 Homologado; 3 Cancelado; 4 Deserto; 5 Fracassado", "itens"),
    ("venc_meepp", "Vencedor do item é ME ou EPP (porte 1 ou 2)", "resultados: porteFornecedorId"),
    ("n_vencedores", "Nº de fornecedores vencedores no item", "resultados"),
    ("orgao / unidade", "Órgão e unidade administrativa contratante", "contratações"),
    ("faixa_valor", "Faixa do valor estimado do item", "derivada"),
    ("cnpj_fornecedor_vencedor", "CNPJ do vencedor do item (só quando há 1 único vencedor)", "resultados: niFornecedor"),
    ("cidade_fornecedor / uf_fornecedor", "Município/UF do vencedor, pelo CNPJ na Receita Federal", "BrasilAPI (fonte externa ao PNCP; ver comando 'fornecedores')"),
    ("porte_fornecedor_vencedor", "Porte do vencedor do item (ME, EPP, Demais...), conforme informado no PNCP", "resultados: porteFornecedorId"),
    ("ano_homologacao", "Ano da homologação do item", "resultados: dataResultado"),
    ("etapa_funil_2025", "Etapa do funil da amostra: 0 fora de pregão eletrônico; 1 pregão eletrônico; 2 + homologado em 2025; 3 + elegível (amostra final)", "derivada"),
    ("data_homologacao", "Data oficial da homologação do item (só quando há resultado)", "resultados: dataResultado"),
    ("data_deserto_ou_fracassado", "APROXIMAÇÃO: data da última atualização do item, só quando deserto/fracassado. Não é uma data oficial de deserto/fracassado — a API do PNCP não disponibiliza esse campo.", "itens: dataAtualizacao"),
]


def tratar(uasgs=None):
    if not (OUT / "raw" / "itens").exists():
        sys.exit("Rode primeiro: python pncp_uberlandia.py baixar --inicio AAAA-MM --fim AAAA-MM")
    dfc, dfi, dfr = carregar()
    print(f"Contratações: {len(dfc)} | itens: {len(dfi)} | resultados: {len(dfr)}")
    base = montar_base(dfc, dfi, dfr, uasgs)
    pd.DataFrame(DICIONARIO, columns=["variavel", "descricao", "origem"]).to_csv(
        OUT / "dicionario_variaveis.csv", index=False, encoding="utf-8-sig")
    resumos(base)

    nulos = base["tipo_beneficio_id"].isna().mean()
    print(f"\n[qualidade] itens sem tipo de benefício informado: {nulos:.1%}")
    print(f"[qualidade] itens elegíveis: {int(base['elegivel_exclusiva'].sum())} de {len(base)}")
    if AUSENTES:
        print(f"[atenção] campos não encontrados na API (confira nomes): {sorted(AUSENTES)}")
    print(f"\nArquivos salvos em: {OUT.resolve()}")


def unidades():
    """Lista as unidades (UASGs) municipais encontradas nas contratações já baixadas."""
    cont = {}
    for f in (OUT / "raw" / "contratacoes").glob("*.json"):
        for c in json.loads(f.read_text(encoding="utf-8")):
            if c["orgaoEntidade"].get("esferaId") != "M":
                continue
            u = c["unidadeOrgao"]
            chave = (str(u.get("codigoUnidade")), u.get("nomeUnidade"),
                     c["orgaoEntidade"].get("razaosocial") or c["orgaoEntidade"].get("razaoSocial"))
            cont[chave] = cont.get(chave, 0) + 1
    print("contratações | UASG | unidade | órgão")
    for (cod, nome, org), n in sorted(cont.items(), key=lambda x: -x[1]):
        print(f"{n:>5} | {cod:<8} | {nome} | {org}")


def parse_uasgs(txt):
    return {u.strip() for u in txt.split(",") if u.strip()} if txt else None


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("baixar", help="baixa contratações, itens e resultados")
    b.add_argument("--inicio", required=True, help="AAAA-MM")
    b.add_argument("--fim", required=True, help="AAAA-MM")
    b.add_argument("--tam", type=int, default=50, help="tamanho da página (padrão 50)")
    b.add_argument("--uasg", help="UASG(s) separadas por vírgula, ex.: 123456,654321")
    t = sub.add_parser("tratar", help="monta a base analítica e os resumos")
    t.add_argument("--uasg", help="UASG(s) separadas por vírgula")
    sub.add_parser("unidades", help="lista UASGs municipais encontradas (para escolher o filtro)")
    sub.add_parser("fornecedores", help="consulta cidade/UF dos fornecedores vencedores (fonte: BrasilAPI, fora do PNCP)")
    a = ap.parse_args()

    if a.cmd == "baixar":
        s = sessao()
        baixar_contratacoes(s, a.inicio, a.fim, a.tam)
        baixar_itens(s, a.tam, parse_uasgs(a.uasg))
        print("\nConcluído. Confira dados_pncp/erros.log (se existir) e rode: tratar")
    elif a.cmd == "unidades":
        unidades()
    elif a.cmd == "fornecedores":
        baixar_fornecedores(sessao_externa())
    else:
        tratar(parse_uasgs(a.uasg))


if __name__ == "__main__":
    main()
