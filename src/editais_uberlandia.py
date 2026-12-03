#!/usr/bin/env python3
"""
Triagem dos editais, POR CONTRATAÇÃO, dos pregões eletrônicos de Uberlândia em que a
exclusividade para ME/EPP era cabível (item de até R$ 80 mil) e NÃO foi aplicada.

Este script continua o pncp_uberlandia.py: ele lê a base_itens_uberlandia.csv gerada
pelo comando "tratar" (precisa ter a coluna etapa_funil_2025).

USO (3 comandos, nesta ordem)
    pip install requests pandas pypdf openpyxl
    python editais_uberlandia.py selecionar --amostra 20
    python editais_uberlandia.py baixar
    python editais_uberlandia.py analisar

  selecionar  lista as contratações-alvo (com pelo menos 1 item cabível sem exclusividade)
              e marca uma amostra estratificada (SRP x serviço) para a validação manual.
  baixar      baixa edital, termo de referência, estudo técnico etc. de cada contratação,
              pela API do PNCP. É retomável: o que já foi baixado é pulado.
  analisar    extrai o texto dos arquivos, procura termos ligados à exclusividade e às
              exceções do art. 49 da LC 123/2006 e gera uma planilha para VALIDAÇÃO MANUAL.

Opções úteis
    selecionar --amostra N     tamanho da amostra para validação (padrão 20)
    baixar --so-amostra        baixa só as contratações da amostra
    baixar --limite N          baixa só as N primeiras (teste rápido)
    baixar --todos             baixa TODOS os documentos da contratação (padrão: só os
                               tipos relevantes: edital, termo de referência, estudo
                               técnico, projeto básico, aviso, anexos, justificativas)
    analisar --so-amostra      analisa só a amostra

IMPORTANTE: o resultado é uma TRIAGEM por palavras-chave, não uma decisão. A classificação
final de cada contratação é feita por quem lê os trechos (colunas em branco na planilha).

FONTES (API pública do PNCP, sem login)
    Lista:    GET /v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/arquivos
    Download: GET /v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/arquivos/{sequencialDocumento}
"""
import argparse
import html
import io
import json
import os
import re
import sys
import time
import zipfile
from pathlib import Path

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_PNCP = os.environ.get("PNCP_BASE", "https://pncp.gov.br/pncp-api/v1")
OUT = Path("dados_pncp")
ED = OUT / "editais"
BASE_CSV = OUT / "base_itens_uberlandia.csv"
ALVO = ED / "contratacoes_alvo.csv"
PAUSA = 0.3
LIMITE_DOCS_SEM_FILTRO = 10  # se nenhum tipo relevante for reconhecido, baixa no máximo isto

# id da contratação no PNCP: CNPJ(14)-esfera/tipo-SEQUENCIAL/ANO
ID_RE = re.compile(r"^(\d{14})-\d+-(\d+)/(\d{4})$")
TIPOS_RELEVANTES = re.compile(
    r"edital|termo\s+de\s+refer|estudo\s+t[eé]cnico|projeto\s+b[aá]sico|aviso|anexo|justificativa",
    re.I)

# ---------------------------------------------------------------------------
# LIVRO DE CÓDIGOS AUTOMÁTICO: categoria -> (descrição, expressões regulares)
# (?i:...) = sem diferenciar maiúsculas; ME/EPP é buscado com maiúsculas para não casar
# palavras comuns ("me", "epp" dentro de outras palavras).
# ---------------------------------------------------------------------------
ME_EPP = r"(?:\bME\b|\bEPP\b|ME/EPP|(?i:microempresas?|empresas?\s+de\s+pequeno\s+porte))"
CATEGORIAS = {
    "exclusividade_prevista": (
        "Texto prevê participação exclusiva de ME/EPP",
        [rf"(?i:exclusiv\w*)[^.]{{0,100}}{ME_EPP}",
         rf"{ME_EPP}[^.]{{0,100}}(?i:exclusiv\w*)",
         r"(?i:itens?\s+exclusiv\w+)"]),
    "ampla_participacao": (
        "Texto fala em ampla participação / ampla concorrência",
        [r"(?i:ampla\s+participa[cç][aã]o)", r"(?i:ampla\s+concorr[eê]ncia)",
         r"(?i:participa[cç][aã]o\s+ampla)"]),
    "cota_reservada": (
        "Cota reservada (até 25%) para ME/EPP",
        [r"(?i:cota\s+reservada)", r"(?i:cota\s+de\s+at[eé]\s+25)", r"(?i:cota\s+principal)",
         r"(?i:vinte\s+e\s+cinco\s+por\s+cento)"]),
    "cita_art48_49_lc123": (
        "Cita o art. 48 ou 49 e/ou a LC 123/2006",
        [r"(?i:art(?:igo|s?\.?)?\s*\.?\s*4[89]\b)",
         r"(?i:lei\s+complementar\s+(?:n[ºo°.]*\s*)?123)", r"(?i:\bLC\s*(?:n[ºo°.]*\s*)?123)"]),
    "menos_de_3_fornecedores": (
        "Art. 49, II: sem mínimo de 3 fornecedores competitivos ME/EPP local/regional",
        [r"(?i:tr[eê]s\s+fornecedores)", r"(?i:\b3\s*\(tr[eê]s\)\s*fornecedores)",
         r"(?i:m[ií]nimo\s+de\s+(?:3|tr[eê]s))", r"(?i:fornecedores\s+competitivos)",
         r"(?i:sediados?\s+local\s+ou\s+regionalmente)"]),
    "nao_vantajoso_prejuizo": (
        "Art. 49, III: tratamento não vantajoso / prejuízo ao conjunto ou complexo do objeto",
        [r"(?i:n[aã]o\s+(?:for|seja|se\s+mostr\w+|representar)\s+vantaj\w+)",
         r"(?i:n[aã]o\s+vantajos\w+)", r"(?i:preju[ií]zo\s+ao\s+conjunto)",
         r"(?i:complexo\s+do\s+objeto)", r"(?i:conjunto\s+(?:ou\s+complexo\s+)?do\s+objeto)"]),
    "lote_ou_grupo": (
        "Licitação/adjudicação por lote ou grupo (valor do lote pode passar de R$ 80 mil)",
        [r"(?i:(?:licita[cç][aã]o|adjudica[cç][aã]o|julgamento)\s+(?:por|em)\s+(?:lote|grupo))",
         r"(?i:menor\s+pre[cç]o\s+(?:por|global\s+por)\s+(?:lote|grupo))"]),
    "limite_80_mil": (
        "Menciona o limite de R$ 80.000",
        [r"R\$\s*80\.000", r"(?i:oitenta\s+mil\s+reais)"]),
    "servico_mao_de_obra": (
        "Serviço com dedicação exclusiva de mão de obra / cessão de mão de obra (contexto)",
        [r"(?i:dedica[cç][aã]o\s+exclusiva\s+de\s+m[aã]o\s+de\s+obra)",
         r"(?i:cess[aã]o\s+de\s+m[aã]o\s+de\s+obra)"]),
}
CATEGORIAS_COMP = {k: (d, [re.compile(p) for p in ps]) for k, (d, ps) in CATEGORIAS.items()}

# Categorias que a PESSOA usa para a codificação final (livro de códigos)
CODIGOS_FINAIS = [
    ("1", "Art. 49, II (LC 123/2006): menos de 3 fornecedores ME/EPP competitivos local ou regionalmente"),
    ("2", "Art. 49, III: tratamento não vantajoso ou prejuízo ao conjunto/complexo do objeto"),
    ("3", "Cota reservada (art. 48, III) usada no lugar da exclusividade"),
    ("4", "Item agrupado em lote/grupo (valor do lote acima de R$ 80 mil)"),
    ("5", "Edital prevê exclusividade para o item (divergente do registro do PNCP)"),
    ("6", "Ampla participação sem justificativa localizada"),
    ("7", "Outra justificativa (descrever em 'observacao')"),
    ("8", "Não localizado / documento sem texto legível"),
]


# ---------------------------------------------------------------------------
# utilidades
# ---------------------------------------------------------------------------
def sessao():
    s = requests.Session()
    retry = Retry(total=5, backoff_factor=2, status_forcelist=[429, 500, 502, 503, 504],
                  allowed_methods=["GET"])
    s.mount("https://", HTTPAdapter(max_retries=retry))
    s.mount("http://", HTTPAdapter(max_retries=retry))
    s.headers.update({"Accept": "application/json, */*",
                      "User-Agent": "pesquisa-academica-uberlandia/1.0"})
    return s


def log_erro(msg):
    ED.mkdir(parents=True, exist_ok=True)
    with open(ED / "erros_editais.log", "a", encoding="utf-8") as f:
        f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {msg}\n")


def como_bool(s):
    if s.dtype == bool:
        return s
    return s.astype(str).str.strip().str.lower().isin(["true", "1", "sim", "verdadeiro"])


def nome_seguro(id_compra):
    return id_compra.replace("/", "_")


def ler_alvo(so_amostra):
    if not ALVO.exists():
        sys.exit("Rode primeiro: python editais_uberlandia.py selecionar")
    a = pd.read_csv(ALVO, dtype={"id_compra": str, "cnpj": str})
    if so_amostra:
        a = a[a["amostra_validacao"] == "Sim"]
    return a


# ---------------------------------------------------------------------------
# 1. SELECIONAR
# ---------------------------------------------------------------------------
def selecionar(amostra):
    if not BASE_CSV.exists():
        sys.exit(f"Não achei {BASE_CSV}. Rode antes: python pncp_uberlandia.py tratar --uasg SUA_UASG")
    b = pd.read_csv(BASE_CSV, dtype={"id_compra": str})
    if "etapa_funil_2025" not in b.columns:
        sys.exit("A base não tem a coluna etapa_funil_2025. Atualize o pncp_uberlandia.py e rode "
                 "'tratar' de novo.")
    e = b[b["etapa_funil_2025"] == 3].copy()  # pregão eletrônico, homologado em 2025, elegível
    e["_com"] = como_bool(e["aplicou_exclusiva"])
    e["_sem"] = ~e["_com"]
    e["_valor_sem"] = e["valor_estimado_item"].where(e["_sem"], 0)
    e["_serv_sem"] = e["_sem"] & e["categoria_item"].astype(str).str.contains("Servi", case=False)
    e["_srp"] = como_bool(e["srp"])

    g = e.groupby("id_compra")
    res = g.agg(
        numero_pregao=("numero_pregao", "first"),
        ano=("ano", "first"),
        unidade=("unidade", "first"),
        srp=("_srp", "first"),
        link_pncp=("link_pncp", "first"),
        n_itens_cabiveis=("numero_item", "size"),
        n_itens_com_exclusiva=("_com", "sum"),
        n_itens_sem_exclusiva=("_sem", "sum"),
        valor_estimado_sem_exclusiva=("_valor_sem", "sum"),
        tem_servico=("_serv_sem", "any"),
    ).reset_index()
    tipos = (e[e["_sem"]].groupby("id_compra")["tipo_beneficio"]
             .agg(lambda x: "; ".join(sorted(set(x.dropna().astype(str))))).rename("tipos_beneficio_sem_excl"))
    res = res.merge(tipos, on="id_compra", how="left")
    alvo = res[res["n_itens_sem_exclusiva"] > 0].copy()

    parsed = alvo["id_compra"].str.extract(ID_RE)
    alvo["cnpj"], alvo["seq"], alvo["ano_pncp"] = parsed[0], parsed[1], parsed[2]
    invalidos = alvo["cnpj"].isna().sum()
    if invalidos:
        print(f"Atenção: {invalidos} id_compra fora do padrão esperado (ficam sem download).")

    alvo["amostra_validacao"] = "Sim"
    n = len(alvo)
    if amostra and amostra < n:
        alvo["amostra_validacao"] = "Não"
        escolhidos = []
        for _, sub in alvo.groupby(["srp", "tem_servico"]):
            k = max(1, round(amostra * len(sub) / n))
            escolhidos += list(sub.sample(min(k, len(sub)), random_state=42).index)
        alvo.loc[escolhidos, "amostra_validacao"] = "Sim"

    ED.mkdir(parents=True, exist_ok=True)
    alvo.to_csv(ALVO, index=False, encoding="utf-8-sig")

    print(f"Itens cabíveis (amostra do artigo): {len(e)}  |  sem exclusividade: {int(e['_sem'].sum())}")
    print(f"Contratações com pelo menos 1 item cabível: {len(res)}  |  alvo (com item sem "
          f"exclusividade): {n}")
    print("Alvo por SRP:", alvo["srp"].value_counts().to_dict())
    print(f"Amostra para validação manual: {(alvo['amostra_validacao'] == 'Sim').sum()} contratações")
    print(f"Salvo em {ALVO}")


# ---------------------------------------------------------------------------
# 2. BAIXAR
# ---------------------------------------------------------------------------
def get_json(s, url):
    r = s.get(url, timeout=60)
    if r.status_code == 204 or not r.content:
        return None
    if r.status_code == 404:
        return None
    r.raise_for_status()
    return r.json()


def tipo_arquivo(conteudo):
    """Descobre o formato pelo conteúdo (o PNCP não informa Content-Type de forma confiável)."""
    if conteudo[:4] == b"%PDF":
        return "pdf"
    if conteudo[:2] == b"PK":
        try:
            nomes = zipfile.ZipFile(io.BytesIO(conteudo)).namelist()
        except zipfile.BadZipFile:
            return "bin"
        return "docx" if "word/document.xml" in nomes else "zip"
    if conteudo[:4] == b"\xd0\xcf\x11\xe0":
        return "doc"  # Word antigo: não suportado
    return "bin"


def nome_membro(info):
    """Nome do arquivo dentro do zip, corrigindo acentos quando o zip foi feito no Windows (cp437)."""
    n = info.filename
    if not (info.flag_bits & 0x800):
        try:
            n = n.encode("cp437").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return n


def extrair_zip(conteudo, destino_base, contador, nivel=0):
    """Extrai PDFs e DOCX de um zip, inclusive de zips dentro de zips (até 3 níveis).
    Mantém o nome original de cada arquivo (ex.: "EDITAL PE RP 257-2025")."""
    salvos = []
    with zipfile.ZipFile(io.BytesIO(conteudo)) as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            nome = nome_membro(info)
            sub = nome.lower().rsplit(".", 1)[-1]
            dados = z.read(info)
            if sub in ("pdf", "docx"):
                contador[0] += 1
                slug = re.sub(r'[\\/:*?"<>|\r\n]+', "_", Path(nome).stem).strip()[:80]
                p = destino_base.with_name(f"{destino_base.name}_z{contador[0]}__{slug}.{sub}")
                p.write_bytes(dados)
                salvos.append(p)
            elif sub == "zip" and nivel < 3:
                try:
                    salvos += extrair_zip(dados, destino_base, contador, nivel + 1)
                except zipfile.BadZipFile:
                    log_erro(f"zip interno inválido: {destino_base.name}: {nome}")
            else:
                log_erro(f"formato não extraído ({sub}): {destino_base.name}: {nome}")
    return salvos


def salvar_documento(destino_base, conteudo):
    """Salva o arquivo; se for .zip, extrai só os PDFs/DOCX de dentro. Devolve os caminhos salvos."""
    ext = tipo_arquivo(conteudo)
    if ext == "zip":
        return extrair_zip(conteudo, destino_base, [0])
    p = destino_base.with_name(f"{destino_base.name}.{ext}")
    p.write_bytes(conteudo)
    return [p]


def baixar(limite, todos, so_amostra):
    a = ler_alvo(so_amostra)
    if limite:
        a = a.head(limite)
    s = sessao()
    (ED / "listas").mkdir(parents=True, exist_ok=True)
    (ED / "arquivos").mkdir(parents=True, exist_ok=True)
    total = len(a)
    n_arq = n_falhas = n_sem_doc = 0
    for i, row in enumerate(a.itertuples(index=False), 1):
        m = ID_RE.match(str(row.id_compra))
        if not m:
            continue
        cnpj, seq, ano = m.group(1), int(m.group(2)), int(m.group(3))
        safe = nome_seguro(row.id_compra)
        base_url = f"{BASE_PNCP}/orgaos/{cnpj}/compras/{ano}/{seq}/arquivos"
        lista_f = ED / "listas" / f"{safe}.json"
        if lista_f.exists():
            docs = json.loads(lista_f.read_text(encoding="utf-8"))
        else:
            try:
                js = get_json(s, base_url)
            except Exception as e:
                log_erro(f"lista {row.id_compra}: {e}")
                n_falhas += 1
                continue
            docs = js.get("documentos", []) if isinstance(js, dict) else (js or [])
            lista_f.write_text(json.dumps(docs, ensure_ascii=False), encoding="utf-8")
            time.sleep(PAUSA)

        ativos = [d for d in docs if d.get("statusAtivo", True) is not False]
        if todos:
            escolhidos = ativos
        else:
            escolhidos = [d for d in ativos
                          if TIPOS_RELEVANTES.search(f"{d.get('tipoDocumentoNome', '')} {d.get('titulo', '')}")]
            if not escolhidos:
                escolhidos = ativos[:LIMITE_DOCS_SEM_FILTRO]
        if not escolhidos:
            n_sem_doc += 1
        for d in escolhidos:
            sd = d.get("sequencialDocumento")
            if sd is None:
                continue
            destino = ED / "arquivos" / f"{safe}__{sd}"
            if list((ED / "arquivos").glob(f"{safe}__{sd}.*")) or \
               list((ED / "arquivos").glob(f"{safe}__{sd}_z*.*")):
                continue  # já baixado
            try:
                r = s.get(f"{base_url}/{sd}", timeout=180)
                r.raise_for_status()
                salvar_documento(destino, r.content)
                n_arq += 1
            except Exception as e:
                log_erro(f"download {row.id_compra} doc {sd}: {e}")
                n_falhas += 1
            time.sleep(PAUSA)
        if i % 10 == 0 or i == total:
            print(f"  {i}/{total} contratações processadas ({n_arq} arquivos novos)")
    print(f"Concluído. Arquivos novos: {n_arq}. Contratações sem documento no PNCP: {n_sem_doc}. "
          f"Falhas: {n_falhas}" + (" (veja dados_pncp/editais/erros_editais.log; rode de novo para tentar "
                                    "essas outra vez)." if n_falhas else "."))


# ---------------------------------------------------------------------------
# 3. ANALISAR
# ---------------------------------------------------------------------------
def paginas_pdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:
        sys.exit("Instale a biblioteca: pip install pypdf")
    r = PdfReader(str(path))
    if r.is_encrypted:
        try:
            r.decrypt("")
        except Exception:
            return None
    out = []
    for p in r.pages:
        try:
            out.append(p.extract_text() or "")
        except Exception:
            out.append("")
    return out


def paginas_docx(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
    xml = re.sub(r"</w:p>", "\n", xml)
    xml = re.sub(r"<[^>]+>", "", xml)
    return [html.unescape(xml)]


def texto_do_arquivo(path):
    """Devolve a lista de páginas (usa cache em editais/texto/). None se não deu para ler."""
    cache = ED / "texto" / f"{path.name}.json"
    if cache.exists():
        return json.loads(cache.read_text(encoding="utf-8"))
    try:
        pag = paginas_pdf(path) if path.suffix == ".pdf" else paginas_docx(path)
    except SystemExit:
        raise
    except Exception as e:
        log_erro(f"leitura {path.name}: {e}")
        return None
    if pag is None:
        return None
    cache.parent.mkdir(parents=True, exist_ok=True)
    cache.write_text(json.dumps(pag, ensure_ascii=False), encoding="utf-8")
    return pag


def sem_texto_util(paginas):
    """PDF escaneado: quase nenhum texto extraído por página."""
    if not paginas:
        return True
    return sum(len(p.strip()) for p in paginas) < 50 * len(paginas)


def buscar(paginas, janela=250, max_por_pagina_cat=3):
    """Procura as categorias e devolve (contagem por categoria, lista de trechos)."""
    cont = {k: 0 for k in CATEGORIAS_COMP}
    trechos = []
    for num, txt in enumerate(paginas, 1):
        t = re.sub(r"\s+", " ", txt)
        for cat, (_, pats) in CATEGORIAS_COMP.items():
            achados = sorted((m.start(), m.end()) for p in pats for m in p.finditer(t))
            cont[cat] += len(achados)
            ultimo_fim, guardados = -1, 0
            for ini, fim in achados:
                if ini < ultimo_fim or guardados >= max_por_pagina_cat:
                    continue
                a, b = max(0, ini - janela), min(len(t), fim + janela)
                trechos.append((num, cat, ("…" if a > 0 else "") + t[a:b] + ("…" if b < len(t) else "")))
                ultimo_fim, guardados = b, guardados + 1
    return cont, trechos


def pre_classificar(c, tem_texto):
    """SUGESTÃO automática (a decisão final é da pessoa que valida)."""
    if not tem_texto:
        return "8 - Sem texto legível / sem documento (verificar manualmente)"
    if c["menos_de_3_fornecedores"]:
        return "1 - Possível art. 49, II (menos de 3 fornecedores)"
    if c["nao_vantajoso_prejuizo"]:
        return "2 - Possível art. 49, III (não vantajoso / prejuízo ao conjunto)"
    if c["cota_reservada"] and not c["exclusividade_prevista"]:
        return "3 - Cota reservada mencionada"
    if c["lote_ou_grupo"]:
        return "4 - Julgamento por lote/grupo mencionado (verificar valor do lote)"
    if c["exclusividade_prevista"]:
        return "5 - Exclusividade mencionada (verificar se vale para o item)"
    if c["ampla_participacao"]:
        return "6 - Ampla participação, sem justificativa localizada"
    return "8 - Nenhuma menção localizada (verificar manualmente)"


def analisar(so_amostra):
    a = ler_alvo(so_amostra)
    pasta = ED / "arquivos"
    if not pasta.exists():
        sys.exit("Rode primeiro: python editais_uberlandia.py baixar")
    linhas, todos_trechos = [], []
    for i, row in enumerate(a.itertuples(index=False), 1):
        safe = nome_seguro(row.id_compra)
        lista_f = ED / "listas" / f"{safe}.json"
        meta = {}
        if lista_f.exists():
            for d in json.loads(lista_f.read_text(encoding="utf-8")):
                meta[str(d.get("sequencialDocumento"))] = d
        arquivos = sorted(p for p in pasta.glob(f"{safe}__*") if p.suffix in (".pdf", ".docx"))
        total = {k: 0 for k in CATEGORIAS_COMP}
        n_sem_texto, nomes = 0, []
        for p in arquivos:
            sd = re.search(r"__(\d+)", p.name).group(1)
            d = meta.get(sd, {})
            nome_doc = f"{d.get('tipoDocumentoNome', '')} - {d.get('titulo', p.name)}".strip(" -")
            partes = p.stem.split("__")
            if len(partes) >= 3:  # arquivo que veio dentro de um zip: mostra o nome original
                nome_doc = f"{partes[2]}  [{nome_doc}]"
            nomes.append(nome_doc)
            pag = texto_do_arquivo(p)
            if pag is None or sem_texto_util(pag):
                n_sem_texto += 1
                continue
            cont, trechos = buscar(pag)
            for k, v in cont.items():
                total[k] += v
            for num, cat, tr in trechos:
                todos_trechos.append({
                    "id_compra": row.id_compra, "documento": nome_doc,
                    "pagina": num if p.suffix == ".pdf" else "",
                    "categoria_automatica": cat, "trecho": tr})
        tem_texto = len(arquivos) > n_sem_texto
        linha = {
            "id_compra": row.id_compra, "numero_pregao": row.numero_pregao, "unidade": row.unidade,
            "srp": row.srp, "link_pncp": row.link_pncp,
            "n_itens_cabiveis": row.n_itens_cabiveis, "n_itens_sem_exclusiva": row.n_itens_sem_exclusiva,
            "tipos_beneficio_sem_excl": row.tipos_beneficio_sem_excl,
            "amostra_validacao": row.amostra_validacao,
            "n_documentos": len(arquivos), "n_documentos_sem_texto": n_sem_texto,
            "documentos": " | ".join(nomes),
        }
        linha.update({f"n_{k}": v for k, v in total.items()})
        linha["pre_classificacao_automatica"] = pre_classificar(total, tem_texto)
        linha.update({"codigo_final": "", "onde_encontrou": "", "observacao": ""})
        linhas.append(linha)
        if i % 20 == 0 or i == len(a):
            print(f"  {i}/{len(a)} contratações analisadas")

    df = pd.DataFrame(linhas)
    tr = pd.DataFrame(todos_trechos, columns=["id_compra", "documento", "pagina",
                                              "categoria_automatica", "trecho"])
    tr["codigo_final"], tr["observacao"] = "", ""
    cod = pd.DataFrame(CODIGOS_FINAIS, columns=["codigo_final", "descricao"])
    cat = pd.DataFrame([(k, d, " || ".join(ps)) for k, (d, ps) in CATEGORIAS.items()],
                       columns=["categoria_automatica", "descricao", "expressoes_regulares"])

    ED.mkdir(parents=True, exist_ok=True)
    try:
        saida = ED / "triagem_editais.xlsx"
        with pd.ExcelWriter(saida, engine="openpyxl") as w:
            df.to_excel(w, sheet_name="contratacoes", index=False)
            tr.to_excel(w, sheet_name="trechos", index=False)
            cod.to_excel(w, sheet_name="codigos_finais", index=False)
            cat.to_excel(w, sheet_name="busca_automatica", index=False)
            from openpyxl.styles import Alignment
            for nome, larguras in {
                "contratacoes": {"A": 34, "C": 28, "E": 40, "L": 60, "V": 52, "X": 30, "Y": 40},
                "trechos": {"A": 34, "B": 40, "D": 28, "E": 110},
                "codigos_finais": {"B": 100}, "busca_automatica": {"B": 70, "C": 100},
            }.items():
                ws = w.sheets[nome]
                ws.freeze_panes = "B2"
                for col, larg in larguras.items():
                    ws.column_dimensions[col].width = larg
                for linha in ws.iter_rows(min_row=2):
                    for c in linha:
                        c.alignment = Alignment(wrap_text=True, vertical="top")
    except ImportError:
        saida = ED / "triagem_editais_contratacoes.csv"
        df.to_csv(saida, index=False, encoding="utf-8-sig")
        tr.to_csv(ED / "triagem_editais_trechos.csv", index=False, encoding="utf-8-sig")
        print("(openpyxl ausente: gerei CSVs. Para Excel: pip install openpyxl)")
    print(f"Pronto: {saida}")
    print(df["pre_classificacao_automatica"].value_counts().to_string())


# ---------------------------------------------------------------------------
# 4. TERMOS: tabela da seção "Da exclusividade de participação de ME e EPP" do Termo de Referência
# ---------------------------------------------------------------------------
TR_ARQUIVO = re.compile(r"termo\s+(?:de\s+)?ref", re.I)
TR_TITULO = re.compile(r"Da\s+exclusividade\s+de\s+participa[cç][aã]o\s+de\s+ME\s+e\s+EPP", re.I)
TR_FIM = re.compile(r"\n\s*(?:Da|Do)\s+[^\n]{3,80}\n\s*\d+\.\d+|\n\s*\d{1,2}\.\s+[A-ZÀ-Ú][A-ZÀ-Ú ]{4,}")
TR_RODAPE = re.compile(
    r"^\s*(?:Requisi[cç][aã]o nr|Atualiza[cç][aã]o\s*:|Termo de Refer[eê]ncia Compras|P\s?á\s?g\s?i\s?n\s?a|"
    r"Av\.|CEP\s*:|Telefone\s*:|www\.|\d{1,3}\s*$)", re.I)
TR_LINHA_ITEM = re.compile(
    r"(?<![\d.,])(\d{1,3}) (ME- ?EPP|MPE|AC) (.+?) (\d{6,8}) ([A-Z]{1,4}) ([\d.]+) R\$ ([\d.,]+) R\$ ([\d.,]+)")
TR_GRUPO = re.compile(r"VALOR TOTAL DO GRUPO (\d+):\s*R\$\s*([\d.,]+)", re.I)


def texto_corrido(path):
    pag = texto_do_arquivo(path)
    return None if pag is None else "\n".join(pag)


def limpar_secao(corpo):
    linhas = [l for l in corpo.split("\n") if l.strip() and not TR_RODAPE.match(l)]
    return re.sub(r"[ \t]+", " ", "\n".join(linhas)).strip()


def extrair_secao(texto):
    """Devolve o texto da seção 'Da exclusividade de participação de ME e EPP' (ou None)."""
    cands = []
    for m in TR_TITULO.finditer(texto):
        resto = limpar_secao(texto[m.end():m.end() + 6000])  # tira rodapés de página antes de achar o fim
        fim = TR_FIM.search("\n" + resto)
        corpo = ("\n" + resto)[:fim.start()] if fim else resto[:2000]
        cands.append(corpo.strip()[:3000])
    boas = [c for c in cands if re.match(r"\d+\.\d+", c)]  # ignora a linha do sumário
    pool = boas or cands
    return max(pool, key=len) if pool else None


def classificar_secao(sec):
    """Marcações simples sobre o texto da seção. A interpretação é de quem lê."""
    if not sec:
        return {"tr_resumo": "Seção não localizada (verificar manualmente)"}
    t = sec.lower()
    ampla = "ampla concorr" in t
    excl = "exclusiv" in t
    cota = "cota" in t
    art = sorted(set(re.findall(r"art\.?\s*4[89]\s*,?\s*(?:inciso|incisos|inc\.)?\s*([ivx]+(?:\s*e\s*[ivx]+)?)", sec, re.I)))
    justif49 = bool(re.search(r"art\.?\s*49|tr[eê]s fornecedores|n[aã]o\s+(?:for|seja)\s+vantaj|preju[ií]zo ao conjunto",
                              t))
    placeholder = bool(re.search(r"\b(?:item|grupo|lote)\s+x\b", t))
    if placeholder:
        resumo = "Texto-modelo não preenchido (ex.: 'item X')"
    elif ampla and excl:
        resumo = "Misto: parte exclusiva ME/EPP, parte ampla concorrência"
    elif ampla:
        resumo = "Ampla concorrência" + ("" if justif49 else " (sem justificativa do art. 49 no texto)")
    elif excl:
        resumo = "Exclusiva ME/EPP"
    else:
        resumo = "Outro (ler o texto)"
    return {"tr_resumo": resumo, "tr_cita_ampla": ampla, "tr_cita_exclusiva": excl,
            "tr_cita_cota": cota, "tr_art_48_incisos": "; ".join(a.upper() for a in art),
            "tr_justificativa_art49": justif49, "tr_modelo_nao_preenchido": placeholder}


def extrair_itens_tr(texto, id_compra):
    """Linhas da tabela de itens que têm a coluna 'ME-EPP ou AC'. Só reconhece o formato em que a
    coluna vem junto de cada item (outros formatos, ex.: por grupo, ficam para leitura manual)."""
    t = re.sub(r"\s+", " ", texto)
    linhas = []
    for m in TR_LINHA_ITEM.finditer(t):
        tag = "ME-EPP" if m.group(2).replace(" ", "").startswith("ME") else m.group(2)
        linhas.append({"id_compra": id_compra, "numero_item": int(m.group(1)), "tr_tipo_participacao": tag,
                       "tr_descricao": m.group(3)[:200], "tr_cadastro": m.group(4), "tr_unidade": m.group(5),
                       "tr_quantidade": m.group(6), "tr_valor_unit": m.group(7), "tr_valor_total": m.group(8)})
    return linhas


def termos(so_amostra):
    a = ler_alvo(so_amostra)
    pasta = ED / "arquivos"
    if not pasta.exists():
        sys.exit("Rode primeiro: python editais_uberlandia.py baixar")
    secoes, itens = [], []
    for row in a.itertuples(index=False):
        safe = nome_seguro(row.id_compra)
        trs = sorted(p for p in pasta.glob(f"{safe}__*")
                     if p.suffix == ".pdf" and len(p.stem.split("__")) >= 3
                     and TR_ARQUIVO.search(p.stem.split("__", 2)[2]))
        linha = {"id_compra": row.id_compra, "numero_pregao": row.numero_pregao, "srp": row.srp,
                 "link_pncp": row.link_pncp, "n_itens_cabiveis": row.n_itens_cabiveis,
                 "n_itens_sem_exclusiva": row.n_itens_sem_exclusiva,
                 "tr_arquivo": " | ".join(p.stem.split("__", 2)[2] for p in trs)}
        if not trs:
            linha["tr_resumo"] = "Termo de referência não encontrado entre os arquivos baixados"
            secoes.append(linha)
            continue
        texto = texto_corrido(trs[0])
        if texto is None or not texto.strip():
            linha["tr_resumo"] = "Sem texto legível (verificar manualmente)"
            secoes.append(linha)
            continue
        sec = extrair_secao(texto)
        linha["tr_titulo_secao"] = "Da exclusividade de participação de ME e EPP" if sec else ""
        linha["tr_secao_texto"] = sec or ""
        linha.update(classificar_secao(sec))
        grupos = TR_GRUPO.findall(re.sub(r"\s+", " ", texto))
        linha["tr_valor_por_grupo"] = "; ".join(f"Grupo {g}: R$ {v}" for g, v in grupos)
        it = extrair_itens_tr(texto, row.id_compra)
        linha["tr_n_itens_com_coluna_me_epp"] = len(it)
        itens += it
        linha.update({"codigo_final": "", "observacao": ""})
        secoes.append(linha)

    df = pd.DataFrame(secoes)
    di = pd.DataFrame(itens)
    # cota reservada: o mesmo código de cadastro aparece com AC e com ME-EPP (item dividido em duas cotas)
    if len(di):
        tipos = di.groupby(["id_compra", "tr_cadastro"])["tr_tipo_participacao"].agg(lambda x: set(x))
        di["tr_item_dividido_em_cotas"] = [
            {"AC", "ME-EPP"} <= tipos[(i, c)] for i, c in zip(di["id_compra"], di["tr_cadastro"])]
        if BASE_CSV.exists():
            b = pd.read_csv(BASE_CSV, dtype={"id_compra": str})
            b = b[["id_compra", "numero_item", "tipo_beneficio", "aplicou_exclusiva", "valor_estimado_item",
                   "etapa_funil_2025"]].rename(columns={"tipo_beneficio": "pncp_tipo_beneficio",
                                                        "aplicou_exclusiva": "pncp_aplicou_exclusiva",
                                                        "valor_estimado_item": "pncp_valor_estimado_item"})
            di = di.merge(b, on=["id_compra", "numero_item"], how="left")
            excl_pncp = di["pncp_aplicou_exclusiva"].astype(str).str.lower().eq("true")
            di["divergencia"] = ""
            dividido = di["tr_item_dividido_em_cotas"]
            di.loc[(di["tr_tipo_participacao"] == "ME-EPP") & ~excl_pncp & di["pncp_tipo_beneficio"].notna(),
                   "divergencia"] = "TR prevê ME/EPP; PNCP não registra exclusividade"
            di.loc[(di["tr_tipo_participacao"] == "AC") & excl_pncp, "divergencia"] = \
                "TR prevê ampla concorrência; PNCP registra exclusividade"
            # item dividido em duas linhas (AC + ME-EPP) = cota principal + cota reservada (art. 48, III)
            di.loc[dividido & (di["tr_tipo_participacao"] == "ME-EPP") & ~excl_pncp, "divergencia"] = \
                "Cota reservada de item dividido (art. 48, III): não é descumprimento"
            di.loc[dividido & (di["tr_tipo_participacao"] == "AC"), "divergencia"] = \
                "Cota principal de item dividido (AC): faz par com cota reservada"
    ED.mkdir(parents=True, exist_ok=True)
    saida = ED / "termos_exclusividade.xlsx"
    try:
        from openpyxl.styles import Alignment
        with pd.ExcelWriter(saida, engine="openpyxl") as w:
            df.to_excel(w, sheet_name="secao_exclusividade", index=False)
            (di if len(di) else pd.DataFrame({"aviso": ["Nenhuma tabela de itens com coluna ME-EPP/AC "
                                                       "reconhecida"]})).to_excel(w, sheet_name="itens_tr", index=False)
            for nome in w.sheets:
                ws = w.sheets[nome]
                ws.freeze_panes = "B2"
                for col in ws.columns:
                    ws.column_dimensions[col[0].column_letter].width = 26
                for linha_ in ws.iter_rows(min_row=2):
                    for c in linha_:
                        c.alignment = Alignment(wrap_text=True, vertical="top")
            ws = w.sheets["secao_exclusividade"]
            if "tr_secao_texto" in df.columns:
                ws.column_dimensions[ws.cell(1, list(df.columns).index("tr_secao_texto") + 1).column_letter].width = 90
    except ImportError:
        saida = ED / "termos_exclusividade_secao.csv"
        df.to_csv(saida, index=False, encoding="utf-8-sig")
        di.to_csv(ED / "termos_exclusividade_itens.csv", index=False, encoding="utf-8-sig")
        print("(openpyxl ausente: gerei CSVs)")
    print(f"Pronto: {saida}")
    print(df["tr_resumo"].value_counts().to_string())
    if len(di):
        print(f"Itens lidos da coluna ME-EPP/AC: {len(di)} (em {di['id_compra'].nunique()} contratações)")
        if "divergencia" in di.columns:
            print(di["divergencia"].replace("", "sem divergência").value_counts().to_string())


# ---------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s1 = sub.add_parser("selecionar", help="lista as contratações-alvo e marca a amostra")
    s1.add_argument("--amostra", type=int, default=20)
    s2 = sub.add_parser("baixar", help="baixa os documentos das contratações-alvo")
    s2.add_argument("--limite", type=int)
    s2.add_argument("--todos", action="store_true")
    s2.add_argument("--so-amostra", action="store_true")
    s3 = sub.add_parser("analisar", help="extrai texto, busca termos e gera a planilha")
    s3.add_argument("--so-amostra", action="store_true")
    s4 = sub.add_parser("termos", help="tabela da seção de exclusividade ME/EPP dos termos de referência")
    s4.add_argument("--so-amostra", action="store_true")
    args = ap.parse_args()
    if args.cmd == "selecionar":
        selecionar(args.amostra)
    elif args.cmd == "baixar":
        baixar(args.limite, args.todos, args.so_amostra)
    elif args.cmd == "termos":
        termos(args.so_amostra)
    else:
        analisar(args.so_amostra)


if __name__ == "__main__":
    main()
