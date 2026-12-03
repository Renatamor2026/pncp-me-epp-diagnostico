#!/usr/bin/env python3
"""Número de ME/EPP ativas sediadas em Uberlândia, por seção da CNAE,
a partir dos Dados Abertos do CNPJ (Receita Federal).

Critério (registrado também na aba 'Critérios' do Excel):
  - estabelecimento MATRIZ (sede), situação cadastral 02 (ativa), município = Uberlândia;
  - CNAE fiscal PRINCIPAL da sede, agregado em seção (A–U);
  - porte da empresa: 01 = ME, 03 = EPP; MEI identificado pela tabela Simples (opção MEI = S,
    sem data de exclusão) e apresentado à parte, porque o MEI é, em regra, enquadrado como ME.

Uso (Colab, na pasta pncp):
  python me_epp_uberlandia.py --saida me_epp_uberlandia.xlsx
Opções: --mes 2026-11 (padrão: o mais recente), --cidade UBERLANDIA, --uf MG, --manter-zip
"""
import argparse
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
import pandas as pd
import requests

URLS = ["https://arquivos.receitafederal.gov.br/dados/cnpj/dados_abertos_cnpj/",
        "https://dadosabertos.rfb.gov.br/CNPJ/dados_abertos_cnpj/"]
DIVISOES = [(1, 3, "A"), (5, 9, "B"), (10, 33, "C"), (35, 35, "D"), (36, 39, "E"), (41, 43, "F"),
            (45, 47, "G"), (49, 53, "H"), (55, 56, "I"), (58, 63, "J"), (64, 66, "K"), (68, 68, "L"),
            (69, 75, "M"), (77, 82, "N"), (84, 84, "O"), (85, 85, "P"), (86, 88, "Q"), (90, 93, "R"),
            (94, 96, "S"), (97, 97, "T"), (99, 99, "U")]
NOMES = {"A": "Agropecuária", "B": "Indústrias extrativas", "C": "Indústrias de transformação",
         "D": "Eletricidade e gás", "E": "Água, esgoto e resíduos", "F": "Construção",
         "G": "Comércio; reparação de veículos", "H": "Transporte e armazenagem",
         "I": "Alojamento e alimentação", "J": "Informação e comunicação",
         "K": "Atividades financeiras", "L": "Atividades imobiliárias",
         "M": "Atividades profissionais, científicas e técnicas",
         "N": "Atividades administrativas e serviços complementares", "O": "Administração pública",
         "P": "Educação", "Q": "Saúde humana e serviços sociais", "R": "Artes, cultura e esporte",
         "S": "Outras atividades de serviços", "T": "Serviços domésticos",
         "U": "Organismos internacionais"}


def sem_acento(t):
    return unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode().upper().strip()


def secao(cnae):
    try:
        div = int(str(cnae).zfill(7)[:2])
    except ValueError:
        return None
    for a, b, s in DIVISOES:
        if a <= div <= b:
            return s
    return None


TOKEN = "YggdBLfdninEJX9"   # compartilhamento público da Receita (Nextcloud/WebDAV)
RAIZ = "https://arquivos.receitafederal.gov.br"
DAV = [f"{RAIZ}/public.php/dav/files/{TOKEN}/", f"{RAIZ}/public.php/webdav/"]
SESS = requests.Session()


def propfind(url):
    """Lista o conteúdo de uma pasta WebDAV: devolve [(nome, url_completa, é_pasta)]."""
    r = SESS.request("PROPFIND", url, headers={"Depth": "1"}, timeout=60)
    if r.status_code not in (200, 207):
        raise RuntimeError(f"HTTP {r.status_code}")
    from urllib.parse import urljoin, unquote, urlparse
    proprio = unquote(urlparse(url).path).rstrip("/")
    saida = []
    for h in re.findall(r"<[^>]*href[^>]*>([^<]+)</", r.text, flags=re.I):
        caminho = unquote(urlparse(h).path if h.startswith("http") else h)
        if caminho.rstrip("/") == proprio:
            continue
        nome = caminho.rstrip("/").split("/")[-1]
        saida.append((nome, urljoin(url, h), caminho.endswith("/")))
    return saida


def achar_dav(mes):
    """Procura, até 4 níveis abaixo da raiz, a pasta AAAA-MM mais recente que tenha Estabelecimentos0.zip."""
    for raiz in DAV:
        try:
            SESS.auth = (TOKEN, "")
            fila, pastas = [(raiz, 0)], []
            while fila:
                url, nivel = fila.pop(0)
                for nome, u, pasta in propfind(url):
                    if pasta and re.fullmatch(r"\d{4}-\d{2}", nome):
                        pastas.append((nome, u))
                    elif pasta and nivel < 4:
                        fila.append((u, nivel + 1))
            if mes:
                pastas = [p for p in pastas if p[0] == mes]
            for nome, u in sorted(pastas, reverse=True):
                itens = propfind(u)
                nomes = {n for n, _, p in itens if not p}
                if "Estabelecimentos0.zip" in nomes:
                    print(f"  pasta {nome} encontrada em {raiz}")
                    return u, nomes
            print(f"  (nenhuma pasta AAAA-MM com os arquivos em {raiz})")
        except Exception as e:
            print(f"  (não abriu {raiz}: {e})")
    return None


def achar_html(base, mes):
    r = requests.get(base, timeout=60)
    r.raise_for_status()
    meses = sorted(set(re.findall(r'href="(\d{4}-\d{2})/?"', r.text)))
    pasta = base.rstrip("/") + "/" + (mes or (meses[-1] if meses else "")) + "/"
    r = requests.get(pasta, timeout=60)
    r.raise_for_status()
    return pasta, set(re.findall(r'href="([^"]+\.zip)"', r.text))


def achar_base(url_manual, mes):
    if url_manual and "public.php" not in url_manual:
        SESS.auth = None
        return achar_html(url_manual, mes)
    if url_manual:
        SESS.auth = (TOKEN, "")
        return url_manual.rstrip("/") + "/", {n for n, _, p in propfind(url_manual.rstrip("/") + "/") if not p}
    achado = achar_dav(mes)
    if achado:
        return achado
    for base in URLS:                       # endereços antigos (podem ter saído do ar)
        try:
            SESS.auth = None
            return achar_html(base, mes)
        except Exception as e:
            print(f"  (não abriu {base}: {e})")
    sys.exit("Não consegui localizar os arquivos da Receita automaticamente. Abra "
             f"{RAIZ}/index.php/s/{TOKEN} no navegador, entre em Dados > Cadastros > CNPJ > mês mais recente "
             "e me envie um print da lista de arquivos.")


def baixar(url, destino):
    with SESS.get(url, stream=True, timeout=120) as r:
        r.raise_for_status()
        with open(destino, "wb") as f:
            for parte in r.iter_content(1 << 20):
                f.write(parte)


def ler(zip_path, usecols):
    with zipfile.ZipFile(zip_path) as z:
        nome = z.namelist()[0]
        with z.open(nome) as f:
            yield from pd.read_csv(f, sep=";", header=None, dtype=str, encoding="latin-1",
                                   usecols=usecols, chunksize=1_000_000, quotechar='"')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", default=None, help="pasta do mês, ex.: https://.../dados_abertos_cnpj/2026-11/")
    ap.add_argument("--mes", default=None)
    ap.add_argument("--cidade", default="UBERLANDIA")
    ap.add_argument("--uf", default="MG")
    ap.add_argument("--saida", default="me_epp_uberlandia.xlsx")
    ap.add_argument("--tmp", default="/content/cnpj_tmp")
    ap.add_argument("--cache", default=None, help="pasta para guardar os resultados parciais (use uma pasta do Drive para não perdê-los)")
    ap.add_argument("--manter-zip", action="store_true")
    a = ap.parse_args()

    base, nomes_arq = achar_base(a.url, a.mes)
    print("Pasta de dados:", base)
    tmp = Path(a.tmp)
    tmp.mkdir(parents=True, exist_ok=True)
    pcache = Path(a.cache) if a.cache else tmp
    pcache.mkdir(parents=True, exist_ok=True)
    arq = lambda prefixo: sorted(n for n in nomes_arq if re.fullmatch(rf"{prefixo}\d*\.zip", n))

    def obter(nome):
        p = tmp / nome
        if not p.exists():
            print("  baixando", nome)
            baixar(base + nome, p)
        return p

    # 1) código do município
    mz = obter("Municipios.zip")
    cod = None
    with zipfile.ZipFile(mz) as z, z.open(z.namelist()[0]) as f:
        for _, linha in pd.read_csv(f, sep=";", header=None, dtype=str, encoding="latin-1").iterrows():
            if sem_acento(linha[1]) == sem_acento(a.cidade):
                cod = linha[0]
    if cod is None:
        sys.exit(f"Município {a.cidade} não encontrado em Municipios.zip")
    print(f"Código do município na Receita: {cod}")

    # 2) sedes ativas no município (resultado guardado: se o script for interrompido, retoma daqui)
    cache_sedes = pcache / f"sedes_{cod}.csv"
    partes = []
    for nome in ([] if cache_sedes.exists() else arq("Estabelecimentos")):
        p = obter(nome)
        for ch in ler(p, [0, 3, 5, 11, 19, 20]):
            ch.columns = ["cnpj_basico", "matriz_filial", "situacao", "cnae", "uf", "mun"]
            f = ch[(ch["mun"] == cod) & (ch["situacao"] == "02") & (ch["matriz_filial"] == "1")]
            if len(f):
                partes.append(f[["cnpj_basico", "cnae"]])
        if not a.manter_zip:
            p.unlink()
    if cache_sedes.exists():
        print("  usando sedes já calculadas:", cache_sedes)
        sedes = pd.read_csv(cache_sedes, dtype=str)
    else:
        sedes = pd.concat(partes).drop_duplicates("cnpj_basico")
        sedes.to_csv(cache_sedes, index=False)
    print(f"Sedes ativas em {a.cidade}: {len(sedes)}")
    basicos = set(sedes["cnpj_basico"])

    # 3) porte
    cache_porte = pcache / f"porte_{cod}.csv"
    port = []
    for nome in ([] if cache_porte.exists() else arq("Empresas")):
        p = obter(nome)
        for ch in ler(p, [0, 5]):
            ch.columns = ["cnpj_basico", "porte"]
            f = ch[ch["cnpj_basico"].isin(basicos)]
            if len(f):
                port.append(f)
        if not a.manter_zip:
            p.unlink()
    if cache_porte.exists():
        port = pd.read_csv(cache_porte, dtype=str)
    else:
        port = pd.concat(port).drop_duplicates("cnpj_basico")
        port.to_csv(cache_porte, index=False)

    # 4) MEI
    p = obter("Simples.zip") if "Simples.zip" in nomes_arq else None
    mei = set()
    if p is not None:
        for ch in ler(p, [0, 4, 6]):
            ch.columns = ["cnpj_basico", "mei", "dt_exclusao_mei"]
            f = ch[ch["cnpj_basico"].isin(basicos)]
            mei |= set(f.loc[(f["mei"] == "S") & (f["dt_exclusao_mei"].isna() | f["dt_exclusao_mei"].isin(["", "00000000"])), "cnpj_basico"])
        if not a.manter_zip:
            p.unlink()

    d = sedes.merge(port, on="cnpj_basico", how="left")
    d["secao_cnae"] = d["cnae"].map(secao)
    d["is_mei"] = d["cnpj_basico"].isin(mei)
    d["classe"] = "Demais / não informado"
    d.loc[d["porte"] == "01", "classe"] = "ME"
    d.loc[d["porte"] == "03", "classe"] = "EPP"
    d["classe_detalhe"] = d["classe"]
    d.loc[(d["classe"] == "ME") & d["is_mei"], "classe_detalhe"] = "ME (MEI)"
    d.loc[(d["classe"] == "ME") & ~d["is_mei"], "classe_detalhe"] = "ME (exceto MEI)"

    tab = pd.crosstab(d["secao_cnae"], d["classe_detalhe"]).reindex(
        columns=["ME (exceto MEI)", "ME (MEI)", "EPP", "Demais / não informado"], fill_value=0)
    tab["ME/EPP sem MEI"] = tab["ME (exceto MEI)"] + tab["EPP"]
    tab["ME/EPP com MEI"] = tab["ME/EPP sem MEI"] + tab["ME (MEI)"]
    tab.insert(0, "descricao_secao", [NOMES.get(s, "") for s in tab.index])
    tab = tab.sort_values("ME/EPP com MEI", ascending=False)
    tot = tab.drop(columns="descricao_secao").sum()
    tab.loc["TOTAL"] = ["", *tot.values]
    tab = tab.reset_index().rename(columns={"secao_cnae": "secao_cnae"})

    crit = pd.DataFrame({"critério": [
        f"Fonte: Dados Abertos do CNPJ, Receita Federal; pasta {base}",
        "Universo: estabelecimentos MATRIZ com situação cadastral ativa e município = " + a.cidade + "/" + a.uf,
        "Seção da CNAE: pelo CNAE fiscal principal da sede (divisões 01–99 agrupadas nas seções A–U)",
        "Porte: campo porte da tabela Empresas (01 = ME, 03 = EPP); MEI pela tabela Simples (opção MEI = S, sem exclusão)",
        "Colunas 'sem MEI' e 'com MEI' apresentadas separadamente porque o MEI é, em regra, enquadrado como ME",
        "O cadastro mostra empresas existentes, não fornecedores competitivos nem interessados em contratar com o poder público"]})
    with pd.ExcelWriter(a.saida, engine="openpyxl") as w:
        tab.to_excel(w, "ME-EPP por seção CNAE", index=False)
        crit.to_excel(w, "Critérios", index=False)
        d.drop(columns=["is_mei"]).to_csv(a.saida.replace(".xlsx", "_empresas.csv"), index=False)
        for ws in w.book.worksheets:
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    max(len(str(c.value)) for c in col if c.value is not None) + 2, 70)
    print(tab.to_string(index=False))
    print("\nArquivo salvo em:", a.saida)


if __name__ == "__main__":
    main()
