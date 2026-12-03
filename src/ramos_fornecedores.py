#!/usr/bin/env python3
"""Passos 1 e 2: ramos (seção CNAE) mais frequentes e origem/porte dos vencedores.

Não faz nenhuma consulta nova: usa o cache já baixado pelo comando 'fornecedores'
(dados_pncp/raw/fornecedores/<cnpj>.json, resposta da BrasilAPI com cnae_fiscal).

Uso (Colab, na pasta pncp):
  python ramos_fornecedores.py --base dados_pncp/base_itens_uberlandia.csv \
      --cache dados_pncp/raw/fornecedores --saida ramos_fornecedores.xlsx
"""
import argparse
import json
import re
from pathlib import Path
import pandas as pd

DIVISOES = [  # (divisão inicial, final, seção)
    (1, 3, "A"), (5, 9, "B"), (10, 33, "C"), (35, 35, "D"), (36, 39, "E"), (41, 43, "F"),
    (45, 47, "G"), (49, 53, "H"), (55, 56, "I"), (58, 63, "J"), (64, 66, "K"), (68, 68, "L"),
    (69, 75, "M"), (77, 82, "N"), (84, 84, "O"), (85, 85, "P"), (86, 88, "Q"), (90, 93, "R"),
    (94, 96, "S"), (97, 97, "T"), (99, 99, "U")]
NOMES = {"A": "Agropecuária", "B": "Indústrias extrativas", "C": "Indústrias de transformação",
         "D": "Eletricidade e gás", "E": "Água, esgoto e resíduos", "F": "Construção",
         "G": "Comércio; reparação de veículos", "H": "Transporte e armazenagem",
         "I": "Alojamento e alimentação", "J": "Informação e comunicação",
         "K": "Atividades financeiras", "L": "Atividades imobiliárias",
         "M": "Atividades profissionais, científicas e técnicas",
         "N": "Atividades administrativas e serviços complementares",
         "O": "Administração pública", "P": "Educação", "Q": "Saúde humana e serviços sociais",
         "R": "Artes, cultura e esporte", "S": "Outras atividades de serviços",
         "T": "Serviços domésticos", "U": "Organismos internacionais"}


def secao(cnae):
    try:
        div = int(str(int(cnae)).zfill(7)[:2])
    except (TypeError, ValueError):
        return None
    for a, b, s in DIVISOES:
        if a <= div <= b:
            return s
    return None


def booleano(s):
    return s.astype(str).str.strip().str.lower().isin(["true", "1", "1.0", "sim"])


def sem_acento(t):
    import unicodedata
    return unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode().upper().strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default="dados_pncp/base_itens_uberlandia.csv")
    ap.add_argument("--cache", default="dados_pncp/raw/fornecedores")
    ap.add_argument("--saida", default="ramos_fornecedores.xlsx")
    ap.add_argument("--cidade", default="UBERLANDIA")
    ap.add_argument("--uf", default="MG")
    a = ap.parse_args()

    b = pd.read_csv(a.base, dtype=str)
    b["aplicou"] = booleano(b["aplicou_exclusiva"])
    b["etapa"] = pd.to_numeric(b["etapa_funil_2025"], errors="coerce")
    s = b[(b["etapa"] == 3) & (~b["aplicou"])].copy()           # os 548 itens / 73 pregões
    s["cnpj"] = s["cnpj_fornecedor_vencedor"].fillna("").str.replace(r"\D", "", regex=True)

    # CNAE principal do vencedor, a partir do cache
    cache = {}
    for f in Path(a.cache).glob("*.json"):
        j = json.loads(f.read_text(encoding="utf-8"))
        cache[f.stem] = (j.get("cnae_fiscal"), j.get("cnae_fiscal_descricao"))
    s["cnae"] = s["cnpj"].map(lambda c: cache.get(c, (None, None))[0])
    s["cnae_desc"] = s["cnpj"].map(lambda c: cache.get(c, (None, None))[1])
    s["secao_cnae"] = s["cnae"].map(secao)

    n_total = len(s)
    com_venc = s["cnpj"].str.len().eq(14)
    com_cnae = s["secao_cnae"].notna()
    print(f"Itens da amostra documental (sem exclusividade): {n_total}")
    print(f"  com CNPJ único de vencedor: {com_venc.sum()} | com CNAE no cache: {com_cnae.sum()}")

    # PASSO 1: ramos
    g = s[com_cnae].groupby("secao_cnae").agg(
        itens=("id_compra", "size"), pregoes=("id_compra", "nunique")).reset_index()
    g["descricao_secao"] = g["secao_cnae"].map(NOMES)
    g["% dos itens"] = (100 * g["itens"] / g["itens"].sum()).round(1)
    g = g.sort_values("itens", ascending=False)
    g["% acumulado"] = g["% dos itens"].cumsum().round(1)
    g = g[["secao_cnae", "descricao_secao", "itens", "pregoes", "% dos itens", "% acumulado"]]

    top_cnae = (s[com_cnae].groupby(["secao_cnae", "cnae", "cnae_desc"]).agg(
        itens=("id_compra", "size"), pregoes=("id_compra", "nunique")).reset_index()
        .sort_values("itens", ascending=False).head(30))

    # PASSO 2: origem e porte dos vencedores
    c = s["cidade_fornecedor"].map(sem_acento)
    u = s["uf_fornecedor"].map(sem_acento)
    s["origem"] = "Sem informação"
    ok = com_venc & s["cidade_fornecedor"].notna()
    s.loc[ok, "origem"] = "Fora de " + a.uf
    s.loc[ok & (u == a.uf), "origem"] = f"Em {a.uf}, fora de Uberlândia"
    s.loc[ok & (u == a.uf) & (c == a.cidade), "origem"] = "Sediado em Uberlândia"
    ordem = ["Sediado em Uberlândia", f"Em {a.uf}, fora de Uberlândia", f"Fora de {a.uf}", "Sem informação"]
    orig = s["origem"].value_counts().reindex(ordem).fillna(0).astype(int).rename("itens").reset_index()
    orig.columns = ["origem do vencedor", "itens"]
    orig["%"] = (100 * orig["itens"] / n_total).round(1)
    orig["pregões"] = [s.loc[s["origem"] == o, "id_compra"].nunique() for o in orig["origem do vencedor"]]

    porte = s["porte_fornecedor_vencedor"].fillna("Sem informação").value_counts().rename("itens").reset_index()
    porte.columns = ["porte do vencedor", "itens"]
    porte["%"] = (100 * porte["itens"] / n_total).round(1)

    cruz = pd.crosstab(s.loc[com_cnae, "secao_cnae"], s.loc[com_cnae, "origem"]).reindex(
        columns=ordem, fill_value=0)
    cruz["total"] = cruz.sum(axis=1)
    cruz["% sediados em Uberlândia"] = (100 * cruz[ordem[0]] / cruz["total"]).round(1)
    cruz = cruz.sort_values("total", ascending=False).reset_index()

    # espaço para o dado externo (passo 3), já com as seções mais frequentes
    ext = g[["secao_cnae", "descricao_secao"]].copy()
    ext["ME_EPP_ativas_Uberlandia"] = ""
    ext["fonte_e_data_da_consulta"] = ""

    with pd.ExcelWriter(a.saida, engine="openpyxl") as w:
        g.to_excel(w, "1 Ramos (seção CNAE)", index=False)
        top_cnae.to_excel(w, "1b CNAEs mais frequentes", index=False)
        orig.to_excel(w, "2 Origem do vencedor", index=False)
        porte.to_excel(w, "2b Porte do vencedor", index=False)
        cruz.to_excel(w, "2c Seção x origem", index=False)
        ext.to_excel(w, "3 Preencher (Mapa Empresas)", index=False)
        for ws in w.book.worksheets:
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    max(len(str(x.value)) for x in col if x.value is not None) + 2, 50)
    print("\nRamos (seção CNAE):\n", g.to_string(index=False))
    print("\nOrigem do vencedor:\n", orig.to_string(index=False))
    print("\nArquivo salvo em:", a.saida)


if __name__ == "__main__":
    main()
