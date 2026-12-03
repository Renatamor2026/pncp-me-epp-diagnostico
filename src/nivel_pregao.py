#!/usr/bin/env python3
"""Distribuição da exclusividade ME/EPP no nível do pregão (contratação).

Amostra: itens com etapa_funil_2025 == 3 (pregão eletrônico, homologado em 2025, elegível).
Uso (Colab):
  python nivel_pregao.py --base dados_pncp/base_itens_uberlandia.csv --saida nivel_pregao.xlsx
"""
import argparse
import numpy as np
import pandas as pd


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default="dados_pncp/base_itens_uberlandia.csv")
    ap.add_argument("--saida", default="nivel_pregao.xlsx")
    a = ap.parse_args()

    b = pd.read_csv(a.base, dtype={"id_compra": str})
    b["aplicou"] = b["aplicou_exclusiva"].astype(str).str.strip().str.lower().isin(["true", "1", "1.0", "sim"])
    b["srp_b"] = b["srp"].astype(str).str.strip().str.lower().isin(["true", "1", "1.0", "sim"])
    s = b[b["etapa_funil_2025"] == 3]

    p = s.groupby("id_compra").agg(
        numero_pregao=("numero_pregao", "first"),
        srp=("srp_b", "max"),
        itens_cabiveis=("aplicou", "size"),
        itens_com_exclusiva=("aplicou", "sum"),
    ).reset_index()
    p["itens_sem_exclusiva"] = p["itens_cabiveis"] - p["itens_com_exclusiva"]
    p["pct_itens_com_exclusiva"] = (100 * p["itens_com_exclusiva"] / p["itens_cabiveis"]).round(1)
    p["perfil"] = np.select(
        [p["itens_com_exclusiva"] == p["itens_cabiveis"], p["itens_com_exclusiva"] == 0],
        ["Todos os itens com exclusividade", "Nenhum item com exclusividade"],
        default="Misto (alguns itens)")
    p["srp"] = p["srp"].map({True: "Sim", False: "Não"})

    n = len(p)
    ordem = ["Todos os itens com exclusividade", "Misto (alguns itens)", "Nenhum item com exclusividade"]
    dist = p["perfil"].value_counts().reindex(ordem).fillna(0).astype(int).rename("pregoes").reset_index()
    dist.columns = ["perfil", "pregoes"]
    dist["%"] = (100 * dist["pregoes"] / n).round(1)

    por_srp = pd.crosstab(p["srp"], p["perfil"]).reindex(columns=ordem, fill_value=0)
    por_srp["total"] = por_srp.sum(axis=1)

    desc = p["pct_itens_com_exclusiva"].describe().round(1).rename("pct_itens_com_exclusiva").reset_index()
    desc.columns = ["estatística", "valor"]

    with pd.ExcelWriter(a.saida, engine="openpyxl") as w:
        dist.to_excel(w, "Distribuição", index=False)
        por_srp.reset_index().to_excel(w, "Perfil x SRP", index=False)
        desc.to_excel(w, "Descritivas", index=False)
        p.sort_values(["perfil", "numero_pregao"]).to_excel(w, "Por pregão", index=False)
        for ws in w.book.worksheets:
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    max(len(str(c.value)) for c in col if c.value is not None) + 2, 45)
    csv = a.saida.replace(".xlsx", "_por_pregao.csv")
    p.sort_values(["perfil", "numero_pregao"]).to_csv(csv, index=False, encoding="utf-8-sig")
    print("CSV para o jamovi:", csv)
    print(f"Pregões na amostra: {n}\n")
    print(dist.to_string(index=False))
    print("\nPerfil x SRP:\n", por_srp.to_string())
    print("\nArquivo salvo em:", a.saida)


if __name__ == "__main__":
    main()
