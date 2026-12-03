# Diagnóstico da exclusividade ME/EPP em pregões eletrônicos (PNCP)

Scripts em Python que reproduzem, para **qualquer município**, o diagnóstico feito para Uberlândia (MG) sobre a aplicação da exclusividade para microempresas e empresas de pequeno porte (LC 123/2006, art. 48) nos itens de pregões eletrônicos, com base no Portal Nacional de Contratações Públicas (PNCP).

> Os dados **não** estão neste repositório. Os scripts os baixam das APIs públicas do PNCP. O resultado mede o **registro** de exclusividade no PNCP; não avalia se a não aplicação foi juridicamente correta (art. 49).

## O que há aqui

| Etapa | Script | Para que serve |
|---|---|---|
| 1 | `src/pncp_uberlandia.py` | Baixa contratações, itens e resultados do PNCP e monta a base por item (`baixar`, `tratar`, `unidades`, `fornecedores`) |
| 2 | `src/nivel_pregao.py` | Distribuição no nível do pregão (todos / alguns / nenhum item com exclusividade) |
| 3 | `src/editais_uberlandia.py` | Baixa editais e termos de referência e extrai a seção sobre exclusividade (`selecionar`, `baixar`, `analisar`, `termos`) |
| 4 | `src/ramos_fornecedores.py` | Ramos (seção CNAE) e origem/porte dos vencedores |
| 5 | `src/me_epp_uberlandia.py` | Conta ME/EPP ativas no município por seção CNAE (Dados Abertos do CNPJ, Receita Federal) |

Os nomes dos arquivos mantêm "uberlandia" por motivo histórico; o município é parâmetro (ver abaixo).

A classificação das razões (leitura dos termos de referência) é **manual**: o script `editais_uberlandia.py` só localiza e organiza os trechos para a leitura. A planilha final de justificativas desta pesquisa não faz parte do repositório porque depende dessa leitura.

## Instalação

```bash
pip install -r requirements.txt
```
Funciona no Google Colab (monte o Drive e rode dentro de uma pasta de trabalho).

## Uso mínimo

```bash
# 1. descubra a UASG do órgão (opcional)
python src/pncp_uberlandia.py baixar --inicio 2025-01 --fim 2025-01   # teste de 1 mês
python src/pncp_uberlandia.py unidades

# 2. baixe e trate (ajuste o período e a UASG)
python src/pncp_uberlandia.py baixar --inicio 2024-10 --fim 2026-08 --uasg SUA_UASG
python src/pncp_uberlandia.py fornecedores      # cidade/UF/CNAE dos vencedores (BrasilAPI)
python src/pncp_uberlandia.py tratar --uasg SUA_UASG

# 3. análise no nível do pregão
python src/nivel_pregao.py --base dados_pncp/base_itens_uberlandia.csv

# 4. ramos e origem dos vencedores; ME/EPP no município (opcionais)
python src/ramos_fornecedores.py
python src/me_epp_uberlandia.py --cidade "NOME DO MUNICIPIO" --uf UF

# 5. editais (opcional)
python src/editais_uberlandia.py selecionar
python src/editais_uberlandia.py baixar
python src/editais_uberlandia.py termos
```

## Adaptar para outro município

1. Defina o código IBGE do município (7 dígitos) antes de rodar:
   `export PNCP_IBGE=3550308` (exemplo: São Paulo). No Colab: `%env PNCP_IBGE=3550308`.
2. Use `unidades` para listar as UASGs municipais encontradas e passe a desejada em `--uasg`.
3. Nos scripts 4 e 5, use `--cidade` e `--uf`.
4. O recorte de "elegível" (item de até R$ 80 mil, orçamento não sigiloso, modalidade com disputa) é **provisório**: não enxerga as exceções do art. 49, lotes/grupos acima do limite nem cotas. Confira no texto dos editais.

## Limites conhecidos

- A amostra é de **itens com resultado homologado no ano de estudo**; itens desertos e fracassados ficam fora.
- A data de homologação é a menor `dataResultado` dos resultados do item.
- Itens do mesmo pregão não são independentes; por isso há a tabulação por pregão.
- Cidade, UF e CNAE do vencedor vêm da BrasilAPI (Receita Federal), fonte externa ao PNCP.
- Os endereços de download dos Dados Abertos do CNPJ mudam. O script `me_epp_uberlandia.py` foi executado com sucesso em dez/2026 sobre a base de 2026-11, no compartilhamento público da Receita (WebDAV); se o endereço mudar, use `--url`. Para não perder o progresso em quedas do Colab, use `--cache` apontando para uma pasta do Drive.
- A triagem de editais por palavras-chave **exige validação manual**.

## Como citar

Veja `CITATION.cff`. Sugestão:

> MOREIRA, R. *Scripts para diagnóstico da exclusividade ME/EPP em pregões eletrônicos a partir do PNCP*. Versão 1.0.0. 2026. Disponível em: <URL do repositório>.

## Licença

MIT (ver `LICENSE`).
