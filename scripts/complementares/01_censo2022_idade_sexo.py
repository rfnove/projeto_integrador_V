#%%
"""
Coleta: Populacao residente por sexo e grupo de idade, por municipio
Fonte: IBGE - Censo Demografico 2022 (via API do SIDRA)
Tabela SIDRA: 9514 (https://sidra.ibge.gov.br/tabela/9514)

O QUE ESTE SCRIPT FAZ
---------------------
1. Le os metadados da tabela 9514 na API do SIDRA para descobrir automaticamente
   os codigos da variavel "Populacao residente" e das classificacoes "Sexo" e
   "Grupo de idade" (nao fica com codigo chumbado no script, porque o SIDRA pode
   reorganizar esses codigos entre tabelas).
2. Busca os dados por Unidade da Federacao (nivel territorial N3), um UF por vez,
   para todos os municipios daquele UF (nivel N6), evitando um payload unico
   gigante com os 5.570 municipios do Brasil.
3. Consolida tudo em um unico CSV, com uma linha por municipio x sexo x faixa de
   idade, pronto para ser pivotado (ex.: populacao_total, populacao_0_14,
   populacao_15_29, populacao_30_44, populacao_45_59, populacao_60_mais,
   populacao_masculina, populacao_feminina, idade_mediana) e juntado a base
   integrada pela coluna "Codigo IBGE (7 digitos)".

COMO RODAR
----------
Este script precisa de acesso normal a internet (ele nao funciona dentro de
sandbox com rede bloqueada). Rode em qualquer maquina/notebook com Python 3 e:

    pip install requests pandas

    python 01_censo2022_idade_sexo.py

Gera o arquivo: dados/complementares/censo2022_populacao_idade_sexo_municipio.csv
"""

import time
import requests
import pandas as pd
from pathlib import Path

BASE = "https://servicodados.ibge.gov.br/api/v3/agregados/9514"
UFS = [11, 12, 13, 14, 15, 16, 17, 21, 22, 23, 24, 25, 26, 27, 28, 29,
       31, 32, 33, 35, 41, 42, 43, 50, 51, 52, 53]  # codigos de UF do IBGE

OUT_DIR = Path(__file__).resolve().parents[2] / "dados" / "complementares"
OUT_DIR.mkdir(exist_ok=True)


def get_metadados():
    r = requests.get(f"{BASE}/metadados", timeout=60)
    r.raise_for_status()
    meta = r.json()
    variavel_id = meta["variaveis"][0]["id"]  # "Populacao residente"

    # Busca por nome EXATO: a tabela 9514 tambem tem a classificacao
    # "Forma de declaracao da idade", que nao e a que queremos.
    sexo_id = None
    idade_id = None
    idade_categorias = []
    for classificacao in meta["classificacoes"]:
        nome = classificacao["nome"].strip().lower()
        if nome == "sexo":
            sexo_id = classificacao["id"]
        if nome == "idade":
            idade_id = classificacao["id"]
            # So o Total (nivel 0) e as faixas quinquenais (nivel 1); os
            # niveis mais finos (idade simples, meses) deixam a consulta
            # pesada demais e a API do SIDRA responde com erro 500.
            idade_categorias = [c["id"] for c in classificacao["categorias"]
                                if c.get("nivel", 0) <= 1]

    if sexo_id is None or idade_id is None:
        raise RuntimeError(
            "Nao encontrei as classificacoes de Sexo/Idade nos metadados da "
            "tabela 9514. Confira manualmente em "
            "https://servicodados.ibge.gov.br/api/v3/agregados/9514/metadados "
            "e ajuste os nomes buscados neste script."
        )
    return variavel_id, sexo_id, (idade_id, idade_categorias)


def fetch_uf(variavel_id, sexo_id, idade, uf_codigo):
    idade_id, idade_categorias = idade
    cats = ",".join(str(c) for c in idade_categorias)
    url = (
        f"{BASE}/periodos/-1/variaveis/{variavel_id}"
        f"?localidades=N6[N3[{uf_codigo}]]"
        f"&classificacao={sexo_id}[all]|{idade_id}[{cats}]"
    )
    r = requests.get(url, timeout=120)
    r.raise_for_status()
    return r.json()


def parse_resultado(payload):
    linhas = []
    for bloco in payload:
        variavel_nome = bloco.get("variavel")
        for serie in bloco.get("resultados", []):
            classificacoes = serie.get("classificacoes", [])
            categorias = {}
            for classif in classificacoes:
                nome_classif = classif.get("nome")
                for _, nome_categoria in classif.get("categoria", {}).items():
                    categorias[nome_classif] = nome_categoria
            for item in serie.get("series", []):
                localidade = item["localidade"]
                for _periodo, valor in item["serie"].items():
                    linhas.append({
                        "codigo_ibge_7": localidade["id"],
                        "municipio_uf": localidade["nome"],
                        "variavel": variavel_nome,
                        **categorias,
                        "valor": valor,
                    })
    return linhas


def main():
    print("Buscando metadados da tabela 9514...")
    variavel_id, sexo_id, idade_id = get_metadados()
    print(f"variavel={variavel_id} sexo_classificacao={sexo_id} idade_classificacao={idade_id}")

    todas_linhas = []
    for uf in UFS:
        print(f"Baixando UF {uf}...")
        payload = fetch_uf(variavel_id, sexo_id, idade_id, uf)
        todas_linhas.extend(parse_resultado(payload))
        time.sleep(0.5)  # educado com a API publica

    df = pd.DataFrame(todas_linhas)
    out_path = OUT_DIR / "censo2022_populacao_idade_sexo_municipio.csv"
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"OK: {len(df)} linhas salvas em {out_path}")
    print(
        "Proximo passo: pivotar este CSV (sexo x faixa de idade em colunas) e "
        "juntar pela coluna 'codigo_ibge_7' com a coluna 'Codigo IBGE (7 digitos)' "
        "da base_integrada.xlsx."
    )


if __name__ == "__main__":
    main()

# %%
