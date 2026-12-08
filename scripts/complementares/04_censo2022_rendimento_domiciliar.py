"""
Coleta: Rendimento domiciliar per capita, por municipio
Fonte: IBGE - Censo Demografico 2022, modulo "Trabalho e Rendimento"
       (resultados da amostra, divulgados em 09/10/2025)
Tabela SIDRA: 10295
(https://sidra.ibge.gov.br/tabela/10295)

ATENCAO: a versao anterior usava a tabela 10268, que NAO e de rendimento
(traz pessoas ocupadas e nivel de ocupacao). A 10295 e a que tem o valor do
rendimento domiciliar per capita medio e mediano por municipio (N6). O Gini
do Censo 2022 (tabela 10301) so existe ate o nivel UF, sem municipio.

POR QUE ESTE SCRIPT SUBSTITUI O ATLAS BRASIL E O PNAD CONTINUA
-----------------------------------------------------------------
1. PNAD Continua NAO serve para granularidade municipal: e uma pesquisa por
   amostra de domicilios, com nivel de desagregacao geografica limitado a
   Brasil, Grandes Regioes, Unidades da Federacao e, com restricoes
   estatisticas, aos municipios das capitais e suas regioes metropolitanas
   (ver IBGE, Nota Tecnica 01/2022 - "Estimativas para estratos de
   Municipios na PNAD Continua"). Para a grande maioria dos ~5.570
   municipios do Brasil ela simplesmente nao produz uma estimativa
   confiavel de renda.
2. O Atlas Brasil (PNUD/Ipea/FJP) usa, na pratica, dados do Censo
   Demografico como insumo, mas sua base municipal mais completa e de
   2010 (com atualizacoes parciais depois), e so e baixavel manualmente
   pela ferramenta "Consulta por planilha" (sem API publica).
3. O proprio IBGE, em 09/10/2025, divulgou o rendimento domiciliar per
   capita 2022 PARA TODOS OS MUNICIPIOS (nao so capitais), a partir do
   proprio Censo 2022 (mais atual que o Atlas Brasil 2010/2021, e
   municipal onde a PNAD Continua nao chega) -- Tabela SIDRA 10268.
   Isso fecha a lacuna de renda do pilar de Sociodemografia de forma mais
   atual e mais simples de automatizar (mesma API dos scripts 01 e 02),
   sem nenhum download manual.

O QUE ESTE SCRIPT FAZ
----------------------
1. Le os metadados da tabela 10268 para descobrir automaticamente as
   variaveis disponiveis (tipicamente "Rendimento nominal mensal
   domiciliar per capita" e participacao do rendimento do trabalho no
   total, entre outras -- o proprio IBGE pode acrescentar variaveis
   entre divulgacoes, por isso o script nao fixa um ID de variavel).
2. Busca os dados por Unidade da Federacao (nivel N3), para todos os
   municipios de cada UF (nivel N6).
3. Consolida tudo em um CSV unico, pronto para juntar na base_integrada
   pela coluna "Codigo IBGE (7 digitos)".

COMO RODAR
----------
    pip install requests pandas
    python 04_censo2022_rendimento_domiciliar.py

Gera: dados/complementares/censo2022_rendimento_domiciliar_municipio.csv

NOTA SOBRE O ATLAS BRASIL
--------------------------
O script 04b_atlas_brasil_loader_OPCIONAL.py (mantido na pasta) continua
util apenas se a administradora quiser, alem da renda 2022, o Indice de
Gini e o IDHM historico (2010) para analises de evolucao -- mas para o
pilar de Sociodemografia do indice, prefira este script (04).
"""

import time
import requests
import pandas as pd
from pathlib import Path

BASE = "https://servicodados.ibge.gov.br/api/v3/agregados/10295"
# 13604 = moradores (pessoas); 13431 = rendimento medio per capita (R$);
# 13534 = rendimento mediano per capita (R$). Ficam de fora as variaveis de
# percentual (id 1000000+). Sem parametro de classificacao, a API devolve o
# Total de Sexo, Cor ou raca e Grupo de idade.
VARIAVEIS = [13604, 13431, 13534]
UFS = [11, 12, 13, 14, 15, 16, 17, 21, 22, 23, 24, 25, 26, 27, 28, 29,
       31, 32, 33, 35, 41, 42, 43, 50, 51, 52, 53]

OUT_DIR = Path(__file__).resolve().parents[2] / "dados" / "complementares"
OUT_DIR.mkdir(exist_ok=True)


def get_metadados():
    r = requests.get(f"{BASE}/metadados", timeout=60)
    r.raise_for_status()
    meta = r.json()
    variaveis = [(v["id"], v["nome"]) for v in meta["variaveis"]]
    classificacoes = meta.get("classificacoes", [])
    print("Variaveis usadas da tabela 10295:")
    for vid, vnome in variaveis:
        if vid in VARIAVEIS:
            print(f"  {vid}: {vnome}")
    faltando = set(VARIAVEIS) - {v[0] for v in variaveis}
    if faltando:
        raise RuntimeError(f"Variaveis {faltando} nao existem mais na tabela 10295; "
                           "confira os metadados e ajuste VARIAVEIS.")
    if classificacoes:
        print("Classificacoes adicionais (sera usado 'Total'):")
        for c in classificacoes:
            print(f"  {c['nome']}")
    return VARIAVEIS


def fetch_uf(variaveis, uf_codigo):
    vars_str = "|".join(str(v) for v in variaveis)
    url = f"{BASE}/periodos/-1/variaveis/{vars_str}?localidades=N6[N3[{uf_codigo}]]"
    r = requests.get(url, timeout=120)
    r.raise_for_status()
    return r.json()


def parse_resultado(payload):
    linhas = []
    for bloco in payload:
        variavel_nome = bloco.get("variavel")
        unidade = bloco.get("unidade")
        for serie in bloco.get("resultados", []):
            for item in serie.get("series", []):
                localidade = item["localidade"]
                for _periodo, valor in item["serie"].items():
                    linhas.append({
                        "codigo_ibge_7": localidade["id"],
                        "municipio_uf": localidade["nome"],
                        "variavel": variavel_nome,
                        "unidade": unidade,
                        "valor": valor,
                    })
    return linhas


def main():
    print("Buscando metadados da tabela 10295...")
    variaveis = get_metadados()

    todas_linhas = []
    for uf in UFS:
        print(f"Baixando UF {uf}...")
        payload = fetch_uf(variaveis, uf)
        todas_linhas.extend(parse_resultado(payload))
        time.sleep(0.5)

    df = pd.DataFrame(todas_linhas)
    out_path = OUT_DIR / "censo2022_rendimento_domiciliar_municipio.csv"
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"OK: {len(df)} linhas salvas em {out_path}")
    print(
        "Proximo passo: pivotar (uma coluna por variavel) e juntar pela "
        "coluna 'codigo_ibge_7' com a coluna 'Codigo IBGE (7 digitos)' da "
        "base_integrada.xlsx -- igual aos scripts 01 e 02."
    )


if __name__ == "__main__":
    main()
