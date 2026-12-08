"""
Coleta: Numero de estabelecimentos agropecuarios e area dos estabelecimentos,
por municipio
Fonte: IBGE - Censo Agropecuario 2017 (via API do SIDRA)
Tabela SIDRA: 8917 (Numero de estabelecimentos agropecuarios e Area dos
estabelecimentos agropecuarios)

PARA QUE SERVE
--------------
Fecha a lacuna apontada na metodologia do Indice de Potencial de Mercado para
o pilar "Economia local" do indice de Veiculos Pesados/Agro: hoje a base
integrada so tem o VAB Agropecuario (em R$) e a frota de caminhoes/tratores,
mas nao tem o numero de propriedades rurais nem a area agricola, que sao o
verdadeiro tamanho do mercado potencial de maquinas agricolas.

COMO RODAR
----------
Precisa de internet normal (nao funciona em sandbox com rede bloqueada).

    pip install requests pandas
    python 02_censo_agropecuario_2017.py

Gera: dados/complementares/censo_agro_2017_estabelecimentos_area_municipio.csv
"""

import time
import requests
import pandas as pd
from pathlib import Path

# Tabela 6754 (e nao 8917): a 8917 so tem dados ate o nivel UF (N3), sem
# municipio. A 6754 traz as mesmas variaveis (183 = estabelecimentos,
# 184 = area em ha) com nivel municipal (N6); sem parametro de
# classificacao, a API devolve o Total de cada classificacao.
BASE = "https://servicodados.ibge.gov.br/api/v3/agregados/6754"
UFS = [11, 12, 13, 14, 15, 16, 17, 21, 22, 23, 24, 25, 26, 27, 28, 29,
       31, 32, 33, 35, 41, 42, 43, 50, 51, 52, 53]

OUT_DIR = Path(__file__).resolve().parents[2] / "dados" / "complementares"
OUT_DIR.mkdir(exist_ok=True)


def get_metadados():
    r = requests.get(f"{BASE}/metadados", timeout=60)
    r.raise_for_status()
    meta = r.json()
    # Tabela 8917 tem 2 variaveis: numero de estabelecimentos e area (ha)
    variaveis = [v["id"] for v in meta["variaveis"]]
    # normalmente nao tem classificacao obrigatoria alem de "Total"; se tiver,
    # pegamos a primeira categoria de cada classificacao (totais)
    classificacoes = meta.get("classificacoes", [])
    return variaveis, classificacoes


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
    print("Buscando metadados da tabela 6754...")
    variaveis, classificacoes = get_metadados()
    print(f"variaveis encontradas: {variaveis}")
    if classificacoes:
        print(
            "Atencao: a tabela tem classificacoes adicionais "
            f"({[c['nome'] for c in classificacoes]}). Este script pega o "
            "total agregado; se precisar quebrar por essas classificacoes "
            "(ex. grupos de area total), adicione o parametro "
            "&classificacao=... na URL de fetch_uf, como no script 01."
        )

    todas_linhas = []
    for uf in UFS:
        print(f"Baixando UF {uf}...")
        payload = fetch_uf(variaveis, uf)
        todas_linhas.extend(parse_resultado(payload))
        time.sleep(0.5)

    df = pd.DataFrame(todas_linhas)
    out_path = OUT_DIR / "censo_agro_2017_estabelecimentos_area_municipio.csv"
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"OK: {len(df)} linhas salvas em {out_path}")
    print(
        "Proximo passo: pivotar (uma coluna por variavel: numero de "
        "estabelecimentos, area total) e juntar pela coluna 'codigo_ibge_7'."
    )


if __name__ == "__main__":
    main()
