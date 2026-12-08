"""
Coleta: Series do Banco Central sobre cotistas de consorcio por faixa de renda
e por segmento (automoveis, imoveis, outros bens/pesados)
Fonte: Banco Central do Brasil - Dados Abertos / SGS (Sistema Gerenciador de
Series Temporais) - https://dadosabertos.bcb.gov.br

ATENCAO - GRANULARIDADE
------------------------
Estas series sao NACIONAIS (nao por municipio). Nao servem para entrar
diretamente no indice municipal, mas servem para:
  (a) validar se os pesos sugeridos na metodologia (ex.: peso maior para
      classe C/D no indice de leves) realmente refletem o perfil atual do
      consorciado;
  (b) acompanhar a evolucao do perfil de renda do consorciado ao longo do
      tempo, por segmento.

Codigos de serie (SGS) confirmados no catalogo de dados abertos do BCB,
grupo "Cotistas por faixa de renda" (series anuais, Unidades = numero de
cotistas pessoa fisica):
    27495 = renda nao informada
    27496 = até 1 s.m.
    27497 = mais de 1 a 2 s.m.
    27498 = mais de 2 a 3 s.m.
    27499 = mais de 3 a 5 s.m.
    27500 = mais de 5 a 10 s.m.
    27501 = mais de 10 a 20 s.m.
    27502 = acima de 20 s.m.
    27503 = total

O catalogo tambem tem o MESMO conjunto de faixas separado por segmento do
bem (ex.: "Cotistas do segmento automoveis por faixa de renda - ...",
"Cotistas do segmento imoveis por faixa de renda - ...", "Cotistas do
segmento outros bens por faixa de renda - ..." -- este ultimo grupo inclui
caminhoes, tratores, maquinas agricolas, ou seja, e o proxy mais proximo do
indice de Pesados/Agro). Os codigos SGS desses grupos por segmento NAO estao
todos confirmados neste script (o buscador so trouxe uma amostra) -- use a
funcao `buscar_codigo_por_nome()` abaixo para descobrir os codigos exatos
antes de rodar em produção, pesquisando o dataset no portal:
https://dadosabertos.bcb.gov.br/dataset?q=cotistas+por+faixa+de+renda

COMO RODAR
----------
    pip install requests pandas
    python 03_bcb_cotistas_consorcio.py

Gera: dados/complementares/bcb_cotistas_por_faixa_de_renda.csv
"""

import requests
import pandas as pd
from pathlib import Path

OUT_DIR = Path(__file__).resolve().parents[2] / "dados" / "complementares"
OUT_DIR.mkdir(exist_ok=True)

# Series confirmadas: "Cotistas por faixa de renda" (todos os segmentos juntos)
SERIES_TOTAL_POR_FAIXA = {
    27495: "renda_nao_informada",
    27496: "até_1_sm",
    27497: "1_a_2_sm",
    27498: "2_a_3_sm",
    27499: "3_a_5_sm",
    27500: "5_a_10_sm",
    27501: "10_a_20_sm",
    27502: "acima_20_sm",
    27503: "total",
}


def fetch_serie_sgs(codigo):
    url = f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{codigo}/dados?formato=json"
    r = requests.get(url, timeout=60)
    r.raise_for_status()
    return r.json()


def buscar_codigo_por_nome(termo_busca):
    """Ajuda a descobrir o codigo SGS certo navegando a API CKAN de busca do
    portal de dados abertos do BCB. Use isso para achar os codigos dos
    segmentos 'imoveis', 'automoveis' e 'outros bens' (pesados) que nao
    foram confirmados a mao neste script."""
    url = "https://dadosabertos.bcb.gov.br/api/3/action/package_search"
    r = requests.get(url, params={"q": termo_busca, "rows": 50}, timeout=60)
    r.raise_for_status()
    resultados = r.json()["result"]["results"]
    saida = []
    for pacote in resultados:
        nome = pacote.get("title")
        codigo_sgs = None
        for extra in pacote.get("extras", []):
            if extra.get("key", "").lower() in ("código sgs", "codigo sgs", "sgs_code"):
                codigo_sgs = extra.get("value")
        saida.append((nome, codigo_sgs))
    return saida


def main():
    linhas = []
    for codigo, rotulo in SERIES_TOTAL_POR_FAIXA.items():
        print(f"Baixando serie SGS {codigo} ({rotulo})...")
        dados = fetch_serie_sgs(codigo)
        for ponto in dados:
            linhas.append({
                "codigo_sgs": codigo,
                "faixa_de_renda": rotulo,
                "data": ponto["data"],
                "valor_cotistas": ponto["valor"],
            })

    df = pd.DataFrame(linhas)
    out_path = OUT_DIR / "bcb_cotistas_por_faixa_de_renda.csv"
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"OK: {len(df)} linhas salvas em {out_path}")

    print(
        "\nPara os segmentos especificos (imoveis, automoveis, outros bens/"
        "pesados), rode buscar_codigo_por_nome('cotistas do segmento') e "
        "confira os codigos SGS retornados antes de automatizar o download "
        "desses grupos."
    )


if __name__ == "__main__":
    main()
