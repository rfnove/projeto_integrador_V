"""
[OPCIONAL -- use 04_censo2022_rendimento_domiciliar.py primeiro]

Carregador: Atlas do Desenvolvimento Humano nos Municipios (PNUD/Ipea/FJP)
Fonte: http://www.atlasbrasil.org.br

QUANDO VALE A PENA USAR ESTE SCRIPT, SE A RENDA JA VEM DO CENSO 2022
----------------------------------------------------------------------
O script 04_censo2022_rendimento_domiciliar.py (rode esse primeiro) ja
traz, direto da API do IBGE e sem download manual, o rendimento
domiciliar per capita 2022 por municipio -- mais atual que o Atlas
Brasil e cobrindo todos os municipios (o que a PNAD Continua, por ser
pesquisa amostral, nao faz: ver a nota no topo do script 04).

Use este loader do Atlas Brasil apenas se, alem da renda 2022, voce
tambem quiser o Indice de Gini e o IDHM por municipio (o Atlas ainda e a
fonte publica mais pratica para esses dois indicadores, porque o Censo
2022 nao os publica no mesmo formato) -- ou se quiser comparar a renda
2022 com a serie historica 1991/2000/2010 do Atlas.

POR QUE ESTE AQUI NAO BAIXA AUTOMATICO
---------------------------------------
Diferente do IBGE (SIDRA) e do Banco Central (SGS), o Atlas Brasil nao
oferece uma API REST publica e documentada para baixar os indicadores de
todos os municipios de uma vez. O caminho oficial e manual:

  1. Acesse http://atlasbrasil.org.br/consulta/planilha
  2. Em "Unidade Territorial", selecione "Municipio" e marque todos os
     municipios (ou todos os estados, um a um).
  3. Em "Indicadores", marque pelo menos:
       - Renda per capita (RDPC)
       - Indice de Gini (GINI)
       - IDHM e IDHM Renda
       - % de pobres / % de extremamente pobres, se disponivel
  4. Baixe a planilha gerada (xlsx ou csv).
  5. Salve o arquivo baixado em dados/complementares/ como "atlas_brasil_bruto.xlsx"
     e rode este script para padronizar as colunas e preparar o merge.

Alternativa mais rapida: o proprio IPEA/PNUD disponibiliza bases historicas
do Atlas (ano-base 2010, com alguma atualizacao parcial depois) em
repositorios de dados abertos como basedosdados.org e no proprio portal do
Atlas (aba "Downloads"). Se a administradora ja usa BigQuery/Base dos Dados,
pode ser mais rapido puxar a tabela "br_mdr_atlas_desenvolvimento_humano"
por ali do que pela planilha manual.

COMO RODAR (depois do download manual)
---------------------------------------
    pip install pandas openpyxl
    python 04_atlas_brasil_loader.py

Gera: dados/complementares/atlas_brasil_padronizado.csv
"""

import pandas as pd
from pathlib import Path

PASTA = Path(__file__).parent
ARQUIVO_BRUTO = Path(__file__).resolve().parents[2] / "dados" / "complementares" / "atlas_brasil_bruto.xlsx"
OUT_DIR = Path(__file__).resolve().parents[2] / "dados" / "complementares"
OUT_DIR.mkdir(exist_ok=True)

# Mapeamento de nomes de colunas comuns no export do Atlas Brasil para nomes
# padronizados. Ajuste conforme os nomes exatos vierem na planilha baixada
# (o Atlas as vezes muda levemente a grafia entre exports).
MAPA_COLUNAS = {
    "Cod": "codigo_ibge_7",
    "Codmun6": "codigo_ibge_6",
    "Territorialidade": "municipio_uf",
    "RDPC": "renda_per_capita_domiciliar",
    "GINI": "indice_gini",
    "IDHM": "idhm",
    "IDHM_R": "idhm_renda",
    "PPOB": "pct_pobres",
    "PIND": "pct_extremamente_pobres",
}


def main():
    if not ARQUIVO_BRUTO.exists():
        print(
            f"Nao encontrei {ARQUIVO_BRUTO.name} em dados/complementares.\n"
            "Baixe manualmente em http://atlasbrasil.org.br/consulta/planilha "
            f"e salve o arquivo como '{ARQUIVO_BRUTO.name}' antes de rodar "
            "este script (veja as instrucoes no topo do arquivo)."
        )
        return

    df = pd.read_excel(ARQUIVO_BRUTO)
    colunas_presentes = {k: v for k, v in MAPA_COLUNAS.items() if k in df.columns}
    faltando = set(MAPA_COLUNAS) - set(colunas_presentes)
    if faltando:
        print(
            f"Aviso: nao encontrei estas colunas esperadas no arquivo: {faltando}. "
            "Confira os nomes reais das colunas com df.columns e ajuste o "
            "MAPA_COLUNAS no topo deste script."
        )

    df = df.rename(columns=colunas_presentes)
    colunas_finais = [c for c in colunas_presentes.values() if c in df.columns]
    df = df[colunas_finais]

    # Codigo IBGE do Atlas Brasil normalmente vem com 7 digitos (as vezes como
    # texto, as vezes como numero); padroniza como string de 7 caracteres.
    if "codigo_ibge_7" in df.columns:
        df["codigo_ibge_7"] = df["codigo_ibge_7"].astype(str).str.zfill(7)

    out_path = OUT_DIR / "atlas_brasil_padronizado.csv"
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"OK: {len(df)} linhas salvas em {out_path}")


if __name__ == "__main__":
    main()
