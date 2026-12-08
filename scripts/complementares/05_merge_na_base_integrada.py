"""
Junta os dados complementares coletados (scripts 01, 02, 04) na base_integrada.xlsx
existente, pela chave "Codigo IBGE (7 digitos)".

PRE-REQUISITOS
--------------
Rode antes (nesta ordem, cada um gera um CSV em dados/complementares/):
    01_censo2022_idade_sexo.py
    02_censo_agropecuario_2017.py
    04_censo2022_rendimento_domiciliar.py
    04b_atlas_brasil_loader_OPCIONAL.py   (opcional; so se quiser Gini/IDHM 2010 tambem)

O script 03 (BCB) e nacional/por segmento, nao entra neste merge municipal -
ele serve so para validar pesos (Passo 6 da metodologia), nao para ser coluna
da base municipal.

COMO RODAR
----------
    pip install pandas openpyxl
    python 05_merge_na_base_integrada.py /caminho/para/base_integrada.xlsx

Gera: dados/complementares/base_integrada_com_complementares.xlsx
"""

import sys
from pathlib import Path
import pandas as pd

PASTA = Path(__file__).parent
SAIDA = Path(__file__).resolve().parents[2] / "dados" / "complementares"


def carregar_censo_idade_sexo():
    caminho = SAIDA / "censo2022_populacao_idade_sexo_municipio.csv"
    if not caminho.exists():
        print(f"Aviso: {caminho.name} nao encontrado, pulando esse bloco.")
        return None
    df = pd.read_csv(caminho, dtype={"codigo_ibge_7": str})
    # Pivota: uma coluna por combinacao de Sexo x Grupo de idade
    colunas_categoria = [c for c in df.columns if c not in
                         ("codigo_ibge_7", "municipio_uf", "variavel", "valor")]
    df["categoria"] = df[colunas_categoria].astype(str).agg(" | ".join, axis=1)
    pivot = df.pivot_table(index="codigo_ibge_7", columns="categoria",
                            values="valor", aggfunc="sum")
    pivot.columns = [f"censo2022_{c}" for c in pivot.columns]
    return pivot.reset_index()


def carregar_censo_agro():
    caminho = SAIDA / "censo_agro_2017_estabelecimentos_area_municipio.csv"
    if not caminho.exists():
        print(f"Aviso: {caminho.name} nao encontrado, pulando esse bloco.")
        return None
    df = pd.read_csv(caminho, dtype={"codigo_ibge_7": str})
    pivot = df.pivot_table(index="codigo_ibge_7", columns="variavel",
                            values="valor", aggfunc="sum")
    pivot.columns = [f"censoagro2017_{c}" for c in pivot.columns]
    return pivot.reset_index()


def carregar_censo_rendimento():
    caminho = SAIDA / "censo2022_rendimento_domiciliar_municipio.csv"
    if not caminho.exists():
        print(f"Aviso: {caminho.name} nao encontrado, pulando esse bloco.")
        return None
    df = pd.read_csv(caminho, dtype={"codigo_ibge_7": str})
    pivot = df.pivot_table(index="codigo_ibge_7", columns="variavel",
                            values="valor", aggfunc="sum")
    pivot.columns = [f"censo2022_rendimento_{c}" for c in pivot.columns]
    return pivot.reset_index()


def carregar_atlas():
    caminho = SAIDA / "atlas_brasil_padronizado.csv"
    if not caminho.exists():
        print(f"Aviso: {caminho.name} nao encontrado (opcional), pulando esse bloco.")
        return None
    df = pd.read_csv(caminho, dtype={"codigo_ibge_7": str})
    return df


def main():
    # Sem argumento, usa a base padrão em dados/base_integrada.xlsx
    args = [a for a in sys.argv[1:] if a.lower().endswith(".xlsx")]
    caminho_base = Path(args[0]) if args else Path(__file__).resolve().parents[2] / "dados" / "base_integrada.xlsx"
    print(f"Lendo base integrada original: {caminho_base}")
    base = pd.read_excel(caminho_base, sheet_name="Dados")
    base["Codigo IBGE (7 digitos)"] = base["Código IBGE (7 dígitos)"].astype(str)

    for nome, carregador in [
        ("Censo 2022 - idade/sexo", carregar_censo_idade_sexo),
        ("Censo Agropecuario 2017", carregar_censo_agro),
        ("Censo 2022 - rendimento domiciliar per capita", carregar_censo_rendimento),
        ("Atlas Brasil (opcional)", carregar_atlas),
    ]:
        extra = carregador()
        if extra is None:
            continue
        print(f"Juntando: {nome} ({len(extra)} municipios no arquivo complementar)")
        base = base.merge(
            extra, left_on="Codigo IBGE (7 digitos)", right_on="codigo_ibge_7",
            how="left"
        )
        base = base.drop(columns=["codigo_ibge_7"], errors="ignore")

    out_path = SAIDA / "base_integrada_com_complementares.xlsx"
    base.to_excel(out_path, index=False, sheet_name="Dados")
    print(f"OK: base final salva em {out_path}")


if __name__ == "__main__":
    main()
