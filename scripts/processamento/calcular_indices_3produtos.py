#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Indice de Potencial de Mercado para Consorcio - 3 indices por produto
(Veiculos Leves, Veiculos Pesados/Agro, Imoveis)

Implementa a metodologia do documento "Indice de Potencial de Mercado para
Consorcio - Metodologia" (artefato Claude Docs), secoes "Metodologia geral
de calculo" e as 3 tabelas de pesos por produto.

Passos (iguais aos do documento):
  1. Winsorizacao (p1/p99) de cada variavel antes de normalizar.
  2. Normalizacao min-max 0-100 (dentro do universo de municipios com dado valido).
  3. Sub-indice por pilar = media ponderada das variaveis normalizadas do pilar.
  4. Encolhimento (shrinkage) do pilar para municipios pequenos, em direcao a
     media nacional do pilar - evita que razoes per capita com denominador
     pequeno (poucos habitantes/domicilios) dominem o topo do ranking so por
     ruido estatistico. [NOVO - v2]
  5. Indice final = media ponderada dos 3 pilares (Socio/Frota/Credito).
  6. Classificacao em faixas por quintil da distribuicao NACIONAL.
  7. Percentil e faixa REGIONAIS (dentro da Regiao do municipio), para uso em
     mapas - evita que Norte/Nordeste aparecam uniformemente "ruins" so por
     terem renda/credito/frota menores em nivel absoluto que Sul/Sudeste.
     [NOVO - v2]
  8. Validacao: correlacao entre pilares (Pearson) + top/bottom 20 de cada indice.

Mudancas da v2 (apos validacao da v1):
  - Pilar Credito: variaveis vindas do ESTBAN (credito/PIB, credito per
    capita, credito rural, credito imobiliario, % imobiliario, depositos/PIB)
    passam a usar 0 (nao NaN) quando o municipio nao tem agencia bancaria
    (coluna "Tem dado ESTBAN" = False). Justificativa: ESTBAN mede operacoes
    registradas na agencia local; sem agencia, a leitura correta de
    "capilaridade/mercado de credito formal já na praça" e zero local, nao
    "dado ausente". Isso evita excluir ~48% dos municipios (os sem agencia)
    do pilar Credito.
  - Shrinkage por porte populacional nos 3 pilares (ver passo 4 acima).
  - Percentil e faixa regionais, calculados em paralelo ao indice nacional
    (o indice nacional/absoluto nao muda; os dois ficam lado a lado na
    planilha de saida).

Uso:
    python calcular_indices_3produtos.py [caminho_base_integrada_com_complementares.xlsx]

Entrada esperada: a planilha gerada por 05_merge_na_base_integrada.py
(base_integrada_com_complementares.xlsx), aba "Dados" (primeira aba).

Saida: ipm_resultado.xlsx (varias abas) e ipm_resultado.csv na pasta "saida_indices/".
"""

import sys
import os
import numpy as np
import pandas as pd

# --- Pasta de dados: todos os arquivos de entrada/saída ficam em dados ---
import os as _os
from pathlib import Path as _Path
try:
    _RAIZ_PROJETO = _Path(__file__).resolve().parents[2]
except NameError:  # Jupyter / janela interativa: procura a pasta que contém "dados" e "scripts"
    _RAIZ_PROJETO = next(p for p in [_Path.cwd(), *_Path.cwd().parents] if (p / "dados").is_dir() and (p / "scripts").is_dir())
_os.chdir(_RAIZ_PROJETO / "dados")

# --------------------------------------------------------------------------
# 0. Configuracao
# --------------------------------------------------------------------------

ARQ_ENTRADA_DEFAULT = "complementares/base_integrada_com_complementares.xlsx"
PASTA_SAIDA = "indices_3produtos"
WINSOR_P_BAIXO = 1
WINSOR_P_ALTO = 99
# Excecao documentada no artefato: credito imobiliario per capita se concentra
# em sedes bancarias (Brasilia/Caixa). Como nao ha variavel regional para essa
# coluna na base atual, aplicamos uma winsorizacao superior mais agressiva
# (Passo 6 do documento) em vez do p99 padrao. [v2: estendido a TODAS as
# variaveis derivadas do ESTBAN, apos validacao mostrar que a mesma distorcao
# de sede bancaria aparecia tambem em "Credito rural e agroindustrial per
# capita" - Brasilia aparecia em 1o lugar no indice de Pesados/Agro so por
# esse motivo, nao por ter agronegocio relevante.]
WINSOR_OVERRIDES = {
    "Crédito imobiliário per capita (R$)": (1, 95),
    "Crédito rural e agroindustrial per capita (R$)": (1, 95),
    "Crédito rural e agroind. / VAB agropecuária": (1, 95),
    "Crédito / PIB": (1, 95),
    "Crédito per capita (R$)": (1, 95),
}

# Municipios-sede de instituicoes financeiras, ja sinalizados na aba
# "Alertas" da base original (Credito/PIB > 300%). Mantidos na amostra
# (winsorizacao ja neutraliza o efeito no score) mas marcados para o time
# comercial nao tratar como demanda real de mercado.
SEDES_BANCARIAS_IBGE = {
    5300108: "Brasília (DF) — sede Banco do Brasil/BRB/diversas instituições",
    3534401: "Osasco (SP) — sede Banco Bradesco",
}

COL_CHAVE = "Código IBGE (7 dígitos)"
COL_CHAVE_DUPLICADA = "Codigo IBGE (7 digitos)"
COL_MUNICIPIO = "Município"
COL_UF = "UF"
COL_POPULACAO = "População estimada"
COL_TEM_ESTBAN = "Tem dado ESTBAN"

# [NOVO - v2] Colunas derivadas do ESTBAN (agencia-based): sem agencia local,
# o BACEN nao tem registro - o valor correto para "mercado de credito formal
# ja na praca" e 0, nao NaN. Isso evita descartar o pilar Credito de ~48%
# dos municipios (os sem agencia bancaria).
COLUNAS_ESTBAN_RATIO = [
    "Crédito / PIB",
    "Crédito per capita (R$)",
    "Crédito rural e agroindustrial per capita (R$)",
    "Crédito rural e agroind. / VAB agropecuária",
    "Crédito imobiliário per capita (R$)",
    "% do crédito que é imobiliário",
    "Depósitos / PIB",
]

# [NOVO - v2] Shrinkage por porte: peso_credibilidade = pop / (pop + K).
# Com K_SHRINKAGE = 15000, um municipio de ~3.200 hab (caso real encontrado
# na validacao, Sebastianopolis do Sul-SP) fica com ~18% de peso no proprio
# dado e ~82% puxado para a media nacional do pilar; um municipio de 100 mil
# hab fica com ~87% de peso no proprio dado (quase sem ajuste).
K_SHRINKAGE = 15000

# [NOVO - v2] Mapeamento UF -> Regiao, para o percentil/faixa regional.
UF_PARA_REGIAO = {
    "AC": "Norte", "AP": "Norte", "AM": "Norte", "PA": "Norte", "RO": "Norte",
    "RR": "Norte", "TO": "Norte",
    "AL": "Nordeste", "BA": "Nordeste", "CE": "Nordeste", "MA": "Nordeste",
    "PB": "Nordeste", "PE": "Nordeste", "PI": "Nordeste", "RN": "Nordeste",
    "SE": "Nordeste",
    "DF": "Centro-Oeste", "GO": "Centro-Oeste", "MT": "Centro-Oeste", "MS": "Centro-Oeste",
    "ES": "Sudeste", "MG": "Sudeste", "RJ": "Sudeste", "SP": "Sudeste",
    "PR": "Sul", "RS": "Sul", "SC": "Sul",
}

# --------------------------------------------------------------------------
# 1. Definicao dos 3 indices: pilares, variaveis, pesos, inversao
# --------------------------------------------------------------------------
# Estrutura: INDICES[indice]["pesos_pilar"][pilar] = peso do pilar no indice
#            INDICES[indice]["variaveis"][pilar] = [(coluna, peso_na_variavel, inverter?), ...]
# Os pesos dentro de cada pilar somam 1.0 (ou 100%).

INDICES = {
    "IPM_Leves": {
        "nome": "Veículos Leves",
        "pesos_pilar": {"Socio": 0.35, "Frota": 0.45, "Credito": 0.20},
        "variaveis": {
            "Socio": [
                ("População estimada", 0.25, False),
                ("PIB per capita (R$)", 0.25, False),
                ("Massa salarial per capita (R$/mês)", 0.25, False),
                ("Grau de urbanização 2022", 0.15, False),
                ("Habitantes por domicílio", 0.10, True),
            ],
            "Frota": [
                ("Automóveis e utilitários por mil hab.", 0.40, False),
                ("Veículos por domicílio", 0.20, False),
                ("% da frota com 10 anos ou mais (renovável)", 0.25, False),
                ("Motos por automóvel", 0.15, True),
            ],
            "Credito": [
                ("Crédito / PIB", 0.30, False),
                ("Agências e postos por 100 mil hab.", 0.30, False),
                ("Crédito per capita (R$)", 0.40, False),
            ],
        },
    },
    "IPM_Pesados_Agro": {
        "nome": "Veículos Pesados / Agro",
        "pesos_pilar": {"Socio": 0.25, "Frota": 0.35, "Credito": 0.40},
        "variaveis": {
            "Socio": [
                ("% VAB Agropecuária", 0.40, False),
                ("VAB Agropecuária (R$ mil)", 0.35, False),
                ("PIB per capita (R$)", 0.25, False),
            ],
            "Frota": [
                ("Caminhões, tratores e reboques por mil hab.", 0.45, False),
                ("% da frota com 10 anos ou mais (renovável)", 0.35, False),
                ("Veículos por mil hab.", 0.20, False),
            ],
            "Credito": [
                ("Crédito rural e agroindustrial per capita (R$)", 0.45, False),
                ("Crédito rural e agroind. / VAB agropecuária", 0.35, False),
                ("Agências e postos por 100 mil hab. (região imediata)", 0.20, False),
            ],
        },
    },
    "IPM_Imoveis": {
        "nome": "Imóveis",
        "pesos_pilar": {"Socio": 0.40, "Credito": 0.40, "Frota": 0.20},
        "variaveis": {
            "Socio": [
                ("PIB per capita (R$)", 0.25, False),
                ("Massa salarial per capita (R$/mês)", 0.20, False),
                ("Crescimento populacional anual 2010-2022 (CAGR)", 0.20, False),
                ("Grau de urbanização 2022", 0.20, False),
                ("Habitantes por domicílio", 0.15, True),
            ],
            "Credito": [
                ("Crédito imobiliário per capita (R$)", 0.40, False),
                ("% do crédito que é imobiliário", 0.25, False),
                ("Depósitos / PIB", 0.20, False),
                ("Agências e postos por 100 mil hab.", 0.15, False),
            ],
            "Frota": [
                ("Veículos por mil hab.", 0.50, False),
                ("Automóveis e utilitários por mil hab.", 0.50, False),
            ],
        },
    },
}

# Fracao minima do peso de um pilar que precisa ter dado valido para o pilar
# nao ser descartado (NaN) para aquele municipio.
PESO_MINIMO_PILAR = 0.5
# Fracao minima do peso de pilares (do indice) que precisa estar presente
# para o indice final nao ser NaN.
PESO_MINIMO_INDICE = 0.5


def carregar_base(caminho):
    print(f"Lendo {caminho} ...")
    df = pd.read_excel(caminho, sheet_name=0)
    print(f"  {df.shape[0]} linhas x {df.shape[1]} colunas")

    # Remove coluna de chave duplicada criada pelo script de merge (sem acentos)
    if COL_CHAVE_DUPLICADA in df.columns and COL_CHAVE in df.columns:
        iguais = (df[COL_CHAVE] == df[COL_CHAVE_DUPLICADA]).all()
        print(f"  Chave duplicada '{COL_CHAVE_DUPLICADA}' == '{COL_CHAVE}' em todas as linhas? {iguais}")
        df = df.drop(columns=[COL_CHAVE_DUPLICADA])

    # [NOVO - v2] Preenche com 0 as variaveis de credito do ESTBAN para
    # municipios sem agencia bancaria (em vez de deixar NaN).
    if COL_TEM_ESTBAN in df.columns:
        sem_agencia = df[COL_TEM_ESTBAN] == False  # noqa: E712
        print(f"  Municípios sem agência bancária (ESTBAN): {sem_agencia.sum()}/{len(df)}"
              " -> variáveis de crédito preenchidas com 0 nesses municípios")
        for col in COLUNAS_ESTBAN_RATIO:
            if col in df.columns:
                df.loc[sem_agencia & df[col].isna(), col] = 0.0

    return df


def winsorizar(serie, p_baixo=WINSOR_P_BAIXO, p_alto=WINSOR_P_ALTO):
    s = pd.to_numeric(serie, errors="coerce")
    validos = s.dropna()
    if len(validos) == 0:
        return s
    lo, hi = np.percentile(validos, [p_baixo, p_alto])
    return s.clip(lower=lo, upper=hi)


def normalizar_minmax(serie):
    """Min-max 0-100 dentro do universo de municipios com dado valido."""
    s = pd.to_numeric(serie, errors="coerce")
    validos = s.dropna()
    if len(validos) == 0 or validos.max() == validos.min():
        return pd.Series(np.nan, index=s.index)
    norm = 100 * (s - validos.min()) / (validos.max() - validos.min())
    return norm


def normalizar_variavel(df, coluna, inverter):
    p_baixo, p_alto = WINSOR_OVERRIDES.get(coluna, (WINSOR_P_BAIXO, WINSOR_P_ALTO))
    if coluna not in df.columns:
        print(f"  [AVISO] Coluna ausente na base: '{coluna}' -> ignorada nesta variavel")
        return pd.Series(np.nan, index=df.index)
    s_wins = winsorizar(df[coluna], p_baixo, p_alto)
    norm = normalizar_minmax(s_wins)
    if inverter:
        norm = 100 - norm
    return norm


def calcular_pilar(df, itens):
    """itens: lista de (coluna, peso, inverter). Retorna serie 0-100 (ou NaN)."""
    normalizados = {}
    pesos = {}
    for coluna, peso, inverter in itens:
        normalizados[coluna] = normalizar_variavel(df, coluna, inverter)
        pesos[coluna] = peso

    mat = pd.DataFrame(normalizados)
    pesos_arr = np.array([pesos[c] for c in mat.columns])

    disponivel = mat.notna().astype(float)
    peso_disponivel = disponivel.values @ pesos_arr  # fracao do peso total presente, por linha
    peso_total = pesos_arr.sum()
    frac_disponivel = peso_disponivel / peso_total

    valores = mat.fillna(0).values @ pesos_arr
    pilar = np.where(peso_disponivel > 0, valores / np.where(peso_disponivel == 0, np.nan, peso_disponivel), np.nan)
    pilar = pd.Series(pilar, index=df.index)
    pilar[frac_disponivel < PESO_MINIMO_PILAR] = np.nan
    return pilar


def aplicar_shrinkage(pilar, populacao, k=K_SHRINKAGE):
    """[NOVO - v2] Encolhe o score do pilar em direcao a media nacional do
    pilar, proporcional ao porte populacional do municipio. Municipios
    pequenos (razoes per capita instaveis, poucos habitantes no
    denominador) ficam mais perto da media; municipios grandes quase nao
    mudam."""
    media_nacional = pilar.mean(skipna=True)
    pop = pd.to_numeric(populacao, errors="coerce")
    peso_credibilidade = pop / (pop + k)
    peso_credibilidade = peso_credibilidade.where(pilar.notna() & pop.notna(), np.nan)
    ajustado = peso_credibilidade * pilar + (1 - peso_credibilidade) * media_nacional
    # Onde nao foi possivel calcular credibilidade (populacao ausente), mantem o valor original.
    ajustado = ajustado.where(ajustado.notna(), pilar)
    return ajustado


def calcular_indice(df, nome_indice, spec):
    print(f"\nCalculando {nome_indice} ({spec['nome']}) ...")
    pilares_calc = {}
    pilares_brutos = {}
    for pilar, itens in spec["variaveis"].items():
        bruto = calcular_pilar(df, itens)
        pilares_brutos[pilar] = bruto
        ajustado = aplicar_shrinkage(bruto, df[COL_POPULACAO])
        pilares_calc[pilar] = ajustado
        validos = ajustado.notna().sum()
        print(f"  Pilar {pilar}: {validos}/{len(df)} municipios com score valido (apos shrinkage)")

    pesos_pilar = spec["pesos_pilar"]
    mat = pd.DataFrame(pilares_calc)
    pesos_arr = np.array([pesos_pilar[p] for p in mat.columns])

    disponivel = mat.notna().astype(float)
    peso_disponivel = disponivel.values @ pesos_arr
    peso_total = pesos_arr.sum()
    frac_disponivel = peso_disponivel / peso_total

    valores = mat.fillna(0).values @ pesos_arr
    indice = np.where(peso_disponivel > 0, valores / np.where(peso_disponivel == 0, np.nan, peso_disponivel), np.nan)
    indice = pd.Series(indice, index=df.index)
    indice[frac_disponivel < PESO_MINIMO_INDICE] = np.nan

    print(f"  {nome_indice}: {indice.notna().sum()}/{len(df)} municipios com indice valido "
          f"(media={indice.mean():.1f}, desvio={indice.std():.1f})")

    return indice, pilares_calc


def faixa_quintil(serie, grupos=None):
    """Classifica em quintis. Se 'grupos' for passado (ex.: Regiao), calcula
    os quintis dentro de cada grupo separadamente em vez de nacionalmente."""
    labels = ["Muito baixo", "Baixo", "Médio", "Alto", "Muito alto"]

    def _qcut_seguro(s):
        try:
            cortes = pd.qcut(s, 5, labels=labels, duplicates="drop")
            return cortes.astype(str)
        except ValueError:
            cortes = pd.qcut(s, 5, labels=False, duplicates="drop")
            return pd.Series([labels[min(i, 4)] for i in cortes], index=s.index)

    faixas = pd.Series(pd.NA, index=serie.index, dtype="object")
    if grupos is None:
        validos = serie.dropna()
        if len(validos) >= 5:
            faixas.loc[validos.index] = _qcut_seguro(validos)
    else:
        tmp = pd.DataFrame({"valor": serie, "grupo": grupos})
        for _, sub in tmp.groupby("grupo"):
            validos = sub["valor"].dropna()
            if len(validos) >= 5:
                faixas.loc[validos.index] = _qcut_seguro(validos)
    return faixas


def percentil_regional(serie, regiao):
    """[NOVO - v2] Percentil (0-100) do municipio dentro da sua propria
    Regiao - usado para nao deixar Norte/Nordeste uniformemente "no fundo"
    de um mapa colorido pelo indice nacional/absoluto."""
    tmp = pd.DataFrame({"valor": serie, "regiao": regiao})
    pct = pd.Series(np.nan, index=serie.index)
    for _, sub in tmp.groupby("regiao"):
        validos = sub["valor"].dropna()
        if len(validos) >= 2:
            rank_pct = validos.rank(pct=True) * 100
            pct.loc[rank_pct.index] = rank_pct
    return pct.round(1)


def correlacao_pilares(pilares_dict, nome_indice):
    df_p = pd.DataFrame(pilares_dict)
    corr = df_p.corr(method="pearson")
    print(f"\n  Correlacao de Pearson entre pilares - {nome_indice}:")
    print(corr.round(2).to_string())
    alertas = []
    for i, p1 in enumerate(corr.columns):
        for p2 in corr.columns[i + 1:]:
            r = corr.loc[p1, p2]
            if pd.notna(r) and abs(r) > 0.8:
                alertas.append(f"{p1} x {p2}: r={r:.2f} (> 0.8, possivel double counting)")
    if alertas:
        for a in alertas:
            print(f"    [ALERTA] {a}")
    else:
        print("    Nenhum par de pilares com |r| > 0.8.")
    return corr


def main():
    caminho = sys.argv[1] if len(sys.argv) > 1 else ARQ_ENTRADA_DEFAULT
    df = carregar_base(caminho)

    regiao = df[COL_UF].map(UF_PARA_REGIAO)
    sem_mapeamento = regiao.isna().sum()
    if sem_mapeamento:
        print(f"  [AVISO] {sem_mapeamento} municípios com UF não mapeada para Região")

    resultado = df[[COL_CHAVE, COL_MUNICIPIO, COL_UF]].copy()
    resultado["Região"] = regiao
    resultado["Sede bancária (alerta)"] = df[COL_CHAVE].map(SEDES_BANCARIAS_IBGE)

    todos_pilares = {}
    todas_correlacoes = {}

    for nome_indice, spec in INDICES.items():
        indice, pilares_calc = calcular_indice(df, nome_indice, spec)
        resultado[nome_indice] = indice.round(1)
        resultado[f"{nome_indice}_Faixa"] = faixa_quintil(indice)
        resultado[f"{nome_indice}_Percentil_Regional"] = percentil_regional(indice, regiao)
        resultado[f"{nome_indice}_Faixa_Regional"] = faixa_quintil(indice, grupos=regiao)
        for pilar, serie in pilares_calc.items():
            resultado[f"{nome_indice}_Pilar_{pilar}"] = serie.round(1)
        todos_pilares[nome_indice] = pilares_calc
        todas_correlacoes[nome_indice] = correlacao_pilares(pilares_calc, nome_indice)

        # Checagem rápida do efeito regional: média nacional vs média por região
        media_regiao = pd.DataFrame({"IPM": indice, "Região": regiao}).groupby("Região")["IPM"].mean()
        print(f"\n  Média do {nome_indice} por região (indice nacional, 0-100):")
        print(media_regiao.round(1).sort_values(ascending=False).to_string())

    os.makedirs(PASTA_SAIDA, exist_ok=True)
    caminho_csv = os.path.join(PASTA_SAIDA, "ipm_resultado.csv")
    caminho_xlsx = os.path.join(PASTA_SAIDA, "ipm_resultado.xlsx")

    resultado_ordenado = resultado.sort_values("IPM_Leves", ascending=False)
    resultado_ordenado.to_csv(caminho_csv, index=False, encoding="utf-8-sig")

    with pd.ExcelWriter(caminho_xlsx, engine="openpyxl") as writer:
        resultado.to_excel(writer, sheet_name="Resultado", index=False)

        for nome_indice, spec in INDICES.items():
            col = nome_indice
            cols_mostrar = [COL_MUNICIPIO, COL_UF, "Região", col, f"{col}_Faixa",
                             f"{col}_Percentil_Regional", f"{col}_Faixa_Regional"]
            top20 = resultado.nlargest(20, col)[cols_mostrar]
            bottom20 = resultado.nsmallest(20, col)[cols_mostrar]
            aba = f"{nome_indice}_Top_Bottom"[:31]
            top20.assign(Grupo="Top 20").to_excel(writer, sheet_name=aba, index=False, startrow=0)
            bottom20.assign(Grupo="Bottom 20").to_excel(writer, sheet_name=aba, index=False, startrow=23)

            # Top 10 por região (so o indice nacional, para ver "o melhor de cada região")
            top_regiao = (
                resultado.dropna(subset=[col])
                .sort_values(col, ascending=False)
                .groupby("Região", group_keys=True)
                .head(10)[[COL_MUNICIPIO, COL_UF, "Região", col, f"{col}_Percentil_Regional"]]
                .sort_values(["Região", col], ascending=[True, False])
            )
            aba_regiao = f"{nome_indice}_Top10_por_Regiao"[:31]
            top_regiao.to_excel(writer, sheet_name=aba_regiao, index=False)

        for nome_indice, corr in todas_correlacoes.items():
            aba = f"Correl_{nome_indice}"[:31]
            corr.round(3).to_excel(writer, sheet_name=aba)

        faixas_resumo = []
        for nome_indice in INDICES:
            cont = resultado[f"{nome_indice}_Faixa"].value_counts()
            for faixa, qtd in cont.items():
                faixas_resumo.append({"Índice": nome_indice, "Faixa": faixa, "Municípios": qtd, "Base": "Nacional"})
        pd.DataFrame(faixas_resumo).to_excel(writer, sheet_name="Distribuição por faixa", index=False)

        medias_regiao = []
        for nome_indice in INDICES:
            m = resultado.groupby("Região")[nome_indice].mean().round(1)
            for reg, val in m.items():
                medias_regiao.append({"Índice": nome_indice, "Região": reg, "Média (nacional, 0-100)": val})
        pd.DataFrame(medias_regiao).to_excel(writer, sheet_name="Média por região", index=False)

    print(f"\nSalvo: {caminho_xlsx}")
    print(f"Salvo: {caminho_csv}")

    print("\nResumo (top 5 de cada indice, base nacional):")
    for nome_indice, spec in INDICES.items():
        top5 = resultado.nlargest(5, nome_indice)[[COL_MUNICIPIO, COL_UF, "Região", nome_indice]]
        print(f"\n  {spec['nome']}:")
        print(top5.to_string(index=False))


if __name__ == "__main__":
    main()
