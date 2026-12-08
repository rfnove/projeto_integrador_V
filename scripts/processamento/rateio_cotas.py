#%%
"""
Rateio top-down de cotas ativas: distribui o total de cada UF entre seus municípios.

    peso do município = IPCM × volume de mercado (massa salarial; se faltar, população × 12)
    cotas do município = peso / soma dos pesos da UF × cotas ativas da UF

Entradas (mesma pasta): ipcm_resultado.xlsx (aba IPCM), base_integrada.xlsx (aba Dados), cotas_ativas_uf.xlsx.
Saída: ipcm_cotas_estimadas.xlsx
"""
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

EXP_IPCM = 1.0   # peso = IPCM**EXP_IPCM × volume. Use 2 ou 3 para dar mais peso ao potencial relativo.
# Volume de mercado usado no peso:
#   "populacao" = população (RECOMENDADO com o IPCM per capita: o tamanho entra só aqui, uma vez)
#   "massa"     = massa salarial do CEMPRE (concentra nas capitais: o CEMPRE conta a folha onde fica o estabelecimento,
#                 inclusive sedes e administração pública; com o IPCM antigo, que já embute tamanho, conta o tamanho 2 vezes)
#   "mistura"   = raiz de (população × massa), meio-termo
VOLUME = "populacao"


def acha_coluna(df, termo, exata=False):
    """Primeira coluna que casa com o termo. Prefere nome idêntico; depois 'contém'."""
    alvo = termo.lower().strip()
    for c in df.columns:
        if str(c).lower().strip() == alvo:
            return c
    if exata:
        return None
    for c in df.columns:
        if alvo in str(c).lower().strip():
            return c
    return None


def carrega_macro(caminho="cotas_ativas_uf.xlsx"):
    xls = pd.ExcelFile(caminho)
    for aba in xls.sheet_names:                       # usa a primeira aba que tenha as 3 colunas
        m = xls.parse(aba)
        c_uf = acha_coluna(m, "estado", exata=True) or acha_coluna(m, "uf", exata=True) or acha_coluna(m, "estado")
        c_ct = acha_coluna(m, "cotas_ativas_uf_total")
        c_pe = acha_coluna(m, "ano_mes")
        if c_uf and c_ct and c_pe:
            print(f"  Macro: aba '{aba}' | UF='{c_uf}' | cotas='{c_ct}' | período='{c_pe}'")
            m = m[[c_uf, c_ct, c_pe]].copy()
            m.columns = ["UF", "cotas_uf", "periodo"]
            m["cotas_uf"] = pd.to_numeric(m["cotas_uf"], errors="coerce")
            m = m[m["cotas_uf"] > 0]
            ult = m["periodo"].max()
            print(f"  Período macro usado: {ult}")
            m = m[m["periodo"] == ult].drop_duplicates("UF")
            m["UF"] = m["UF"].astype(str).str.strip().str.upper()
            return m[["UF", "cotas_uf"]], ult
    raise RuntimeError(f"Nenhuma aba de {caminho} tem as colunas estado, cotas_ativas_uf_total e ano_mes. Abas: {xls.sheet_names}")


def realizar_rateio_cotas():
    print("Iniciando o rateio top-down de cotas...")
    for f in ("ipcm_resultado.xlsx", "base_integrada.xlsx", "cotas_ativas_uf.xlsx"):
        if not os.path.exists(f):
            raise FileNotFoundError(f"Falta o arquivo '{f}' na pasta {os.getcwd()}")

    ipcm = pd.read_excel("ipcm_resultado.xlsx", sheet_name="IPCM")
    base = pd.read_excel("base_integrada.xlsx", sheet_name="Dados")

    c_cod_i = acha_coluna(ipcm, "Código IBGE (7 dígitos)") or acha_coluna(ipcm, "IBGE")
    c_cod_b = acha_coluna(base, "Código IBGE (7 dígitos)") or acha_coluna(base, "IBGE")
    c_pop_i = acha_coluna(ipcm, "População estimada")
    c_pop_b = acha_coluna(base, "População estimada")
    c_massa = acha_coluna(base, "Salários e outras remunerações (R$ mil/ano)") or acha_coluna(base, "Salários e outras")
    if not (c_cod_i and c_cod_b):
        raise KeyError(f"Coluna de código IBGE não encontrada. IPCM: {list(ipcm.columns)[:6]} | base: {list(base.columns)[:6]}")

    # --- CORREÇÃO DO KeyError: a base só traz o que o IPCM NÃO tem. Antes, 'População estimada' existia nos dois
    # arquivos; o merge criava 'População estimada_x' e '_y' e a coluna original deixava de existir.
    extras = pd.DataFrame({"cod": pd.to_numeric(base[c_cod_b], errors="coerce")})
    extras["massa"] = pd.to_numeric(base[c_massa], errors="coerce") if c_massa else np.nan
    if not c_pop_i and c_pop_b:
        extras["pop_base"] = pd.to_numeric(base[c_pop_b], errors="coerce")
    extras = extras.dropna(subset=["cod"]).drop_duplicates("cod")
    extras["cod"] = extras["cod"].astype("int64")

    df = ipcm.copy()
    df["cod"] = pd.to_numeric(df[c_cod_i], errors="coerce").astype("int64")
    df = df.merge(extras, on="cod", how="left", validate="one_to_one")
    df["pop"] = pd.to_numeric(df[c_pop_i], errors="coerce") if c_pop_i else df["pop_base"]
    df["pop"] = df["pop"].fillna(0)
    print(f"  Municípios: {len(df)} | com massa salarial: {int((df['massa'] > 0).sum())} | sem: {int((~(df['massa'] > 0)).sum())}")

    macro, periodo = carrega_macro()
    df["UF"] = df["UF"].astype(str).str.strip().str.upper()
    df = df.merge(macro, on="UF", how="left")
    sem_uf = df[df["cotas_uf"].isna()]["UF"].unique()
    if len(sem_uf):
        print(f"  ATENÇÃO: UFs sem cotas no macro (ficarão sem estimativa): {list(sem_uf)}")

    # --- volume de mercado: massa salarial; fallback = população × fator ---
    # A massa (R$ mil/ano) e a população estão em escalas diferentes. O fator abaixo converte população em "massa
    # equivalente" usando a mediana de (massa ÷ população) dos municípios que têm os dois dados.
    ok = (df["massa"] > 0) & (df["pop"] > 0)
    fator = float((df.loc[ok, "massa"] / df.loc[ok, "pop"]).median())
    print(f"  Fator população→massa (mediana): {fator:,.2f} R$ mil/ano por habitante")
    massa_eq = np.where(df["massa"] > 0, df["massa"], df["pop"] * fator)
    if VOLUME == "populacao":
        df["volume_mercado"] = df["pop"]
    elif VOLUME == "mistura":
        df["volume_mercado"] = np.sqrt(df["pop"] * massa_eq)
    else:
        df["volume_mercado"] = massa_eq
    print(f"  Volume de mercado: {VOLUME} | expoente do IPCM: {EXP_IPCM}")
    df["volume_mercado"] = df["volume_mercado"].clip(lower=1)

    df["IPCM_usado"] = pd.to_numeric(df["IPCM__geral"], errors="coerce")
    df["peso_bruto"] = (df["IPCM_usado"].clip(lower=0) ** EXP_IPCM) * df["volume_mercado"]
    df["peso_bruto"] = df["peso_bruto"].fillna(0)

    soma = df.groupby("UF")["peso_bruto"].transform("sum")
    df["peso_municipio_no_estado"] = df["peso_bruto"] / soma.where(soma > 0)
    df["cotas_estimadas_municipio"] = (df["peso_municipio_no_estado"] * df["cotas_uf"]).round(0)

    # --- checagens ---
    chk = df.groupby("UF").agg(cotas_uf=("cotas_uf", "first"), soma_mun=("cotas_estimadas_municipio", "sum"))
    chk["dif"] = chk["soma_mun"] - chk["cotas_uf"]
    print(f"  Checagem: maior diferença (soma dos municípios − total da UF) = {chk['dif'].abs().max():.0f} cotas (arredondamento)")
    # concentração: maior cidade de cada UF (em geral a capital) — participação nas cotas ÷ participação na população
    top = df.sort_values("pop", ascending=False).groupby("UF").head(1)
    tot_pop = df.groupby("UF")["pop"].transform("sum")
    razao = (top["cotas_estimadas_municipio"] / top["cotas_uf"]) / (top["pop"] / tot_pop.loc[top.index])
    print(f"  Maior cidade de cada UF: recebe em média {razao.median():.2f}x a sua participação na população da UF "
          f"(mín {razao.min():.2f} em {df.loc[razao.idxmin(), 'UF']}, máx {razao.max():.2f} em {df.loc[razao.idxmax(), 'UF']}). Referência heurística (não validada): 1,2 a 1,5; acima de 2 sugere concentração excessiva.")
    rho = df[["pop", "cotas_estimadas_municipio"]].corr(method="spearman").iloc[0, 1]
    print(f"  Correlação de postos população × cota estimada: {rho:.2f}")

    saida = df[["cod", "Município", "UF", "pop", "IPCM_usado", "massa", "volume_mercado", "cotas_uf",
                "peso_municipio_no_estado", "cotas_estimadas_municipio"]].rename(columns={
        "cod": "Código IBGE (7 dígitos)", "pop": "População estimada", "IPCM_usado": "IPCM__geral",
        "massa": "Massa salarial (R$ mil/ano)", "volume_mercado": "Volume_Mercado", "cotas_uf": "cotas_ativas_uf_total"})
    saida = saida.sort_values(["UF", "cotas_estimadas_municipio"], ascending=[True, False])
    saida.to_excel("ipcm_cotas_estimadas.xlsx", index=False)
    print("\nSucesso! Arquivo 'ipcm_cotas_estimadas.xlsx' gerado.")
    print("\nTop 10 municípios:")
    print(saida[["Município", "UF", "População estimada", "cotas_estimadas_municipio"]].head(0).to_string(index=False)
          if False else saida.nlargest(10, "cotas_estimadas_municipio")[["Município", "UF", "População estimada", "IPCM__geral", "cotas_estimadas_municipio"]].to_string(index=False))
    return saida


if __name__ == "__main__":
    realizar_rateio_cotas()
# %%