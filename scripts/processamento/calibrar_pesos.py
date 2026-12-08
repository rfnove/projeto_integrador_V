#%%!/usr/bin/env python3
"""
IPCM - Índice de Potencial de Consórcio Municipal (versão de viabilidade).

Lê a aba "Dados" do base_integrada.xlsx e calcula, por município e por segmento
(geral, imóveis, auto/moto, pesados/agro):

  * 5 pilares (0-100): massa salarial, demografia, frota, restrição de crédito, PIB per capita
  * IPCM (0-100) = média ponderada dos pilares (pesos configuráveis por segmento)
  * Quadrante "Oceano Azul" = demanda alta + crédito restrito (filtro, não soma)
  * rankings nacional e por UF, sinalizadores de qualidade (sede bancária, sem agência, município pequeno)

Método (por variável): log nas variáveis de tamanho -> limite nos percentis 1% e 99% -> posto percentual (0-1).
O posto percentual evita que São Paulo/Brasília dominem a escala. Variáveis "inversas" (menos = mais potencial)
usam o posto invertido, com os empates no extremo recebendo a nota máxima (município sem agência = restrição máxima).
Pilar = média ponderada das variáveis disponíveis (exige >= 50% do peso disponível).

Saídas: ipcm_resultado.xlsx, ipcm_resultado.csv, ipcm_dashboard.json
Requisitos: pip install pandas numpy openpyxl
Uso:        python calcular_ipcm.py [caminho_da_base.xlsx]
"""
import json
import re
import sys

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --- Pasta de dados: todos os arquivos de entrada/saída ficam em dados ---
import os as _os
from pathlib import Path as _Path
try:
    _RAIZ_PROJETO = _Path(__file__).resolve().parents[2]
except NameError:  # Jupyter / janela interativa: procura a pasta que contém "dados" e "scripts"
    _RAIZ_PROJETO = next(p for p in [_Path.cwd(), *_Path.cwd().parents] if (p / "dados").is_dir() and (p / "scripts").is_dir())
_os.chdir(_RAIZ_PROJETO / "dados")

ARQ_ENTRADA = "base_integrada.xlsx"
SAIDA_XLSX, SAIDA_CSV, SAIDA_JSON = "ipcm_resultado.xlsx", "ipcm_resultado.csv", "ipcm_dashboard.json"

# ============================================================================ PARÂMETROS
PILARES = ["massa", "demografia", "frota", "credito", "pib"]
ROTULOS = {"massa": "Massa salarial", "demografia": "Demografia", "frota": "Frota alvo",
           "credito": "Restrição de crédito", "pib": "PIB per capita"}
SEGMENTOS = ["geral", "imoveis", "auto_moto", "pesados_agro"]
PESOS = {   # pontos (normalizados na hora); AJUSTE AQUI
    # CALIBRADO (02/11/2026): geral = opção "C" do calibrar_pesos.py (Spearman 0,48 ponderado / 0,59 média simples
    # contra cotas por mil hab. das 27 UFs, contra 0,30 / 0,36 dos pesos antigos 25/15/20/25/15).
    # Lições aplicadas: demografia = 0 (é tamanho; o rateio já multiplica pelo volume de mercado) e crédito = 5
    # (a restrição de crédito correlaciona NEGATIVAMENTE com as cotas por habitante: -0,68; ela segue como filtro do Oceano Azul).
    "geral":        {"massa": 25, "demografia": 0, "frota": 30, "credito": 5, "pib": 40},
    # Demais segmentos: NÃO calibrados (o macro só tem o total de cotas por UF). Mesma regra: demografia 0, crédito 5 e
    # o restante redistribuído proporcionalmente aos pesos antigos.
    "imoveis":      {"massa": 50, "demografia": 0, "frota": 10, "credito": 5, "pib": 35},
    "auto_moto":    {"massa": 35, "demografia": 0, "frota": 45, "credito": 5, "pib": 15},
    "pesados_agro": {"massa": 20, "demografia": 0, "frota": 50, "credito": 5, "pib": 25},
}
# Pesos antigos (para comparar): geral 25/15/20/25/15 | imóveis 30/20/5/25/20 | auto/moto 25/10/35/20/10 | pesados/agro 15/5/35/25/20
MODO_PERCAPITA = True      # True = IPCM só com variáveis por habitante/intensidade (sem variáveis de TAMANHO) e infraestrutura da
                           # região imediata. O tamanho do mercado entra depois, no rateio (volume). False = versão anterior.
HQ_QUANTIL = 0.99          # crédito per capita acima deste percentil (entre municípios com agência) = sede bancária
HQ_MANUAL = [5300108, 3534401]   # Brasília e Osasco (sedes de BB/Caixa/BRB e Bradesco)
MIN_POP_OCEANO = 10_000    # população mínima para entrar no quadrante Oceano Azul
ENCOLHER = True            # Encolhimento (shrinkage) das variáveis por habitante em municípios pequenos (só vale com MODO_PERCAPITA)
K_ENCOLHIMENTO = 10_000    # peso do dado do município = pop / (pop + K). Com K = 10 mil: 10 mil hab. = 50% dado próprio + 50% mediana da UF;
                           # 2 mil hab. = 17%; 100 mil hab. = 91%. Use K = 0 para desligar. Razões por habitante de cidades de poucos
                           # milhares de pessoas são instáveis (uma empresa, uma agência ou um posto muda tudo).
POP_REF_ENCOLHIMENTO = 10_000   # a mediana de referência da UF usa só municípios com pelo menos essa população
RODAR_TESTE_ENCOLHIMENTO = True # imprime uma tabela comparando valores de K (geral); leva alguns segundos a mais
Q_DEMANDA, Q_RESTRICAO = 0.60, 0.60   # percentis mínimos de demanda e de restrição para o Oceano Azul
MODO_OCEANO = "residuo"    # "residuo" = restrição de crédito ACIMA DO ESPERADO para aquele nível de demanda (recomendado: os pilares
                           # ficaram muito correlacionados, e exigir demanda alta E restrição alta quase não deixa polos)
                           # "classico" = demanda >= p60 e restrição >= p60 (Q_DEMANDA, Q_RESTRICAO)
Q_DEMANDA_RES = 0.60       # modo resíduo: percentil mínimo de demanda (entre municípios >= 10 mil e sem sede bancária)
Q_RESIDUO = 0.80           # modo resíduo: percentil mínimo do resíduo de restrição (p60/p80 = cerca de 8% dos elegíveis)
OCEANO_INSUMOS = {}        # preenchido em calcula(); usado na grade de sensibilidade
PISO_DEMANDA_UF = 0.40     # Oceano Azul ESTADUAL: demanda mínima NACIONAL (percentil entre municípios elegíveis). Evita polos "relativos ao estado"
                           # com demanda muito baixa (ex.: mediana de 14 a 16 em AM, RR e MA, contra 52 no país). None desliga o piso.
OCEANO_PISO = {}           # preenchido em calcula(): valor absoluto do piso por segmento
MIN_ELEG_UF = 10           # Oceano Azul ESTADUAL: mínimo de municípios elegíveis (>= 10 mil hab., sem sede bancária) para a UF ter polos
MIN_PILARES = 4            # pilares mínimos para calcular o IPCM


def v(col, w, log=False, inv=False, na=None, hq=False, sh=False):
    """na: None | 'zero' (sem dado = 0) | 'max' (sem dado = nota máxima); hq: neutraliza em sedes bancárias;
    sh: aplica encolhimento por população (variáveis por habitante/intensidade)."""
    return {"col": col, "w": w, "log": log, "inv": inv, "na": na, "hq": hq, "sh": sh}


_MASSA = [v("Salários e outras remunerações (R$ mil/ano)", .40, log=True),
          v("Massa salarial per capita (R$/mês)", .40),
          v("Salário de admissão (em salários mínimos)", .20)]
_DEMO = [v("População estimada", .50, log=True), v("Densidade demográfica 2022 (hab/km²)", .20, log=True),
         v("Grau de urbanização 2022", .15), v("Crescimento populacional anual 2010-2022 (CAGR)", .15)]
_FROTA_GERAL = [v("Total da frota", .30, log=True), v("Veículos por mil hab.", .30),
                v("Frota com 10 anos ou mais (unidades)", .25, log=True),
                v("% da frota com 10 anos ou mais (renovável)", .15)]
_CRED_BASE = [v("Agências e postos por 100 mil hab.", .45, inv=True, na="zero"),
              v("Habitantes por agência ou posto", .20, na="max")]


def _cred(extra_col):
    return _CRED_BASE + [v(extra_col, .35, log=True, inv=True, na="zero", hq=True)]


VARIAVEIS = {
    "geral": {"massa": _MASSA, "demografia": _DEMO, "frota": _FROTA_GERAL, "credito": _cred("Crédito per capita (R$)"),
              "pib": [v("PIB per capita (R$)", 1.0, log=True)]},
    "imoveis": {"massa": _MASSA, "demografia": _DEMO, "frota": _FROTA_GERAL,
                "credito": _cred("Crédito imobiliário per capita (R$)"),
                "pib": [v("PIB per capita (R$)", .70, log=True), v("Crescimento populacional anual 2010-2022 (CAGR)", .30)]},
    "auto_moto": {"massa": _MASSA, "demografia": _DEMO,
                  "frota": [v("Automóveis e utilitários", .20, log=True), v("Motocicletas", .20, log=True),
                            v("Automóveis e utilitários por mil hab.", .15), v("Motocicletas por mil hab.", .15),
                            v("Frota com 10 anos ou mais (unidades)", .20, log=True),
                            v("% da frota com 10 anos ou mais (renovável)", .10)],
                  "credito": _cred("Crédito per capita (R$)"), "pib": [v("PIB per capita (R$)", 1.0, log=True)]},
    "pesados_agro": {"massa": _MASSA, "demografia": _DEMO,
                     "frota": [v("Caminhões, tratores e reboques", .40, log=True),
                               v("Caminhões, tratores e reboques por mil hab.", .40),
                               v("% da frota com 10 anos ou mais (renovável)", .20)],
                     "credito": _cred("Crédito rural e agroindustrial per capita (R$)"),
                     "pib": [v("PIB per capita (R$)", .50, log=True), v("% VAB Agropecuária", .30),
                             v("% VAB Indústria", .20)]},
}
if MODO_PERCAPITA:
    _MASSA_PC = [v("Massa salarial per capita (R$/mês)", .50), v("Salário de admissão (em salários mínimos)", .25),
                 v("Assalariados formais por 100 hab.", .25)]
    _DEMO_PC = [v("Crescimento populacional anual 2010-2022 (CAGR)", .50), v("Grau de urbanização 2022", .30),
                v("Densidade demográfica 2022 (hab/km²)", .20, log=True)]      # dinamismo, não tamanho
    _FROTA_PC = {
        "geral": [v("Veículos por mil hab.", .45), v("Frota com 10+ anos por mil hab.", .30),
                  v("% da frota com 10 anos ou mais (renovável)", .25)],
        "auto_moto": [v("Automóveis e utilitários por mil hab.", .30), v("Motocicletas por mil hab.", .30),
                      v("Frota com 10+ anos por mil hab.", .25), v("% da frota com 10 anos ou mais (renovável)", .15)],
        "pesados_agro": [v("Caminhões, tratores e reboques por mil hab.", .75),
                         v("% da frota com 10 anos ou mais (renovável)", .25)]}
    _FROTA_PC["imoveis"] = _FROTA_PC["geral"]

    def _cred_pc(extra_col):
        # Infraestrutura da REGIÃO (sem dado = ignorada) pesa mais que a do município; crédito per capita segue com neutralização de sedes
        return [v("Agências e postos por 100 mil hab. (região imediata)", .35, inv=True),
                v("Agências e postos por 100 mil hab.", .15, inv=True, na="zero"),
                v("Habitantes por agência ou posto (região imediata)", .15, na="max"),
                v(extra_col, .35, log=True, inv=True, na="zero", hq=True)]
    _CRED_EXTRA = {"geral": "Crédito per capita (R$)", "imoveis": "Crédito imobiliário per capita (R$)",
                   "auto_moto": "Crédito per capita (R$)", "pesados_agro": "Crédito rural e agroindustrial per capita (R$)"}
    for _seg in VARIAVEIS:
        VARIAVEIS[_seg]["massa"] = _MASSA_PC
        VARIAVEIS[_seg]["demografia"] = _DEMO_PC
        VARIAVEIS[_seg]["frota"] = _FROTA_PC[_seg]
        VARIAVEIS[_seg]["credito"] = _cred_pc(_CRED_EXTRA[_seg])
# Colunas por habitante/intensidade que sofrem encolhimento (urbanização, densidade e a infraestrutura REGIONAL ficam de fora)
COLS_ENCOLHER = {
    "Massa salarial per capita (R$/mês)", "Salário de admissão (em salários mínimos)", "Assalariados formais por 100 hab.",
    "Crescimento populacional anual 2010-2022 (CAGR)", "Veículos por mil hab.", "Frota com 10+ anos por mil hab.",
    "% da frota com 10 anos ou mais (renovável)", "Automóveis e utilitários por mil hab.", "Motocicletas por mil hab.",
    "Caminhões, tratores e reboques por mil hab.", "Agências e postos por 100 mil hab.", "Crédito per capita (R$)",
    "Crédito imobiliário per capita (R$)", "Crédito rural e agroindustrial per capita (R$)", "PIB per capita (R$)",
    "% VAB Agropecuária", "% VAB Indústria"}
if MODO_PERCAPITA and ENCOLHER:
    for _seg in VARIAVEIS:
        for _p in VARIAVEIS[_seg]:
            for _it in VARIAVEIS[_seg][_p]:
                _it["sh"] = _it["col"] in COLS_ENCOLHER
COL_COD, COL_NOME, COL_UF, COL_POP = "Código IBGE (7 dígitos)", "Município", "UF", "População estimada"


# ============================================================================ funções
def posto(s, log, inv):
    x = np.log1p(s.clip(lower=0)) if log else s.astype(float)
    lo, hi = x.quantile(.01), x.quantile(.99)
    x = x.clip(lo, hi)
    return x.rank(pct=True, ascending=False, method="max") if inv else x.rank(pct=True, method="average")


def encolhe(s, d):
    """Puxa o valor de municípios pequenos para a mediana da UF (calculada só entre municípios com POP_REF_ENCOLHIMENTO ou mais).
    valor = w * valor_do_município + (1 - w) * mediana_da_UF,  w = pop / (pop + K_ENCOLHIMENTO). Não preenche vazios."""
    pop = d[COL_POP].astype(float)
    w = (pop / (pop + K_ENCOLHIMENTO)).clip(0, 1).fillna(1.0)
    ref = s.where(pop >= POP_REF_ENCOLHIMENTO)
    prior_nac = ref.median()
    prior_uf = ref.groupby(d[COL_UF]).transform("median")
    n_ref = ref.groupby(d[COL_UF]).transform("count")
    prior = prior_uf.where(n_ref >= 5, prior_nac).fillna(prior_nac)
    return (w * s + (1 - w) * prior).where(s.notna())


def pilar_score(d, itens, hq):
    cols, pesos = [], []
    for it in itens:
        if it["col"] not in d.columns:
            print(f"    aviso: coluna ausente '{it['col']}' (ignorada)")
            continue
        s = d[it["col"]].astype(float)
        if it["na"] == "zero":
            s = s.fillna(0)
        if it["hq"]:
            s = s.mask(hq)
        if it.get("sh") and K_ENCOLHIMENTO > 0:
            s = encolhe(s, d)
        p = posto(s, it["log"], it["inv"])
        if it["na"] == "max":
            p = p.fillna(1.0)
        cols.append(p)
        pesos.append(it["w"])
    if not cols:
        return pd.Series(np.nan, index=d.index)
    m = pd.concat(cols, axis=1)
    w = np.array(pesos)
    disp = m.notna().values * w
    num = (m.fillna(0).values * w).sum(axis=1)
    den = disp.sum(axis=1)
    out = np.where(den >= 0.5 * w.sum(), num / np.where(den > 0, den, 1), np.nan)
    return pd.Series(out * 100, index=d.index)


def combina(pil, pesos):
    w = pd.Series({k: pesos[k] for k in PILARES}, dtype=float)
    m = pil[PILARES]
    disp = (m.notna() * w).sum(axis=1)
    num = (m.fillna(0) * w).sum(axis=1)
    sc = (num / disp.where(disp > 0))
    return sc.where(m.notna().sum(axis=1) >= MIN_PILARES)


# ============================================================================ cálculo
def calcula(d):
    d = d.copy()
    n = len(d)
    
    tem = d["Tem dado ESTBAN"].astype(bool)
    cpc = d["Crédito per capita (R$)"]
    corte = cpc[tem & (cpc > 0)].quantile(HQ_QUANTIL)
    hq = (tem & (cpc > corte)) | d[COL_COD].isin(HQ_MANUAL)
    d["sede_bancaria"] = hq
    
    # ATUALIZAÇÃO: Agora avalia se o município tem zero infraestrutura combinada
    if "Agências e Postos (Total)" in d.columns:
        d["sem_agencia"] = d["Agências e Postos (Total)"].fillna(0) <= 0
    else:
        d["sem_agencia"] = d["Agências (ESTBAN)"].fillna(0) <= 0
        
    d["municipio_pequeno"] = d[COL_POP] < MIN_POP_OCEANO
    
    print(f"  Sedes bancárias neutralizadas no crédito: {int(hq.sum())}")
    print(f"  Municípios sem agência/posto (restrição máxima): {int(d['sem_agencia'].sum())} ({d['sem_agencia'].mean():.0%})")
    res = d[[COL_COD, COL_NOME, COL_UF, COL_POP]].copy()
    res["sede_bancaria"], res["sem_agencia"], res["municipio_pequeno"] = d["sede_bancaria"], d["sem_agencia"], d["municipio_pequeno"]
    detalhe = {}
    for seg in SEGMENTOS:
        print(f"  Segmento: {seg}")
        pil = pd.DataFrame({p: pilar_score(d, VARIAVEIS[seg][p], hq) for p in PILARES})
        for p in PILARES:
            res[f"{p}__{seg}"] = pil[p].round(1)
        res[f"IPCM__{seg}"] = combina(pil, PESOS[seg]).round(1)
        # demanda = massa, demografia e frota (pesos do segmento); restrição = pilar de crédito
        wd = {k: PESOS[seg][k] for k in ("massa", "demografia", "frota")}
        dem = (pil[list(wd)].fillna(0) * pd.Series(wd)).sum(axis=1) / (pil[list(wd)].notna() * pd.Series(wd)).sum(axis=1)
        res[f"demanda__{seg}"] = dem.round(1)
        base_q = ~d["municipio_pequeno"] & ~hq
        cred = pil["credito"]
        ok = base_q & dem.notna() & cred.notna()
        if MODO_OCEANO == "residuo":
            # restrição esperada = reta de regressão da restrição sobre a demanda (municípios >= 10 mil, sem sedes bancárias);
            # resíduo > 0 = menos crédito do que cidades de demanda parecida
            b1, a0 = np.polyfit(dem[ok], cred[ok], 1)
            resid = cred - (a0 + b1 * dem)
            r2 = np.corrcoef(dem[ok], cred[ok])[0, 1] ** 2
            td, tr = dem[base_q].quantile(Q_DEMANDA_RES), resid[ok].quantile(Q_RESIDUO)
            alta_d, alta_r = dem >= td, resid >= tr
            res[f"residuo_restricao__{seg}"] = resid.round(1)
            pr_resid = resid.where(ok).rank(pct=True) * 100
            OCEANO_INSUMOS[seg] = (dem, resid, ok)
            print(f"    restrição esperada = {a0:.1f} + {b1:.2f} x demanda (R2 = {r2:.2f})")
        else:
            td, tr = dem[base_q].quantile(Q_DEMANDA), cred[base_q].quantile(Q_RESTRICAO)
            alta_d, alta_r = dem >= td, cred >= tr
            pr_resid = None
        quad = np.select([alta_d & alta_r, alta_d & ~alta_r, ~alta_d & alta_r], ["Oceano azul", "Saturado", "Restrito sem demanda"], "Baixo potencial")
        quad = pd.Series(quad, index=d.index).mask(dem.isna() | pil["credito"].isna(), "Sem dados")
        quad = quad.mask(hq, "Sede bancária (crédito não comparável)")
        res[f"quadrante__{seg}"] = quad
        res[f"oceano_azul__{seg}"] = ((quad == "Oceano azul") & ~d["municipio_pequeno"]).values
        if pr_resid is not None:      # média geométrica entre demanda e posição no resíduo (0-100)
            score_o = np.sqrt(dem * pr_resid).round(1)
        else:
            score_o = np.sqrt(dem * pil["credito"]).round(1)
        res[f"score_oceano__{seg}"] = np.where(res[f"oceano_azul__{seg}"], score_o, np.nan)
        # --- Oceano Azul ESTADUAL: mesmos critérios (demanda e resíduo), mas com os percentis calculados DENTRO de cada UF.
        # O resíduo continua vindo da regressão nacional. Responde "quais são os melhores do estado", não "do país".
        if MODO_OCEANO == "residuo":
            e = pd.DataFrame({"uf": d[COL_UF], "dem": dem, "res": resid})[ok]
            ge = e.groupby("uf")
            td_u = ge["dem"].transform(lambda x: x.quantile(Q_DEMANDA_RES))
            tr_u = ge["res"].transform(lambda x: x.quantile(Q_RESIDUO))
            n_u = ge["dem"].transform("size")
            piso_val = dem[ok].quantile(PISO_DEMANDA_UF) if PISO_DEMANDA_UF else -np.inf
            OCEANO_PISO[seg] = piso_val
            flag_u = (e["dem"] >= td_u) & (e["res"] >= tr_u) & (n_u >= MIN_ELEG_UF) & (e["dem"] >= piso_val)
            score_u = np.sqrt(e["dem"] * (ge["res"].rank(pct=True) * 100)).round(1).where(flag_u)
            res[f"oceano_azul_uf__{seg}"] = flag_u.reindex(d.index, fill_value=False).astype(bool).values
            res[f"score_oceano_uf__{seg}"] = score_u.reindex(d.index).values
            res[f"rank_oceano_uf__{seg}"] = res[f"score_oceano_uf__{seg}"].groupby(res[COL_UF]).rank(ascending=False, method="min")
        res[f"rank_nacional__{seg}"] = res[f"IPCM__{seg}"].rank(ascending=False, method="min")
        res[f"rank_nacional_10k__{seg}"] = res[f"IPCM__{seg}"].where(~d["municipio_pequeno"]).rank(ascending=False, method="min")
        res[f"rank_uf__{seg}"] = res.groupby(COL_UF)[f"IPCM__{seg}"].rank(ascending=False, method="min")
        detalhe[seg] = (td, tr)
        print(f"    limiares: demanda >= {td:.1f} | {'resíduo de restrição' if MODO_OCEANO == 'residuo' else 'restrição'} >= {tr:.1f} | oceano azul: {int(res[f'oceano_azul__{seg}'].sum())} municípios"
              + (f" | estadual: {int(res[f'oceano_azul_uf__{seg}'].sum())} em {res.loc[res[f'oceano_azul_uf__{seg}'], COL_UF].nunique()} UFs (piso de demanda {OCEANO_PISO.get(seg, float('nan')):.1f})" if f"oceano_azul_uf__{seg}" in res else ""))
    return res, detalhe


def sensibilidade(d_pil_cols, res):
    """Quanto o ranking geral muda ao variar o peso do crédito (demais pesos reescalados)."""
    base = PESOS["geral"]
    pil = pd.DataFrame({p: res[f"{p}__geral"] for p in PILARES})
    ref = combina(pil, base)
    top_ref = set(ref.nlargest(100).index)
    linhas = []
    for wc in [0, 10, 25, 40, 60]:
        resto = sum(v_ for k, v_ in base.items() if k != "credito")
        pes = {k: (v_ / resto) * (100 - wc) for k, v_ in base.items() if k != "credito"}
        pes["credito"] = wc
        s = combina(pil, pes)
        linhas.append({"peso do crédito": wc, "Spearman com o ranking padrão": round(s.corr(ref, method="spearman"), 3),
                       "municípios do top 100 padrão que continuam no top 100": len(top_ref & set(s.nlargest(100).index))})
    return pd.DataFrame(linhas)


def validacao(d, res):
    out = {}
    pil_g = res[[f"{p}__geral" for p in PILARES]].rename(columns=lambda c: ROTULOS[c.split("__")[0]])
    out["Correlação entre pilares (Spearman, geral)"] = pil_g.corr(method="spearman").round(2).reset_index().rename(columns={"index": "pilar"})
    ref = {"População": COL_POP, "PIB total": "PIB total (R$ mil)", "Frota total": "Total da frota",
           "Massa salarial (nível)": "Salários e outras remunerações (R$ mil/ano)"}
    out["IPCM geral x tamanho do município (Spearman)"] = pd.DataFrame(
        [{"variável": k, "Spearman com IPCM geral": round(res["IPCM__geral"].corr(d[c], method="spearman"), 3)} for k, c in ref.items()])
    out["Sensibilidade ao peso do crédito (geral)"] = sensibilidade(None, res)
    dist = res[[f"IPCM__{s}" for s in SEGMENTOS]].describe(percentiles=[.1, .5, .9]).T.round(1).reset_index().rename(columns={"index": "indicador"})
    out["Distribuição do IPCM"] = dist
    cap = ["SP", "RJ", "DF", "MG", "BA", "CE", "PE", "RS", "PR", "AM", "PA", "GO"]
    top = res.nsmallest(100, "rank_nacional__geral")
    out["Top 100 geral: composição"] = pd.DataFrame({
        "indicador": ["% com menos de 50 mil hab.", "% com menos de 10 mil hab.", "% em municípios sem agência", "mediana de população", "UFs distintas"],
        "valor": [round((top[COL_POP] < 50_000).mean() * 100, 1), round((top[COL_POP] < 10_000).mean() * 100, 1),
                  round(top["sem_agencia"].mean() * 100, 1), int(top[COL_POP].median()), top[COL_UF].nunique()]})
    return out


# ============================================================================ saída
HEAD = (Font(name="Arial", size=10, bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78"),
        Alignment(wrap_text=True, vertical="center", horizontal="center"))


def salva(res, d, val, detalhe, caminho):
    cols_id = [COL_COD, COL_NOME, COL_UF, COL_POP, "sede_bancaria", "sem_agencia", "municipio_pequeno"]
    abas = {"IPCM": res}
    for seg in SEGMENTOS:
        c = cols_id[:4] + [f"IPCM__{seg}", f"rank_nacional__{seg}", f"rank_uf__{seg}"] + [f"{p}__{seg}" for p in PILARES] + \
            [f"demanda__{seg}", f"quadrante__{seg}", f"score_oceano__{seg}"]
        if seg == "geral":
            abas["Ranking_Geral"] = res.sort_values(f"rank_nacional__{seg}")[c].head(300)
            abas["Ranking_Geral_10k"] = res[res["rank_nacional_10k__geral"].notna()].sort_values("rank_nacional_10k__geral")[c + ["rank_nacional_10k__geral"]].head(300)
        abas[f"OceanoAzul_{seg}"[:31]] = res[res[f"oceano_azul__{seg}"]].sort_values(f"score_oceano__{seg}", ascending=False)[c]
        if f"oceano_azul_uf__{seg}" in res:
            abas[f"OceanoAzulUF_{seg}"[:31]] = res[res[f"oceano_azul_uf__{seg}"]].sort_values(
                [COL_UF, f"rank_oceano_uf__{seg}"])[c + [f"residuo_restricao__{seg}", f"score_oceano_uf__{seg}", f"rank_oceano_uf__{seg}"]]
    param = [{"segmento": s, **{ROTULOS[p]: PESOS[s][p] for p in PILARES}, "limiar demanda": round(detalhe[s][0], 1),
              ("limiar resíduo de restrição" if MODO_OCEANO == "residuo" else "limiar restrição"): round(detalhe[s][1], 1)} for s in SEGMENTOS]
    abas["Parâmetros"] = pd.DataFrame(param)
    linhas = []
    for seg in SEGMENTOS:
        for p in PILARES:
            for it in VARIAVEIS[seg][p]:
                linhas.append({"segmento": seg, "pilar": ROTULOS[p], "variável": it["col"], "peso no pilar": it["w"],
                               "log": it["log"], "invertida (menos = mais potencial)": it["inv"],
                               "sem dado": {None: "ignorada", "zero": "=0", "max": "nota máxima"}[it["na"]],
                               "neutralizada em sede bancária": it["hq"]})
    abas["Variáveis"] = pd.DataFrame(linhas)
    for nome, t in val.items():
        abas[("Val_" + nome)[:31]] = t
    with pd.ExcelWriter(caminho, engine="openpyxl") as w:
        for nome, t in abas.items():
            nome = re.sub(r"[:\\/?*\[\]]", "-", nome)[:31]          # caracteres inválidos em nome de aba
            t.to_excel(w, sheet_name=nome, index=False)
            ws = w.sheets[nome]
            for j, c in enumerate(t.columns, 1):
                h = ws.cell(row=1, column=j)
                h.font, h.fill, h.alignment = HEAD
                ws.column_dimensions[get_column_letter(j)].width = 28 if c in (COL_NOME, "variável") else 16
            ws.freeze_panes = "A2"
            ws.row_dimensions[1].height = 40
    res.to_csv(SAIDA_CSV, index=False, encoding="utf-8-sig")
    reg = []
    for _, r in res.iterrows():
        o = {"cod": int(r[COL_COD]), "nome": r[COL_NOME], "uf": r[COL_UF], "pop": int(r[COL_POP]) if pd.notna(r[COL_POP]) else None,
             "sede_bancaria": bool(r["sede_bancaria"]), "sem_agencia": bool(r["sem_agencia"])}
        for seg in SEGMENTOS:
            o[seg] = {"ipcm": None if pd.isna(r[f"IPCM__{seg}"]) else float(r[f"IPCM__{seg}"]),
                      "pilares": {p: (None if pd.isna(r[f"{p}__{seg}"]) else float(r[f"{p}__{seg}"])) for p in PILARES},
                      "demanda": None if pd.isna(r[f"demanda__{seg}"]) else float(r[f"demanda__{seg}"]),
                      "quadrante": r[f"quadrante__{seg}"], "oceano_azul": bool(r[f"oceano_azul__{seg}"]),
                      "oceano_azul_uf": bool(r[f"oceano_azul_uf__{seg}"]) if f"oceano_azul_uf__{seg}" in r.index else False}
        reg.append(o)
    json.dump({"pesos_padrao": PESOS, "rotulos": ROTULOS, "limiares": {s: {"demanda": float(detalhe[s][0]), "restricao": float(detalhe[s][1])} for s in SEGMENTOS},
               "municipios": reg}, open(SAIDA_JSON, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print(f"\nSalvo: {caminho}, {SAIDA_CSV}, {SAIDA_JSON}")


def teste_encolhimento(d, ks=(0, 5_000, 10_000, 20_000, 50_000)):
    """Compara o IPCM geral para vários valores de K: quem sobe ao topo e quanto o ranking muda."""
    import contextlib
    import io
    global K_ENCOLHIMENTO, SEGMENTOS
    k0, seg0 = K_ENCOLHIMENTO, SEGMENTOS
    SEGMENTOS = ["geral"]
    linhas, ref = [], None
    try:
        for k in ks:
            K_ENCOLHIMENTO = k
            with contextlib.redirect_stdout(io.StringIO()):
                res, _ = calcula(d)
            ipcm = res["IPCM__geral"]
            top = res.nlargest(100, "IPCM__geral")
            if ref is None:
                ref = ipcm
            linhas.append({"K": k, "mediana de população do top 100": int(top[COL_POP].median()),
                           "% do top 100 com menos de 10 mil hab.": round((top[COL_POP] < 10_000).mean() * 100, 0),
                           "% do top 100 com menos de 50 mil hab.": round((top[COL_POP] < 50_000).mean() * 100, 0),
                           "Spearman com K=0": round(ipcm.corr(ref, method="spearman"), 3)})
    finally:
        K_ENCOLHIMENTO, SEGMENTOS = k0, seg0
    return pd.DataFrame(linhas)


def grade_oceano(qd=(0.40, 0.50, 0.60), qr=(0.60, 0.70, 0.80)):
    """Quantos polos Oceano Azul cada par de cortes gera (demanda mínima x resíduo mínimo), por segmento."""
    linhas = []
    for seg, (dem, resid, ok) in OCEANO_INSUMOS.items():
        for a_ in qd:
            for b_ in qr:
                td, tr = dem[ok].quantile(a_), resid[ok].quantile(b_)
                linhas.append({"segmento": seg, "demanda >= p": int(a_ * 100), "resíduo >= p": int(b_ * 100),
                               "polos": int(((dem >= td) & (resid >= tr) & ok).sum())})
    t = pd.DataFrame(linhas)
    return t.pivot_table(index=["segmento", "demanda >= p"], columns="resíduo >= p", values="polos").reset_index()


def grade_piso(d, pisos=(None, 0.10, 0.25, 0.40, 0.50)):
    """Segmento geral: efeito do piso nacional de demanda no número de polos estaduais e nas UFs cobertas."""
    dem, resid, ok = OCEANO_INSUMOS["geral"]
    e = pd.DataFrame({"uf": d[COL_UF], "dem": dem, "res": resid})[ok]
    ge = e.groupby("uf")
    base = (e["dem"] >= ge["dem"].transform(lambda x: x.quantile(Q_DEMANDA_RES))) & \
           (e["res"] >= ge["res"].transform(lambda x: x.quantile(Q_RESIDUO))) & (ge["dem"].transform("size") >= MIN_ELEG_UF)
    todas = set(e["uf"].unique())
    linhas = []
    for p in pisos:
        v_ = dem[ok].quantile(p) if p else -np.inf
        f = base & (e["dem"] >= v_)
        com = set(e.loc[f, "uf"].unique())
        sem = sorted(todas - com)
        linhas.append({"piso (percentil nacional)": "sem piso" if p is None else f"p{int(p * 100)}", "demanda mínima": round(float(v_), 1) if p else None,
                       "polos estaduais": int(f.sum()), "UFs com polo": len(com), "UFs sem polo": ", ".join(sem) if len(sem) <= 10 else f"{len(sem)} UFs"})
    return pd.DataFrame(linhas)


def main(arq):
    print(f"Lendo {arq} ...")
    d = pd.read_excel(arq, sheet_name="Dados")
    print(f"  {len(d)} municípios, {d.shape[1]} colunas")
    res, detalhe = calcula(d)
    val = validacao(d, res)
    for nome, t in val.items():
        print(f"\n{nome}:\n{t.to_string(index=False)}")
    if MODO_OCEANO == "residuo" and OCEANO_INSUMOS:
        print("\nNúmero de polos Oceano Azul por corte (demanda mínima x resíduo mínimo):\n" + grade_oceano().to_string(index=False))
    if "oceano_azul_uf__geral" in res:
        tab = res.groupby(COL_UF).agg(elegiveis=("municipio_pequeno", lambda x: int((~x).sum())),
                                      polos_nacional=("oceano_azul__geral", "sum"), polos_estadual=("oceano_azul_uf__geral", "sum"))
        print("\nOceano Azul geral por UF (nacional x estadual):\n" + tab.sort_values("polos_estadual", ascending=False).to_string())
        print(f"UFs com pelo menos 1 polo: nacional {int((tab['polos_nacional'] > 0).sum())} | estadual {int((tab['polos_estadual'] > 0).sum())} de {len(tab)}")
    if "geral" in OCEANO_INSUMOS:
        print("\nOceano Azul estadual: efeito do piso nacional de demanda (geral):\n" + grade_piso(d).to_string(index=False))
    if RODAR_TESTE_ENCOLHIMENTO and ENCOLHER and MODO_PERCAPITA:
        print("\nEfeito do encolhimento (K) no IPCM geral:\n" + teste_encolhimento(d).to_string(index=False))
    g = res.nsmallest(15, "rank_nacional__geral")[[COL_NOME, COL_UF, COL_POP, "IPCM__geral", "demanda__geral", "credito__geral", "quadrante__geral"]]
    print("\nTop 15 IPCM geral:\n" + g.to_string(index=False))
    oa = res[res["oceano_azul__geral"]].nlargest(15, "score_oceano__geral")[[COL_NOME, COL_UF, COL_POP, "IPCM__geral", "demanda__geral", "credito__geral"] + (["residuo_restricao__geral"] if MODO_OCEANO == "residuo" else []) + ["score_oceano__geral"]]
    print("\nTop 15 Oceano Azul (geral):\n" + oa.to_string(index=False))
    salva(res, d, val, detalhe, SAIDA_XLSX)


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if a.lower().endswith(".xlsx")]
    main(args[0] if args else ARQ_ENTRADA)

# %%