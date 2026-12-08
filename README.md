# Projeto Integrador V — IPCM: Índice de Potencial de Mercado para Consórcio

O IPCM é um score relativo de 0 a 100 que mede o potencial de consórcio de cada município brasileiro (~5.570), por segmento de produto: Veículos Leves, Pesados/Agro e Imóveis. Ele é calculado **só com dados públicos**, e todas as bases são unidas pelo **código IBGE de 7 dígitos**.

> **Limite importante:** não existe dado público de cotas por município. Por isso o IPCM serve para **ranquear** municípios, não para medir volume. As quantidades municipais (`ipcm_cotas_estimadas.xlsx`) vêm de um rateio: o total de cotas ativas de cada UF (`cotas_ativas_uf.xlsx`) é dividido entre os municípios.

## Estrutura

```
.
├── scripts/
│   ├── coleta/            # coleta das fontes públicas (IBGE, BCB, SENATRAN, MTE)
│   ├── complementares/    # Censo 2022, Censo Agro 2017, perfil do cotista (BCB)
│   ├── processamento/     # cruzamento das bases, cálculo do IPCM, índices por produto, rateio
│   └── exploratorio/      # testes e validações pontuais
├── dados/                 # entradas e saídas de todos os scripts
├── dashboard/             # dashboard HTML/JS do IPCM
├── apresentacoes/         # apresentações HTML (versões finais)
├── docs/                  # metodologias, apresentação em PDF, análise descritiva e imagens
└── requirements.txt
```

## Pilares e fontes

| Pilar | Fonte | Script |
|---|---|---|
| PIB, VAB setorial, população, domicílios | IBGE (SIDRA / API de agregados) | `coleta/coletar_ibge.py` |
| Crédito, depósitos, agências | BCB — ESTBAN | `coleta/coletar_estban.py` |
| Agências e postos de atendimento | BCB — cadastros mensais (`202609AGENCIAS.xlsx`, `202606POSTOS.xlsx`) | `coleta/coletar_infra_credito.py`, `coleta/coletar_postos_bcb.py` |
| Frota por tipo de veículo | SENATRAN | `coleta/coletar_frota.py` |
| Emprego formal / massa salarial | MTE — Novo CAGED e RAIS | `coleta/coletar_caged.py` |
| Área, densidade, urbanização, CEMPRE, idade da frota | IBGE / SENATRAN | `coleta/coletar_pendentes.py` |
| Região geográfica imediata | IBGE | `coleta/coletar_regiao_imediata.py` |
| Idade/sexo, renda domiciliar (Censo 2022), Censo Agro 2017, perfil do cotista (BCB) | IBGE / BCB | `complementares/01`–`05` |
| Visão macro (cotas por UF, Selic, dólar, FIPE, Trends, ABAC) | BCB, IBGE, FIPE, Google Trends | `coleta/coletar_macro.py` |

Detalhes das variáveis: [`docs/fontes_de_dados.md`](docs/fontes_de_dados.md). Metodologia completa: [`docs/ipm_metodologia_e_insights.pdf`](docs/ipm_metodologia_e_insights.pdf).

## Como executar

```bash
pip install -r requirements.txt
```

Os scripts leem e gravam **sempre em `dados/`**, de qualquer pasta em que forem executados. Também funcionam como células `#%%` no VS Code/Jupyter, desde que a pasta de trabalho fique dentro do projeto.

**1. Coleta** (precisa de internet; cada script gera um `dados/dados_*_municipios.xlsx`):

```bash
python scripts/coleta/coletar_ibge.py
python scripts/coleta/coletar_estban.py
python scripts/coleta/coletar_frota.py
python scripts/coleta/coletar_caged.py          # baixa ~1,4 GB de microdados para dados/cache_caged/
python scripts/coleta/coletar_pendentes.py
python scripts/coleta/coletar_infra_credito.py
python scripts/coleta/coletar_postos_bcb.py
python scripts/coleta/coletar_regiao_imediata.py
python scripts/coleta/coletar_macro.py          # visão macro → dados/dados_macro.xlsx + dados/macro_csv/
```

**2. Integração e IPCM:**

```bash
python scripts/processamento/cruzar_dados.py    # → dados/base_integrada.xlsx / .csv
python scripts/processamento/calcular_ipcm.py   # → dados/ipcm_resultado.xlsx / .csv, dados/ipcm_dashboard.json
python scripts/processamento/calibrar_pesos.py  # variante de calcular_ipcm com calibração → dados/calibracao_pesos.xlsx
python scripts/processamento/rateio_cotas.py    # → dados/ipcm_cotas_estimadas.xlsx
```

**3. Dados complementares e índices por produto:** veja [`scripts/complementares/README.md`](scripts/complementares/README.md). Depois:

```bash
python scripts/processamento/calcular_indices_3produtos.py   # → dados/indices_3produtos/
```

**4. Visualização:**

```bash
python -m http.server 8000      # na raiz do projeto
# abra http://localhost:8000/dashboard/
```

O dashboard lê `dados/ipcm_dashboard.json`. Por isso precisa de um servidor local: o navegador bloqueia `fetch()` em arquivos abertos via `file://`. As apresentações em `apresentacoes/` são autossuficientes e abrem direto no navegador.

## Pasta `dados/`

| Arquivo | Origem | Conteúdo |
|---|---|---|
| `dados_ibge_municipios.xlsx` | coletar_ibge | PIB, VAB, população, domicílios |
| `dados_estban_municipios.xlsx` | coletar_estban | Crédito, depósitos, agências (ESTBAN) |
| `dados_frota_municipios.xlsx` | coletar_frota | Frota por grupo de veículo |
| `dados_caged_municipios.xlsx` | coletar_caged | Emprego CLT (movimentação, estoque estimado) |
| `dados_pendentes_municipios.xlsx` | coletar_pendentes | Área, densidade, urbanização, massa salarial, idade da frota |
| `dados_infra_municipios.xlsx` / `dados_postos_municipios.xlsx` | coletar_infra_credito / coletar_postos_bcb | Agências, postos e cooperativas por município |
| `dados_regiao_imediata.xlsx` | coletar_regiao_imediata | Região geográfica imediata |
| `202609AGENCIAS.xlsx`, `202606POSTOS.xlsx` | download manual — BCB | Cadastros brutos usados pela coleta de infraestrutura |
| `dados_macro.xlsx`, `macro_csv/` | coletar_macro | Visão macro UF/nacional |
| `cotas_ativas_uf.xlsx` | BCB (consolidado) | Cotas ativas por UF — entrada do rateio |
| `base_integrada.xlsx` / `.csv` | cruzar_dados | Base municipal unificada |
| `ipcm_resultado.xlsx` / `.csv`, `ipcm_dashboard.json` | calcular_ipcm | Scores IPCM por segmento |
| `calibracao_pesos.xlsx` | calibrar_pesos | Calibração dos pesos |
| `ipcm_cotas_estimadas.xlsx` | rateio_cotas | Cotas estimadas por município |
| `complementares/` | scripts/complementares | Censo 2022, Censo Agro 2017, cotistas BCB, base com complementares |
| `indices_3produtos/` | calcular_indices_3produtos | Índices Leves / Pesados-Agro / Imóveis |

**Fora do Git** (veja `.gitignore`): `dados/cache_caged/`, com os microdados CAGED/RAIS (~1,4 GB, recriados por `coletar_caged.py`), e a malha municipal do IBGE (`BR_Municipios_2025.*`, ~320 MB). A malha pode ser baixada em [IBGE — Malhas territoriais](https://www.ibge.gov.br/geociencias/organizacao-do-territorio/malhas-territoriais.html).

## Apresentações e documentos

| Arquivo | Descrição |
|---|---|
| `apresentacoes/apresentacao_motor_inteligencia.html` | Apresentação do motor de inteligência (versão final, v6) |
| `apresentacoes/ipm.html` | Painel do Índice de Potencial de Mercado |
| `apresentacoes/visao_de_mercado.html` | Visão de mercado (macro) |
| `docs/apresentacao_motor_inteligencia.pdf` | Apresentação final em PDF |
| `docs/analise_descritiva.pdf` | Análise descritiva |
| `docs/imagens/` | Capturas de tela do dashboard |
| `docs/ipm_metodologia_e_insights.pdf` / `.docx` | Metodologia e insights do IPM |
| `docs/visao_de_mercado_metodologia.pdf` / `.docx` | Metodologia, variáveis e insights da visão de mercado |
| `docs/contexto_projeto.md` | Registro de decisões, pendências e limitações do projeto (documento de trabalho) |
| `docs/fontes_de_dados.md` | Variáveis coletadas por fonte |
