# Coleta de dados complementares — Índice de Potencial de Mercado (IPCM)

Scripts para fechar as lacunas apontadas na metodologia do IPCM (documento
"Índice de Potencial de Mercado para Consórcio — Metodologia"): renda
domiciliar, população por idade e sexo, estrutura fundiária/agrícola, e
dados de calibração do próprio Banco Central sobre o perfil de renda do
consorciado.

## Atualização: por que não usamos PNAD Contínua nem só o Atlas Brasil

Foi perguntado se dava para coletar a renda pelo PNAD. Resposta curta: **não
dá, para a maioria dos municípios** — a PNAD Contínua é uma pesquisa por
amostra de domicílios, com nível de desagregação geográfica limitado a
Brasil, Grandes Regiões, Unidades da Federação e, com restrições
estatísticas, aos municípios das capitais e suas regiões metropolitanas (IBGE,
Nota Técnica 01/2022 — "Estimativas para estratos de Municípios na PNAD
Contínua"). Para a grande maioria dos ~5.570 municípios ela não produz uma
estimativa confiável.

A boa notícia: o próprio IBGE divulgou em 09/10/2025 o módulo **Censo
Demográfico 2022: Trabalho e Rendimento**, com o **rendimento domiciliar per
capita para todos os municípios** (não só capitais), baseado no Censo (muito
mais atual que o Atlas Brasil, cuja base municipal mais completa é de 2010) —
via API do SIDRA, tabela 10268, sem nenhum download manual. Por isso criamos
o script `04_censo2022_rendimento_domiciliar.py`, que resolve a lacuna de
renda do mesmo jeito automatizado que os scripts 01 e 02. O loader do Atlas
Brasil (`04b`) virou **opcional**, só para quem também quiser o Índice de
Gini e o IDHM, que o Censo 2022 não publica no mesmo formato.

## Ordem de execução

```bash
# a partir da pasta ./scripts/complementares
pip install -r ../../requirements.txt

python 01_censo2022_idade_sexo.py              # Censo 2022: população por idade/sexo
python 02_censo_agropecuario_2017.py           # Censo Agropecuário 2017: estabelecimentos/área
python 03_bcb_cotistas_consorcio.py            # BCB: perfil de renda do consorciado (nacional, calibração)
python 04_censo2022_rendimento_domiciliar.py   # Censo 2022: rendimento domiciliar per capita (RECOMENDADO)

# Opcional, só se quiser também Gini/IDHM (precisa de 1 download manual antes,
# instruções no topo do próprio arquivo):
python 04b_atlas_brasil_loader_OPCIONAL.py

# Por fim, junta tudo na base_integrada.xlsx (padrão: ../../dados/base_integrada.xlsx):
python 05_merge_na_base_integrada.py
```

Cada script grava sua saída em `dados/complementares/*.csv` (ou `.xlsx` no caso do merge
final). Todos usam a coluna `codigo_ibge_7` / `Código IBGE (7 dígitos)` como
chave, igual à `dados/base_integrada.xlsx`.

## O que cada um resolve

| Script | Fonte | Fecha a lacuna de... |
| --- | --- | --- |
| 01 | IBGE SIDRA, tabela 9514 (Censo 2022) | Idade e sexo da população, por município |
| 02 | IBGE SIDRA, tabela 8917 (Censo Agropecuário 2017) | Número de estabelecimentos e área agrícola, por município — melhora o índice de Pesados/Agro |
| 03 | Banco Central (SGS, dados abertos) | Perfil de renda do consorciado por faixa de renda (nacional) — usar para calibrar os pesos, não como coluna municipal |
| 04 | IBGE SIDRA, tabela 10268 (Censo 2022, Trabalho e Rendimento, out/2025) | Renda domiciliar per capita, por município — substitui PNAD Contínua (que não cobre todos os municípios) e o Atlas Brasil (2010) |
| 04b (opcional) | Atlas do Desenvolvimento Humano (PNUD/Ipea/FJP) | Índice de Gini e IDHM, por município (exige download manual) |
| 05 | — | Junta 01+02+04 (e 04b, se usado) na base_integrada.xlsx existente |

## Se algo der erro

- **01, 02 e 04** dependem da API pública do IBGE (servicodados.ibge.gov.br)
  estar no ar; se o nome de uma classificação ou variável mudar, o próprio
  script avisa e aponta onde ajustar (ele lê os metadados antes de pedir os
  dados, em vez de chumbar códigos).
- **03** tem só os códigos confirmados de "Cotistas por faixa de renda"
  (geral); os códigos específicos por segmento (imóveis, automóveis, pesados)
  precisam ser conferidos com a função `buscar_codigo_por_nome()` incluída no
  próprio script antes de automatizar.
- **04b** (opcional) não tem contorno automático: o Atlas Brasil não oferece
  API pública de bulk download, só a ferramenta de consulta manual em
  atlasbrasil.org.br/consulta/planilha.
