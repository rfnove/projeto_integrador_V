import pandas as pd
import numpy as np

# --- Pasta de dados: todos os arquivos de entrada/saída ficam em dados ---
import os as _os
from pathlib import Path as _Path
try:
    _RAIZ_PROJETO = _Path(__file__).resolve().parents[2]
except NameError:  # Jupyter / janela interativa: procura a pasta que contém "dados" e "scripts"
    _RAIZ_PROJETO = next(p for p in [_Path.cwd(), *_Path.cwd().parents] if (p / "dados").is_dir() and (p / "scripts").is_dir())
_os.chdir(_RAIZ_PROJETO / "dados")

# 1. Carregar os dados das agências
# O ficheiro começa com o cabeçalho do BACEN, logo saltamos as primeiras 9 linhas (header=9)
caminho_ficheiro = '202609AGENCIAS.xlsx'
df_agencias = pd.read_excel(caminho_ficheiro, header=9)

# Limpar espaços invisíveis nos nomes das colunas para evitar falhas de chamada
df_agencias.columns = df_agencias.columns.str.strip()

# 2. Agrupar e contar as agências por Município IBGE
# Usamos o 'size()' para obter o número total de agências por cidade
df_contagem = df_agencias.groupby('MUNICIPIO IBGE').size().reset_index(name='QTD_AGENCIAS')

# Converter o código IBGE para inteiro (remove casas decimais)
df_contagem['MUNICIPIO IBGE'] = df_contagem['MUNICIPIO IBGE'].astype(int)

# 3. Unir com o Tamanho do Mercado (A tua base de população)
# NOTA: O código abaixo usa dados de exemplo (São Paulo vs Paraty) para veres a correção a funcionar.
# Na tua máquina, deves substituir o 'df_populacao' pelo teu DataFrame real do IBGE SIDRA.
dados_exemplo = {
    'MUNICIPIO IBGE': [3550308, 3303807], # Códigos de SP e Paraty
    'POPULACAO': [11451245, 43680]        # Habitantes aproximados
}
df_populacao = pd.DataFrame(dados_exemplo)

# Fazemos o merge (união) à esquerda para manter todos os municípios da tua base populacional
df_ipcm = pd.merge(df_populacao, df_contagem, on='MUNICIPIO IBGE', how='left')

# Se um município não tiver agências, preenchemos o valor nulo (NaN) com 0
df_ipcm['QTD_AGENCIAS'] = df_ipcm['QTD_AGENCIAS'].fillna(0)

# 4. Calcular o Novo Peso (Fator de Mercado)
# Multiplicar a oferta (Agências) pela procura potencial (População)
# Isto resolve o teu problema: cidades gigantes terão um fator de mercado exponencialmente maior
df_ipcm['FATOR_MERCADO'] = df_ipcm['QTD_AGENCIAS'] * df_ipcm['POPULACAO']

# Calcular o Rateio (Percentagem de cotas a receber)
total_mercado_nacional = df_ipcm['FATOR_MERCADO'].sum()
df_ipcm['PERCENTUAL_RATEIO'] = (df_ipcm['FATOR_MERCADO'] / total_mercado_nacional)

# Exemplo de distribuição de cotas (Vamos assumir que o estado/país tem 10.000 cotas ativas)
COTAS_TOTAIS = 10000
df_ipcm['COTAS_ESTIMADAS'] = df_ipcm['PERCENTUAL_RATEIO'] * COTAS_TOTAIS

print(df_ipcm[['MUNICIPIO IBGE', 'QTD_AGENCIAS', 'POPULACAO', 'COTAS_ESTIMADAS']])