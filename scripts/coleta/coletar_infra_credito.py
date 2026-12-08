#%%
import os

import pandas as pd

# --- Pasta de dados: todos os arquivos de entrada/saída ficam em dados ---
import os as _os
from pathlib import Path as _Path
try:
    _RAIZ_PROJETO = _Path(__file__).resolve().parents[2]
except NameError:  # Jupyter / janela interativa: procura a pasta que contém "dados" e "scripts"
    _RAIZ_PROJETO = next(p for p in [_Path.cwd(), *_Path.cwd().parents] if (p / "dados").is_dir() and (p / "scripts").is_dir())
_os.chdir(_RAIZ_PROJETO / "dados")

PESO_POSTO = 1.0   # 1 posto = PESO_POSTO agências (use 0.5 para postos valerem metade)
PESO_COOP_AGENCIA = 1.0

def processar_infra_bcb():
    arq_agencias = "202609AGENCIAS.xlsx"
    arq_postos = "202606POSTOS.xlsx"
    caminho_saida = "dados_infra_municipios.xlsx"
    
    dfs = []
    
    # 1. Ler Agências
    if os.path.exists(arq_agencias):
        print(f"Lendo {arq_agencias}...")
        df_ag = pd.read_excel(arq_agencias, skiprows=9)
        df_ag.columns = df_ag.columns.str.strip()
        df_ag = df_ag.dropna(subset=['MUNICIPIO IBGE'])
        df_ag['Código IBGE (7 dígitos)'] = df_ag['MUNICIPIO IBGE'].astype(int)
        df_ag['Tipo_Infra'] = 'Agência'
        df_ag['É_Cooperativa'] = df_ag['SEGMENTO'].str.contains("Cooperativa", na=False, case=False).astype(int)
        dfs.append(df_ag[['Código IBGE (7 dígitos)', 'Tipo_Infra', 'É_Cooperativa']])
    else:
        print(f"Aviso: {arq_agencias} não encontrado.")

    # 2. Ler Postos (Cooperativas e outros)
    if os.path.exists(arq_postos):
        print(f"Lendo {arq_postos}...")
        df_po = pd.read_excel(arq_postos, skiprows=9)
        df_po.columns = df_po.columns.str.strip()
        df_po = df_po.dropna(subset=['MUNICIPIO IBGE'])
        df_po['Código IBGE (7 dígitos)'] = df_po['MUNICIPIO IBGE'].astype(int)
        df_po['Tipo_Infra'] = 'Posto'
        df_po['É_Cooperativa'] = df_po['SEGMENTO'].str.contains("Cooperativa", na=False, case=False).astype(int)
        dfs.append(df_po[['Código IBGE (7 dígitos)', 'Tipo_Infra', 'É_Cooperativa']])
    else:
        print(f"Aviso: {arq_postos} não encontrado.")

    # 3. Concatenar e Agrupar
    if not dfs:
        print("Nenhum ficheiro do BCB encontrado. Abortando.")
        return
        
    df_infra = pd.concat(dfs, ignore_index=True)
    df_infra['Total_Infra'] = 1
    df_infra['Peso'] = df_infra['Tipo_Infra'].map({'Agência': 1.0, 'Posto': PESO_POSTO})
    df_infra['Is_Agencia'] = (df_infra['Tipo_Infra'] == 'Agência').astype(int)
    df_infra['Is_Posto'] = (df_infra['Tipo_Infra'] == 'Posto').astype(int)
    
    print("Agrupando dados por município...")
    agrupado = df_infra.groupby('Código IBGE (7 dígitos)').agg(
        Total_Infraestrutura=('Peso', 'sum'),
        Agencias_BCB=('Is_Agencia', 'sum'),
        Postos_BCB=('Is_Posto', 'sum'),
        Cooperativas_Total=('É_Cooperativa', 'sum')
    ).reset_index()
    
    agrupado['Bancos_Tradicionais'] = (agrupado['Agencias_BCB'] + agrupado['Postos_BCB']) - agrupado['Cooperativas_Total']
    
    # 4. Exportar
    agrupado.to_excel(caminho_saida, index=False)
    
    print("\n--- Diagnóstico Consolidado ---")
    print(f"Total de municípios com infraestrutura (Agências + Postos): {len(agrupado)}")
    print(f"Destes, possuem presença de Cooperativas: {(agrupado['Cooperativas_Total'] > 0).sum()}")
    print(f"Com agência: {(agrupado['Agencias_BCB'] > 0).sum()} | com posto: {(agrupado['Postos_BCB'] > 0).sum()} | só posto/cooperativa (sem agência): {((agrupado['Agencias_BCB'] == 0) & (agrupado['Postos_BCB'] > 0)).sum()}")
    print(f"Total: {int(agrupado['Agencias_BCB'].sum())} agências e {int(agrupado['Postos_BCB'].sum())} postos")
    print(f"Arquivo salvo em: {caminho_saida}")

if __name__ == "__main__":
    processar_infra_bcb()
# %%