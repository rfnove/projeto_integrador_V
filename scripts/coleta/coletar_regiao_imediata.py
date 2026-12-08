#%%
"""
Baixa, da API de localidades do IBGE, a Região Geográfica Imediata de cada município.
A região imediata é a área de influência do dia a dia (compras, serviços, banco): serve para medir a
infraestrutura bancária da REGIÃO, e não só a do município (cidades-dormitório usam as agências do vizinho).

Saída: dados_regiao_imediata.xlsx (Código IBGE (7 dígitos), Região imediata (código), Região imediata (nome))
Requisitos: pip install requests pandas openpyxl
"""
import pandas as pd
import requests

# --- Pasta de dados: todos os arquivos de entrada/saída ficam em dados ---
import os as _os
from pathlib import Path as _Path
try:
    _RAIZ_PROJETO = _Path(__file__).resolve().parents[2]
except NameError:  # Jupyter / janela interativa: procura a pasta que contém "dados" e "scripts"
    _RAIZ_PROJETO = next(p for p in [_Path.cwd(), *_Path.cwd().parents] if (p / "dados").is_dir() and (p / "scripts").is_dir())
_os.chdir(_RAIZ_PROJETO / "dados")
#%%

URL = "https://servicodados.ibge.gov.br/api/v1/localidades/municipios"


def main(saida="dados_regiao_imediata.xlsx"):
    r = requests.get(URL, headers={"User-Agent": "Mozilla/5.0 (coleta-regiao)"}, timeout=120)
    r.raise_for_status()
    linhas = []
    for m in r.json():
        ri = m.get("regiao-imediata") or {}
        linhas.append({"Código IBGE (7 dígitos)": int(m["id"]),
                       "Região imediata (código)": ri.get("id"),
                       "Região imediata (nome)": ri.get("nome")})
    df = pd.DataFrame(linhas)
    sem = int(df["Região imediata (código)"].isna().sum())
    print(f"{len(df)} municípios | {df['Região imediata (código)'].nunique()} regiões imediatas | sem região: {sem}")
    df.to_excel(saida, index=False)
    print(f"Salvo: {saida}")


if __name__ == "__main__":
    main()
#%%