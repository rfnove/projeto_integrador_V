#%%

# --- Pasta de dados: todos os arquivos de entrada/saída ficam em dados ---
import os as _os
from pathlib import Path as _Path
try:
    _RAIZ_PROJETO = _Path(__file__).resolve().parents[2]
except NameError:  # Jupyter / janela interativa: procura a pasta que contém "dados" e "scripts"
    _RAIZ_PROJETO = next(p for p in [_Path.cwd(), *_Path.cwd().parents] if (p / "dados").is_dir() and (p / "scripts").is_dir())
_os.chdir(_RAIZ_PROJETO / "dados")
import sys as _sys
_sys.path.insert(0, str(_RAIZ_PROJETO / "scripts" / "coleta"))
import coletar_estban as ce
per, z = ce.acha_periodo("202606")
raw = ce.le_estban(z)
print(raw.shape, [c for c in raw.columns if c.startswith("VERBETE_16")])
col = next(c for c in raw.columns if c.startswith("VERBETE_160"))
raw[col] = ce.to_num(raw[col])
inst = next(c for c in raw.columns if c.startswith("NOME_INST"))
print((raw.groupby(inst)[col].sum().sort_values(ascending=False).head(10) / 1e9).round(0))   # R$ bilhões
print("linhas duplicadas por município+CNPJ:", raw.duplicated(["CODMUN", "CNPJ"]).sum())
# %%
