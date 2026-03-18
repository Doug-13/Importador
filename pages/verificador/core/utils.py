import unicodedata
import pandas as pd

def normalizar(valor):
    if pd.isna(valor):
        return ""
    valor = str(valor).strip().casefold()
    valor = unicodedata.normalize("NFKD", valor)
    valor = "".join([c for c in valor if not unicodedata.combining(c)])
    return " ".join(valor.split())
