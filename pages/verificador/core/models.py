from dataclasses import dataclass
from typing import Literal, Optional
import pandas as pd

IssueType = Literal["Erro", "Aviso"]

@dataclass
class ValidationIssue:
    tipo: IssueType
    linha: Optional[int]
    coluna: str
    valor: str
    mensagem: str

@dataclass
class ValidationResult:
    df_dados: pd.DataFrame
    erros: list[ValidationIssue]
    avisos: list[ValidationIssue]
