from __future__ import annotations

from datetime import datetime
import pandas as pd

from pages.verificador.core.utils import normalizar
from pages.verificador.core.models import ValidationIssue, ValidationResult
from pages.verificador.db.connection import get_conn


def _parse_excel_df(path: str, sheet_name=None, header_row: int = 2) -> pd.DataFrame:
    return pd.read_excel(
        path,
        sheet_name=sheet_name if sheet_name else 0,
        header=max(0, header_row - 1),
    )


def _slice_data_rows(df: pd.DataFrame, start_row: int, header_row: int) -> pd.DataFrame:
    excel_first_data_row = header_row + 1
    slice_start = max(0, start_row - excel_first_data_row)
    return df.iloc[slice_start:].reset_index(drop=True)


def _get_lista(conn, tabela: str) -> list[str]:
    df = pd.read_sql(f'SELECT nome FROM "{tabela}"', conn)
    return df["nome"].dropna().map(normalizar).tolist()


def _parse_sigla_valor(raw: str) -> tuple[str, str] | None:
    """
    ✅ Formato esperado: SIGLA - VALOR (com espaço antes e depois do hífen)

    Exemplos válidos:
      "BLT - Balança Toledo"
      "ANE - Anemômetro"

    Exemplos inválidos:
      "BLT-Balança Toledo"
      "BLT -Balança Toledo"
      "BLT- Balança Toledo"
      "BLT  -  Balança Toledo"  (por ser diferente de ' - ' exatamente)
    """
    if raw is None:
        return None

    s = str(raw).strip()
    if not s:
        return None

    sep = " - "
    if sep not in s:
        return None

    # evita ambiguidade caso exista mais de um " - "
    if s.count(sep) != 1:
        return None

    sigla, valor = s.split(sep, 1)
    sigla_norm = normalizar(sigla)
    valor_norm = normalizar(valor)

    if not sigla_norm or not valor_norm:
        return None

    return sigla_norm, valor_norm


def validate_planilha(
    caminho_planilha: str,
    db_config: dict,
    projeto_id: int,
    *,
    start_row: int = 2,
    header_row: int = 2,
    sheet_name=None,
) -> ValidationResult:
    import os
    import mimetypes

    erros: list[ValidationIssue] = []
    avisos: list[ValidationIssue] = []

    df_raw = _parse_excel_df(caminho_planilha, sheet_name=sheet_name, header_row=header_row)
    df_dados = _slice_data_rows(df_raw, start_row=start_row, header_row=header_row)

    colunas_planilha = list(df_raw.columns)
    colunas_planilha_norm = [normalizar(c) for c in colunas_planilha]

    # ============================================================
    # ✅ BUILT-INS: colunas técnicas que NÃO precisam estar em Metadados
    # ============================================================
    BUILTIN_NORM = {
        normalizar("path_name"),
        normalizar("pathname"),
        normalizar("path name"),
        normalizar("arquivo"),
        normalizar("revisao"),
        normalizar("revisão"),
        normalizar("importacao"),
        normalizar("importacao_datahora"),
        normalizar("importação"),
        normalizar("importação_datahora"),
    }

    def _ext_from_path(p: str) -> str:
        ext = os.path.splitext((p or "").strip())[1].strip().lower()
        if ext and not ext.startswith("."):
            ext = "." + ext
        return ext

    def _is_document_path(p: str) -> bool:
        mime, _ = mimetypes.guess_type(p)
        if not mime:
            return True
        mime = mime.lower()
        if mime.startswith(("image/", "audio/", "video/")):
            return False
        return True

    # ============================================================
    # ✅ NOVO: validação do path_name / pathname
    # ============================================================
    path_col = None
    for original_col, col_norm in zip(colunas_planilha, colunas_planilha_norm):
        if col_norm in {normalizar("path_name"), normalizar("pathname"), normalizar("path name")}:
            path_col = original_col
            break

    if path_col is not None and (df_dados is not None) and (not df_dados.empty):
        for idx, raw in enumerate(df_dados[path_col]):
            if pd.isna(raw):
                continue

            excel_line = start_row + idx
            path_local = str(raw).strip().strip('"')

            if not path_local:
                continue

            ext = _ext_from_path(path_local)
            if not ext:
                erros.append(
                    ValidationIssue(
                        tipo="Erro",
                        linha=excel_line,
                        coluna=str(path_col),
                        valor=str(raw),
                        mensagem="O arquivo informado não possui extensão (ex.: .pdf, .docx).",
                    )
                )
                continue

            if (not os.path.exists(path_local)) or (not os.path.isfile(path_local)):
                erros.append(
                    ValidationIssue(
                        tipo="Erro",
                        linha=excel_line,
                        coluna=str(path_col),
                        valor=str(raw),
                        mensagem=f"Arquivo não encontrado no caminho informado: {path_local}",
                    )
                )
                continue

            if not _is_document_path(path_local):
                erros.append(
                    ValidationIssue(
                        tipo="Erro",
                        linha=excel_line,
                        coluna=str(path_col),
                        valor=str(raw),
                        mensagem="O caminho informado não parece ser um documento (imagem/áudio/vídeo não permitido).",
                    )
                )
                continue

    # ============================================================
    # ✅ NOVO helper: lista SIGLA-VALOR (ex.: Areas) vindo de tabela
    # - tenta descobrir qual coluna de "valor" existe (nome/valor/descricao)
    # ============================================================
    def _get_lista_sigla(conn, tabela: str) -> set[str]:
        """
        Retorna set com chaves normalizadas no formato: 'sigla-valor'
        Ex.: {'civ-civil', 'ele-eletrica', ...}
        """
        # tentativas comuns de coluna de "valor"
        candidates = [
            ("sigla", "nome"),
            ("sigla", "valor"),
            ("sigla", "descricao"),
            ("sigla", "descrição"),
        ]

        last_err = None
        for col_sigla, col_valor in candidates:
            try:
                df = pd.read_sql(
                    f'SELECT "{col_sigla}" as sigla, "{col_valor}" as valor FROM "{tabela}"',
                    conn,
                )
                pares: list[str] = []
                for _, r in df.iterrows():
                    s = normalizar(r.get("sigla"))
                    v = normalizar(r.get("valor"))
                    if s and v:
                        pares.append(f"{s}-{v}")
                return set(pares)
            except Exception as e:
                last_err = e
                continue

        # se nenhuma combinação funcionou, sobe um aviso "tratável" por quem chamou
        raise RuntimeError(
            f"Não foi possível ler sigla/valor de '{tabela}'. "
            f"Tente garantir colunas (sigla + nome/valor/descricao). Erro: {last_err}"
        )

    # ============================================================
    # A partir daqui: validação de metadados no banco
    # ============================================================
    with get_conn(db_config) as conn:
        query = f"""
            SELECT nomeinterno, tipo, id_metadado, tipolista, id_projeto
            FROM "Metadados"
            WHERE id_projeto = {int(projeto_id)}
        """
        df_meta = pd.read_sql(query, conn)
        df_meta["nome_normalizado"] = df_meta["nomeinterno"].map(normalizar)

        for original_col, col_norm in zip(colunas_planilha, colunas_planilha_norm):

            if col_norm in BUILTIN_NORM:
                continue

            meta_row = df_meta[df_meta["nome_normalizado"] == col_norm]

            if meta_row.empty:
                avisos.append(
                    ValidationIssue(
                        tipo="Aviso",
                        linha=None,
                        coluna=str(original_col),
                        valor="",
                        mensagem="Coluna não mapeada nos metadados (nomeinterno)",
                    )
                )
                continue

            tipo = normalizar(meta_row.iloc[0]["tipo"])
            tipolista = normalizar(meta_row.iloc[0]["tipolista"])
            id_metadado = int(meta_row.iloc[0]["id_metadado"])

            # ============================================================
            # DATA
            # ============================================================
            if tipo == "data":
                for idx, valor in enumerate(df_dados[original_col]):
                    if pd.isna(valor):
                        continue

                    ok = False
                    if isinstance(valor, (pd.Timestamp, datetime)):
                        ok = True
                    elif isinstance(valor, str):
                        try:
                            datetime.strptime(valor.strip(), "%d/%m/%Y")
                            ok = True
                        except Exception:
                            ok = False

                    if not ok:
                        excel_line = start_row + idx
                        erros.append(
                            ValidationIssue(
                                tipo="Erro",
                                linha=excel_line,
                                coluna=str(original_col),
                                valor=str(valor),
                                mensagem="Formato de data inválido (esperado dd/mm/aaaa)",
                            )
                        )
                continue

            # ============================================================
            # ✅ LISTAS / MULTI / LISTA_SIGLA
            # - tipolista 'areas' e 'unidades' => tratados como lista_sigla
            # ============================================================
            tipo_efetivo = tipo
            if tipo == "lista" and tipolista in ("areas", "unidades"):
                tipo_efetivo = "lista_sigla"

            if tipo_efetivo in ("lista", "multi-valor", "lista_sigla"):
                fonte_dados: list[str] = []
                fonte_sigla_valor: set[str] | None = None

                # ----------------------------
                # valores_fixos
                # ----------------------------
                if tipolista == "valores_fixos":
                    if tipo_efetivo == "lista_sigla":
                        q = f"""
                            SELECT sigla, valor
                            FROM "ListasMetadados"
                            WHERE id_metadado = {id_metadado}
                              AND (desabilitado IS NULL OR desabilitado = false)
                        """
                        df_lista = pd.read_sql(q, conn)

                        pares: list[str] = []
                        for _, r in df_lista.iterrows():
                            s = normalizar(r.get("sigla"))
                            v = normalizar(r.get("valor"))
                            if s and v:
                                pares.append(f"{s}-{v}")
                        fonte_sigla_valor = set(pares)
                    else:
                        q = f"""
                            SELECT valor
                            FROM "ListasMetadados"
                            WHERE id_metadado = {id_metadado}
                              AND (desabilitado IS NULL OR desabilitado = false)
                        """
                        fonte_dados = (
                            pd.read_sql(q, conn)["valor"]
                            .dropna()
                            .map(normalizar)
                            .tolist()
                        )

                # ----------------------------
                # tabelas do sistema (usuarios/grupos/areas/funcoes/unidades)
                # ----------------------------
                elif tipolista in ("usuarios", "grupos", "areas", "funcoes", "unidades"):
                    mapa = {
                        "usuarios": "Usuarios",
                        "grupos": "Grupos",
                        "areas": "BPMAreas",
                        "funcoes": "BPMFuncoes",
                        "unidades": "BPMUnidades",
                    }

                    if tipo_efetivo == "lista_sigla":
                        # ✅ lista_sigla habilitado para 'areas' e 'unidades'
                        if tipolista not in ("areas", "unidades"):
                            avisos.append(
                                ValidationIssue(
                                    tipo="Aviso",
                                    linha=None,
                                    coluna=str(original_col),
                                    valor="",
                                    mensagem="lista_sigla só está habilitado para tipolista='areas', 'unidades' ou 'valores_fixos'",
                                )
                            )
                            continue
                        try:
                            fonte_sigla_valor = _get_lista_sigla(conn, mapa[tipolista])
                        except Exception as e:
                            avisos.append(
                                ValidationIssue(
                                    tipo="Aviso",
                                    linha=None,
                                    coluna=str(original_col),
                                    valor="",
                                    mensagem=f"Falha ao carregar lista_sigla de {tipolista} ({mapa[tipolista]}): {e}",
                                )
                            )
                            continue
                    else:
                        fonte_dados = _get_lista(conn, mapa[tipolista])

                else:
                    avisos.append(
                        ValidationIssue(
                            tipo="Aviso",
                            linha=None,
                            coluna=str(original_col),
                            valor="",
                            mensagem=f"Tipolista '{tipolista}' não tratado",
                        )
                    )
                    continue

                # ----------------------------
                # validação linha a linha
                # ----------------------------
                for idx, valor in enumerate(df_dados[original_col]):
                    if pd.isna(valor):
                        continue

                    excel_line = start_row + idx

                    if tipo_efetivo == "multi-valor":
                        itens = [v.strip() for v in str(valor).split(",") if v.strip()]
                    else:
                        itens = [str(valor).strip()]

                    for item in itens:
                        if tipo_efetivo == "lista_sigla":
                            parsed = _parse_sigla_valor(item)
                            if not parsed:
                                erros.append(
                                    ValidationIssue(
                                        tipo="Erro",
                                        linha=excel_line,
                                        coluna=str(original_col),
                                        valor=str(item),
                                        mensagem="Formato inválido (esperado SIGLA - VALOR)",
                                    )
                                )
                                continue

                            sigla_norm, valor_norm = parsed
                            chave = f"{sigla_norm}-{valor_norm}"

                            if not fonte_sigla_valor or chave not in fonte_sigla_valor:
                                erros.append(
                                    ValidationIssue(
                                        tipo="Erro",
                                        linha=excel_line,
                                        coluna=str(original_col),
                                        valor=str(item),
                                        mensagem=f"SIGLA - VALOR não encontrado na lista ({tipolista})",
                                    )
                                )
                            continue

                        v_norm = normalizar(item)
                        if v_norm not in fonte_dados:
                            erros.append(
                                ValidationIssue(
                                    tipo="Erro",
                                    linha=excel_line,
                                    coluna=str(original_col),
                                    valor=str(item),
                                    mensagem=f"Valor não encontrado em {tipolista}",
                                )
                            )

    return ValidationResult(df_dados=df_dados, erros=erros, avisos=avisos)