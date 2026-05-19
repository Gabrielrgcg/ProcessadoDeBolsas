from __future__ import annotations

import re
import shutil
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Iterable

import pandas as pd


COL_TIMESTAMP = "Carimbo de data/hora"
COL_EMAIL = "Endereço de e-mail"
COL_CPF = "Número do seu CPF (Digitar somente números, sem hifen)"
COL_NOME = "NOME COMPLETO sem abreviações"
COL_CELULAR = "CELULAR"
COL_PROJETO = "COORDENADOR e TÍTULO  DO PROJETO"
COL_TIPO_BOLSA = "TIPO DE BOLSA"
COL_MATRICULA = "MATRÍCULA"
COL_MOTIVO = "motivo da desclassificação"
COL_CLASSIFICACAO = "classificação"

SHEET_DISCENTE = "Discente"
SHEET_UNIVERSIDADE = "Universidade Aberta"
SHEET_ENTREVISTAS = "Entrevistas"

ALIASES_COLUNAS = {
    COL_PROJETO: (
        "coordenador e titulo do projeto",
        "coordenador e título do projeto",
        "coordenador titulo projeto",
        "coordenador projeto",
        "projeto",
        "projeto escolhido",
        "projeto pretendido",
        "titulo do projeto",
        "título do projeto",
    ),
    COL_TIPO_BOLSA: (
        "tipo de bolsa",
        "tipo bolsa",
        "bolsa",
        "categoria da bolsa",
        "modalidade da bolsa",
    ),
    COL_MOTIVO: (
        "motivo da desclassificacao",
        "motivo da desclassificação",
        "motivo desclassificacao",
        "motivo desclassificação",
        "motivo",
        "desclassificacao",
        "desclassificação",
    ),
    COL_CLASSIFICACAO: (
        "classificacao",
        "classificação",
        "classificacao final",
        "classificação final",
        "colocacao",
        "colocação",
        "ranking",
        "ranking final",
    ),
}


def limpar_nome_arquivo(nome: object, limite: int = 150) -> str:
    texto = re.sub(r"[^a-zA-Z0-9áéíóúàâêôãõçÁÉÍÓÚÀÂÊÔÃÕÇ\s\-_]", "", str(nome))
    texto = re.sub(r"\s+", " ", texto).strip(" -_")
    return (texto[:limite].rstrip(" -_") or "Coordenador")


def limpar_nome_aba(nome: object) -> str:
    texto = re.sub(r"[\[\]:\"'/\\?*]", " ", str(nome))
    texto = re.sub(r"\s+", " ", texto).strip()
    return (texto[:31].rstrip() or "Dados")


def normalizar_texto(texto: object) -> str:
    valor = unicodedata.normalize("NFKD", str(texto))
    valor = "".join(char for char in valor if not unicodedata.combining(char))
    valor = valor.lower()
    valor = re.sub(r"[^a-z0-9]+", " ", valor)
    return re.sub(r"\s+", " ", valor).strip()


def encontrar_coluna(df: pd.DataFrame, coluna_canonica: str) -> str | None:
    if coluna_canonica in df.columns:
        return coluna_canonica

    aliases = {normalizar_texto(coluna_canonica)}
    aliases.update(normalizar_texto(alias) for alias in ALIASES_COLUNAS.get(coluna_canonica, ()))
    colunas_normalizadas = {col: normalizar_texto(col) for col in df.columns}

    for col, normalizada in colunas_normalizadas.items():
        if normalizada in aliases:
            return col

    for col, normalizada in colunas_normalizadas.items():
        for alias in aliases:
            palavras = alias.split()
            if len(palavras) > 1 and all(palavra in normalizada for palavra in palavras):
                return col
    return None


def normalizar_colunas_importantes(df: pd.DataFrame) -> pd.DataFrame:
    normalizado = df.copy()
    renomear = {}
    for canonica in (COL_PROJETO, COL_TIPO_BOLSA, COL_MOTIVO, COL_CLASSIFICACAO):
        encontrada = encontrar_coluna(normalizado, canonica)
        if encontrada and encontrada != canonica and canonica not in normalizado.columns:
            renomear[encontrada] = canonica
    if renomear:
        normalizado = normalizado.rename(columns=renomear)
    return normalizado


def encontrar_coluna_nome(df: pd.DataFrame) -> str | None:
    for col in df.columns:
        if normalizar_texto(col).startswith("nome"):
            return col
    return encontrar_coluna(df, COL_NOME)


def mover_colunas_apos_nome(df: pd.DataFrame, colunas_para_mover: Iterable[str]) -> pd.DataFrame:
    colunas_existentes = list(df.columns)
    mover = [col for col in colunas_para_mover if col in colunas_existentes]
    if not mover:
        return df

    restantes = [col for col in colunas_existentes if col not in mover]
    coluna_nome = encontrar_coluna_nome(df)
    if coluna_nome not in restantes:
        return df[restantes + mover]

    indice_nome = restantes.index(coluna_nome)
    nova_ordem = restantes[: indice_nome + 1] + mover + restantes[indice_nome + 1 :]
    return df[nova_ordem]


def validar_colunas_pre_classificacao(df: pd.DataFrame) -> None:
    df = normalizar_colunas_importantes(df)
    faltantes = [col for col in (COL_PROJETO, COL_TIPO_BOLSA) if col not in df.columns]
    if faltantes:
        raise ValueError("Coluna(s) obrigatória(s) não encontrada(s): " + ", ".join(faltantes))


def _pastas_backup_candidatas(origem: Path, pasta_backup: str | Path | None) -> list[Path]:
    candidatas: list[Path] = []
    if pasta_backup:
        destino = Path(pasta_backup)
        if not destino.is_absolute():
            destino = Path.cwd() / destino
        candidatas.append(destino)
    candidatas.append(origem.parent / "backups")
    candidatas.append(Path.home() / "Documents" / "UENF_Backups")

    unicas: list[Path] = []
    for pasta in candidatas:
        if pasta not in unicas:
            unicas.append(pasta)
    return unicas


def criar_backup_e_copia(arquivo: str | Path, pasta_backup: str | Path | None = "backups") -> tuple[Path, Path]:
    origem = Path(arquivo)
    if not origem.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {origem}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    erros: list[str] = []

    for destino_backup in _pastas_backup_candidatas(origem, pasta_backup):
        try:
            destino_backup.mkdir(parents=True, exist_ok=True)
            backup = destino_backup / f"{origem.stem}_BACKUP_{timestamp}{origem.suffix}"
            copia = destino_backup / f"{origem.stem}_COPIA_TRABALHO_{timestamp}{origem.suffix}"
            shutil.copy2(origem, backup)
            shutil.copy2(origem, copia)
            return backup, copia
        except PermissionError as exc:
            erros.append(f"{destino_backup}: sem permissão ({exc})")
        except OSError as exc:
            erros.append(f"{destino_backup}: {exc}")

    detalhes = "\n".join(erros)
    raise PermissionError(
        "Não foi possível criar o backup/cópia de trabalho em nenhuma pasta disponível.\n"
        "Feche a planilha no Excel e tente novamente. Se continuar, mova o arquivo para uma pasta como Documentos ou Downloads.\n\n"
        f"Detalhes:\n{detalhes}"
    )


def carregar_planilha(arquivo: str | Path) -> pd.DataFrame:
    caminho = Path(arquivo)
    try:
        if caminho.suffix.lower() == ".csv":
            return normalizar_colunas_importantes(pd.read_csv(caminho, encoding="utf-8-sig"))
        return normalizar_colunas_importantes(pd.read_excel(caminho))
    except PermissionError as exc:
        raise PermissionError(
            f"Sem permissão para abrir '{caminho}'. Feche o arquivo no Excel e tente novamente."
        ) from exc


def classificar_tipo_bolsa(valor: object) -> str | None:
    texto = str(valor).strip().lower()
    if texto.startswith("discente"):
        return SHEET_DISCENTE
    if texto.startswith("universidade"):
        return SHEET_UNIVERSIDADE
    return None


def preparar_abas_pre_classificacao(df_projeto: pd.DataFrame) -> dict[str, pd.DataFrame]:
    df_projeto = normalizar_colunas_importantes(df_projeto)
    validar_colunas_pre_classificacao(df_projeto)

    tipos_normalizados = df_projeto[COL_TIPO_BOLSA].map(classificar_tipo_bolsa)
    discente = df_projeto[tipos_normalizados == SHEET_DISCENTE].copy()
    universidade = df_projeto[tipos_normalizados == SHEET_UNIVERSIDADE].copy()

    for col in (COL_MOTIVO, COL_CLASSIFICACAO):
        if col not in discente.columns:
            discente[col] = ""
    if COL_MOTIVO not in universidade.columns:
        universidade[COL_MOTIVO] = ""

    discente = mover_colunas_apos_nome(discente, (COL_MOTIVO, COL_CLASSIFICACAO))
    universidade = mover_colunas_apos_nome(universidade, (COL_MOTIVO,))

    return {
        SHEET_DISCENTE: discente,
        SHEET_UNIVERSIDADE: universidade,
    }


def exportar_pre_classificacao(df: pd.DataFrame, pasta_saida: str | Path) -> list[Path]:
    df = normalizar_colunas_importantes(df)
    validar_colunas_pre_classificacao(df)
    destino = Path(pasta_saida)
    destino.mkdir(parents=True, exist_ok=True)

    arquivos: list[Path] = []
    for projeto, df_projeto in df.groupby(COL_PROJETO, dropna=True):
        nome_base = limpar_nome_arquivo(projeto)
        caminho = destino / f"{nome_base}.xlsx"
        contador = 2
        while caminho.exists():
            caminho = destino / f"{nome_base}_{contador}.xlsx"
            contador += 1

        abas = preparar_abas_pre_classificacao(df_projeto)
        with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
            abas[SHEET_DISCENTE].to_excel(writer, sheet_name=SHEET_DISCENTE, index=False)
            abas[SHEET_UNIVERSIDADE].to_excel(writer, sheet_name=SHEET_UNIVERSIDADE, index=False)
        arquivos.append(caminho)

    return arquivos


def buscar_inscricoes(df: pd.DataFrame, termo: str) -> pd.DataFrame:
    termo_limpo = termo.strip()
    if not termo_limpo:
        return df.iloc[0:0].copy()
    mascara = df.astype(str).apply(lambda col: col.str.contains(termo_limpo, case=False, na=False)).any(axis=1)
    return df[mascara].copy()


def excluir_inscricao_por_indice(df: pd.DataFrame, indice: int) -> pd.DataFrame:
    if indice not in df.index:
        raise KeyError(f"Índice não encontrado: {indice}")
    return df.drop(index=indice).reset_index(drop=True)


def detectar_duplicidades(df: pd.DataFrame, criterio: str = "CPF") -> pd.DataFrame:
    df = normalizar_colunas_importantes(df)
    criterios = {
        "CPF": [COL_CPF],
        "Email": [COL_EMAIL],
        "CPF e Email": [COL_CPF, COL_EMAIL],
        "Nome + CPF": [COL_NOME, COL_CPF],
    }
    colunas = criterios.get(criterio, [COL_CPF, COL_EMAIL])
    colunas = [col for col in colunas if col in df.columns]
    if not colunas:
        return pd.DataFrame(columns=["CPF", "Email", "Nome", "Ocorrências", "Datas", "Índices"])

    trabalho = df.copy()
    for col in colunas:
        trabalho[col] = trabalho[col].astype(str).str.strip().str.lower()
    trabalho["_chave_dup"] = trabalho[colunas].agg("|".join, axis=1)
    trabalho = trabalho[trabalho["_chave_dup"].str.replace("|", "", regex=False).str.strip() != ""]

    linhas = []
    for _, grupo in trabalho.groupby("_chave_dup", dropna=True):
        if len(grupo) <= 1:
            continue
        linhas.append(
            {
                "CPF": str(grupo.iloc[0].get(COL_CPF, "")),
                "Email": str(grupo.iloc[0].get(COL_EMAIL, "")),
                "Nome": str(grupo.iloc[0].get(COL_NOME, "")),
                "Ocorrências": len(grupo),
                "Datas": " | ".join(grupo.get(COL_TIMESTAMP, pd.Series(dtype=str)).astype(str).str[:16].tolist()),
                "Índices": ", ".join(str(i) for i in grupo.index.tolist()),
            }
        )
    return pd.DataFrame(linhas)


def ordenar_discente_por_classificacao(df: pd.DataFrame) -> pd.DataFrame:
    df = normalizar_colunas_importantes(df)
    if COL_CLASSIFICACAO not in df.columns:
        return df.copy()
    ordenado = df.copy()
    ordenado["_ordem_classificacao"] = pd.to_numeric(ordenado[COL_CLASSIFICACAO], errors="coerce")
    ordenado = ordenado.sort_values(
        by=["_ordem_classificacao", COL_CLASSIFICACAO],
        ascending=[True, True],
        na_position="last",
        kind="mergesort",
    )
    return mover_colunas_apos_nome(ordenado.drop(columns=["_ordem_classificacao"]), (COL_MOTIVO, COL_CLASSIFICACAO))


def filtrar_nao_desclassificados(df: pd.DataFrame) -> pd.DataFrame:
    df = normalizar_colunas_importantes(df)
    if COL_MOTIVO not in df.columns:
        return df.copy()
    motivo = df[COL_MOTIVO].fillna("").astype(str).str.strip()
    return df[motivo == ""].copy()


def gerar_slots(
    data_inicial: date,
    data_final: date,
    hora_inicial: time,
    hora_final: time,
    duracao_minutos: int,
    incluir_fim_de_semana: bool = False,
) -> list[tuple[date, time]]:
    if data_final < data_inicial:
        raise ValueError("A data final deve ser igual ou posterior à data inicial.")
    if duracao_minutos <= 0:
        raise ValueError("A duração da entrevista deve ser maior que zero.")
    if hora_final <= hora_inicial:
        raise ValueError("A hora final deve ser posterior à hora inicial.")

    slots: list[tuple[date, time]] = []
    data_atual = data_inicial
    while data_atual <= data_final:
        if incluir_fim_de_semana or data_atual.weekday() < 5:
            atual = datetime.combine(data_atual, hora_inicial)
            fim = datetime.combine(data_atual, hora_final)
            while atual < fim:
                slots.append((atual.date(), atual.time()))
                atual += timedelta(minutes=duracao_minutos)
        data_atual += timedelta(days=1)
    return slots


def montar_tabela_entrevistas(candidatos: pd.DataFrame, slots: Iterable[tuple[date, time]], duracao_minutos: int) -> pd.DataFrame:
    candidatos = normalizar_colunas_importantes(candidatos)
    linhas = []
    for (_, row), (data_slot, hora_slot) in zip(candidatos.iterrows(), slots):
        linhas.append(
            {
                "Nome": row.get(COL_NOME, row.get("Nome", "")),
                "Email": row.get(COL_EMAIL, row.get("Email", "")),
                "CPF": row.get(COL_CPF, row.get("CPF", "")),
                "Data": data_slot.strftime("%d/%m/%Y"),
                "Hora": hora_slot.strftime("%H:%M"),
                "Duração": f"{duracao_minutos} min",
            }
        )
    return pd.DataFrame(linhas)


def processar_pos_classificacao(
    arquivo_professor: str | Path,
    pasta_saida: str | Path,
    data_inicial: date,
    data_final: date,
    hora_inicial: time,
    hora_final: time,
    duracao_minutos: int,
    incluir_fim_de_semana: bool = False,
) -> tuple[Path, int, int]:
    try:
        abas = pd.read_excel(arquivo_professor, sheet_name=None)
    except PermissionError as exc:
        raise PermissionError(
            f"Sem permissão para abrir '{arquivo_professor}'. Feche o arquivo no Excel e tente novamente."
        ) from exc
    abas = {nome: normalizar_colunas_importantes(df) for nome, df in abas.items()}
    discente = abas.get(SHEET_DISCENTE)
    if discente is None:
        discente = abas.get("Discentes", pd.DataFrame())
    universidade = abas.get(SHEET_UNIVERSIDADE, pd.DataFrame())

    discente_ordenado = ordenar_discente_por_classificacao(discente)
    universidade_ok = filtrar_nao_desclassificados(universidade)
    slots = gerar_slots(data_inicial, data_final, hora_inicial, hora_final, duracao_minutos, incluir_fim_de_semana)
    entrevistas = montar_tabela_entrevistas(universidade_ok, slots, duracao_minutos)

    origem = Path(arquivo_professor)
    destino = Path(pasta_saida)
    destino.mkdir(parents=True, exist_ok=True)
    saida = destino / f"{origem.stem}_POS_CLASSIFICACAO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        discente_ordenado.to_excel(writer, sheet_name=SHEET_DISCENTE, index=False)
        universidade.to_excel(writer, sheet_name=SHEET_UNIVERSIDADE, index=False)
        universidade_ok.to_excel(writer, sheet_name="Universidade Habilitados", index=False)
        entrevistas.to_excel(writer, sheet_name=SHEET_ENTREVISTAS, index=False)

    return saida, len(universidade_ok), len(entrevistas)
