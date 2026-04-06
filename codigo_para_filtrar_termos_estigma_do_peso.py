# -*- coding: utf-8 -*-
"""
Marca artigos que mencionam termos DIRETOS de estigma/preconceito relacionado a peso/obesidade
em TI_raw (título), AB_raw (resumo) e KW_Merged (palavras-chave).

VERSÃO OPÇÃO 1:
- remove totalmente a lógica de coocorrência
- só marca quando encontra expressões diretas
- maior especificidade, menor ruído

Requisitos:
  pip install pandas openpyxl Unidecode
"""

from __future__ import annotations

import re
from pathlib import Path

import pandas as pd
from unidecode import unidecode


# ====== CONFIG ======
ARQUIVO_ENTRADA = "base.xlsx"
ARQUIVO_SAIDA = "resultado_flag_termos_peso_estigma_opcao1_sem_coocorrencia.xlsx"
COLS_TEXTO = ["TI_raw", "AB_raw", "KW_Merged"]


# ====== NORMALIZAÇÃO ======
_HIFENS_VARIOS = r"[\u2010\u2011\u2012\u2013\u2014\u2212\-]"


def normalizar(texto: object) -> str:
    """
    - lowercase
    - remove acentos
    - troca hífens/underscores por espaço
    - remove pontuação mais comum
    - compacta espaços
    """
    s = "" if pd.isna(texto) else str(texto)
    s = unidecode(s.lower())

    s = re.sub(_HIFENS_VARIOS, " ", s)
    s = s.replace("_", " ")
    s = re.sub(r"[^\w\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


# ====== PADRÕES DIRETOS (regex) ======
PADROES_DIRETOS = [
    # núcleo principal
    (r"\bweight\s+stigm(a|as|atiz\w*)\b", "weight stigma"),
    (r"\bweight\s+bias(es)?\b", "weight bias"),
    (r"\bweight\s+prejudic(e|es|ed|ial)\b", "weight prejudice"),
    (r"\bweight\s+discriminat(e|es|ed|ion|ions|ory)\b", "weight discrimination"),
    (r"\bweight\s+based\s+discriminat(e|es|ed|ion|ions|ory)\b", "weight-based discrimination"),
    (r"\bweight\s+based\s+stigm(a|as|atiz\w*)\b", "weight-based stigma"),

    # variações úteis, ainda específicas
    (r"\bexplicit\s+weight\s+bias\b", "explicit weight bias"),
    (r"\bimplicit\s+weight\s+bias\b", "implicit weight bias"),
    (r"\bweight\s+based\s+stereotyp(e|es|ed|ing)\b", "weight-based stereotypes"),
    (r"\bweight\s+bias\s+internaliz(e|es|ed|ation|ations)\b", "weight bias internalization"),
    (r"\bweight\s+bias\s+internalis(e|es|ed|ation|ations)\b", "weight bias internalisation"),

    # termos alternativos
    (r"\bweightism\b", "weightism"),
    (r"\bsizeism\b", "sizeism"),
    (r"\bfatphobi\w*\b", "fatphobia"),
    (r"\bfat\s+phobi\w*\b", "fat phobia"),

    # obesidade — manter só se você quiser captar também essa formulação
    (r"\bobesity\s+stigm(a|as|atiz\w*)\b", "obesity stigma"),
    (r"\bstigm(a|as)\s+of\s+obesity\b", "stigma of obesity"),
    (r"\bobesity\s+bias(es)?\b", "obesity bias"),

    # outras expressões explícitas
    (r"\bstigm(a|as)\s+of\s+weight\b", "stigma of weight"),
    (r"\bfat\s+bias(es)?\b", "fat bias"),
    (r"\bfat\s+sham(e|es|ed|ing)\b", "fat shaming"),
]

PADROES_DIRETOS_COMPILADOS = [(re.compile(p), rotulo) for p, rotulo in PADROES_DIRETOS]


# ====== FUNÇÕES ======
def linha_sem_texto(row: pd.Series) -> bool:
    """True se TI_raw, AB_raw e KW_Merged estiverem vazios/NaN/espaços."""
    for col in COLS_TEXTO:
        c = row.get(col)
        if isinstance(c, str) and c.strip():
            return False
        if pd.notna(c) and not isinstance(c, str):
            return False
    return True


def remover_duplicatas_preservando_ordem(itens: list[str]) -> list[str]:
    vistos = set()
    out = []
    for item in itens:
        if item not in vistos:
            out.append(item)
            vistos.add(item)
    return out


def encontrar_termos_diretos(texto_norm: str) -> list[str]:
    """Retorna termos diretos encontrados."""
    achados = []
    for rgx, rotulo in PADROES_DIRETOS_COMPILADOS:
        if rgx.search(texto_norm):
            achados.append(rotulo)
    return remover_duplicatas_preservando_ordem(achados)


def encontrar_termos(texto_norm: str) -> list[str]:
    """
    Retorna apenas termos diretos.
    Nesta versão, NÃO há coocorrência.
    """
    return encontrar_termos_diretos(texto_norm)


def montar_detalhe_achados(id_artigo: int, achados: list[str]) -> str:
    if not achados:
        return ""

    if len(achados) == 1:
        return f"No artigo {id_artigo} foi encontrado o termo: {achados[0]}"
    return f"No artigo {id_artigo} foram encontrados os termos: " + "; ".join(achados)


def flag_e_achados(row: pd.Series) -> tuple[bool | None, str, str]:
    """
    Retorna:
    (flag True/False/None, termos_encontrados, detalhe_achados)
    """
    if row["sem_texto"]:
        return None, "", ""

    achados = encontrar_termos(row["texto_norm"])
    if achados:
        termos_str = "; ".join(achados)
        detalhe = montar_detalhe_achados(row["id_artigo"], achados)
        return True, termos_str, detalhe

    return False, "", ""


# ====== MAIN ======
def main() -> None:
    caminho = Path(ARQUIVO_ENTRADA)
    if not caminho.exists():
        raise FileNotFoundError(
            f"Não achei '{ARQUIVO_ENTRADA}' no diretório atual: {Path.cwd()}\n"
            "Dica: abra no VS Code a pasta onde está o base.xlsx, "
            "ou coloque o caminho completo em ARQUIVO_ENTRADA."
        )

    df = pd.read_excel(caminho)

    for col in COLS_TEXTO:
        if col not in df.columns:
            df[col] = ""

    df.insert(0, "id_artigo", range(1, len(df) + 1))

    df["texto"] = (
        df["TI_raw"].fillna("").astype(str) + " " +
        df["AB_raw"].fillna("").astype(str) + " " +
        df["KW_Merged"].fillna("").astype(str)
    )

    df["texto_norm"] = df["texto"].apply(normalizar)
    df["sem_texto"] = df.apply(linha_sem_texto, axis=1)

    flags_achados = df.apply(flag_e_achados, axis=1, result_type="expand")
    df["flag_termos_peso_estigma"] = flags_achados[0]
    df["termos_encontrados"] = flags_achados[1]
    df["detalhe_achados"] = flags_achados[2]

    df_incluidos = df[df["flag_termos_peso_estigma"] == True].copy()
    df_excluidos = df[df["flag_termos_peso_estigma"] == False].copy()
    df_sem_texto = df[df["flag_termos_peso_estigma"].isna()].copy()

    resumo_achados = df_incluidos[["id_artigo", "termos_encontrados", "detalhe_achados"]].copy()

    with pd.ExcelWriter(ARQUIVO_SAIDA, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="base_completa", index=False)
        df_incluidos.to_excel(writer, sheet_name="incluidos_true", index=False)
        df_excluidos.to_excel(writer, sheet_name="excluidos_false", index=False)
        df_sem_texto.to_excel(writer, sheet_name="sem_texto_none", index=False)
        resumo_achados.to_excel(writer, sheet_name="resumo_achados", index=False)

    print("✅ Concluído!")
    print("Modo: OPÇÃO 1 — sem coocorrência")
    print(f"- Total linhas: {len(df)}")
    print(f"- Incluídos (True): {len(df_incluidos)}")
    print(f"- Excluídos (False): {len(df_excluidos)}")
    print(f"- Sem texto (None): {len(df_sem_texto)}")
    print(f"Arquivo gerado: {ARQUIVO_SAIDA}")

    if not resumo_achados.empty:
        print("\nExemplos de achados:")
        for _, row in resumo_achados.head(10).iterrows():
            print(row["detalhe_achados"])


if __name__ == "__main__":
    main()