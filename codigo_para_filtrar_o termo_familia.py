# -*- coding: utf-8 -*-
"""
Marca artigos que mencionam termos relacionados a contexto familiar
em TI_raw (título), AB_raw (resumo) e KW_Merged (palavras-chave).

Também informa quais termos foram encontrados em cada artigo.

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
ARQUIVO_SAIDA = "resultado_flag_termos_familia.xlsx"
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


# ====== PADRÕES DIRETOS (ATUALIZADOS) ======
PADROES_DIRETOS = [
    # família geral
    (r"\bfamily\b", "family"),
    (r"\bfamilies\b", "families"),
    (r"\bfamilial\b", "familial"),
    (r"\bfamily\s+based\b", "family-based"),
    (r"\bfamily\s+related\b", "family-related"),
    (r"\bfamily\s+level\b", "family-level"),
    (r"\bfamily\s+context\b", "family context"),
    (r"\bfamily\s+environment\b", "family environment"),
    (r"\bfamily\s+dynamics\b", "family dynamics"),
    (r"\bfamily\s+functioning\b", "family functioning"),
    (r"\bfamily\s+structure\b", "family structure"),
    (r"\bfamily\s+support\b", "family support"),
    (r"\bfamily\s+influence\b", "family influence"),
    (r"\bfamily\s+relationship(s)?\b", "family relationships"),
    (r"\bfamily\s+interaction(s)?\b", "family interactions"),
    (r"\bfamily\s+system\b", "family system"),
    (r"\bfamily\s+unit\b", "family unit"),
    (r"\bfamily\s+member(s)?\b", "family members"),
    (r"\bfamily\s+network(s)?\b", "family network"),

    # domicílio
    (r"\bhousehold\b", "household"),
    (r"\bhousehold\s+member(s)?\b", "household member"),
    (r"\bhome\s+environment\b", "home environment"),
    (r"\bdomestic\s+environment\b", "domestic environment"),

    # cuidadores
    (r"\bcaregiver(s)?\b", "caregiver"),
    (r"\bprimary\s+caregiver\b", "primary caregiver"),
    (r"\bguardian(s)?\b", "guardian"),

    # pais
    (r"\bmother\b", "mother"),
    (r"\bfather\b", "father"),
    (r"\bparents\b", "parents"),
    (r"\bmom\b", "mom"),
    (r"\bdad\b", "dad"),
    (r"\bmaternal\b", "maternal"),
    (r"\bpaternal\b", "paternal"),

    # irmãos
    (r"\bsibling(s)?\b", "sibling"),
    (r"\bbrother(s)?\b", "brother"),
    (r"\bsister(s)?\b", "sister"),
    (r"\btwin(s)?\b", "twin"),

    # parceiros
    (r"\bspouse\b", "spouse"),
    (r"\bhusband\b", "husband"),
    (r"\bwife\b", "wife"),
    (r"\bpartner(s)?\b", "partner"),
    (r"\bmarital\s+partner\b", "marital partner"),
    (r"\bromantic\s+partner\b", "romantic partner"),
    (r"\bcohabiting\s+partner\b", "cohabiting partner"),
    (r"\bsignificant\s+other\b", "significant other"),
    (r"\bboyfriend\b", "boyfriend"),
    (r"\bgirlfriend\b", "girlfriend"),

    # filhos (mantidos apenas conforme sua lista)
    (r"\bson(s)?\b", "son"),
    (r"\bdaughter(s)?\b", "daughter"),

    # avós
    (r"\bgrandparent(s)?\b", "grandparent"),
    (r"\bgrandmother\b", "grandmother"),
    (r"\bgrandfather\b", "grandfather"),

    # família ampliada
    (r"\baunt\b", "aunt"),
    (r"\buncle\b", "uncle"),
    (r"\bcousin(s)?\b", "cousin"),

    # afinidade (in-law)
    (r"\bbrother\s+in\s+law\b", "brother-in-law"),
    (r"\bsister\s+in\s+law\b", "sister-in-law"),
    (r"\bfather\s+in\s+law\b", "father-in-law"),
    (r"\bmother\s+in\s+law\b", "mother-in-law"),
]

PADROES_DIRETOS_COMPILADOS = [(re.compile(p), rotulo) for p, rotulo in PADROES_DIRETOS]


# ====== FUNÇÕES ======
def linha_sem_texto(row: pd.Series) -> bool:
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


def encontrar_termos(texto_norm: str) -> list[str]:
    achados = []
    for rgx, rotulo in PADROES_DIRETOS_COMPILADOS:
        if rgx.search(texto_norm):
            achados.append(rotulo)
    return remover_duplicatas_preservando_ordem(achados)


def montar_detalhe_achados(id_artigo: int, achados: list[str]) -> str:
    if not achados:
        return ""

    if len(achados) == 1:
        return f"No artigo {id_artigo} foi encontrado o termo: {achados[0]}"
    return f"No artigo {id_artigo} foram encontrados os termos: " + "; ".join(achados)


def flag_e_achados(row: pd.Series) -> tuple[bool | None, str, str]:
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
            f"Não achei '{ARQUIVO_ENTRADA}' no diretório atual: {Path.cwd()}"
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
    df["flag_termos_familia"] = flags_achados[0]
    df["termos_encontrados"] = flags_achados[1]
    df["detalhe_achados"] = flags_achados[2]

    df_incluidos = df[df["flag_termos_familia"] == True].copy()
    df_excluidos = df[df["flag_termos_familia"] == False].copy()
    df_sem_texto = df[df["flag_termos_familia"].isna()].copy()

    resumo_achados = df_incluidos[["id_artigo", "termos_encontrados", "detalhe_achados"]].copy()

    with pd.ExcelWriter(ARQUIVO_SAIDA, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="base_completa", index=False)
        df_incluidos.to_excel(writer, sheet_name="incluidos_true", index=False)
        df_excluidos.to_excel(writer, sheet_name="excluidos_false", index=False)
        df_sem_texto.to_excel(writer, sheet_name="sem_texto_none", index=False)
        resumo_achados.to_excel(writer, sheet_name="resumo_achados", index=False)

    print("✅ Concluído!")


if __name__ == "__main__":
    main()