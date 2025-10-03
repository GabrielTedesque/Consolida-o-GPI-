# -*- coding: utf-8 -*-
"""
ETL Capex: Consolidação de abas específicas de arquivos Excel + Tratamento que replica passos do Power Query (M).

Fluxo:
  1) Consolidação:
     - Procura SOMENTE pelos arquivos especificados (lista alvo).
     - Lê a aba-alvo (ex.: "2 - Cadência Capex Projeto") sem cabeçalho para preservar linhas superiores.
     - Gera Parquet RAW com todas as colunas como texto (evita perda por inferência prematura).
  2) Tratamento (réplica do M):
     - Skip(3), PromoteHeaders com deduplicação, remoção de colunas técnicas/anos agregados.
     - Descoberta de colunas de data, Unpivot, split de "Atributo" e criação de "Data de lançamento".
     - Parse numérico pt/en para "Valor", filtro de nulos/Bloco==0.
     - Força schema final com 16 colunas e salva Parquet tratado.

Uso:
  python GPI.py \
    --input-dir "[seu caminho]/[sua pasta raiz]" \
    --out-dir   "[seu caminho]/[sua pasta de saída]" \
    --sheet     "2 - Cadência Capex Projeto" \
    --file-list "[seu caminho]/alvos.txt"

Requisitos:
  pip install pandas openpyxl pyarrow
"""

from __future__ import annotations

import argparse
import os
import re
from typing import List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook
import pyarrow as pa
import pyarrow.parquet as pq


# ===================== CONFIG Padrão (pode ser sobrescrito por CLI) =====================
DEFAULT_INPUT_DIR   = "[seu caminho]/[sua pasta raiz]"
DEFAULT_OUT_DIR     = "[seu caminho]/[sua pasta de saída]"
DEFAULT_SHEET_NAME  = "2 - Cadência Capex Projeto"
DEFAULT_KEY_COL     = "Ativo"

# Saídas padrão
DEFAULT_PARQUET_RAW = "ARQUIVOS_ESPECIFICOS_CONSOLIDADOS.parquet"
DEFAULT_PARQUET_M   = "ARQUIVOS_ESPECIFICOS_TRATADO_M.parquet"

# Lista de arquivos alvo (apenas NOMES, sem caminho). Use --file-list para ler de um .txt
DEFAULT_TARGET_FILES: List[str] = [
    "[nome do seu arquivo 1].xlsx",
    "[nome do seu arquivo 2].xlsx",
    # ...
]


# =============== Funções utilitárias: arquivos, leitura e escrita ===============
def ensure_out_dir(path: str) -> None:
    """Garante que o diretório de saída exista."""
    os.makedirs(path, exist_ok=True)


def load_target_list(file_list_path: Optional[str]) -> List[str]:
    """
    Lê uma lista de arquivos alvo de um .txt (um nome por linha).
    Se não informado, retorna DEFAULT_TARGET_FILES.
    """
    if not file_list_path:
        return DEFAULT_TARGET_FILES
    with open(file_list_path, "r", encoding="utf-8") as f:
        lines = [ln.strip() for ln in f.readlines()]
    return [ln for ln in lines if ln and not ln.startswith("#")]


def find_specific_files(input_dir: str, targets: List[str]) -> List[str]:
    """
    Percorre input_dir e retorna caminhos completos dos arquivos
    cujo NOME está na lista targets. Ignora temporários (~$).
    """
    found: List[str] = []
    target_set = set(targets)
    for root, _, files in os.walk(input_dir):
        for file in files:
            if file.startswith("~$"):
                continue
            if file in target_set:
                found.append(os.path.join(root, file))
    return sorted(found)


def verify_target_sheet(path: str, sheet_name: str) -> bool:
    """
    Verifica se o arquivo Excel contém a aba-alvo.
    Retorna True/False.
    """
    try:
        wb = load_workbook(path, read_only=True)
        names = [ws.title for ws in wb.worksheets]
        wb.close()
        return sheet_name in names
    except Exception:
        return False


def read_target_sheet(path: str, sheet_name: str) -> Optional[pd.DataFrame]:
    """
    Lê a planilha alvo sem cabeçalho (header=None) e retorna DataFrame (string).
    Adiciona colunas auxiliares de auditoria que serão descartadas mais à frente.
    """
    try:
        df = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=str)
        df["Arquivo_Origem"] = os.path.basename(path)
        df["Caminho_Completo"] = path
        return df
    except Exception:
        return None


def write_parquet_all_text(df: pd.DataFrame, out_path: str) -> None:
    """
    Grava um Parquet com TODAS as colunas como string (all-text).
    Evita perdas por inferência precoce de tipos.
    """
    df = df.copy()
    df.columns = [str(c) for c in df.columns]

    # Converte para string preservando nulos como None (não "nan")
    try:
        df = df.apply(lambda s: s.astype("string"))
        series_dict = {c: df[c].astype(object).where(df[c].notna(), None) for c in df.columns}
    except Exception:
        series_dict = {}
        for c in df.columns:
            col = df[c]
            series_dict[c] = col.apply(lambda x: None if pd.isna(x) else str(x))

    arrays = [pa.array(series_dict[c], type=pa.string()) for c in df.columns]
    table = pa.Table.from_arrays(arrays, names=list(df.columns))
    pq.write_table(table, out_path, compression="snappy")


# ===================== Helpers que replicam comportamentos do Power Query =====================
def _dedupe_like_pq(cols: List[str]) -> List[str]:
    """
    Deduplica nomes de colunas como o Power Query faz: col, col_1, col_2, ...
    """
    seen = {}
    out = []
    for c in cols:
        c = "" if c is None else str(c)
        if c not in seen:
            seen[c] = 0
            out.append(c)
        else:
            seen[c] += 1
            out.append(f"{c}_{seen[c]}")
    return out


def promote_headers_like_pq(df: pd.DataFrame) -> pd.DataFrame:
    """
    Usa a primeira linha como cabeçalho, com deduplicação estilo Power Query.
    """
    hdr = df.iloc[0].astype(str).tolist()
    hdr = [h if h.lower() != "nan" else "" for h in hdr]
    hdr = _dedupe_like_pq(hdr)
    out = df.iloc[1:].copy()
    out.columns = hdr
    out.reset_index(drop=True, inplace=True)
    return out


def safe_drop(df: pd.DataFrame, cols: List[str] | set[str]) -> pd.DataFrame:
    """Drop seguro (ignora colunas inexistentes)."""
    return df.drop(columns=[c for c in cols if c in df.columns], errors="ignore")


def reorder_like(df: pd.DataFrame, order: List[str]) -> pd.DataFrame:
    """Reordena colocando as colunas listadas primeiro e preservando o restante."""
    existing = [c for c in order if c in df.columns]
    tail = [c for c in df.columns if c not in existing]
    return df[existing + tail]


def parse_number_pt_en(s: pd.Series) -> pd.Series:
    """
    Converte série textual para número tolerando pt/en:
      "1.234,56" -> 1234.56
      "1,234.56" -> 1234.56
      "1.234.567" -> 1234567
    Retorna dtype numérico (float).
    """
    s = s.astype(str).str.strip()
    s = s.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})

    def _norm(x: str):
        if x is pd.NA or x is None:
            return pd.NA
        x = x.strip()
        if not x:
            return pd.NA
        x2 = x.replace(" ", "")
        if "," in x2:
            # Cenário pt-BR: ponto milhar, vírgula decimal
            x2 = x2.replace(".", "")
            x2 = x2.replace(",", ".")
            return x2
        if x2.count(".") > 1 and "," not in x2:
            # Muitos pontos sem vírgula => assume milhar + decimal final
            parts = x2.split(".")
            x2 = "".join(parts[:-1]) + "." + parts[-1]
            return x2
        if "," in x2 and "." not in x2:
            # vírgula como milhar, nenhum ponto
            x2 = x2.replace(",", "")
            return x2
        if "," in x2 and "." in x2:
            # remove vírgulas (tratando como milhar)
            x2 = x2.replace(",", "")
            return x2
        return x2

    norm = s.map(_norm)
    return pd.to_numeric(norm, errors="coerce")


# ===================== Consolidação =====================
def pipeline_consolidacao(
    input_dir: str,
    out_dir: str,
    parquet_raw: str,
    target_files: List[str],
    sheet_name: str
) -> bool:
    """
    Consolida a aba-alvo dos arquivos listados em um Parquet RAW (all-text).
    """
    ensure_out_dir(out_dir)
    files = find_specific_files(input_dir, target_files)
    if not files:
        print("❌ Nenhum arquivo alvo encontrado no diretório informado.")
        return False

    valid = [p for p in files if verify_target_sheet(p, sheet_name)]
    if not valid:
        print(f"❌ Nenhum arquivo contém a aba '{sheet_name}'.")
        return False

    dfs: List[pd.DataFrame] = []
    for p in valid:
        df = read_target_sheet(p, sheet_name)
        if df is not None and len(df) > 0:
            dfs.append(df)

    if not dfs:
        print("❌ Falha ao ler todas as planilhas alvo.")
        return False

    consolidated = pd.concat(dfs, ignore_index=True)
    write_parquet_all_text(consolidated, parquet_raw)
    print(f"✅ Parquet consolidado salvo em: {parquet_raw}")
    return True


# ===================== Tratamento (réplica do M) =====================
def _discover_date_like_columns(df: pd.DataFrame) -> List[str]:
    """
    Descobre colunas que representam datas no formato 'YYYY-MM-01 00:00:00'
    (incluindo sufixos _1, _2, ...).
    """
    cols: List[str] = []
    base_candidates: List[str] = []
    # Gera base de nomes mais comuns (ajuste o range se necessário)
    for y in range(2025, 2035):
        for m in range(1, 13):
            base_candidates.append(f"{y}-{m:02d}-01 00:00:00")

    for base in base_candidates:
        if base in df.columns:
            cols.append(base)
        i = 1
        while f"{base}_{i}" in df.columns:
            cols.append(f"{base}_{i}")
            i += 1
    return cols


def pipeline_tratamento(
    parquet_raw: str,
    parquet_final: str,
    key_col: str
) -> None:
    """
    Aplica tratamentos que espelham o Power Query (M) e gera o Parquet final (16 colunas).
    """
    # 1) Leitura
    df = pd.read_parquet(parquet_raw, engine="pyarrow")

    # 2) Skip(3)
    df = df.iloc[3:].reset_index(drop=True)

    # 3) PromoteHeaders
    df = promote_headers_like_pq(df)

    # 4) Cast tudo para string
    for c in df.columns:
        df[c] = df[c].astype("string")

    # 5) Filtro pela coluna chave (remove cabeçalhos fantasmas/linhas vazias)
    if key_col in df.columns:
        col = df[key_col].astype("string").str.strip()
        mask = col.notna() & (col != "") & (~col.isin([key_col, "B"]))
        df = df.loc[mask].copy()

    # 6) Remoções específicas de colunas (ajuste conforme sua regra)
    to_drop = {"2025", "2026", "2027", "2025-01-01 00:00:00"}
    df = df.drop(columns=[c for c in to_drop if c in df.columns], errors="ignore")

    # 6.1) Renomeio comum quando há duplicidade da coluna de data do primeiro mês
    if "2025-01-01 00:00:00_1" in df.columns:
        df = df.rename(columns={"2025-01-01 00:00:00_1": "2025-01-01 00:00:00"})

    # 7) Reordenação inicial (mantém o resto no final)
    reorder_list = [
        "0","Ativo","Água/Esgoto/Demais","Tipo de intervenção","Diâmetro",
        "Memorial de Cálculo","Column11","Inicio da projeção",
    ]
    df = reorder_like(df, reorder_list)

    # 8) Drop anos agregados + colunas técnicas de exemplo
    anos_agreg = ["2028","2029","2030","2031","2032","2033","2034"]
    tecnicas = [f"Column{i}" for i in range(160, 182)] + ["0_7"]
    df = safe_drop(df, anos_agreg + tecnicas)

    # 8.1) Drop colunas de arquivo/caminho herdadas
    drop_dynamic = [c for c in df.columns if c.lower().endswith(".xlsx") or re.search(r":[\\/]", c)]
    if drop_dynamic:
        df = safe_drop(df, drop_dynamic)

    # 9) Unpivot de colunas de data
    value_cols = _discover_date_like_columns(df)
    id_cols = [c for c in df.columns if c not in value_cols]
    if value_cols:
        df = df.melt(id_vars=id_cols, value_vars=value_cols, var_name="Atributo", value_name="Valor")
    else:
        df["Atributo"] = pd.NA
        df["Valor"] = pd.NA

    # 10) Split Atributo
    split = df["Atributo"].astype("string").str.split("_", n=1, expand=True)
    df["Atributo.1"] = split[0]
    df["Atributo.2"] = split[1] if split.shape[1] > 1 else pd.NA

    # 11) Valor -> float robusto
    df["Valor"] = parse_number_pt_en(df["Valor"]).astype("Float64")

    # 12) Drop chaves técnicas
    df = safe_drop(df, {"0","Chave 01","Chave 2","Chave 3","Chave 4","Chave 5"})

    # 13) Reordenar bloco 2 (mantém os demais ao fim)
    reorder2 = [
        "Ativo","Água/Esgoto/Demais","Tipo de intervenção","Diâmetro","Memorial de Cálculo",
        "Column11","Inicio da projeção","0_2","0_3","Chave COGNOS","0_4","Município","Tipo custo",
        "0_5","Diretoria","Bloco","Projeto","Versão","0_6","Chave Imput","Custos obras","Atributo.1","Valor"
    ]
    df = reorder_like(df, reorder2)

    # 14) Drop 0_6
    df = safe_drop(df, {"0_6"})

    # 15) Data de lançamento
    df["Data de lançamento"] = pd.to_datetime(df["Atributo.1"], errors="coerce").dt.date
    df = safe_drop(df, {"Atributo.1", "Atributo.2"})

    # 16) Drop 0_2..0_5
    df = safe_drop(df, {"0_2","0_3","0_4","0_5"})

    # 17) Drop campos não mais necessários
    df = safe_drop(df, {"Memorial de Cálculo","Chave Imput"})

    # 18) Forçar 16 colunas finais
    final_cols = [
        "Ativo","Água/Esgoto/Demais","Tipo de intervenção","Diâmetro","Column11",
        "Inicio da projeção","Chave COGNOS","Município","Tipo custo","Diretoria",
        "Bloco","Projeto","Versão","Custos obras","Data de lançamento","Valor",
    ]
    for c in final_cols:
        if c not in df.columns:
            df[c] = pd.NA
    df = df[final_cols].copy()

    # Tipagem
    for c in [c for c in df.columns if c not in {"Data de lançamento","Valor"}]:
        df[c] = df[c].astype("string")
    df["Data de lançamento"] = pd.to_datetime(df["Data de lançamento"], errors="coerce").dt.date

    # 18.1) Valor não nulo (mantém zeros)
    df = df[df["Valor"].notna()].copy()

    # 18.2) Remove linhas com Bloco == 0 (se for numérico)
    if "Bloco" in df.columns:
        bloco_num = pd.to_numeric(
            df["Bloco"].astype("string").str.replace(",", ".", regex=False).str.strip(),
            errors="coerce"
        )
        df = df.loc[~((bloco_num == 0) & bloco_num.notna())].copy()

    # 19) Salvar Parquet final
    table = pa.Table.from_pandas(df, preserve_index=False)
    pq.write_table(table, parquet_final, compression="snappy")


# ===================== CLI / MAIN =====================
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Consolida abas específicas de Excel e replica tratamentos do Power Query para Parquet."
    )
    parser.add_argument("--input-dir", default=DEFAULT_INPUT_DIR, help="Pasta raiz onde estão os arquivos Excel.")
    parser.add_argument("--out-dir",   default=DEFAULT_OUT_DIR, help="Pasta de saída dos Parquet.")
    parser.add_argument("--raw-name",  default=DEFAULT_PARQUET_RAW, help="Nome do Parquet consolidado (RAW).")
    parser.add_argument("--final-name",default=DEFAULT_PARQUET_M, help="Nome do Parquet tratado (final).")
    parser.add_argument("--sheet",     default=DEFAULT_SHEET_NAME, help="Nome da aba a ser lida em cada arquivo.")
    parser.add_argument("--key-col",   default=DEFAULT_KEY_COL, help="Coluna chave usada no primeiro filtro (após promote).")
    parser.add_argument("--file-list", default=None, help="TXT com a lista de arquivos alvo (um nome por linha).")
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    input_dir  = args.input_dir
    out_dir    = args.out_dir
    parquet_raw = os.path.join(out_dir, args.raw_name)
    parquet_m   = os.path.join(out_dir, args.final_name)

    targets = load_target_list(args.file_list)

    ok = pipeline_consolidacao(
        input_dir=input_dir,
        out_dir=out_dir,
        parquet_raw=parquet_raw,
        target_files=targets,
        sheet_name=args.sheet,
    )
    if ok:
        pipeline_tratamento(
            parquet_raw=parquet_raw,
            parquet_final=parquet_m,
            key_col=args.key_col,
        )
        print(f"✅ Tratamento concluído. Arquivo final: {parquet_m}")
    else:
        print("⚠️  Consolidação não executada; abortando tratamento.")


if __name__ == "__main__":
    main()
