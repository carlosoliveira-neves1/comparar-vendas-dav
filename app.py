
import streamlit as st
import pandas as pd
import numpy as np
import re
import io
from typing import Optional

st.set_page_config(page_title="Comparador de Vendas", layout="wide")

# ----------------------------- Utils -----------------------------

def coerce_number(x: Optional[str]) -> float:
    """
    Converte valores monetários PT-BR/EN para float.
    Ex.: "R$ 1.234,56" -> 1234.56 ; "1234,56" -> 1234.56 ; "1234.56" -> 1234.56
    """
    if pd.isna(x):
        return np.nan
    if isinstance(x, (int, float, np.number)):
        return float(x)
    s = str(x).strip()
    if s == "":
        return np.nan
    # remove moeda e espaços
    s = re.sub(r"[^\d,.\-]", "", s)
    # se tem ponto e vírgula: assume BR (ponto milhar, vírgula decimal)
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s and "." not in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return np.nan

def normalize_sale_number(v):  # legacy, kept for fallback
    """
    Normaliza o número da venda (genérico). Mantido por compatibilidade.
    """
    if pd.isna(v):
        return None
    s = str(v).strip()
    if re.fullmatch(r"\d+(\.0+)?", s):
        s = s.split(".")[0]
    return re.sub(r"\s+", "", s)

# ----------------------------- Extractors (format-aware) -----------------------------

def extract_sale_number_mov(v):
    """
    Movimento diário: geralmente "126572 | 1".
    Usa a parte antes do "|" e extrai o primeiro grupo de dígitos.
    Remove zeros à esquerda.
    """
    if pd.isna(v):
        return None
    s = str(v).replace("\xa0", " ").strip()
    part = s.split("|")[0]
    m = re.search(r"(\d+)", part)
    if not m:
        return None
    num = m.group(1)
    num = num.lstrip("0") or "0"
    return num

def extract_sale_number_minhas(v):
    """
    Minhas vendas: ex. "NF 126609/D1".
    Extrai o primeiro grupo de dígitos do texto, removendo zeros à esquerda.
    """
    if pd.isna(v):
        return None
    s = str(v).replace("\xa0", " ").strip()
    m = re.search(r"(\d+)", s)
    if not m:
        return None
    num = m.group(1)
    num = num.lstrip("0") or "0"
    return num

def extract_vendedor_from_row(row) -> Optional[str]:
    """
    Procura por 'Vendedor: NOME' em qualquer célula da linha (ignora NBSP).
    """
    for cell in row:
        if isinstance(cell, str):
            txt = cell.replace("\xa0", " ")
            if "vendedor" in txt.lower():
                m = re.search(r"(?i)^\s*vendedor\s*:\s*(.+)\s*$", txt)
                if m:
                    return m.group(1).strip()
    return None

def read_table(uploaded_file, assume_excel=True):
    """
    Lê arquivo .xlsx (sheet 0) ou .csv (delimitador auto).
    Retorna DataFrame com header=None.
    """
    if uploaded_file is None:
        return None
    name = uploaded_file.name.lower()
    data = uploaded_file.read()
    bio = io.BytesIO(data)
    if name.endswith(".xlsx") or (assume_excel and not name.endswith(".csv")):
        # Excel (primeira aba)
        df = pd.read_excel(bio, header=None, dtype=object)
    else:
        df = pd.read_csv(bio, header=None, dtype=object, sep=None, engine="python")
    return df

def safe_col(df: pd.DataFrame, idx: int) -> pd.Series:
    return df.iloc[:, idx] if df is not None and df.shape[1] > idx else pd.Series([np.nan] * (0 if df is None else len(df)))

def build_movimento_df(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    A partir da planilha 'Movimento diário' (sem cabeçalho), extrai Vendedor, Numero (col C) e Valor (col H).
    Corrige o alinhamento do vendedor para evitar erro de comprimento ao descartar as linhas 'Vendedor:'.
    """
    if raw_df is None or len(raw_df) == 0:
        return pd.DataFrame(columns=["numero_venda", "valor_movimento", "Vendedor"])

    # Varre todas as linhas capturando o vendedor atual e marcando quais linhas são cabeçalho "Vendedor:"
    current_vendor = None
    vendedores = []
    header_mask = []
    for _, row in raw_df.iterrows():
        vend_here = extract_vendedor_from_row(row.values.tolist())
        if vend_here:
            current_vendor = vend_here
            header_mask.append(True)
        else:
            header_mask.append(False)
        vendedores.append(current_vendor)

    # Atribui a coluna Vendedor com o mesmo comprimento do raw_df
    df_full = raw_df.copy()
    df_full["Vendedor"] = vendedores

    # Remove as linhas de cabeçalho "Vendedor:" preservando o alinhamento por índice
    df = df_full.loc[[not h for h in header_mask]].copy()

    # C (2) = numero venda; H (7) = valor documento
    num = safe_col(df, 2).map(extract_sale_number_mov)
    val = safe_col(df, 7).map(coerce_number)

    out = pd.DataFrame({
        "numero_venda": num,
        "valor_movimento": val,
        "Vendedor": df["Vendedor"]
    })
    out = out.dropna(subset=["numero_venda"]).reset_index(drop=True)
    return out

def build_minhas_df(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    A partir da planilha 'Minhas vendas' (sem cabeçalho), extrai Numero (col A) e Valor (col G).
    """
    if raw_df is None or len(raw_df) == 0:
        return pd.DataFrame(columns=["numero_venda", "valor_minhas_vendas"])
    num = safe_col(raw_df, 0).map(extract_sale_number_minhas)
    val = safe_col(raw_df, 6).map(coerce_number)
    out = pd.DataFrame({
        "numero_venda": num,
        "valor_minhas_vendas": val
    })
    out = out.dropna(subset=["numero_venda"]).reset_index(drop=True)
    return out

def compare_frames(mov_df: pd.DataFrame, minhas_df: pd.DataFrame, tol: float = 0.02) -> pd.DataFrame:
    merged = mov_df.merge(minhas_df, on="numero_venda", how="outer", indicator=True)
    def compare_values(a, b):
        if pd.isna(a) or pd.isna(b):
            return False
        return abs(a - b) <= tol
    merged["bateu"] = merged.apply(lambda r: compare_values(r.get("valor_movimento", np.nan), r.get("valor_minhas_vendas", np.nan)), axis=1)
    def classify(r):
        if r["_merge"] == "both":
            return "BATEU" if r["bateu"] else "NAO_BATEU_VALOR"
        elif r["_merge"] == "left_only":
            return "SO_MOVIMENTO"
        else:
            return "SO_MINHAS_VENDAS"
    merged["status"] = merged.apply(classify, axis=1)
    merged["Vendedor"] = merged["Vendedor"].fillna("SEM VENDEDOR (apenas Minhas Vendas)")
    return merged

def make_summary(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=["Vendedor","BATEU","NAO_BATEU_VALOR","SO_MOVIMENTO","SO_MINHAS_VENDAS","TOTAL"])
    g = df.groupby(["Vendedor", "status"], dropna=False).size().unstack(fill_value=0)
    for col in ["BATEU","NAO_BATEU_VALOR","SO_MOVIMENTO","SO_MINHAS_VENDAS"]:
        if col not in g.columns:
            g[col] = 0
    g["TOTAL"] = g.sum(axis=1)
    g = g.reset_index()
    return g

def to_excel_bytes(merged: pd.DataFrame) -> bytes:
    import pandas as pd
    import re
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary = make_summary(merged)
        summary.to_excel(writer, index=False, sheet_name="Resumo")

        # Bateram
        merged.loc[merged["status"]=="BATEU"].sort_values(["Vendedor","numero_venda"]).to_excel(
            writer, index=False, sheet_name="Bateram"
        )
        # Não bateram (valor diferente)
        merged.loc[merged["status"]=="NAO_BATEU_VALOR"].sort_values(["Vendedor","numero_venda"]).to_excel(
            writer, index=False, sheet_name="Nao_Bateram_VALOR"
        )
        # Não encontradas (sem relação no de/para)
        nao_encontradas = merged.loc[merged["status"].isin(["SO_MOVIMENTO","SO_MINHAS_VENDAS"])].copy()
        nao_encontradas["Origem"] = np.where(nao_encontradas["status"]=="SO_MOVIMENTO", "Somente Movimento", "Somente Minhas Vendas")
        cols = ["Vendedor","Origem","numero_venda","valor_movimento","valor_minhas_vendas"]
        nao_encontradas.sort_values(["Vendedor","Origem","numero_venda"])[cols].to_excel(
            writer, index=False, sheet_name="Nao_Encontradas"
        )

        # Abas por vendedor (com tudo)
        for vend, sub in merged.groupby("Vendedor"):
            safe_name = re.sub(r"[^A-Za-z0-9_\- ]", "_", str(vend))[:25]
            sub.sort_values(["status","numero_venda"]).to_excel(writer, index=False, sheet_name=f"V_{safe_name}")

    output.seek(0)
    return output.getvalue()

# ----------------------------- UI -----------------------------

st.title("🧮 Comparador de Vendas — Minhas Vendas x Movimento Diário")
st.markdown("""Compare os números de venda e valores entre as duas planilhas.
- **Chaves**: Nº da venda — Movimento (col **C**, ex. `126572 | 1`) x Minhas Vendas (col **A**, ex. `NF 126609/D1`)
- **Valores**: Movimento (col **H** — Valor do Documento) x Minhas Vendas (col **G**)
- **Vendedor**: detectado por linhas que começam com **“Vendedor: ”** no Movimento Diário.
""")

col_u1, col_u2 = st.columns(2)
with col_u1:
    mov_file = st.file_uploader("📄 Movimento diário (.xlsx ou .csv)", type=["xlsx","csv"], key="mov")
with col_u2:
    minhas_file = st.file_uploader("📄 Minhas vendas (.xlsx ou .csv)", type=["xlsx","csv"], key="minhas")

tol = st.slider("Tolerância para comparação de valores (R$)", min_value=0.00, max_value=5.00, value=0.02, step=0.01)

if mov_file and minhas_file:
    # Leitura
    raw_mov = read_table(mov_file, assume_excel=True)
    raw_minhas = read_table(minhas_file, assume_excel=True)

    # Construção dos DFs
    mov_df = build_movimento_df(raw_mov)
    minhas_df = build_minhas_df(raw_minhas)

    # Comparação
    merged = compare_frames(mov_df, minhas_df, tol=tol)
    summary = make_summary(merged)

    # KPIs topo (geral)
    total_linhas = len(merged)
    q_bateu = int((merged["status"]=="BATEU").sum())
    q_nao_bateu = int((merged["status"]=="NAO_BATEU_VALOR").sum())
    q_nao_encontradas = int(merged["status"].isin(["SO_MOVIMENTO","SO_MINHAS_VENDAS"]).sum())

    c1,c2,c3,c4 = st.columns(4)
    c1.metric("Linhas totais", f"{total_linhas}")
    c2.metric("Bateram", f"{q_bateu}")
    c3.metric("Não bateram (valor)", f"{q_nao_bateu}")
    c4.metric("Não encontradas (sem de/para)", f"{q_nao_encontradas}")

    st.subheader("📊 Resumo por vendedor")
    st.dataframe(summary, use_container_width=True)

    # Filtros
    vendedores = ["(Todos)"] + sorted([v for v in merged["Vendedor"].dropna().unique().tolist()])
    vendor_sel = st.selectbox("Filtrar por vendedor", vendedores, index=0)

    if vendor_sel != "(Todos)":
        merged_view = merged.loc[merged["Vendedor"] == vendor_sel].copy()
    else:
        merged_view = merged.copy()

    tabs = st.tabs(["✅ Bateram", "⚠️ Não bateram (valor)", "🔎 Não encontradas (sem de/para)", "🧾 Todos (detalhe)"])
    with tabs[0]:
        bateu = merged_view.loc[merged_view["status"]=="BATEU", ["Vendedor","numero_venda","valor_movimento","valor_minhas_vendas"]].sort_values(["Vendedor","numero_venda"])
        st.metric("Quantidade", len(bateu))
        st.dataframe(bateu, use_container_width=True, height=380)
    with tabs[1]:
        nao_val = merged_view.loc[merged_view["status"]=="NAO_BATEU_VALOR", ["Vendedor","numero_venda","valor_movimento","valor_minhas_vendas"]].sort_values(["Vendedor","numero_venda"])
        st.metric("Quantidade", len(nao_val))
        st.dataframe(nao_val, use_container_width=True, height=380)
    with tabs[2]:
        nao_rel = merged_view.loc[merged_view["status"].isin(["SO_MOVIMENTO","SO_MINHAS_VENDAS"])].copy()
        nao_rel["Origem"] = np.where(nao_rel["status"]=="SO_MOVIMENTO", "Somente Movimento", "Somente Minhas Vendas")
        cols = ["Vendedor","Origem","numero_venda","valor_movimento","valor_minhas_vendas"]
        st.metric("Quantidade", len(nao_rel))
        st.dataframe(nao_rel.sort_values(["Vendedor","Origem","numero_venda"])[cols], use_container_width=True, height=380)
    with tabs[3]:
        st.dataframe(merged_view.sort_values(["Vendedor","status","numero_venda"]), use_container_width=True, height=420)

    # Download Excel
    st.divider()
    st.subheader("📥 Exportar Excel")
    excel_bytes = to_excel_bytes(merged)
    st.download_button(
        label="Baixar comparacao_vendas.xlsx",
        data=excel_bytes,
        file_name="comparacao_vendas.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

else:
    st.info("Envie os dois arquivos para iniciar a comparação.")
