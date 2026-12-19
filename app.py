import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Painel Financeiro", page_icon="📊", layout="wide")
st.markdown("""
<style>
div[data-testid="stMetricValue"] {
    font-size: 1.15rem !important;
}
div[data-testid="stMetricLabel"] {
    font-size: 0.75rem !important;
}
</style>
""", unsafe_allow_html=True)

st.title("📊 Painel Financeiro")
st.caption("Importe uma planilha Excel para analisar despesas, pagamentos, fornecedores e sócios.")

st.info("Cada análise considera uma planilha por vez. Ao importar outro arquivo, a análise anterior desta sessão é substituída. Os dados são processados durante a sessão e não são gravados em uma base própria pelo aplicativo.")

uploaded = st.file_uploader("Selecione a planilha da loja", type=["xlsx", "xls"])

def money(v):
    try:
        return f"R$ {float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "R$ 0,00"

def normalize_headers(frame):
    frame = frame.copy()
    frame.columns = [str(c).strip() for c in frame.columns]
    return frame

def find_col(frame, candidates):
    lookup = {str(c).strip().casefold(): c for c in frame.columns}
    for candidate in candidates:
        if candidate.casefold() in lookup:
            return lookup[candidate.casefold()]
    return None

def normalize_text(series):
    return series.fillna("").astype(str).str.strip().str.upper()

def to_num(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0)
    s = series.fillna("").astype(str).str.strip()
    s = s.str.replace("R$", "", regex=False).str.replace(" ", "", regex=False)
    # Trata valores no padrão brasileiro e também números já no padrão decimal.
    s = s.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
    return pd.to_numeric(s, errors="coerce").fillna(0)

def classify(frame, name_col, cc_col):
    name = normalize_text(frame[name_col]) if name_col else pd.Series([""] * len(frame), index=frame.index)
    cc = normalize_text(frame[cc_col]) if cc_col else pd.Series([""] * len(frame), index=frame.index)
    result = pd.Series("Outros", index=frame.index, dtype="object")
    # Regra confirmada: Nome classifica despesas; Centro de Custo Nível 1 só classifica fornecedores e acionistas.
    mapping = {
        "DESPESA": "Despesas fixas",
        "DESPESA EXTRA": "Despesas extras",
        "DESPESA MESES ANTERIORES": "Despesas de meses anteriores",
        "DÍVIDAS ANTIGAS": "Dívidas antigas",
        "DIVIDAS ANTIGAS": "Dívidas antigas",
    }
    for key, label in mapping.items():
        result.loc[name == key] = label
    result.loc[cc == "FORNECEDORES"] = "Fornecedores"
    result.loc[cc == "ACIONISTAS"] = "Sócios"
    return result

if uploaded is None:
    st.markdown("### Como funciona")
    st.write("1. Envie um arquivo Excel.  2. Confira os indicadores.  3. Use os filtros de datas e a pesquisa por Nome.")
    st.stop()

try:
    raw = pd.read_excel(uploaded)
except Exception as e:
    st.error(f"Não foi possível ler o arquivo. Verifique se é uma planilha Excel válida. Detalhe: {e}")
    st.stop()

df = normalize_headers(raw)
name_col = find_col(df, ["Nome"])
value_col = find_col(df, ["Valor"])
paid_col = find_col(df, ["Valor Pago"])
cc_col = find_col(df, ["C. Custos Nível 1", "Centro de Custo Nível 1", "Centro de Custo Nivel 1"])
payment_date_col = find_col(df, ["Data Pagamento"])
entry_date_col = find_col(df, ["Data Entrada"])
history_col = find_col(df, ["Histórico", "Historico"])

missing = []
for label, col in [("Nome", name_col), ("Valor", value_col), ("Valor Pago", paid_col)]:
    if col is None:
        missing.append(label)
if missing:
    st.error("A planilha não contém as colunas obrigatórias: " + ", ".join(missing))
    st.write("Colunas encontradas:", list(df.columns))
    st.stop()

df["_valor"] = to_num(df[value_col])
df["_pago"] = to_num(df[paid_col])
df["_saldo"] = df["_valor"] - df["_pago"]
df["_nome_norm"] = normalize_text(df[name_col])
df["_centro_norm"] = normalize_text(df[cc_col]) if cc_col else ""
df["_categoria"] = classify(df, name_col, cc_col)

st.success(f"Planilha carregada: {len(df):,} registros | {len(df.columns):,} colunas".replace(",", "."))

def metrics_block(title, subset):
    total = subset["_valor"].sum()
    paid = subset["_pago"].sum()
    pending = subset["_saldo"].sum()
    a, b, c = st.columns(3)
    a.metric(f"{title} — lançado", money(total))
    b.metric(f"{title} — pago", money(paid))
    c.metric(f"{title} — pendente", money(pending))

st.header("1. Visão geral")
st.caption("Os indicadores de cada grupo são calculados separadamente, conforme as regras de classificação definidas.")
groups = [
    ("Despesas fixas (Nome = DESPESA)", "Despesas fixas"),
    ("Despesas extras", "Despesas extras"),
    ("Despesas de meses anteriores", "Despesas de meses anteriores"),
    ("Dívidas antigas", "Dívidas antigas"),
    ("Fornecedores", "Fornecedores"),
    ("Sócios / acionistas", "Sócios"),
]
for i in range(0, len(groups), 2):
    cols = st.columns(2)
    for col, (label, category) in zip(cols, groups[i:i+2]):
        with col:
            metrics_block(label, df[df["_categoria"] == category])

st.header("2. Situação dos pagamentos")
status_df = df.copy()
status_df["_situacao"] = "Pendente"
status_df.loc[(status_df["_pago"] > 0) & (status_df["_pago"] < status_df["_valor"]), "_situacao"] = "Parcial"
status_df.loc[(status_df["_valor"] > 0) & (status_df["_pago"] >= status_df["_valor"]), "_situacao"] = "Pago"
status_df.loc[(status_df["_valor"] <= 0) & (status_df["_pago"] > 0), "_situacao"] = "Pago"
tabela_status = (
    status_df.groupby("_situacao", dropna=False)
    .agg(
        Registros=("_situacao", "size"),
        **{
            "Valor lançado": ("_valor", "sum"),
            "Valor pago": ("_pago", "sum"),
            "Saldo": ("_saldo", "sum")
        }
    )
    .reset_index()
)

st.dataframe(
    tabela_status = (
    status_df.groupby("_situacao", dropna=False)
    .agg(
        Registros=("_situacao", "size"),
        **{
            "Valor lançado": ("_valor", "sum"),
            "Valor pago": ("_pago", "sum"),
            "Saldo": ("_saldo", "sum")
        }
    )
    .reset_index()
)

st.dataframe(
    tabela_status.style.format({
        "Valor lançado": money,
        "Valor pago": money,
        "Saldo": money
    }),
    use_container_width=True,
    hide_index=True
)

st.header("3. Análise por Data de Pagamento")
if payment_date_col:
    pay = df.copy()
    pay[payment_date_col] = pd.to_datetime(pay[payment_date_col], errors="coerce")
    valid_dates = pay[payment_date_col].dropna()
    if not valid_dates.empty:
        min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
        c1, c2 = st.columns(2)
        start = c1.date_input("Data inicial do pagamento", value=min_d, key="pay_start")
        end = c2.date_input("Data final do pagamento", value=max_d, key="pay_end")
        if start > end:
            st.warning("A data inicial não pode ser posterior à data final.")
        else:
            selected = pay[pay[payment_date_col].dt.date.between(start, end)].copy()
            selected["_diferenca"] = selected["_pago"] - selected["_valor"]
            st.metric("Soma de Valor Pago - Valor no período", money(selected["_diferenca"].sum()))
            st.caption(f"{len(selected)} registros com Data de Pagamento no período.")
            st.subheader("Evolução dos valores por dia")

grafico_pagamento = (
    selected.groupby(selected[payment_date_col].dt.date)
    .agg(
        Valor=("_valor", "sum"),
        **{"Valor Pago": ("_pago", "sum")}
    )
    .sort_index()
)

if not grafico_pagamento.empty:
    st.bar_chart(grafico_pagamento)
            show_cols = [c for c in [name_col, value_col, paid_col, payment_date_col, history_col] if c]
            st.dataframe(selected[show_cols].assign(**{"Diferença (Pago - Valor)": selected["_diferenca"]}), use_container_width=True, hide_index=True)
    else:
        st.info("Não há datas de pagamento preenchidas nesta planilha.")
else:
    st.warning("A coluna Data Pagamento não foi encontrada.")

st.header("4. Análise por Data Entrada")
if entry_date_col:
    ent = df.copy()
    ent[entry_date_col] = pd.to_datetime(ent[entry_date_col], errors="coerce")
    valid_dates = ent[entry_date_col].dropna()
    if not valid_dates.empty:
        c1, c2 = st.columns(2)
        start_e = c1.date_input("Data inicial da entrada", value=valid_dates.min().date(), key="entry_start")
        end_e = c2.date_input("Data final da entrada", value=valid_dates.max().date(), key="entry_end")
        if start_e > end_e:
            st.warning("A data inicial não pode ser posterior à data final.")
        else:
            selected_e = ent[ent[entry_date_col].dt.date.between(start_e, end_e)]
            st.metric("Total de Valor dos lançamentos no período", money(selected_e["_valor"].sum()))
            st.caption(f"{len(selected_e)} registros com Data Entrada no período.")
            st.subheader("Evolução dos lançamentos por dia")

grafico_entrada = (
    selected_e.groupby(selected_e[entry_date_col].dt.date)
    .agg(
        Valor=("_valor", "sum"),
        **{"Valor Pago": ("_pago", "sum")}
    )
    .sort_index()
)

if not grafico_entrada.empty:
    st.bar_chart(grafico_entrada)
            show_cols = [c for c in [name_col, value_col, paid_col, entry_date_col, history_col, cc_col] if c]
            st.dataframe(selected_e[show_cols], use_container_width=True, hide_index=True)
    else:
        st.info("Não há datas de entrada preenchidas nesta planilha.")
else:
    st.warning("A coluna Data Entrada não foi encontrada.")

st.header("5. Descritivos por categoria")
for label, category in [("Despesas extras", "Despesas extras"), ("Despesas de meses anteriores", "Despesas de meses anteriores"), ("Dívidas antigas", "Dívidas antigas")]:
    with st.expander(label):
        subset = df[df["_categoria"] == category].copy()
        if subset.empty:
            st.info("Esta categoria não aparece nesta planilha.")
        else:
            cols = [c for c in [name_col, value_col, paid_col, history_col, "Vencimento", entry_date_col] if c and c in subset.columns]
            st.dataframe(subset[cols].assign(**{"Saldo pendente": subset["_saldo"]}), use_container_width=True, hide_index=True)
            st.write(f"**Total lançado:** {money(subset['_valor'].sum())}  |  **Total pago:** {money(subset['_pago'].sum())}  |  **Pendente:** {money(subset['_saldo'].sum())}")

st.header("6. Pesquisa por Nome")
query = st.text_input("Digite um nome ou parte do nome (coluna Nome)", placeholder="Ex.: DESPESA, DBC COMERCIO...")
if query.strip():
    result = df[df["_nome_norm"].str.contains(query.strip().upper(), regex=False, na=False)].copy()
    if result.empty:
        st.warning("Nenhum registro encontrado.")
    else:
        a, b, c = st.columns(3)
        a.metric("Valor lançado", money(result["_valor"].sum()))
        b.metric("Valor pago", money(result["_pago"].sum()))
        c.metric("Saldo pendente", money(result["_saldo"].sum()))
        cols = [c for c in [name_col, value_col, paid_col, "Vencimento", payment_date_col, entry_date_col, history_col, cc_col] if c and c in result.columns]
        st.dataframe(result[cols].assign(**{"Saldo pendente": result["_saldo"]}), use_container_width=True, hide_index=True)

st.header("7. Exportar análise")
export_df = df.drop(columns=["_valor", "_pago", "_saldo", "_nome_norm", "_centro_norm", "_categoria"], errors="ignore").copy()
export_df["Saldo pendente"] = df["_saldo"]
buffer = BytesIO()
with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
    export_df.to_excel(writer, index=False, sheet_name="Analise")
st.download_button("📥 Baixar planilha com saldo pendente", data=buffer.getvalue(), file_name="painel_financeiro_analise.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
