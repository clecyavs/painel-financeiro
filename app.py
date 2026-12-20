import streamlit as st
import pandas as pd
import unicodedata
from io import BytesIO

st.set_page_config(page_title="Painel Financeiro", page_icon="📊", layout="wide")
st.markdown("""
<style>
div[data-testid="stMetricValue"] {
    font-size: 1.05rem !important;
    white-space: normal !important;
    overflow-wrap: anywhere !important;
}
div[data-testid="stMetricLabel"] {font-size: .78rem !important;}
</style>
""", unsafe_allow_html=True)

st.title("📊 Painel Financeiro")
st.caption("Importe uma planilha Excel para analisar despesas, pagamentos, fornecedores e sócios.")
st.info(
    "Cada análise considera uma aba por vez. Se o arquivo tiver várias abas, "
    "selecione qual loja deseja analisar. Os dados são processados durante a sessão "
    "e não são gravados em uma base própria pelo aplicativo."
)
uploaded = st.file_uploader("Selecione a planilha da loja", type=["xlsx", "xls"])


def money(value):
    try:
        value = float(value)
        return f"R$ {value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except (TypeError, ValueError):
        return "R$ 0,00"


def normalize_key(value):
    value = unicodedata.normalize("NFKD", str(value))
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    return " ".join(value.strip().casefold().replace("_", " ").split())


def normalize_headers(frame):
    frame = frame.copy()
    frame.columns = [str(c).strip() for c in frame.columns]
    return frame


def find_col(frame, candidates):
    lookup = {normalize_key(c): c for c in frame.columns}
    for candidate in candidates:
        key = normalize_key(candidate)
        if key in lookup:
            return lookup[key]
    return None


def normalize_text(series):
    return (
        series.fillna("")
        .astype(str)
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
        .str.upper()
    )


def to_num(series):
    """Converte números do Excel e valores no padrão brasileiro para número."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0).round(2)

    values = series.fillna("").astype(str).str.strip()
    values = values.str.replace("R$", "", regex=False).str.replace(" ", "", regex=False)
    # Quando há vírgula, considera ponto como separador de milhar e vírgula decimal.
    has_comma = values.str.contains(",", regex=False)
    values.loc[has_comma] = (
        values.loc[has_comma]
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )
    # Sem vírgula, mantém ponto como separador decimal.
    return pd.to_numeric(values, errors="coerce").fillna(0).round(2)


def classify(frame, name_col, cc_col):
    name = normalize_text(frame[name_col]) if name_col else pd.Series("", index=frame.index)
    cc = normalize_text(frame[cc_col]) if cc_col else pd.Series("", index=frame.index)

    result = pd.Series("Outros", index=frame.index, dtype="object")
    mapping = {
        "DESPESA": "Despesas fixas",
        "DESPESA EXTRA": "Despesas extras",
        "DESPESA MESES ANTERIORES": "Despesas de meses anteriores",
        "DÍVIDAS ANTIGAS": "Dívidas antigas",
        "DIVIDAS ANTIGAS": "Dívidas antigas",
    }
    for key, label in mapping.items():
        result.loc[name == key] = label

    # Aceita singular/plural e pequenas variações no texto do centro de custo.
    result.loc[cc.str.contains(r"\bFORNECEDOR(?:ES)?\b", regex=True, na=False)] = "Fornecedores"
    result.loc[cc.str.contains(r"\bACIONISTAS?\b", regex=True, na=False)] = "Sócios"
    return result


def daily_chart(frame, date_col, title):
    if frame.empty:
        st.info("Não há registros neste período para montar o gráfico.")
        return
    daily = (
        frame.assign(_dia=frame[date_col].dt.strftime("%d/%m/%Y"))
        .groupby("_dia")
        .agg(Valor=("_valor", "sum"), **{"Valor pago": ("_pago", "sum")})
    )
    st.subheader(title)
    st.bar_chart(daily, use_container_width=True)


def metrics_block(title, subset):
    a, b, c = st.columns(3)
    a.metric(f"{title} — lançado", money(subset["_valor"].sum()))
    b.metric(f"{title} — pago", money(subset["_pago"].sum()))
    c.metric(f"{title} — pendente", money(subset["_saldo"].sum()))


if uploaded is None:
    st.markdown("### Como funciona")
    st.write(
        "1. Envie um arquivo Excel. 2. Selecione a aba da loja, se houver mais de uma. "
        "3. Confira os indicadores e use os filtros de datas e as pesquisas."
    )
    st.stop()

try:
    workbook = pd.read_excel(uploaded, sheet_name=None)
except Exception as error:
    st.error(f"Não foi possível ler o arquivo Excel. Detalhe: {error}")
    st.stop()

sheet_names = list(workbook.keys())
if not sheet_names:
    st.error("O arquivo não contém abas para leitura.")
    st.stop()

if len(sheet_names) > 1:
    selected_sheet = st.selectbox("Selecione a aba da loja para analisar", sheet_names)
else:
    selected_sheet = sheet_names[0]
    st.caption(f"Aba analisada: {selected_sheet}")

df = normalize_headers(workbook[selected_sheet])
name_col = find_col(df, ["Nome"])
value_col = find_col(df, ["Valor"])
paid_col = find_col(df, ["Valor Pago", "Valor Pago "])
cc_col = find_col(
    df,
    [
        "C. Custos Nível 1",
        "C. Custos Nivel 1",
        "Centro de Custo Nível 1",
        "Centro de Custo Nivel 1",
        "Centro de Custos Nível 1",
        "Centro de Custos Nivel 1",
    ],
)
payment_date_col = find_col(df, ["Data Pagamento", "Data de Pagamento"])
entry_date_col = find_col(df, ["Data Entrada", "Data de Entrada"])
history_col = find_col(df, ["Histórico", "Historico"])

missing = [
    label
    for label, col in [("Nome", name_col), ("Valor", value_col), ("Valor Pago", paid_col)]
    if col is None
]
if missing:
    st.error("A planilha não contém as colunas obrigatórias: " + ", ".join(missing))
    st.write("Colunas encontradas:", list(df.columns))
    st.stop()

df["_valor"] = to_num(df[value_col])
df["_pago"] = to_num(df[paid_col])
df["_nome_norm"] = normalize_text(df[name_col])
df["_centro_norm"] = normalize_text(df[cc_col]) if cc_col else ""
df["_categoria"] = classify(df, name_col, cc_col)

# Regra especial de fornecedores:
# cada nota tem seu próprio saldo; excedente de uma nota não reduz a dívida de outra.
df["_saldo_bruto"] = (df["_valor"] - df["_pago"]).round(2)
supplier_mask = df["_categoria"].eq("Fornecedores")
df["_saldo"] = df["_saldo_bruto"]
df.loc[supplier_mask, "_saldo"] = (
    df.loc[supplier_mask, "_saldo_bruto"].clip(lower=0).round(2)
)
df["_excedente_pagamento"] = 0.0
df.loc[supplier_mask, "_excedente_pagamento"] = (
    df.loc[supplier_mask, "_pago"] - df.loc[supplier_mask, "_valor"]
).clip(lower=0).round(2)

st.success(
    f"Planilha carregada: {len(df):,} registros | {len(df.columns):,} colunas"
    .replace(",", ".")
)

st.header("1. Visão geral")
st.caption(
    "Os indicadores são calculados conforme a classificação. Para fornecedores, "
    "o saldo pendente é calculado nota a nota e nunca fica negativo."
)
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
    for col, (label, category) in zip(cols, groups[i:i + 2]):
        with col:
            metrics_block(label, df[df["_categoria"] == category])

suppliers = df[df["_categoria"] == "Fornecedores"].copy()
if not suppliers.empty:
    excess_total = suppliers["_excedente_pagamento"].sum()
    if excess_total > 0:
        st.caption(
            f"Pagamentos excedentes identificados em notas de fornecedores: "
            f"{money(excess_total)}. Esses excedentes não são abatidos de outras notas."
        )

st.header("2. Situação dos pagamentos")
status_df = df.copy()
status_df["_situacao"] = "Pendente"
status_df.loc[
    (status_df["_pago"] > 0) & (status_df["_pago"] < status_df["_valor"]),
    "_situacao",
] = "Parcial"
status_df.loc[
    (status_df["_valor"] > 0) & (status_df["_pago"] >= status_df["_valor"]),
    "_situacao",
] = "Pago"
status_df.loc[
    (status_df["_valor"] <= 0) & (status_df["_pago"] > 0),
    "_situacao",
] = "Pago"

tabela_status = (
    status_df.groupby("_situacao", dropna=False)
    .agg(
        Registros=("_situacao", "size"),
        Valor_lancado=("_valor", "sum"),
        Valor_pago=("_pago", "sum"),
        Saldo=("_saldo", "sum"),
    )
    .reset_index()
    .rename(
        columns={
            "_situacao": "Situação",
            "Valor_lancado": "Valor lançado",
            "Valor_pago": "Valor pago",
        }
    )
)
for column in ["Valor lançado", "Valor pago", "Saldo"]:
    tabela_status[column] = tabela_status[column].apply(money)
st.dataframe(tabela_status, use_container_width=True, hide_index=True)

st.header("3. Análise por Data de Pagamento")
if payment_date_col:
    pay = df.copy()
    pay[payment_date_col] = pd.to_datetime(
        pay[payment_date_col], errors="coerce", dayfirst=True
    )
    valid_dates = pay[payment_date_col].dropna()
    if not valid_dates.empty:
        c1, c2 = st.columns(2)
        start = c1.date_input(
            "Data inicial do pagamento", value=valid_dates.min().date(), key="pay_start"
        )
        end = c2.date_input(
            "Data final do pagamento", value=valid_dates.max().date(), key="pay_end"
        )
        if start > end:
            st.warning("A data inicial não pode ser posterior à data final.")
        else:
            selected = pay[pay[payment_date_col].dt.date.between(start, end)].copy()
            supplier_names = sorted(
                selected.loc[selected["_categoria"] == "Fornecedores", "_nome_norm"]
                .replace("", pd.NA)
                .dropna()
                .unique()
                .tolist()
            )
            chosen_suppliers = st.multiselect(
                "Filtrar fornecedores (opcional)",
                supplier_names,
                key="pay_suppliers",
            )
            if chosen_suppliers:
                selected = selected[
                    (selected["_categoria"] != "Fornecedores")
                    | selected["_nome_norm"].isin(chosen_suppliers)
                ].copy()
            selected["_diferenca"] = (selected["_pago"] - selected["_valor"]).round(2)
            a, b, c = st.columns(3)
            a.metric("Valor lançado no período", money(selected["_valor"].sum()))
            b.metric("Valor pago no período", money(selected["_pago"].sum()))
            c.metric("Saldo pendente", money(selected["_saldo"].sum()))
            st.caption(f"{len(selected)} registros com Data de Pagamento no período.")
            daily_chart(selected, payment_date_col, "Valores por dia de pagamento")
            cols = [
                c for c in [name_col, value_col, paid_col, payment_date_col, history_col, cc_col]
                if c and c in selected.columns
            ]
            details = selected[cols].copy()
            details["Saldo pendente"] = selected["_saldo"].apply(money)
            details["Excedente pago"] = selected["_excedente_pagamento"].apply(money)
            st.dataframe(details, use_container_width=True, hide_index=True)
    else:
        st.info("Não há datas de pagamento preenchidas nesta planilha.")
else:
    st.warning("A coluna Data Pagamento não foi encontrada.")

st.header("4. Análise por Data de Entrada")
if entry_date_col:
    ent = df.copy()
    ent[entry_date_col] = pd.to_datetime(
        ent[entry_date_col], errors="coerce", dayfirst=True
    )
    valid_dates = ent[entry_date_col].dropna()
    if not valid_dates.empty:
        c1, c2 = st.columns(2)
        start_e = c1.date_input(
            "Data inicial da entrada", value=valid_dates.min().date(), key="entry_start"
        )
        end_e = c2.date_input(
            "Data final da entrada", value=valid_dates.max().date(), key="entry_end"
        )
        if start_e > end_e:
            st.warning("A data inicial não pode ser posterior à data final.")
        else:
            selected_e = ent[
                ent[entry_date_col].dt.date.between(start_e, end_e)
            ].copy()
            supplier_names_e = sorted(
                selected_e.loc[
                    selected_e["_categoria"] == "Fornecedores", "_nome_norm"
                ].replace("", pd.NA).dropna().unique().tolist()
            )
            chosen_suppliers_e = st.multiselect(
                "Filtrar fornecedores (opcional)",
                supplier_names_e,
                key="entry_suppliers",
            )
            if chosen_suppliers_e:
                selected_e = selected_e[
                    (selected_e["_categoria"] != "Fornecedores")
                    | selected_e["_nome_norm"].isin(chosen_suppliers_e)
                ].copy()
            a, b, c = st.columns(3)
            a.metric("Valor lançado no período", money(selected_e["_valor"].sum()))
            b.metric("Valor pago no período", money(selected_e["_pago"].sum()))
            c.metric("Saldo pendente", money(selected_e["_saldo"].sum()))
            st.caption(f"{len(selected_e)} registros com Data de Entrada no período.")
            daily_chart(selected_e, entry_date_col, "Valores por dia de entrada")
            cols = [
                c for c in [
                    name_col, value_col, paid_col, entry_date_col, history_col, cc_col
                ]
                if c and c in selected_e.columns
            ]
            details_e = selected_e[cols].copy()
            details_e["Saldo pendente"] = selected_e["_saldo"].apply(money)
            details_e["Excedente pago"] = selected_e["_excedente_pagamento"].apply(money)
            st.dataframe(details_e, use_container_width=True, hide_index=True)
    else:
        st.info("Não há datas de entrada preenchidas nesta planilha.")
else:
    st.warning("A coluna Data Entrada não foi encontrada.")

st.header("5. Descritivos por categoria")
for label, category in [
    ("Despesas extras", "Despesas extras"),
    ("Despesas de meses anteriores", "Despesas de meses anteriores"),
    ("Dívidas antigas", "Dívidas antigas"),
]:
    with st.expander(label):
        subset = df[df["_categoria"] == category].copy()
        if subset.empty:
            st.info("Esta categoria não aparece nesta planilha.")
        else:
            cols = [
                c for c in [
                    name_col, value_col, paid_col, history_col, "Vencimento", entry_date_col
                ]
                if c and c in subset.columns
            ]
            details = subset[cols].copy()
            details["Saldo pendente"] = subset["_saldo"].apply(money)
            st.dataframe(details, use_container_width=True, hide_index=True)
            st.write(
                f"**Total lançado:** {money(subset['_valor'].sum())} | "
                f"**Total pago:** {money(subset['_pago'].sum())} | "
                f"**Pendente:** {money(subset['_saldo'].sum())}"
            )

with st.expander("Detalhamento de fornecedores"):
    if suppliers.empty:
        st.info("Não foram encontrados registros classificados como fornecedores.")
    else:
        supplier_options = sorted(
            suppliers["_nome_norm"].replace("", pd.NA).dropna().unique().tolist()
        )
        selected_names = st.multiselect(
            "Selecione um ou mais fornecedores",
            supplier_options,
            key="supplier_detail_filter",
        )
        supplier_details = suppliers.copy()
        if selected_names:
            supplier_details = supplier_details[
                supplier_details["_nome_norm"].isin(selected_names)
            ]
        a, b, c = st.columns(3)
        a.metric("Total lançado", money(supplier_details["_valor"].sum()))
        b.metric("Total pago", money(supplier_details["_pago"].sum()))
        c.metric("Total a pagar", money(supplier_details["_saldo"].sum()))
        detail_cols = [
            c for c in [
                name_col, value_col, paid_col, "Vencimento",
                payment_date_col, entry_date_col, history_col, cc_col
            ]
            if c and c in supplier_details.columns
        ]
        supplier_table = supplier_details[detail_cols].copy()
        supplier_table["Saldo individual"] = supplier_details["_saldo"].apply(money)
        supplier_table["Excedente pago"] = supplier_details[
            "_excedente_pagamento"
        ].apply(money)
        st.dataframe(supplier_table, use_container_width=True, hide_index=True)

st.header("6. Pesquisa por Nome")
query = st.text_input(
    "Digite um nome ou parte do nome (coluna Nome)",
    placeholder="Ex.: DESPESA, DBC COMERCIO...",
)
if query.strip():
    result = df[
        df["_nome_norm"].str.contains(query.strip().upper(), regex=False, na=False)
    ].copy()
    if result.empty:
        st.warning("Nenhum registro encontrado.")
    else:
        a, b, c = st.columns(3)
        a.metric("Valor lançado", money(result["_valor"].sum()))
        b.metric("Valor pago", money(result["_pago"].sum()))
        c.metric("Saldo pendente", money(result["_saldo"].sum()))
        cols = [
            c for c in [
                name_col, value_col, paid_col, "Vencimento",
                payment_date_col, entry_date_col, history_col, cc_col
            ]
            if c and c in result.columns
        ]
        details = result[cols].copy()
        details["Saldo pendente"] = result["_saldo"].apply(money)
        details["Excedente pago"] = result["_excedente_pagamento"].apply(money)
        st.dataframe(details, use_container_width=True, hide_index=True)

st.header("7. Exportar análise")
export_df = df.drop(
    columns=[
        "_valor", "_pago", "_saldo", "_saldo_bruto", "_nome_norm",
        "_centro_norm", "_categoria", "_excedente_pagamento"
    ],
    errors="ignore",
).copy()
export_df["Saldo pendente"] = df["_saldo"]
export_df["Excedente pago"] = df["_excedente_pagamento"]
buffer = BytesIO()
with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
    export_df.to_excel(writer, index=False, sheet_name="Analise")

st.download_button(
    "📥 Baixar planilha com saldo pendente",
    data=buffer.getvalue(),
    file_name="painel_financeiro_analise.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
