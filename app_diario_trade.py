import io
import pandas as pd
import plotly.express as px
import streamlit as st

# Configuração da página
st.set_page_config(page_title="Diário de Trade - Profit", layout="wide")


def encontrar_linha_cabecalho(conteudo_texto):
    linhas = conteudo_texto.splitlines()
    for i, linha in enumerate(linhas):
        if "Ativo" in linha and (
            "Abertura" in linha or "Preço Compra" in linha
        ):
            return i
    return 0


def limpar_numero(valor):
    if pd.isna(valor) or str(valor).strip() in ["", "-"]:
        return 0.0
    texto = str(valor).replace("R$", "").replace("%", "").strip()
    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
        texto = texto.replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return 0.0


def processar_csv_profit(arquivo_carregado):
    conteudo_bytes = arquivo_carregado.getvalue()
    try:
        texto = conteudo_bytes.decode("latin1")
    except UnicodeDecodeError:
        texto = conteudo_bytes.decode("utf-8", errors="replace")

    linha_inicio = encontrar_linha_cabecalho(texto)

    df = pd.read_csv(
        io.StringIO(texto),
        sep=";",
        skiprows=linha_inicio,
        on_bad_lines="skip",
    )
    df.columns = [c.strip() for c in df.columns]
    df = df[
        df["Ativo"].notna() & (df["Ativo"].astype(str).str.strip() != "")
    ].copy()

    col_ativo = next((c for c in df.columns if "Ativo" in c), None)
    col_abertura = next((c for c in df.columns if "Abertura" in c), None)
    col_fechamento = next((c for c in df.columns if "Fechamento" in c), None)
    col_tempo = next(
        (c for c in df.columns if "Tempo" in c or "Duração" in c), None
    )
    col_qtd = next(
        (c for c in df.columns if "Qtd" in c or "Quantidade" in c), None
    )
    col_lado = next((c for c in df.columns if "Lado" in c or "Tipo" in c), None)
    col_p_compra = next(
        (c for c in df.columns if "Preço Compra" in c or "Compra" in c), None
    )
    col_p_venda = next(
        (c for c in df.columns if "Preço Venda" in c or "Venda" in c), None
    )
    col_res_op = next(
        (
            c
            for c in df.columns
            if "Res. Operação" in c or ("Resultado" in c and "%" not in c)
        ),
        None,
    )

    dados = pd.DataFrame()
    dados["Ativo"] = df[col_ativo].astype(str).str.strip()
    dados["Abertura"] = (
        df[col_abertura].astype(str).str.strip() if col_abertura else ""
    )
    dados["Fechamento"] = (
        df[col_fechamento].astype(str).str.strip() if col_fechamento else ""
    )
    dados["Data"] = dados["Abertura"].apply(
        lambda x: x.split(" ")[0] if " " in x else x
    )
    dados["Duração"] = (
        df[col_tempo].astype(str).str.strip() if col_tempo else ""
    )
    dados["Direção"] = (
        df[col_lado].astype(str).str.strip() if col_lado else "Trade"
    )
    dados["Qtd"] = df[col_qtd].apply(limpar_numero) if col_qtd else 0
    dados["Preço Compra"] = (
        df[col_p_compra].apply(limpar_numero) if col_p_compra else 0.0
    )
    dados["Preço Venda"] = (
        df[col_p_venda].apply(limpar_numero) if col_p_venda else 0.0
    )
    dados["Resultado"] = (
        df[col_res_op].apply(limpar_numero) if col_res_op else 0.0
    )
    dados["Status"] = dados["Resultado"].apply(
        lambda x: "Gain" if x > 0 else ("Loss" if x < 0 else "Zero a Zero")
    )

    return dados


# ==========================================
# INTERFACE DO SITE
# ==========================================
st.title("📈 Meu Diário de Trade")
st.markdown(
    "Arraste o arquivo **CSV exportado do Profit** na barra lateral para analisar suas operações."
)

# Barra lateral para upload e filtros
with st.sidebar:
    st.header("1. Importar Dados")
    arquivos_csv = st.file_uploader(
        "Selecione um ou mais arquivos CSV do Profit",
        type=["csv"],
        accept_multiple_files=True,
    )

if arquivos_csv:
    # Junta todos os arquivos enviados em uma única tabela
    lista_dfs = [processar_csv_profit(arq) for arq in arquivos_csv]
    df_total = pd.concat(lista_dfs, ignore_index=True).drop_duplicates()

    # Filtros na barra lateral
    with st.sidebar:
        st.header("2. Filtros")
        ativos_disponiveis = ["Todos"] + sorted(
            df_total["Ativo"].unique().tolist()
        )
        ativo_selecionado = st.selectbox("Filtrar por Ativo", ativos_disponiveis)

    if ativo_selecionado != "Todos":
        df_filtrado = df_total[df_total["Ativo"] == ativo_selecionado].copy()
    else:
        df_filtrado = df_total.copy()

    # ==========================================
    # MÉTRICAS PRINCIPAIS (KPIs)
    # ==========================================
    resultado_total = df_filtrado["Resultado"].sum()
    total_trades = len(df_filtrado)
    gains = len(df_filtrado[df_filtrado["Status"] == "Gain"])
    losses = len(df_filtrado[df_filtrado["Status"] == "Loss"])
    win_rate = (gains / total_trades * 100) if total_trades > 0 else 0

    media_gain = (
        df_filtrado[df_filtrado["Resultado"] > 0]["Resultado"].mean()
        if gains > 0
        else 0
    )
    media_loss = (
        abs(df_filtrado[df_filtrado["Resultado"] < 0]["Resultado"].mean())
        if losses > 0
        else 0
    )
    payoff = (media_gain / media_loss) if media_loss > 0 else 0

    col1, col2, col3, col4, col5 = st.columns(5)
    col1.metric("Resultado Líquido", f"R$ {resultado_total:,.2f}")
    col2.metric("Total de Trades", total_trades)
    col3.metric("Win Rate (Acerto)", f"{win_rate:.1f}%")
    col4.metric("Payoff", f"{payoff:.2f}x")
    col5.metric("Gains / Losses", f"{gains} / {losses}")

    st.divider()

    # ==========================================
    # AGRUPAMENTO POR DIA E GRÁFICOS
    # ==========================================
    resumo_diario = (
        df_filtrado.groupby("Data", sort=False)
        .agg(
            Trades=("Resultado", "count"),
            Gains=("Status", lambda x: (x == "Gain").sum()),
            Losses=("Status", lambda x: (x == "Loss").sum()),
            Resultado_Dia=("Resultado", "sum"),
        )
        .reset_index()
    )

    resumo_diario["Saldo_Acumulado"] = resumo_diario["Resultado_Dia"].cumsum()

    graf1, graf2 = st.columns(2)

    with graf1:
        st.subheader("Curva de Patrimônio (Acumulado)")
        fig_linha = px.line(
            resumo_diario,
            x="Data",
            y="Saldo_Acumulado",
            markers=True,
            labels={"Saldo_Acumulado": "Saldo (R$)", "Data": "Dia"},
        )
        fig_linha.update_traces(line_color="#00CC96", line_width=3)
        st.plotly_chart(fig_linha, use_container_width=True)

    with graf2:
        st.subheader("Resultado por Dia (R$)")
        cores = [
            "#00CC96" if val >= 0 else "#EF553B"
            for val in resumo_diario["Resultado_Dia"]
        ]
        fig_barras = px.bar(
            resumo_diario,
            x="Data",
            y="Resultado_Dia",
            labels={"Resultado_Dia": "Resultado (R$)", "Data": "Dia"},
        )
        fig_barras.update_traces(marker_color=cores)
        st.plotly_chart(fig_barras, use_container_width=True)

    # ==========================================
    # ABAS DE TABELAS DETALHADAS
    # ==========================================
    aba_diario, aba_trades = st.tabs(
        ["📅 Resumo Diário", "📋 Todas as Operações"]
    )

    with aba_diario:
        st.dataframe(resumo_diario, use_container_width=True, hide_index=True)

    with aba_trades:
        st.dataframe(df_filtrado, use_container_width=True, hide_index=True)

else:
    st.info(
        "👈 Use o menu à esquerda para carregar o seu arquivo `operacoes_profit.csv`."
    )
