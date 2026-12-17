import io
import pandas as pd
import streamlit as st

st.title("CONCILIA FISCAL")

# Visual mais limpo nos cards de indicadores
st.markdown("""
    <style>
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 5px solid #F26522;
        padding: 12px 16px;
        border-radius: 8px;
        box-shadow: 0 1px 3px rgba(27, 50, 128, 0.08);
    }
    h1 {
        color: #1B3280 !important;
        font-weight: 800 !important;
        letter-spacing: 0.5px;
    }
    </style>
""", unsafe_allow_html=True)

CFOPS_ESPECIAIS = {"5932", "6932"}
SEM_COLUNA = "— Não informar —"

def ler_arquivo(arquivo, linha_cabecalho=1):
    header_idx = max(0, linha_cabecalho - 1)
    nome = arquivo.name.lower()
    if nome.endswith(".csv"):
        try:
            df = pd.read_csv(arquivo, sep=";", decimal=",", header=header_idx, encoding="latin-1")
            if df.shape[1] == 1:
                arquivo.seek(0)
                df = pd.read_csv(arquivo, sep=",", header=header_idx, encoding="utf-8")
        except Exception:
            arquivo.seek(0)
            df = pd.read_csv(arquivo, sep=",", header=header_idx)
    else:
        df = pd.read_excel(arquivo, header=header_idx)
    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how="all")

def converter_moeda_br(serie):
    if pd.api.types.is_numeric_dtype(serie):
        return pd.to_numeric(serie, errors="coerce").fillna(0.0)
    limpa = (
        serie.astype(str)
        .str.replace("R$", "", regex=False)
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.strip()
    )
    return pd.to_numeric(limpa, errors="coerce").fillna(0.0)

def converter_para_excel(df_completo, df_pendencias, df_resumo, modo="completo"):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        if modo == "completo":
            df_completo.to_excel(writer, index=False, sheet_name="Conciliacao_Completa")
            df_resumo.to_excel(writer, index=False, sheet_name="Resumo_Gerencial")
        elif modo == "pendencias":
            df_pendencias.to_excel(writer, index=False, sheet_name="Pendencias")
        elif modo == "resumo":
            df_resumo.to_excel(writer, index=False, sheet_name="Resumo_Gerencial")

        # Ajusta automaticamente a largura das colunas no Excel
        for aba in writer.sheets.values():
            for col in aba.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                aba.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)
    buffer.seek(0)
    return buffer

def limpar_texto(serie):
    return serie.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)

def conciliar_bases(df_frota, df_ctt, map_f, map_c, tolerancia):
    f = df_frota.copy().rename(columns={
        map_f["filial"]: "FILIAL",
        map_f["serie"]: "SERIE",
        map_f["numero"]: "NUMERO_CTE",
        map_f["frete"]: "FRETE_FROTA",
        map_f["icms"]: "ICMS_FROTA",
    })
    c = df_ctt.copy().rename(columns={
        map_c["filial"]: "FILIAL",
        map_c["serie"]: "SERIE",
        map_c["numero"]: "NUMERO_CTE",
        map_c["frete"]: "FRETE_CTT790",
        map_c["icms"]: "ICMS_CTT790",
    })

    f["CFOP_FROTA"] = limpar_texto(f[map_f["cfop"]]) if map_f["cfop"] != SEM_COLUNA else ""
    c["CFOP_CTT790"] = limpar_texto(c[map_c["cfop"]]) if map_c["cfop"] != SEM_COLUNA else ""

    if map_f["emissao"] != SEM_COLUNA:
        f["EMISSAO_FROTA"] = pd.to_datetime(f[map_f["emissao"]], errors="coerce").dt.strftime("%d/%m/%Y").fillna("")
    else:
        f["EMISSAO_FROTA"] = ""

    if map_c["emissao"] != SEM_COLUNA:
        c["EMISSAO_CTT790"] = pd.to_datetime(c[map_c["emissao"]], errors="coerce").dt.strftime("%d/%m/%Y").fillna("")
    else:
        c["EMISSAO_CTT790"] = ""

    for df in (f, c):
        df["FILIAL"] = limpar_texto(df["FILIAL"])
        df["SERIE"] = limpar_texto(df["SERIE"])
        df["NUMERO_CTE"] = limpar_texto(df["NUMERO_CTE"])
        df["CHAVE_CTE"] = df["FILIAL"] + "-" + df["SERIE"] + "-" + df["NUMERO_CTE"]

    for col in ["FRETE_FROTA", "ICMS_FROTA"]:
        f[col] = converter_moeda_br(f[col])
    for col in ["FRETE_CTT790", "ICMS_CTT790"]:
        c[col] = converter_moeda_br(c[col])

    f["DUPLICADO_FROTA"] = f.duplicated(subset=["CHAVE_CTE"], keep=False)
    c["DUPLICADO_CTT790"] = c.duplicated(subset=["CHAVE_CTE"], keep=False)

    f_agg = f.groupby(["CHAVE_CTE", "FILIAL", "SERIE", "NUMERO_CTE"], as_index=False).agg({
        "EMISSAO_FROTA": "first",
        "CFOP_FROTA": lambda x: "/".join(sorted(set(v for v in x if v and v != "nan"))),
        "FRETE_FROTA": "sum",
        "ICMS_FROTA": "sum",
        "DUPLICADO_FROTA": "max"
    })
    c_agg = c.groupby(["CHAVE_CTE"], as_index=False).agg({
        "EMISSAO_CTT790": "first",
        "CFOP_CTT790": lambda x: "/".join(sorted(set(v for v in x if v and v != "nan"))),
        "FRETE_CTT790": "sum",
        "ICMS_CTT790": "sum",
        "DUPLICADO_CTT790": "max"
    })

    base = pd.merge(f_agg, c_agg, on="CHAVE_CTE", how="left")
    base["NO_CTT790"] = base["FRETE_CTT790"].notna()
    base["EMISSAO_CTT790"] = base["EMISSAO_CTT790"].fillna("")
    base["CFOP_CTT790"] = base["CFOP_CTT790"].fillna("")
    base["FRETE_CTT790"] = base["FRETE_CTT790"].fillna(0.0)
    base["ICMS_CTT790"] = base["ICMS_CTT790"].fillna(0.0)
    base["DUPLICADO_CTT790"] = base["DUPLICADO_CTT790"].fillna(False)

    def checar_cfop_especial(row):
        todos = set(
            (row["CFOP_FROTA"].split("/") if row["CFOP_FROTA"] else []) +
            (row["CFOP_CTT790"].split("/") if row["CFOP_CTT790"] else [])
        )
        return len(todos.intersection(CFOPS_ESPECIAIS)) > 0

    base["EH_CFOP_5932_6932"] = base.apply(checar_cfop_especial, axis=1)

    def ajustar_icms_especial(row):
        icms_f, icms_c = row["ICMS_FROTA"], row["ICMS_CTT790"]
        if row["NO_CTT790"] and row["EH_CFOP_5932_6932"]:
            if icms_f == 0 and icms_c > 0:
                return icms_c, icms_c, "ICMS puxado do CTT790 (CFOP 5932/6932)"
            if icms_c == 0 and icms_f > 0:
                return icms_f, icms_f, "ICMS puxado do FROTA (CFOP 5932/6932)"
        return icms_f, icms_c, ""

    ajustes = base.apply(ajustar_icms_especial, axis=1)
    base["ICMS_FROTA_AJUST"] = [a[0] for a in ajustes]
    base["ICMS_CTT790_AJUST"] = [a[1] for a in ajustes]
    base["OBS_REGRA"] = [a[2] for a in ajustes]

    base["DIF_FRETE"] = (base["FRETE_FROTA"] - base["FRETE_CTT790"]).round(2)
    base["DIF_ICMS"] = (base["ICMS_FROTA_AJUST"] - base["ICMS_CTT790_AJUST"]).round(2)

    def classificar(row):
        if not row["NO_CTT790"]:
            return "Ausente no CTT790"
        if row["FRETE_FROTA"] == 0 and row["FRETE_CTT790"] > 0:
            return "OK - Cancelada"

        div_frete = abs(row["DIF_FRETE"]) > tolerancia
        div_icms = abs(row["DIF_ICMS"]) > tolerancia
        duplicado = row["DUPLICADO_FROTA"] or row["DUPLICADO_CTT790"]

        if duplicado and (div_frete or div_icms):
            return "Divergência + Duplicidade"
        if duplicado:
            return "Duplicidade"
        if div_frete and div_icms:
            return "Divergência Frete e ICMS"
        if div_frete:
            return "Divergência de Frete"
        if div_icms:
            return "Divergência de ICMS"
        if row["OBS_REGRA"] != "":
            return "OK - CFOP 5932/6932 (ICMS compensado)"
        return "Conciliado"

    base["SITUACAO"] = base.apply(classificar, axis=1)

    colunas_ordenadas = [
        "FILIAL", "SERIE", "NUMERO_CTE",
        "EMISSAO_FROTA", "EMISSAO_CTT790",
        "CFOP_FROTA", "CFOP_CTT790",
        "FRETE_FROTA", "FRETE_CTT790", "DIF_FRETE",
        "ICMS_FROTA", "ICMS_CTT790", "DIF_ICMS",
        "SITUACAO", "OBS_REGRA"
    ]
    return base[colunas_ordenadas]

# --- BARRA LATERAL ---
st.sidebar.header("⚙️ Configurações")
empresa = st.sidebar.text_input("Nome da Empresa", value="Transprex (Exemplo)")
filial_info = st.sidebar.text_input("Filial", value="Todas")
periodo = st.sidebar.text_input("Período de Referência", value="12/2026")
tolerancia = st.sidebar.number_input("Tolerância de centavos (R$)", min_value=0.0, value=0.05, step=0.01)

st.sidebar.divider()
st.sidebar.subheader("📂 Importar Relatórios")
linha_cab_f = st.sidebar.number_input("Linha do cabeçalho (FROTA)", min_value=1, value=1, step=1)
arq_frota = st.sidebar.file_uploader("Relatório FROTA (.xlsx / .csv)", type=["xlsx", "csv"])
linha_cab_c = st.sidebar.number_input("Linha do cabeçalho (CTT790)", min_value=1, value=1, step=1)
arq_ctt = st.sidebar.file_uploader("Relatório CTT790 (.xlsx / .csv)", type=["xlsx", "csv"])

st.title("📊 CONCILIA FISCAL | Frete, ICMS, CFOP & Emissão")
st.caption(f"**Empresa:** {empresa} | **Filial:** {filial_info} | **Período:** {periodo}")

if not arq_frota or not arq_ctt:
    st.info("👈 Faça o upload dos arquivos **FROTA** e **CTT790** na barra lateral para iniciar a conciliação.")
    st.stop()

df_frota = ler_arquivo(arq_frota, linha_cab_f)
df_ctt = ler_arquivo(arq_ctt, linha_cab_c)

def achar_indice(opcoes, palavras_chave, padrao=0):
    for i, v in enumerate(opcoes):
        texto = v.upper()
        if any(p in texto for p in palavras_chave):
            return i
    return padrao

with st.expander("🔧 Mapear colunas (Frete, ICMS, CFOP e Emissão)", expanded=False):
    col1, col2 = st.columns(2)
    cols_f, cols_c = list(df_frota.columns), list(df_ctt.columns)
    op_em_f, op_cf_f = [SEM_COLUNA] + cols_f, [SEM_COLUNA] + cols_f
    op_em_c, op_cf_c = [SEM_COLUNA] + cols_c, [SEM_COLUNA] + cols_c

    with col1:
        st.markdown("**Colunas - FROTA**")
        map_f = {
            "filial": st.selectbox("Filial (FROTA)", cols_f, index=achar_indice(cols_f, ["FILIAL"], 0)),
            "serie": st.selectbox("Série (FROTA)", cols_f, index=achar_indice(cols_f, ["SERIE", "SÉRIE"], min(1, len(cols_f)-1))),
            "numero": st.selectbox("Número CT-e (FROTA)", cols_f, index=achar_indice(cols_f, ["NUMERO", "NÚMERO", "CTE"], min(2, len(cols_f)-1))),
            "emissao": st.selectbox("Emissão (FROTA)", op_em_f, index=achar_indice(op_em_f, ["EMISS", "DATA"], 0)),
            "cfop": st.selectbox("CFOP (FROTA)", op_cf_f, index=achar_indice(op_cf_f, ["CFOP"], 0)),
            "frete": st.selectbox("Valor do Frete (FROTA)", cols_f, index=achar_indice(cols_f, ["FRETE"], min(3, len(cols_f)-1))),
            "icms": st.selectbox("ICMS do Frete (FROTA)", cols_f, index=achar_indice(cols_f, ["ICMS"], min(4, len(cols_f)-1))),
        }
    with col2:
        st.markdown("**Colunas - CTT790**")
        map_c = {
            "filial": st.selectbox("Filial (CTT790)", cols_c, index=achar_indice(cols_c, ["FILIAL"], 0)),
            "serie": st.selectbox("Série (CTT790)", cols_c, index=achar_indice(cols_c, ["SERIE", "SÉRIE"], min(1, len(cols_c)-1))),
            "numero": st.selectbox("Número CT-e (CTT790)", cols_c, index=achar_indice(cols_c, ["NUMERO", "NÚMERO", "CTE"], min(2, len(cols_c)-1))),
            "emissao": st.selectbox("Emissão (CTT790)", op_em_c, index=achar_indice(op_em_c, ["EMISS", "DATA"], 0)),
            "cfop": st.selectbox("CFOP (CTT790)", op_cf_c, index=achar_indice(op_cf_c, ["CFOP"], 0)),
            "frete": st.selectbox("Valor do Frete (CTT790)", cols_c, index=achar_indice(cols_c, ["FRETE"], min(3, len(cols_c)-1))),
            "icms": st.selectbox("ICMS do Frete (CTT790)", cols_c, index=achar_indice(cols_c, ["ICMS"], min(4, len(cols_c)-1))),
        }

resultado = conciliar_bases(df_frota, df_ctt, map_f, map_c, tolerancia)

status_ok = ["Conciliado", "OK - Cancelada", "OK - CFOP 5932/6932 (ICMS compensado)"]
df_pendencias = resultado[~resultado["SITUACAO"].isin(status_ok)].copy()

total_analisados = len(resultado)
total_conciliados = resultado["SITUACAO"].isin(["Conciliado", "OK - CFOP 5932/6932 (ICMS compensado)"]).sum()
total_compensados = (resultado["SITUACAO"] == "OK - CFOP 5932/6932 (ICMS compensado)").sum()
total_ausentes = (resultado["SITUACAO"] == "Ausente no CTT790").sum()
total_cancelados = (resultado["SITUACAO"] == "OK - Cancelada").sum()
total_erros_resolver = len(df_pendencias)

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("CT-es analisados", total_analisados)
k2.metric("✅ Conciliados (incl. 5932/6932)", total_conciliados)
k3.metric("🚨 Erros a resolver", total_erros_resolver)
k4.metric("🔴 Ausentes no CTT790", total_ausentes)
k5.metric("🔵 Cancelados", total_cancelados)

if total_compensados > 0:
    st.info(f"ℹ️ **{total_compensados} CT-e(s)** com CFOP **5932/6932** tiveram o ICMS compensado automaticamente pela outra planilha.")

st.divider()

aba_geral, aba_analise = st.tabs(["📋 Conciliação & Filtros", "📈 Análise de Dados (Erros a Resolver)"])

with aba_analise:
    st.subheader("Diagnóstico dos Erros que Precisam ser Resolvidos")
    if total_erros_resolver == 0:
        st.success("🎉 Nenhum erro pendente! Todos os CT-es estão conciliados.")
    else:
        taxa_erro = (total_erros_resolver / total_analisados) * 100
        impacto_frete = df_pendencias["DIF_FRETE"].abs().sum()
        impacto_icms = df_pendencias["DIF_ICMS"].abs().sum()

        a1, a2, a3 = st.columns(3)
        a1.metric("Taxa de Erro", f"{taxa_erro:.1f}%", delta=f"{total_erros_resolver} de {total_analisados} CT-es", delta_color="inverse")
        a2.metric("Impacto Absoluto - Frete", f"R$ {impacto_frete:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
        a3.metric("Impacto Absoluto - ICMS", f"R$ {impacto_icms:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))

        st.markdown("#### Quantidade de Erros por Tipo")
        contagem_erros = df_pendencias["SITUACAO"].value_counts().reset_index()
        contagem_erros.columns = ["Tipo de Erro", "Quantidade"]
        st.bar_chart(contagem_erros.set_index("Tipo de Erro"))

        st.markdown("#### Fila de Prioridade (Somente Pendências)")
        st.dataframe(df_pendencias, use_container_width=True, hide_index=True)

with aba_geral:
    st.subheader("🔍 Consultar Resultados")
    fc1, fc2, fc3, fc4 = st.columns(4)
    filtro_filial = fc1.multiselect("Filial", sorted(resultado["FILIAL"].unique()))
    filtro_cfop = fc2.multiselect("CFOP (FROTA)", sorted(resultado["CFOP_FROTA"].unique()))
    filtro_situacao = fc3.multiselect("Situação", sorted(resultado["SITUACAO"].unique()))
    filtro_numero = fc4.text_input("Buscar Número do CT-e")

    df_filtrado = resultado.copy()
    if filtro_filial:
        df_filtrado = df_filtrado[df_filtrado["FILIAL"].isin(filtro_filial)]
    if filtro_cfop:
        df_filtrado = df_filtrado[df_filtrado["CFOP_FROTA"].isin(filtro_cfop)]
    if filtro_situacao:
        df_filtrado = df_filtrado[df_filtrado["SITUACAO"].isin(filtro_situacao)]
    if filtro_numero:
        df_filtrado = df_filtrado[df_filtrado["NUMERO_CTE"].str.contains(filtro_numero, na=False)]

    st.dataframe(df_filtrado, use_container_width=True, hide_index=True)

st.divider()
st.subheader("📥 Exportar Resultados")
df_resumo = pd.DataFrame([
    {"Indicador": "CT-es analisados", "Quantidade": total_analisados},
    {"Indicador": "Conciliados (incl. CFOP 5932/6932)", "Quantidade": total_conciliados},
    {"Indicador": "Erros a resolver (Total Pendências)", "Quantidade": total_erros_resolver},
    {"Indicador": "Ausentes no CTT790", "Quantidade": total_ausentes},
    {"Indicador": "Cancelados (OK - Cancelada)", "Quantidade": total_cancelados},
    {"Indicador": "Compensados CFOP 5932/6932", "Quantidade": total_compensados},
])

b1, b2, b3 = st.columns(3)
with b1:
    st.download_button("📄 Baixar Conciliação Completa", converter_para_excel(resultado, df_pendencias, df_resumo, "completo"), "Conciliacao_Completa.xlsx", use_container_width=True)
with b2:
    st.download_button("⚠️ Baixar Somente Pendências", converter_para_excel(resultado, df_pendencias, df_resumo, "pendencias"), "Conciliacao_Pendencias.xlsx", use_container_width=True)
with b3:
    st.download_button("📊 Baixar Resumo Gerencial", converter_para_excel(resultado, df_pendencias, df_resumo, "resumo"), "Resumo_Gerencial.xlsx", use_container_width=True)
