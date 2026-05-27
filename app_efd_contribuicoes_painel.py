# app_efd_contribuicoes_painel.py
# Sistema para conferência de créditos e débitos da EFD Contribuições
# Execute com:
#   pip install streamlit pandas plotly openpyxl
#   streamlit run app_efd_contribuicoes_painel.py

from __future__ import annotations

from io import BytesIO
from typing import Dict, List, Any, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


# =========================
# Layouts principais usados
# =========================

REG_LAYOUTS: Dict[str, List[str]] = {
    "0000": [
        "REG", "COD_VER", "TIPO_ESCRIT", "IND_SIT_ESP", "NUM_REC_ANTERIOR",
        "DT_INI", "DT_FIN", "NOME", "CNPJ", "UF", "COD_MUN", "SUFRAMA",
        "IND_NAT_PJ", "IND_ATIV"
    ],

    # Créditos PIS
    "M100": [
        "REG", "COD_CRED", "IND_CRED_ORI", "VL_BC_PIS", "ALIQ_PIS",
        "QUANT_BC_PIS", "ALIQ_PIS_QUANT", "VL_CRED", "VL_AJUS_ACRES",
        "VL_AJUS_REDUC", "VL_CRED_DIF", "VL_CRED_DISP", "IND_DESC_CRED",
        "VL_CRED_DESC", "SLD_CRED"
    ],

    # Débito / apuração PIS por CST/natureza
    "M210": [
        "REG", "COD_CONT", "VL_REC_BRT", "VL_BC_CONT", "ALIQ_PIS",
        "QUANT_BC_PIS", "ALIQ_PIS_QUANT", "VL_CONT_APUR",
        "VL_AJUS_ACRES", "VL_CONT_DIFER", "VL_CONT_DIFER_ANT",
        "VL_AJUS_REDUC", "VL_CONT_PER"
    ],

    # Consolidação PIS
    "M200": [
        "REG", "VL_TOT_CONT_NC_PER", "VL_TOT_CRED_DESC",
        "VL_TOT_CRED_DESC_ANT", "VL_TOT_CONT_NC_DEV", "VL_RET_NC",
        "VL_OUT_DED_NC", "VL_CONT_NC_REC", "VL_TOT_CONT_CUM_PER",
        "VL_RET_CUM", "VL_OUT_DED_CUM", "VL_CONT_CUM_REC",
        "VL_TOT_CONT_REC"
    ],

    # PIS a recolher por código de receita
    "M205": ["REG", "NUM_CAMPO", "COD_REC", "VL_DEBITO"],

    # Créditos COFINS
    "M500": [
        "REG", "COD_CRED", "IND_CRED_ORI", "VL_BC_COFINS", "ALIQ_COFINS",
        "QUANT_BC_COFINS", "ALIQ_COFINS_QUANT", "VL_CRED", "VL_AJUS_ACRES",
        "VL_AJUS_REDUC", "VL_CRED_DIF", "VL_CRED_DISP", "IND_DESC_CRED",
        "VL_CRED_DESC", "SLD_CRED"
    ],

    # Débito / apuração COFINS por CST/natureza
    "M610": [
        "REG", "COD_CONT", "VL_REC_BRT", "VL_BC_CONT", "ALIQ_COFINS",
        "QUANT_BC_COFINS", "ALIQ_COFINS_QUANT", "VL_CONT_APUR",
        "VL_AJUS_ACRES", "VL_CONT_DIFER", "VL_CONT_DIFER_ANT",
        "VL_AJUS_REDUC", "VL_CONT_PER"
    ],

    # Consolidação COFINS
    "M600": [
        "REG", "VL_TOT_CONT_NC_PER", "VL_TOT_CRED_DESC",
        "VL_TOT_CRED_DESC_ANT", "VL_TOT_CONT_NC_DEV", "VL_RET_NC",
        "VL_OUT_DED_NC", "VL_CONT_NC_REC", "VL_TOT_CONT_CUM_PER",
        "VL_RET_CUM", "VL_OUT_DED_CUM", "VL_CONT_CUM_REC",
        "VL_TOT_CONT_REC"
    ],

    # COFINS a recolher por código de receita
    "M605": ["REG", "NUM_CAMPO", "COD_REC", "VL_DEBITO"],

    # Controle de créditos fiscais - PIS (Bloco 1)
    "1100": [
        "REG", "PER_APU_CRED", "ORIG_CRED", "CNPJ_SUC", "COD_CRED",
        "VL_CRED_APU", "VL_CRED_EXT_APU", "VL_TOT_CRED_APU", "VL_CRED_DESC_PA_ANT",
        "VL_CRED_PER_PA_ANT", "VL_CRED_DCOMP_PA_ANT", "SD_CRED_DISP_EFD", "VL_CRED_DESC_EFD",
        "VL_CRED_PER_EFD", "VL_CRED_DCOMP_EFD", "VL_CRED_TRANS", "VL_CRED_OUT", "SLD_CRED_FIM"
    ],

    # Controle de créditos fiscais - COFINS (Bloco 1)
    "1500": [
        "REG", "PER_APU_CRED", "ORIG_CRED", "CNPJ_SUC", "COD_CRED",
        "VL_CRED_APU", "VL_CRED_EXT_APU", "VL_TOT_CRED_APU", "VL_CRED_DESC_PA_ANT",
        "VL_CRED_PER_PA_ANT", "VL_CRED_DCOMP_PA_ANT", "SD_CRED_DISP_EFD", "VL_CRED_DESC_EFD",
        "VL_CRED_PER_EFD", "VL_CRED_DCOMP_EFD", "VL_CRED_TRANS", "VL_CRED_OUT", "SLD_CRED_FIM"
    ],
}


NUMERIC_PREFIXES = ("VL_", "ALIQ_", "QUANT_", "SLD_", "SD_")


# =========================
# Funções auxiliares
# =========================

def br_to_float(value: Any) -> float:
    """Converte número padrão SPED/Brasil: 1.234,56 -> 1234.56."""
    parsed, _ = br_to_float_safe(value)
    return parsed


def br_to_float_safe(value: Any) -> Tuple[float, bool]:
    """Converte número BR e informa se a conversão foi válida."""
    if value is None:
        return 0.0, True

    txt = str(value).strip()
    if txt == "":
        return 0.0, True

    # EFD costuma usar vírgula decimal. Remover separador de milhar se existir.
    txt = txt.replace(".", "").replace(",", ".")

    try:
        return float(txt), True
    except ValueError:
        return 0.0, False


def money(value: float) -> str:
    """Formata número como moeda brasileira."""
    return f"R$ {value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def parse_date_sped(value: Any) -> str:
    txt = str(value or "").strip()
    if len(txt) == 8 and txt.isdigit():
        return f"{txt[0:2]}/{txt[2:4]}/{txt[4:8]}"
    return txt


def decode_uploaded_file(file_bytes: bytes) -> str:
    """Tenta ler o TXT da EFD em encodings comuns."""
    for encoding in ("utf-8-sig", "latin-1", "cp1252"):
        try:
            return file_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue

    # Último recurso: ignora caracteres inválidos
    return file_bytes.decode("latin-1", errors="ignore")


def split_sped_line(line: str) -> List[str]:
    """Quebra linha do SPED: |REG|CAMPO1|CAMPO2|...|"""
    parts = line.strip("\n\r").split("|")

    if parts and parts[0] == "":
        parts = parts[1:]
    if parts and parts[-1] == "":
        parts = parts[:-1]

    return parts


def parse_efd_contribuicoes(text: str) -> Dict[str, pd.DataFrame]:
    """Lê o TXT e retorna DataFrames dos registros principais."""
    parsed_rows: Dict[str, List[dict]] = {reg: [] for reg in REG_LAYOUTS}
    all_registers: List[dict] = []
    invalid_numeric_fields: List[dict] = []
    layout_issues: List[dict] = []

    for line_no, line in enumerate(text.splitlines(), start=1):
        if not line.startswith("|"):
            continue

        parts = split_sped_line(line)
        if not parts:
            continue

        reg = parts[0]
        all_registers.append({"REG": reg, "LINHA": line_no})

        if reg not in REG_LAYOUTS:
            continue

        layout = REG_LAYOUTS[reg]
        if len(parts) != len(layout):
            layout_issues.append({
                "REG": reg,
                "LINHA": line_no,
                "CAMPOS_ESPERADOS": len(layout),
                "CAMPOS_ENCONTRADOS": len(parts),
                "DIFERENCA": len(parts) - len(layout),
            })

        padded = parts + [""] * max(0, len(layout) - len(parts))
        row = dict(zip(layout, padded[:len(layout)]))
        row["LINHA"] = line_no

        for col in layout:
            if col.startswith(NUMERIC_PREFIXES):
                parsed_value, is_valid = br_to_float_safe(row.get(col, ""))
                if not is_valid:
                    invalid_numeric_fields.append({
                        "REG": reg,
                        "CAMPO": col,
                        "LINHA": line_no,
                        "VALOR_ORIGINAL": row.get(col, ""),
                    })
                row[col] = parsed_value

        parsed_rows[reg].append(row)

    dfs: Dict[str, pd.DataFrame] = {}

    for reg, rows in parsed_rows.items():
        df = pd.DataFrame(rows)

        if df.empty:
            df = pd.DataFrame(columns=REG_LAYOUTS[reg] + ["LINHA"])
        else:
            if reg == "0000":
                for col in ("DT_INI", "DT_FIN"):
                    if col in df.columns:
                        df[col] = df[col].apply(parse_date_sped)

        dfs[reg] = df

    if all_registers:
        regs = pd.DataFrame(all_registers)
        counts = (
            regs.groupby("REG")
            .size()
            .reset_index(name="QTD_LINHAS")
            .sort_values("REG")
        )
    else:
        counts = pd.DataFrame(columns=["REG", "QTD_LINHAS"])

    dfs["_CONTAGEM_REGISTROS"] = counts
    dfs["_ERROS_NUMERICOS"] = pd.DataFrame(invalid_numeric_fields)
    dfs["_ALERTAS_LAYOUT"] = pd.DataFrame(layout_issues)

    return dfs


def sum_col(dfs: Dict[str, pd.DataFrame], reg: str, col: str) -> float:
    df = dfs.get(reg, pd.DataFrame())
    if df.empty or col not in df.columns:
        return 0.0
    return float(pd.to_numeric(df[col], errors="coerce").fillna(0).sum())


def calc_resumo(dfs: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Calcula resumo PIS e COFINS."""
    pis = {
        "Tributo": "PIS/Pasep",
        "Débito apurado - itens/receitas": sum_col(dfs, "M210", "VL_CONT_DIFER_ANT"),
        "Crédito gerado": sum_col(dfs, "M100", "VL_CRED"),
        "Crédito descontado": sum_col(dfs, "M100", "VL_CRED_DESC"),
        "Saldo de crédito": sum_col(dfs, "M100", "SLD_CRED"),
        "A recolher - consolidação": sum_col(dfs, "M200", "VL_TOT_CONT_REC"),
        "A recolher - código receita": sum_col(dfs, "M205", "VL_DEBITO"),
    }

    cofins = {
        "Tributo": "COFINS",
        "Débito apurado - itens/receitas": sum_col(dfs, "M610", "VL_CONT_DIFER_ANT"),
        "Crédito gerado": sum_col(dfs, "M500", "VL_CRED"),
        "Crédito descontado": sum_col(dfs, "M500", "VL_CRED_DESC"),
        "Saldo de crédito": sum_col(dfs, "M500", "SLD_CRED"),
        "A recolher - consolidação": sum_col(dfs, "M600", "VL_TOT_CONT_REC"),
        "A recolher - código receita": sum_col(dfs, "M605", "VL_DEBITO"),
    }

    resumo = pd.DataFrame([pis, cofins])
    resumo["Diferença consolidação x código receita"] = (
        resumo["A recolher - consolidação"] - resumo["A recolher - código receita"]
    )
    resumo["Diferença (Crédito - Débito)"] = (
        resumo["Crédito gerado"] - resumo["Débito apurado - itens/receitas"]
    )

    return resumo


def add_check(rows: List[dict], descricao: str, valor_efd: float, valor_calculado: float, tolerancia: float = 0.05):
    diferenca = round(valor_efd - valor_calculado, 2)
    rows.append({
        "Conferência": descricao,
        "Valor no registro consolidador": valor_efd,
        "Valor calculado/somado": valor_calculado,
        "Diferença": diferenca,
        "Status": "OK" if abs(diferenca) <= tolerancia else "DIVERGÊNCIA"
    })


def calc_conferencias(dfs: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Conferências básicas entre registros do Bloco M."""
    rows: List[dict] = []

    # Crédito descontado
    add_check(
        rows,
        "PIS: M200 VL_TOT_CRED_DESC x soma M100 VL_CRED_DESC",
        sum_col(dfs, "M200", "VL_TOT_CRED_DESC"),
        sum_col(dfs, "M100", "VL_CRED_DESC")
    )

    add_check(
        rows,
        "COFINS: M600 VL_TOT_CRED_DESC x soma M500 VL_CRED_DESC",
        sum_col(dfs, "M600", "VL_TOT_CRED_DESC"),
        sum_col(dfs, "M500", "VL_CRED_DESC")
    )

    # A recolher por código de receita
    add_check(
        rows,
        "PIS: M200 VL_TOT_CONT_REC x soma M205 VL_DEBITO",
        sum_col(dfs, "M200", "VL_TOT_CONT_REC"),
        sum_col(dfs, "M205", "VL_DEBITO")
    )

    add_check(
        rows,
        "COFINS: M600 VL_TOT_CONT_REC x soma M605 VL_DEBITO",
        sum_col(dfs, "M600", "VL_TOT_CONT_REC"),
        sum_col(dfs, "M605", "VL_DEBITO")
    )

    # Débitos apurados por M210/M610 x campos de contribuição do M200/M600
    pis_deb_m200 = sum_col(dfs, "M200", "VL_CONT_NC_REC") + sum_col(dfs, "M200", "VL_CONT_CUM_REC")
    cofins_deb_m600 = sum_col(dfs, "M600", "VL_CONT_NC_REC") + sum_col(dfs, "M600", "VL_CONT_CUM_REC")

    add_check(
        rows,
        "PIS: M200 contribuições a recolher NC+CUM x soma M210 VL_CONT_PER",
        pis_deb_m200,
        sum_col(dfs, "M210", "VL_CONT_PER")
    )

    add_check(
        rows,
        "COFINS: M600 contribuições a recolher NC+CUM x soma M610 VL_CONT_PER",
        cofins_deb_m600,
        sum_col(dfs, "M610", "VL_CONT_PER")
    )

    return pd.DataFrame(rows)


def classificar_alertas(resumo: pd.DataFrame, conferencias: pd.DataFrame, dfs: Dict[str, pd.DataFrame]) -> List[str]:
    alertas: List[str] = []

    registros_essenciais = ["M100", "M200", "M210", "M500", "M600", "M610"]
    ausentes = [reg for reg in registros_essenciais if dfs.get(reg, pd.DataFrame()).empty]
    if ausentes:
        alertas.append(
            "Registros essenciais ausentes para conferência completa: " + ", ".join(ausentes)
        )

    erros_numericos = dfs.get("_ERROS_NUMERICOS", pd.DataFrame())
    if not erros_numericos.empty:
        alertas.append(
            f"Foram encontrados {len(erros_numericos)} campo(s) numéricos inválidos convertidos para 0,00."
        )

    alertas_layout = dfs.get("_ALERTAS_LAYOUT", pd.DataFrame())
    if not alertas_layout.empty:
        alertas.append(
            f"Foram encontradas {len(alertas_layout)} linha(s) com quantidade de campos diferente do layout esperado."
        )

    divergencias = conferencias[conferencias["Status"] == "DIVERGÊNCIA"]
    if not divergencias.empty:
        alertas.append(f"Foram encontradas {len(divergencias)} conferência(s) com divergência.")

    for _, row in resumo.iterrows():
        tributo = row["Tributo"]
        if row["Crédito gerado"] > 0 and row["Crédito descontado"] == 0:
            alertas.append(f"{tributo}: há crédito gerado, mas não há crédito descontado no período.")
        if abs(row["Diferença consolidação x código receita"]) > 0.05:
            alertas.append(f"{tributo}: valor a recolher da consolidação está diferente do total por código de receita.")
        if row["A recolher - consolidação"] == 0 and row["Débito apurado - itens/receitas"] > 0:
            alertas.append(f"{tributo}: existe débito apurado, mas o total a recolher está zerado. Verificar créditos, retenções e deduções.")

    if not alertas:
        alertas.append("Nenhum alerta crítico identificado nas conferências básicas.")

    return alertas


def format_money_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    money_columns = {
        "Débito apurado - itens/receitas",
        "Crédito gerado",
        "Crédito descontado",
        "Saldo de crédito",
        "A recolher - consolidação",
        "A recolher - código receita",
        "Diferença consolidação x código receita",
        "Diferença (Crédito - Débito)",
        "Valor a recolher ou repassar",
        "Valor no registro consolidador",
        "Valor calculado/somado",
        "Diferença",
        "Valor",
        "TOTAL_LINHA",
        "Soma total das linhas",
        "Soma SLD_CRED_FIM",
    }

    for col in out.columns:
        if pd.api.types.is_numeric_dtype(out[col]) and (col.startswith(("VL_", "SLD_")) or col in money_columns):
            out[col] = out[col].apply(money)
    return out


def sanitize_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Remove caracteres ilegais para escrita de células no Excel."""
    out = df.copy()
    object_cols = out.select_dtypes(include=["object"]).columns
    for col in object_cols:
        out[col] = out[col].apply(
            lambda v: ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v
        )
    return out


def gerar_excel(dfs: Dict[str, pd.DataFrame], resumo: pd.DataFrame, conferencias: pd.DataFrame) -> bytes:
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        sanitize_for_excel(resumo).to_excel(writer, index=False, sheet_name="Resumo")
        sanitize_for_excel(conferencias).to_excel(writer, index=False, sheet_name="Conferencias")

        for reg in [
            "M100", "M200", "M205", "M210", "M500", "M600", "M605", "M610", "1100", "1500",
            "_CONTAGEM_REGISTROS", "_ERROS_NUMERICOS", "_ALERTAS_LAYOUT"
        ]:
            df = dfs.get(reg)
            if df is not None and not df.empty:
                sheet = reg.replace("_", "")[:31]
                sanitize_for_excel(df).to_excel(writer, index=False, sheet_name=sheet)

    return output.getvalue()


# =========================
# Interface Streamlit
# =========================

@st.cache_data(show_spinner=False)
def parse_efd_contribuicoes_cached(text: str, parser_version: str) -> Dict[str, pd.DataFrame]:
    return parse_efd_contribuicoes(text)


@st.cache_data(show_spinner=False)
def gerar_excel_cached(dfs: Dict[str, pd.DataFrame], resumo: pd.DataFrame, conferencias: pd.DataFrame) -> bytes:
    return gerar_excel(dfs, resumo, conferencias)

st.set_page_config(
    page_title="Painel EFD Contribuições",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Painel de Conferência — EFD Contribuições")
st.caption("Importe o arquivo TXT da EFD Contribuições para conferir créditos, débitos e valores a recolher de PIS/COFINS.")

with st.sidebar:
    st.header("Arquivo")
    uploaded = st.file_uploader("Selecione o TXT da EFD Contribuições", type=["txt"])

    st.divider()
    st.markdown("### Registros analisados")
    st.write("0000, M100, M200, M205, M210, M500, M600, M605, M610, 1100 e 1500")

    st.info(
        "O painel usa principalmente o Bloco M. "
        "Ele não substitui a validação oficial do PVA, mas ajuda a localizar divergências de apuração."
    )

if not uploaded:
    st.warning("Envie um arquivo `.txt` da EFD Contribuições para iniciar a análise.")
    st.stop()

text = decode_uploaded_file(uploaded.getvalue())
dfs = parse_efd_contribuicoes_cached(text, parser_version="v2")

resumo = calc_resumo(dfs)
conferencias = calc_conferencias(dfs)
alertas = classificar_alertas(resumo, conferencias, dfs)

# Dados da empresa/período
df_0000 = dfs.get("0000", pd.DataFrame())
if not df_0000.empty:
    info = df_0000.iloc[0].to_dict()
    st.subheader("Empresa / Período")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Empresa", str(info.get("NOME", ""))[:35])
    c2.metric("CNPJ", str(info.get("CNPJ", "")))
    c3.metric("Início", str(info.get("DT_INI", "")))
    c4.metric("Fim", str(info.get("DT_FIN", "")))

st.divider()

# Cards principais
pis = resumo[resumo["Tributo"] == "PIS/Pasep"].iloc[0]
cof = resumo[resumo["Tributo"] == "COFINS"].iloc[0]

st.subheader("Resumo Geral")
m1, m2, m3, m4 = st.columns(4)
m1.metric("PIS a recolher", money(pis["A recolher - consolidação"]))
m2.metric("COFINS a recolher", money(cof["A recolher - consolidação"]))
m3.metric("Créditos PIS descontados", money(pis["Crédito descontado"]))
m4.metric("Créditos COFINS descontados", money(cof["Crédito descontado"]))

m5, m6, m7, m8 = st.columns(4)
m5.metric("Débito PIS apurado", money(pis["Débito apurado - itens/receitas"]))
m6.metric("Débito COFINS apurado", money(cof["Débito apurado - itens/receitas"]))
m7.metric("Saldo crédito PIS", money(pis["Saldo de crédito"]))
m8.metric("Saldo crédito COFINS", money(cof["Saldo de crédito"]))

# Totalizadores
total_credito_gerado = pis["Crédito gerado"] + cof["Crédito gerado"]
total_debito_apurado = pis["Débito apurado - itens/receitas"] + cof["Débito apurado - itens/receitas"]
diferenca_credito_debito = total_credito_gerado - total_debito_apurado

m9, m10, m11 = st.columns(3)
m9.metric("Total Crédito Gerado", money(total_credito_gerado))
m10.metric("Total Débito Apurado", money(total_debito_apurado))
m11.metric("Diferença (Crédito - Débito)", money(diferenca_credito_debito))

resumo_credito_debito = resumo[[
    "Tributo",
    "Crédito gerado",
    "Débito apurado - itens/receitas",
    "Diferença (Crédito - Débito)",
]].copy()
resumo_credito_debito["Situação"] = resumo_credito_debito["Diferença (Crédito - Débito)"].apply(
    lambda x: "Crédito a repassar" if x >= 0 else "Débito a recolher"
)
resumo_credito_debito["Valor a recolher ou repassar"] = resumo_credito_debito[
    "Diferença (Crédito - Débito)"
].abs()

tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
    "📌 Resumo",
    "✅ Conferências",
    "🧾 Créditos",
    "📕 Débitos",
    "🔎 Registros",
    "💰 Crédito x Débito",
    "🧮 Registros 1100/1500"
])

with tab1:
    st.markdown("### Resumo por tributo")
    st.dataframe(format_money_df(resumo), use_container_width=True)

    graf = resumo.melt(
        id_vars="Tributo",
        value_vars=[
            "Débito apurado - itens/receitas",
            "Crédito descontado",
            "A recolher - consolidação",
            "Saldo de crédito"
        ],
        var_name="Indicador",
        value_name="Valor"
    )

    fig = px.bar(
        graf,
        x="Tributo",
        y="Valor",
        color="Indicador",
        barmode="group",
        text_auto=".2s",
        title="Comparativo de débitos, créditos e saldo a recolher"
    )
    st.plotly_chart(fig, use_container_width=True)

    st.markdown("### Alertas")
    for alerta in alertas:
        alerta_lower = alerta.lower()
        if (
            "divergência" in alerta_lower
            or "zerado" in alerta_lower
            or "diferente" in alerta_lower
            or "ausentes" in alerta_lower
            or "inválidos" in alerta_lower
        ):
            st.error(alerta)
        elif "crédito gerado" in alerta_lower:
            st.warning(alerta)
        else:
            st.success(alerta)

with tab2:
    st.markdown("### Conferências automáticas")
    st.dataframe(format_money_df(conferencias), use_container_width=True)

    qtd_ok = int((conferencias["Status"] == "OK").sum())
    qtd_div = int((conferencias["Status"] == "DIVERGÊNCIA").sum())

    col_a, col_b = st.columns(2)
    col_a.metric("Conferências OK", qtd_ok)
    col_b.metric("Divergências", qtd_div)

with tab3:
    st.markdown("### Créditos de PIS — M100")
    df_m100 = dfs.get("M100", pd.DataFrame())
    st.dataframe(format_money_df(df_m100), use_container_width=True)

    st.markdown("### Créditos de COFINS — M500")
    df_m500 = dfs.get("M500", pd.DataFrame())
    st.dataframe(format_money_df(df_m500), use_container_width=True)

    if not df_m100.empty:
        st.markdown("### PIS: créditos por código de crédito")
        g_pis = (
            df_m100.groupby("COD_CRED", dropna=False)[["VL_CRED", "VL_CRED_DESC", "SLD_CRED"]]
            .sum()
            .reset_index()
        )
        st.dataframe(format_money_df(g_pis), use_container_width=True)

    if not df_m500.empty:
        st.markdown("### COFINS: créditos por código de crédito")
        g_cof = (
            df_m500.groupby("COD_CRED", dropna=False)[["VL_CRED", "VL_CRED_DESC", "SLD_CRED"]]
            .sum()
            .reset_index()
        )
        st.dataframe(format_money_df(g_cof), use_container_width=True)

with tab4:
    st.markdown("### Débitos de PIS — M210")
    df_m210 = dfs.get("M210", pd.DataFrame())
    st.dataframe(format_money_df(df_m210), use_container_width=True)

    st.markdown("### Débitos de COFINS — M610")
    df_m610 = dfs.get("M610", pd.DataFrame())
    st.dataframe(format_money_df(df_m610), use_container_width=True)

    st.markdown("### PIS a recolher por código de receita — M205")
    st.dataframe(format_money_df(dfs.get("M205", pd.DataFrame())), use_container_width=True)

    st.markdown("### COFINS a recolher por código de receita — M605")
    st.dataframe(format_money_df(dfs.get("M605", pd.DataFrame())), use_container_width=True)

with tab5:
    st.markdown("### Quantidade de registros encontrados no arquivo")
    st.dataframe(dfs.get("_CONTAGEM_REGISTROS", pd.DataFrame()), use_container_width=True)

    st.markdown("### Qualidade dos dados: campos numéricos inválidos")
    st.dataframe(dfs.get("_ERROS_NUMERICOS", pd.DataFrame()), use_container_width=True)

    st.markdown("### Qualidade dos dados: divergências de layout")
    st.dataframe(dfs.get("_ALERTAS_LAYOUT", pd.DataFrame()), use_container_width=True)

    st.markdown("### Consolidação PIS — M200")
    st.dataframe(format_money_df(dfs.get("M200", pd.DataFrame())), use_container_width=True)

    st.markdown("### Consolidação COFINS — M600")
    st.dataframe(format_money_df(dfs.get("M600", pd.DataFrame())), use_container_width=True)

with tab6:
    st.markdown("### Crédito gerado x Débito apurado por tributo")
    st.dataframe(format_money_df(resumo_credito_debito), use_container_width=True)

    situacao_total = "Crédito a repassar" if diferenca_credito_debito >= 0 else "Débito a recolher"
    total_a_recolher_ou_repassar = abs(diferenca_credito_debito)

    t1, t2, t3, t4 = st.columns(4)
    t1.metric("Total Crédito Gerado", money(total_credito_gerado))
    t2.metric("Total Débito Apurado", money(total_debito_apurado))
    t3.metric("Diferença (Crédito - Débito)", money(diferenca_credito_debito))
    t4.metric("Situação final", situacao_total)

    st.metric("Valor a recolher ou repassar", money(total_a_recolher_ou_repassar))

with tab7:
    st.markdown("### Soma da coluna SLD_CRED_FIM dos registros 1100 (PIS) e 1500 (COFINS)")

    df_1100 = dfs.get("1100", pd.DataFrame()).copy()
    df_1500 = dfs.get("1500", pd.DataFrame()).copy()

    soma_sld_1100 = sum_col(dfs, "1100", "SLD_CRED_FIM")
    soma_sld_1500 = sum_col(dfs, "1500", "SLD_CRED_FIM")

    consolidado_1100_1500 = pd.DataFrame([
        {
            "Registro": "1100",
            "Tributo": "PIS/Pasep",
            "Qtd linhas": int(len(df_1100)),
            "Soma SLD_CRED_FIM": soma_sld_1100,
        },
        {
            "Registro": "1500",
            "Tributo": "COFINS",
            "Qtd linhas": int(len(df_1500)),
            "Soma SLD_CRED_FIM": soma_sld_1500,
        },
    ])

    c1100, c1500, ctotal = st.columns(3)
    c1100.metric("1100 (PIS) - Soma SLD_CRED_FIM", money(soma_sld_1100))
    c1500.metric("1500 (COFINS) - Soma SLD_CRED_FIM", money(soma_sld_1500))
    ctotal.metric("Total geral 1100 + 1500", money(soma_sld_1100 + soma_sld_1500))

    st.markdown("### Consolidado")
    st.dataframe(format_money_df(consolidado_1100_1500), use_container_width=True)

    st.markdown("### Detalhe do registro 1100 (PIS)")
    st.dataframe(format_money_df(df_1100), use_container_width=True)

    st.markdown("### Detalhe do registro 1500 (COFINS)")
    st.dataframe(format_money_df(df_1500), use_container_width=True)

st.divider()

excel_bytes = gerar_excel_cached(dfs, resumo, conferencias)
st.download_button(
    label="📥 Baixar relatório em Excel",
    data=excel_bytes,
    file_name="relatorio_conferencia_efd_contribuicoes.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
