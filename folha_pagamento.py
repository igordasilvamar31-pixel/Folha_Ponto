from datetime import date, datetime
import calendar
import time
from zoneinfo import ZoneInfo
from fpdf import FPDF
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Folha de Pagamento & Holerite - Dielétrica Ltda",
    layout="wide",
)

FUSO_MANAUS = ZoneInfo("America/Manaus")

# Mesma planilha usada pelo sistema de Controle de Ponto
ID_PLANILHA_PONTO = "1MJLQfsi6FCs5e2jwVwuDB6NMHeeUkCkK_HcP8TxSn_g"

COLUNAS_PONTO = [
    "ID Registro",
    "Data",
    "Dia Semana",
    "Funcionário",
    "Tipo Batida",
    "Hora",
    "Indústria / Local",
    "Latitude",
    "Longitude",
    "Link Mapa",
    "Observação",
]

COLUNAS_FERIADOS = [
    "ID Feriado",
    "Data",
    "Descrição",
    "Esfera",
]

COLUNAS_CADASTRO = [
    "Funcionário",
    "CPF",
    "Cargo",
    "Data Admissão",
    "Salário Base",
    "Periculosidade 30%",
    "Vale Transporte 6%",
    "Dependentes IR",
    "Adiantamento Fixo",
    "Ajuda Custo Fixa",
    "Ativo",
]

COLUNAS_HISTORICO_FOLHA = [
    "ID Folha",
    "Competência",
    "Funcionário",
    "Cargo",
    "Salário Base",
    "Periculosidade",
    "HE 50% (h)",
    "Valor HE 50%",
    "HE 100% (h)",
    "Valor HE 100%",
    "DSR s/ Extras",
    "Ajuda de Custo",
    "Faltas/Atrasos (h)",
    "Desc. Faltas",
    "INSS",
    "IRRF",
    "Vale Transporte",
    "Adiantamento",
    "Outros Desc.",
    "Total Proventos",
    "Total Descontos",
    "Salário Líquido",
    "FGTS (8%)",
    "Data Fechamento",
]

NOMES_MESES = {
    1: "01 - Janeiro",
    2: "02 - Fevereiro",
    3: "03 - Março",
    4: "04 - Abril",
    5: "05 - Maio",
    6: "06 - Junho",
    7: "07 - Julho",
    8: "08 - Agosto",
    9: "09 - Setembro",
    10: "10 - Outubro",
    11: "11 - Novembro",
    12: "12 - Dezembro",
}


# ==========================================
# UTILITÁRIOS E CONEXÃO GOOGLE SHEETS
# ==========================================
def executar_com_retry(funcao, *args, tentativas=4, espera_inicial=1.5, **kwargs):
    ultimo_erro = None
    for tentativa in range(tentativas):
        try:
            return funcao(*args, **kwargs)
        except gspread.exceptions.APIError as e:
            ultimo_erro = e
            if tentativa < tentativas - 1:
                time.sleep(espera_inicial * (tentativa + 1))
            else:
                raise ultimo_erro
    raise ultimo_erro


def parse_float_br(valor):
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    s = str(valor).strip().replace("R$", "").replace(" ", "")
    if not s:
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def formatar_moeda(valor):
    neg = valor < 0
    v = abs(float(valor))
    texto = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"-R$ {texto}" if neg else f"R$ {texto}"


def formatar_horas(horas_float):
    sinal = "-" if horas_float < 0 else ""
    total_min = int(round(abs(horas_float) * 60))
    h = total_min // 60
    m = total_min % 60
    return f"{sinal}{h:02d}:{m:02d}"


def texto_seguro_pdf(txt):
    return str(txt).encode("latin-1", "replace").decode("latin-1")


# ==========================================
# LOGIN EXCLUSIVO PARA GESTORES
# ==========================================
def verificar_login_gestor():
    if "folha_gestor" not in st.session_state:
        st.session_state["folha_gestor"] = None

    if st.session_state["folha_gestor"]:
        return True

    st.title("Folha de Pagamento & Holerite - Acesso Restrito")
    st.caption("Módulo exclusivo para administração e fechamento salarial.")

    if "gestores" not in st.secrets:
        st.error("Configure a seção '[gestores]' nos Secrets do Streamlit.")
        st.stop()

    gestores = dict(st.secrets.get("gestores", {}))

    with st.form("form_login_folha"):
        nome_sel = st.selectbox("Selecione o Gestor:", list(gestores.keys()))
        senha_dig = st.text_input("Senha:", type="password")
        if st.form_submit_button("Entrar no Módulo Folha", type="primary"):
            if senha_dig == str(gestores[nome_sel]) and senha_dig != "":
                st.session_state["folha_gestor"] = nome_sel
                st.rerun()
            else:
                st.error("Senha incorreta.")

    return False


if not verificar_login_gestor():
    st.stop()


@st.cache_resource
def conectar_gspread():
    escopos = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    credenciais_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(credenciais_dict, scopes=escopos)
    return gspread.authorize(creds)


@st.cache_resource
def obter_abas_sistema():
    cliente = conectar_gspread()
    planilha = executar_com_retry(cliente.open_by_key, ID_PLANILHA_PONTO)

    aba_ponto = planilha.sheet1

    try:
        aba_feriados = executar_com_retry(planilha.worksheet, "Feriados")
    except gspread.exceptions.WorksheetNotFound:
        aba_feriados = executar_com_retry(
            planilha.add_worksheet, title="Feriados", rows=300, cols=6
        )
        executar_com_retry(
            aba_feriados.update, values=[COLUNAS_FERIADOS], range_name="A1"
        )

    try:
        aba_cadastro = executar_com_retry(planilha.worksheet, "Cadastro_Salarial")
    except gspread.exceptions.WorksheetNotFound:
        aba_cadastro = executar_com_retry(
            planilha.add_worksheet, title="Cadastro_Salarial", rows=100, cols=15
        )
        executar_com_retry(
            aba_cadastro.update, values=[COLUNAS_CADASTRO], range_name="A1"
        )

    primeira_cad = executar_com_retry(aba_cadastro.row_values, 1)
    if not primeira_cad:
        executar_com_retry(
            aba_cadastro.update, values=[COLUNAS_CADASTRO], range_name="A1"
        )

    try:
        aba_historico = executar_com_retry(planilha.worksheet, "Historico_Folha")
    except gspread.exceptions.WorksheetNotFound:
        aba_historico = executar_com_retry(
            planilha.add_worksheet, title="Historico_Folha", rows=500, cols=26
        )
        executar_com_retry(
            aba_historico.update, values=[COLUNAS_HISTORICO_FOLHA], range_name="A1"
        )

    primeira_hist = executar_com_retry(aba_historico.row_values, 1)
    if not primeira_hist:
        executar_com_retry(
            aba_historico.update, values=[COLUNAS_HISTORICO_FOLHA], range_name="A1"
        )

    return aba_ponto, aba_feriados, aba_cadastro, aba_historico


@st.cache_data(ttl=30, show_spinner=False)
def carregar_registros_ponto():
    aba_ponto, _, _, _ = obter_abas_sistema()
    valores = executar_com_retry(aba_ponto.get_all_values)
    if len(valores) <= 1:
        return pd.DataFrame(columns=COLUNAS_PONTO)
    df = pd.DataFrame(valores[1:], columns=valores[0]).astype(str)
    for col in COLUNAS_PONTO:
        if col not in df.columns:
            df[col] = ""
    return df[COLUNAS_PONTO]


@st.cache_data(ttl=60, show_spinner=False)
def carregar_feriados():
    _, aba_feriados, _, _ = obter_abas_sistema()
    valores = executar_com_retry(aba_feriados.get_all_values)
    if len(valores) <= 1:
        return pd.DataFrame(columns=COLUNAS_FERIADOS)
    df = pd.DataFrame(valores[1:], columns=valores[0]).astype(str)
    for col in COLUNAS_FERIADOS:
        if col not in df.columns:
            df[col] = ""
    return df[COLUNAS_FERIADOS]


@st.cache_data(ttl=30, show_spinner=False)
def carregar_cadastro_salarial():
    _, _, aba_cadastro, _ = obter_abas_sistema()
    valores = executar_com_retry(aba_cadastro.get_all_values)
    if len(valores) <= 1:
        return pd.DataFrame(columns=COLUNAS_CADASTRO)
    df = pd.DataFrame(valores[1:], columns=valores[0]).astype(str)
    for col in COLUNAS_CADASTRO:
        if col not in df.columns:
            df[col] = ""
    return df[COLUNAS_CADASTRO]


def salvar_cadastro_salarial(df):
    _, _, aba_cadastro, _ = obter_abas_sistema()
    executar_com_retry(aba_cadastro.clear)
    dados_lista = [COLUNAS_CADASTRO] + df[COLUNAS_CADASTRO].values.tolist()
    executar_com_retry(
        aba_cadastro.update,
        values=dados_lista,
        range_name="A1",
        value_input_option="USER_ENTERED",
    )
    carregar_cadastro_salarial.clear()


@st.cache_data(ttl=30, show_spinner=False)
def carregar_historico_folha():
    _, _, _, aba_historico = obter_abas_sistema()
    valores = executar_com_retry(aba_historico.get_all_values)
    if len(valores) <= 1:
        return pd.DataFrame(columns=COLUNAS_HISTORICO_FOLHA)
    df = pd.DataFrame(valores[1:], columns=valores[0]).astype(str)
    for col in COLUNAS_HISTORICO_FOLHA:
        if col not in df.columns:
            df[col] = ""
    return df[COLUNAS_HISTORICO_FOLHA]


def salvar_historico_folha(df):
    _, _, _, aba_historico = obter_abas_sistema()
    executar_com_retry(aba_historico.clear)
    dados_lista = [COLUNAS_HISTORICO_FOLHA] + df[COLUNAS_HISTORICO_FOLHA].values.tolist()
    executar_com_retry(
        aba_historico.update,
        values=dados_lista,
        range_name="A1",
        value_input_option="USER_ENTERED",
    )
    carregar_historico_folha.clear()


# ==========================================
# MOTOR DE APURAÇÃO DO PONTO (MESMA REGRA DO PONTO)
# ==========================================
def calcular_resumo_diario(df_registros, mapa_feriados=None):
    if df_registros.empty:
        return pd.DataFrame()

    if mapa_feriados is None:
        mapa_feriados = {}

    linhas_resumo = []
    agrupado = df_registros.groupby(["Funcionário", "Data"], sort=False)

    for (func, data_str), grupo in agrupado:
        try:
            dt_data = datetime.strptime(data_str, "%d/%m/%Y").date()
            dia_semana_num = dt_data.weekday()
        except ValueError:
            dt_data = date.today()
            dia_semana_num = 0

        eh_feriado = bool(mapa_feriados.get(data_str, ""))
        tipos = grupo["Tipo Batida"].tolist()

        if "Abono / Atestado (8h)" in tipos:
            linhas_resumo.append({
                "Data_dt": dt_data,
                "Data": data_str,
                "Funcionário": func,
                "Trabalhado (h)": 8.0,
                "Extra Dia Útil (h)": 0.0,
                "Extra Fim de Semana / Feriado (h)": 0.0,
                "Falta / Atraso (h)": 0.0,
                "Status Dia": "Abono / Atestado",
            })
            continue

        def pegar_hora(tipo_nome):
            regs = grupo[grupo["Tipo Batida"] == tipo_nome]["Hora"].tolist()
            return regs[0] if regs else ""

        def para_minutos(hhmm):
            if not hhmm or ":" not in hhmm:
                return None
            partes = hhmm.split(":")
            return int(partes[0]) * 60 + int(partes[1])

        m_ent = para_minutos(pegar_hora("1. Entrada"))
        m_s_alm = para_minutos(pegar_hora("2. Saída Almoço"))
        m_v_alm = para_minutos(pegar_hora("3. Volta Almoço"))
        m_sai = para_minutos(pegar_hora("4. Saída"))

        minutos_trab = 0
        status_dia = "Incompleto"

        if (
            m_ent is not None
            and m_s_alm is not None
            and m_v_alm is not None
            and m_sai is not None
        ):
            manha = max(0, m_s_alm - m_ent)
            tarde = max(0, m_sai - m_v_alm)
            minutos_trab = manha + tarde
            status_dia = "Completo"
        elif m_ent is not None and m_sai is not None:
            bruto = max(0, m_sai - m_ent)
            minutos_trab = max(0, bruto - 60) if bruto > 360 else bruto
            status_dia = "Sem reg. almoço"

        horas_trab = minutos_trab / 60.0
        eh_fim_de_semana_ou_feriado = (dia_semana_num in (5, 6)) or eh_feriado

        if eh_fim_de_semana_ou_feriado:
            extra_util = 0.0
            extra_fds_fer = horas_trab
            falta_atraso = 0.0
        else:
            jornada_padrao = 8.0
            if status_dia == "Incompleto":
                extra_util = 0.0
                extra_fds_fer = 0.0
                falta_atraso = 0.0
            else:
                diff = horas_trab - jornada_padrao
                if abs(diff) <= (10 / 60.0):
                    extra_util = 0.0
                    falta_atraso = 0.0
                elif diff > 0:
                    extra_util = diff
                    falta_atraso = 0.0
                else:
                    extra_util = 0.0
                    falta_atraso = abs(diff)
            extra_fds_fer = 0.0

        linhas_resumo.append({
            "Data_dt": dt_data,
            "Data": data_str,
            "Funcionário": func,
            "Trabalhado (h)": horas_trab,
            "Extra Dia Útil (h)": extra_util,
            "Extra Fim de Semana / Feriado (h)": extra_fds_fer,
            "Falta / Atraso (h)": falta_atraso,
            "Status Dia": status_dia,
        })

    return pd.DataFrame(linhas_resumo)


def contar_dias_uteis_e_dsr(ano, mes, mapa_feriados):
    """Conta dias úteis (Seg-Sáb) e dias de descanso (Domingos + Feriados) no mês para DSR."""
    _, num_dias = calendar.monthrange(ano, mes)
    dias_uteis = 0
    dias_dsr = 0
    for d in range(1, num_dias + 1):
        dt = date(ano, mes, d)
        dt_str = dt.strftime("%d/%m/%Y")
        if dt.weekday() == 6 or dt_str in mapa_feriados:
            dias_dsr += 1
        else:
            dias_uteis += 1
    return max(1, dias_uteis), dias_dsr


# ==========================================
# CÁLCULOS TRABALHISTAS E TRIBUTÁRIOS (2026)
# ==========================================
def calcular_inss_2026(base_inss):
    """Tabela progressiva INSS 2026 (Portaria Interministerial MPS/MF)."""
    if base_inss <= 0:
        return 0.0
    faixas = [
        (1621.00, 0.075),
        (2902.84, 0.09),
        (4354.27, 0.12),
        (8475.55, 0.14),
    ]
    inss = 0.0
    limite_anterior = 0.0
    for teto, aliquota in faixas:
        if base_inss > limite_anterior:
            parcela = min(base_inss, teto) - limite_anterior
            inss += parcela * aliquota
            limite_anterior = teto
        else:
            break
    return round(inss, 2)


def calcular_irrf_2026(rendimento_tributavel, inss_descontado, num_dependentes=0):
    """Cálculo IRRF 2026 (Lei 15.270/2025: isenção até R$ 5.000 e redução gradual até R$ 7.350)."""
    if rendimento_tributavel <= 0:
        return 0.0

    deducao_dependentes = int(num_dependentes) * 189.59
    deducao_legal = inss_descontado + deducao_dependentes
    desconto_simplificado = 607.20
    deducao_aplicada = max(deducao_legal, desconto_simplificado)

    base_ir = max(0.0, rendimento_tributavel - deducao_aplicada)

    if base_ir <= 2428.80:
        imposto_tabela = 0.0
    elif base_ir <= 2826.65:
        imposto_tabela = base_ir * 0.075 - 182.16
    elif base_ir <= 3751.05:
        imposto_tabela = base_ir * 0.15 - 394.16
    elif base_ir <= 4664.68:
        imposto_tabela = base_ir * 0.225 - 675.49
    else:
        imposto_tabela = base_ir * 0.275 - 908.73

    imposto_tabela = max(0.0, imposto_tabela)

    if rendimento_tributavel <= 5000.00:
        return 0.0
    elif rendimento_tributavel <= 7350.00:
        redutor = max(0.0, 978.62 - (0.133145 * rendimento_tributavel))
        imposto_final = max(0.0, imposto_tabela - redutor)
        return round(imposto_final, 2)
    else:
        return round(imposto_tabela, 2)


def calcular_holerite_colaborador(
    cad_row,
    he_50_h,
    he_100_h,
    faltas_h,
    dias_uteis_mes,
    dias_dsr_mes,
    adiantamento_mes,
    ajuda_custo_mes,
    outros_proventos=0.0,
    outros_descontos=0.0,
):
    salario_base = parse_float_br(cad_row["Salário Base"])
    tem_peric = str(cad_row["Periculosidade 30%"]).strip().lower() == "sim"
    tem_vt = str(cad_row["Vale Transporte 6%"]).strip().lower() == "sim"
    dep_ir = int(parse_float_br(cad_row["Dependentes IR"]))

    val_periculosidade = round(salario_base * 0.30, 2) if tem_peric else 0.0

    # Base hora = (Salário Base + Periculosidade) / 220h (Súmula 132 TST)
    remuneracao_base_hora = salario_base + val_periculosidade
    valor_hora_normal = remuneracao_base_hora / 220.0

    val_he_50 = round(he_50_h * valor_hora_normal * 1.5, 2)
    val_he_100 = round(he_100_h * valor_hora_normal * 2.0, 2)

    # DSR sobre horas extras
    val_dsr = round(
        ((val_he_50 + val_he_100) / dias_uteis_mes) * dias_dsr_mes, 2
    )

    # Desconto de faltas/atrasos (calculado sobre o salário hora normal)
    val_faltas = round(faltas_h * (salario_base / 220.0), 2)

    # Base tributável (Ajuda de custo indenizatória não entra na base de INSS/IRRF/FGTS - Art. 457 CLT)
    base_tributavel = max(
        0.0,
        salario_base
        + val_periculosidade
        + val_he_50
        + val_he_100
        + val_dsr
        + outros_proventos
        - val_faltas,
    )

    val_inss = calcular_inss_2026(base_tributavel)
    val_irrf = calcular_irrf_2026(base_tributavel, val_inss, dep_ir)
    val_vt = round(salario_base * 0.06, 2) if tem_vt else 0.0
    val_fgts = round(base_tributavel * 0.08, 2)

    aj_custo = round(float(ajuda_custo_mes), 2)
    out_prov = round(float(outros_proventos), 2)
    adiant_val = round(float(adiantamento_mes), 2)
    out_desc = round(float(outros_descontos), 2)

    total_proventos = round(
        salario_base
        + val_periculosidade
        + val_he_50
        + val_he_100
        + val_dsr
        + aj_custo
        + out_prov,
        2,
    )
    total_descontos = round(
        val_faltas
        + val_inss
        + val_irrf
        + val_vt
        + adiant_val
        + out_desc,
        2,
    )
    liquido = round(total_proventos - total_descontos, 2)

    return {
        "Funcionário": cad_row["Funcionário"],
        "CPF": cad_row["CPF"],
        "Cargo": cad_row["Cargo"],
        "Data Admissão": cad_row["Data Admissão"],
        "Salário Base": salario_base,
        "Periculosidade": val_periculosidade,
        "HE 50% (h)": he_50_h,
        "Valor HE 50%": val_he_50,
        "HE 100% (h)": he_100_h,
        "Valor HE 100%": val_he_100,
        "DSR s/ Extras": val_dsr,
        "Ajuda de Custo": aj_custo,
        "Outros Proventos": out_prov,
        "Faltas/Atrasos (h)": faltas_h,
        "Desc. Faltas": val_faltas,
        "INSS": val_inss,
        "IRRF": val_irrf,
        "Vale Transporte": val_vt,
        "Adiantamento": adiant_val,
        "Outros Desc.": out_desc,
        "Total Proventos": total_proventos,
        "Total Descontos": total_descontos,
        "Salário Líquido": liquido,
        "Base Tributável": base_tributavel,
        "FGTS (8%)": val_fgts,
    }


# ==========================================
# GERADOR DE HOLERITE EM PDF (2 VIAS POR FOLHA A4)
# ==========================================
def desenhar_via_holerite(
    pdf,
    y_inicio,
    rotulo_via,
    dados,
    competencia_str,
    empresa_nome,
    empresa_cnpj,
    empresa_cidade,
):
    margem_x = 10
    largura_total = 190  # A4 retrato = 210mm - 20mm margens

    # Moldura externa da via (altura 132mm para caberem 2 vias na A4 de 297mm)
    altura_via = 132
    pdf.set_draw_color(60, 60, 60)
    pdf.set_line_width(0.3)
    pdf.rect(margem_x, y_inicio, largura_total, altura_via)

    # Cabeçalho Empresa + Título
    pdf.set_xy(margem_x, y_inicio)
    pdf.set_fill_color(235, 240, 247)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.cell(125, 5.5, texto_seguro_pdf(f" {empresa_nome}"), border="B", fill=True)
    pdf.set_font("Helvetica", "B", 8)
    pdf.cell(
        65,
        5.5,
        texto_seguro_pdf(f"RECIBO DE PAGAMENTO ({rotulo_via}) "),
        border="B",
        align="R",
        fill=True,
        ln=True,
    )

    pdf.set_x(margem_x)
    pdf.set_font("Helvetica", "", 7)
    pdf.cell(
        125,
        4.5,
        texto_seguro_pdf(f" CNPJ: {empresa_cnpj} | {empresa_cidade}"),
        border="B",
    )
    pdf.set_font("Helvetica", "B", 7.5)
    pdf.cell(
        65,
        4.5,
        texto_seguro_pdf(f"Competência: {competencia_str} "),
        border="B",
        align="R",
        ln=True,
    )

    # Dados do Colaborador
    pdf.set_x(margem_x)
    pdf.set_font("Helvetica", "B", 7.5)
    pdf.cell(
        95,
        5,
        texto_seguro_pdf(f" Colaborador: {dados['Funcionário']}"),
        border="B",
    )
    pdf.set_font("Helvetica", "", 7.2)
    pdf.cell(50, 5, texto_seguro_pdf(f"CPF: {dados['CPF']}"), border="B")
    pdf.cell(
        45,
        5,
        texto_seguro_pdf(f"Admissão: {dados['Data Admissão']}"),
        border="B",
        ln=True,
    )

    pdf.set_x(margem_x)
    pdf.cell(
        125,
        4.8,
        texto_seguro_pdf(f" Cargo / Função: {dados['Cargo']}"),
        border="B",
    )
    pdf.cell(
        65,
        4.8,
        texto_seguro_pdf(f"Salário Base: {formatar_moeda(dados['Salário Base'])} "),
        border="B",
        align="R",
        ln=True,
    )

    # Cabeçalho da Tabela de Eventos
    cols_w = [14, 84, 24, 34, 34]
    cols_t = ["Cód.", "Descrição do Evento", "Referência", "Proventos", "Descontos"]
    pdf.set_x(margem_x)
    pdf.set_fill_color(220, 230, 242)
    pdf.set_font("Helvetica", "B", 7.2)
    for w, titulo in zip(cols_w, cols_t):
        al = "C" if titulo in ("Cód.", "Referência") else ("R" if titulo in ("Proventos", "Descontos") else "L")
        pdf.cell(w, 5, texto_seguro_pdf(titulo), border=1, align=al, fill=True)
    pdf.ln()

    # Monta linhas de eventos ativos
    eventos = [
        ("001", "Salário Base Mensal", "220:00", formatar_moeda(dados["Salário Base"]), ""),
    ]
    if dados["Periculosidade"] > 0:
        eventos.append(
            ("012", "Adicional de Periculosidade (30%)", "30%", formatar_moeda(dados["Periculosidade"]), "")
        )
    if dados["Valor HE 50%"] > 0:
        eventos.append(
            ("020", "Horas Extras 50% (Dias Úteis)", formatar_horas(dados["HE 50% (h)"]), formatar_moeda(dados["Valor HE 50%"]), "")
        )
    if dados["Valor HE 100%"] > 0:
        eventos.append(
            ("021", "Horas Extras 100% (Sáb/Dom/Fer.)", formatar_horas(dados["HE 100% (h)"]), formatar_moeda(dados["Valor HE 100%"]), "")
        )
    if dados["DSR s/ Extras"] > 0:
        eventos.append(
            ("025", "DSR s/ Horas Extras", "-", formatar_moeda(dados["DSR s/ Extras"]), "")
        )
    if dados["Ajuda de Custo"] > 0:
        eventos.append(
            ("040", "Ajuda de Custo / Diárias", "-", formatar_moeda(dados["Ajuda de Custo"]), "")
        )
    if dados["Outros Proventos"] > 0:
        eventos.append(
            ("049", "Outros Proventos / Bonificação", "-", formatar_moeda(dados["Outros Proventos"]), "")
        )
    if dados["Desc. Faltas"] > 0:
        eventos.append(
            ("101", "Faltas / Atrasos Injustificados", formatar_horas(dados["Faltas/Atrasos (h)"]), "", formatar_moeda(dados["Desc. Faltas"]))
        )
    if dados["INSS"] > 0:
        eventos.append(
            ("201", "INSS Folha de Pagamento", "-", "", formatar_moeda(dados["INSS"]))
        )
    if dados["IRRF"] > 0:
        eventos.append(
            ("202", "IRRF - Imposto de Renda Retido", "-", "", formatar_moeda(dados["IRRF"]))
        )
    if dados["Vale Transporte"] > 0:
        eventos.append(
            ("210", "Vale-Transporte (6%)", "6%", "", formatar_moeda(dados["Vale Transporte"]))
        )
    if dados["Adiantamento"] > 0:
        eventos.append(
            ("215", "Adiantamento Salarial / Vales", "-", "", formatar_moeda(dados["Adiantamento"]))
        )
    if dados["Outros Desc."] > 0:
        eventos.append(
            ("299", "Outros Descontos", "-", "", formatar_moeda(dados["Outros Desc."]))
        )

    # Preenche até 12 linhas fixas para manter altura padrão da via
    max_linhas = 12
    pdf.set_font("Helvetica", "", 7)
    for idx in range(max_linhas):
        pdf.set_x(margem_x)
        if idx < len(eventos):
            cod, desc, ref, prov, desc_v = eventos[idx]
        else:
            cod, desc, ref, prov, desc_v = "", "", "", "", ""
        pdf.cell(cols_w[0], 4.3, texto_seguro_pdf(cod), border="LR", align="C")
        pdf.cell(cols_w[1], 4.3, texto_seguro_pdf(f" {desc}"), border="LR", align="L")
        pdf.cell(cols_w[2], 4.3, texto_seguro_pdf(ref), border="LR", align="C")
        pdf.cell(cols_w[3], 4.3, texto_seguro_pdf(f"{prov} "), border="LR", align="R")
        pdf.cell(cols_w[4], 4.3, texto_seguro_pdf(f"{desc_v} "), border="LR", align="R", ln=True)

    # Totais e Líquido a Receber
    pdf.set_x(margem_x)
    pdf.set_font("Helvetica", "B", 7.3)
    pdf.set_fill_color(245, 245, 245)
    pdf.cell(122, 5, texto_seguro_pdf("TOTAIS DE VENCIMENTOS E DESCONTOS:"), border=1, align="R", fill=True)
    pdf.cell(34, 5, texto_seguro_pdf(f"{formatar_moeda(dados['Total Proventos'])} "), border=1, align="R", fill=True)
    pdf.cell(34, 5, texto_seguro_pdf(f"{formatar_moeda(dados['Total Descontos'])} "), border=1, align="R", fill=True, ln=True)

    # Rodapé de Bases (INSS, FGTS, IRRF) + Valor Líquido
    pdf.set_x(margem_x)
    pdf.set_font("Helvetica", "", 6.8)
    bases_txt = (
        f" Base INSS: {formatar_moeda(dados['Base Tributável'])}  |  "
        f"Base FGTS: {formatar_moeda(dados['Base Tributável'])}  |  "
        f"FGTS Mês (8%): {formatar_moeda(dados['FGTS (8%)'])}"
    )
    pdf.cell(122, 5.5, texto_seguro_pdf(bases_txt), border=1, align="L")
    pdf.set_fill_color(220, 235, 222)
    pdf.set_font("Helvetica", "B", 8)
    pdf.cell(
        68,
        5.5,
        texto_seguro_pdf(f"LÍQUIDO A RECEBER: {formatar_moeda(dados['Salário Líquido'])} "),
        border=1,
        align="R",
        fill=True,
        ln=True,
    )

    # Declaração e Assinatura
    pdf.set_x(margem_x)
    pdf.set_font("Helvetica", "", 6.6)
    pdf.cell(
        190,
        4.2,
        texto_seguro_pdf(
            " Declaro ter recebido a importância líquida discriminada neste recibo, correspondente aos serviços prestados na competência acima."
        ),
        ln=True,
    )
    pdf.ln(3.5)
    pdf.set_x(margem_x)
    pdf.set_font("Helvetica", "", 7)
    pdf.cell(60, 4, "   Data: ____/____/20____", align="L")
    pdf.cell(130, 4, "_________________________________________________________   ", align="R", ln=True)
    pdf.set_x(margem_x)
    pdf.set_font("Helvetica", "B", 6.8)
    pdf.cell(60, 3.5, "")
    pdf.cell(
        130,
        3.5,
        texto_seguro_pdf(f"Assinatura: {dados['Funcionário']}   "),
        align="R",
        ln=True,
    )


def gerar_pdf_holerite_2_vias(
    lista_dados_holerites,
    competencia_str,
    empresa_nome="DIELÉTRICA LTDA",
    empresa_cnpj="00.000.000/0001-00",
    empresa_cidade="Manaus - AM",
):
    """Gera PDF A4 com 2 vias por página (1ª Via Empregador em cima, 2ª Via Empregado embaixo)."""
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=False)

    for dados in lista_dados_holerites:
        pdf.add_page()

        # 1ª Via (Topo da A4: y = 8mm)
        desenhar_via_holerite(
            pdf,
            y_inicio=8,
            rotulo_via="1ª VIA - EMPREGADOR",
            dados=dados,
            competencia_str=competencia_str,
            empresa_nome=empresa_nome,
            empresa_cnpj=empresa_cnpj,
            empresa_cidade=empresa_cidade,
        )

        # Linha pontilhada de corte no meio da A4 (y = 148.5mm)
        pdf.set_draw_color(130, 130, 130)
        pdf.set_line_width(0.2)
        y_corte = 148.5
        for x_dash in range(10, 200, 4):
            pdf.line(x_dash, y_corte, x_dash + 2, y_corte)

        # 2ª Via (Metade inferior da A4: y = 156mm)
        desenhar_via_holerite(
            pdf,
            y_inicio=156,
            rotulo_via="2ª VIA - EMPREGADO",
            dados=dados,
            competencia_str=competencia_str,
            empresa_nome=empresa_nome,
            empresa_cnpj=empresa_cnpj,
            empresa_cidade=empresa_cidade,
        )

    return bytes(pdf.output())


# ==========================================
# INTERFACE PRINCIPAL DO GESTOR
# ==========================================
agora_manaus = datetime.now(FUSO_MANAUS)
gestor_atual = st.session_state["folha_gestor"]

c1, c2, c3 = st.columns([4, 2.5, 1])
with c1:
    st.title("Folha de Pagamento & Holerite")
    st.caption("Integrado automaticamente com a planilha de Controle de Ponto")
with c2:
    st.markdown(
        f"**Gestor:** {gestor_atual}  \n"
        f"**Data/Hora (Manaus):** {agora_manaus.strftime('%d/%m/%Y %H:%M')}"
    )
with c3:
    if st.button("Sair"):
        st.session_state["folha_gestor"] = None
        st.rerun()

aba_calculo, aba_cadastro, aba_historico = st.tabs([
    "1. Processar Folha & Gerar Holerite PDF",
    "2. Cadastro Salarial dos Funcionários",
    "3. Histórico de Folhas Fechadas",
])

df_ponto = carregar_registros_ponto()
df_feriados = carregar_feriados()
df_cadastro = carregar_cadastro_salarial()
mapa_feriados = dict(zip(df_feriados["Data"], df_feriados["Descrição"]))

# ==========================================
# ABA 1: PROCESSAR FOLHA & HOLERITE 2 VIAS
# ==========================================
with aba_calculo:
    col_top_a, col_top_b, col_top_c, col_top_d = st.columns([1, 1.3, 1.8, 1.4])
    ano_sel = col_top_a.selectbox(
        "Ano:",
        [str(a) for a in range(agora_manaus.year, 2024, -1)],
    )
    mes_num_sel = col_top_b.selectbox(
        "Mês de Competência:",
        options=list(NOMES_MESES.keys()),
        index=agora_manaus.month - 1,
        format_func=lambda m: NOMES_MESES[m],
    )
    empresa_nome_in = col_top_c.text_input(
        "Razão Social no Holerite:", value="DIELÉTRICA LTDA"
    )
    empresa_cnpj_in = col_top_d.text_input(
        "CNPJ:", value="00.000.000/0001-00"
    )

    if st.button("Sincronizar Batidas do Ponto"):
        carregar_registros_ponto.clear()
        carregar_feriados.clear()
        carregar_cadastro_salarial.clear()
        st.rerun()

    if df_cadastro.empty:
        st.warning(
            "Nenhum funcionário cadastrado na aba 'Cadastro_Salarial'. Vá até a aba **2. Cadastro Salarial dos Funcionários** para cadastrar os salários primeiro."
        )
    else:
        df_ativos = df_cadastro[
            df_cadastro["Ativo"].str.strip().str.lower() != "não"
        ].copy()

        # Filtra registros do ponto para a competência selecionada
        df_ponto_calc = df_ponto.copy()
        if not df_ponto_calc.empty:
            df_ponto_calc["Data_dt"] = pd.to_datetime(
                df_ponto_calc["Data"], format="%d/%m/%Y", errors="coerce"
            )
            df_ponto_mes = df_ponto_calc[
                (df_ponto_calc["Data_dt"].dt.year == int(ano_sel))
                & (df_ponto_calc["Data_dt"].dt.month == int(mes_num_sel))
            ]
        else:
            df_ponto_mes = pd.DataFrame(columns=COLUNAS_PONTO)

        df_resumo_ponto = calcular_resumo_diario(df_ponto_mes, mapa_feriados)
        dias_uteis_mes, dias_dsr_mes = contar_dias_uteis_e_dsr(
            int(ano_sel), int(mes_num_sel), mapa_feriados
        )

        st.info(
            f"Competência **{NOMES_MESES[mes_num_sel]}/{ano_sel}** — "
            f"Dias Úteis para DSR: **{dias_uteis_mes}** | Domingos/Feriados para DSR: **{dias_dsr_mes}**"
        )

        # Tabela editável para lançamentos variáveis do mês (Adiantamento, Ajuda de Custo, Outros)
        st.markdown("### Conferência e Lançamentos Variáveis do Mês")
        st.caption(
            "As horas extras (50% e 100%) e faltas são puxadas automaticamente do ponto. Ajuste abaixo valores pontuais de Adiantamento, Ajuda de Custo ou Outros descontos/bônus antes de calcular."
        )

        linhas_inputs = []
        for _, row_c in df_ativos.iterrows():
            nome_f = row_c["Funcionário"]
            if not df_resumo_ponto.empty and nome_f in df_resumo_ponto["Funcionário"].values:
                sub_p = df_resumo_ponto[df_resumo_ponto["Funcionário"] == nome_f]
                he50 = float(sub_p["Extra Dia Útil (h)"].sum())
                he100 = float(sub_p["Extra Fim de Semana / Feriado (h)"].sum())
                faltas = float(sub_p["Falta / Atraso (h)"].sum())
            else:
                he50, he100, faltas = 0.0, 0.0, 0.0

            linhas_inputs.append({
                "Funcionário": nome_f,
                "Salário Base": parse_float_br(row_c["Salário Base"]),
                "Peric. 30%": row_c["Periculosidade 30%"],
                "VT 6%": row_c["Vale Transporte 6%"],
                "HE 50% (h)": round(he50, 2),
                "HE 100% (h)": round(he100, 2),
                "Faltas (h)": round(faltas, 2),
                "Adiantamento (R$)": parse_float_br(row_c["Adiantamento Fixo"]),
                "Ajuda de Custo (R$)": parse_float_br(row_c["Ajuda Custo Fixa"]),
                "Outros Proventos (R$)": 0.0,
                "Outros Descontos (R$)": 0.0,
            })

        df_edicao_mes = st.data_editor(
            pd.DataFrame(linhas_inputs),
            use_container_width=True,
            hide_index=True,
            disabled=["Funcionário", "Salário Base", "Peric. 30%", "VT 6%"],
            key=f"editor_folha_{ano_sel}_{mes_num_sel}",
        )

        # Processa o cálculo completo de cada funcionário
        resultados_folha = []
        for _, row_ed in df_edicao_mes.iterrows():
            nome_f = row_ed["Funcionário"]
            cad_row = df_ativos[df_ativos["Funcionário"] == nome_f].iloc[0]
            res = calcular_holerite_colaborador(
                cad_row=cad_row,
                he_50_h=float(row_ed["HE 50% (h)"]),
                he_100_h=float(row_ed["HE 100% (h)"]),
                faltas_h=float(row_ed["Faltas (h)"]),
                dias_uteis_mes=dias_uteis_mes,
                dias_dsr_mes=dias_dsr_mes,
                adiantamento_mes=float(row_ed["Adiantamento (R$)"]),
                ajuda_custo_mes=float(row_ed["Ajuda de Custo (R$)"]),
                outros_proventos=float(row_ed["Outros Proventos (R$)"]),
                outros_descontos=float(row_ed["Outros Descontos (R$)"]),
            )
            resultados_folha.append(res)

        df_calc_final = pd.DataFrame(resultados_folha)

        st.divider()
        st.markdown("### Resumo Consolidado da Folha")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total Proventos", formatar_moeda(df_calc_final["Total Proventos"].sum()))
        m2.metric("Total Descontos", formatar_moeda(df_calc_final["Total Descontos"].sum()))
        m3.metric("Total Líquido a Pagar", formatar_moeda(df_calc_final["Salário Líquido"].sum()))
        m4.metric("Total FGTS (8%)", formatar_moeda(df_calc_final["FGTS (8%)"].sum()))

        df_exib = df_calc_final.copy()
        cols_moeda = [
            "Salário Base",
            "Periculosidade",
            "Valor HE 50%",
            "Valor HE 100%",
            "DSR s/ Extras",
            "Ajuda de Custo",
            "Desc. Faltas",
            "INSS",
            "IRRF",
            "Vale Transporte",
            "Adiantamento",
            "Total Proventos",
            "Total Descontos",
            "Salário Líquido",
            "FGTS (8%)",
        ]
        for c_m in cols_moeda:
            df_exib[c_m] = df_exib[c_m].map(formatar_moeda)

        st.dataframe(
            df_exib[
                [
                    "Funcionário",
                    "Salário Base",
                    "Periculosidade",
                    "Valor HE 50%",
                    "Valor HE 100%",
                    "DSR s/ Extras",
                    "Ajuda de Custo",
                    "INSS",
                    "IRRF",
                    "Vale Transporte",
                    "Adiantamento",
                    "Salário Líquido",
                ]
            ],
            use_container_width=True,
            hide_index=True,
        )

        st.divider()
        st.markdown("### Emitir Holerites em PDF (2 Vias por Folha A4)")

        competencia_label = f"{NOMES_MESES[mes_num_sel]}/{ano_sel}"
        ca1, ca2, ca3 = st.columns([2, 1.5, 1.5])

        opcoes_pdf_func = ["Todos os Funcionários (Lote Único)"] + df_calc_final["Funcionário"].tolist()
        escolha_pdf = ca1.selectbox("Selecionar Colaborador:", opcoes_pdf_func)

        if escolha_pdf == "Todos os Funcionários (Lote Único)":
            lista_para_pdf = resultados_folha
            nome_arq_pdf = f"Holerites_Equipe_{ano_sel}_{mes_num_sel:02d}_2Vias.pdf"
        else:
            lista_para_pdf = [r for r in resultados_folha if r["Funcionário"] == escolha_pdf]
            nome_arq_pdf = f"Holerite_{escolha_pdf}_{ano_sel}_{mes_num_sel:02d}_2Vias.pdf".replace(" ", "_")

        bytes_pdf_holerite = gerar_pdf_holerite_2_vias(
            lista_dados_holerites=lista_para_pdf,
            competencia_str=competencia_label,
            empresa_nome=empresa_nome_in,
            empresa_cnpj=empresa_cnpj_in,
        )

        with ca2:
            st.write("")
            st.write("")
            st.download_button(
                label="Baixar Holerite PDF (2 Vias / A4)",
                data=bytes_pdf_holerite,
                file_name=nome_arq_pdf,
                mime="application/pdf",
                type="primary",
                use_container_width=True,
            )

        with ca3:
            st.write("")
            st.write("")
            if st.button("Salvar Fechamento no Histórico", use_container_width=True):
                df_hist_atual = carregar_historico_folha()
                df_hist_atual = df_hist_atual[
                    df_hist_atual["Competência"] != competencia_label
                ]
                dt_fech = agora_manaus.strftime("%d/%m/%Y %H:%M")
                novas_linhas_hist = []
                for idx_h, r in enumerate(resultados_folha):
                    novas_linhas_hist.append({
                        "ID Folha": f"{ano_sel}{mes_num_sel:02d}{idx_h:02d}",
                        "Competência": competencia_label,
                        "Funcionário": r["Funcionário"],
                        "Cargo": r["Cargo"],
                        "Salário Base": f"{r['Salário Base']:.2f}",
                        "Periculosidade": f"{r['Periculosidade']:.2f}",
                        "HE 50% (h)": f"{r['HE 50% (h)']:.2f}",
                        "Valor HE 50%": f"{r['Valor HE 50%']:.2f}",
                        "HE 100% (h)": f"{r['HE 100% (h)']:.2f}",
                        "Valor HE 100%": f"{r['Valor HE 100%']:.2f}",
                        "DSR s/ Extras": f"{r['DSR s/ Extras']:.2f}",
                        "Ajuda de Custo": f"{r['Ajuda de Custo']:.2f}",
                        "Faltas/Atrasos (h)": f"{r['Faltas/Atrasos (h)']:.2f}",
                        "Desc. Faltas": f"{r['Desc. Faltas']:.2f}",
                        "INSS": f"{r['INSS']:.2f}",
                        "IRRF": f"{r['IRRF']:.2f}",
                        "Vale Transporte": f"{r['Vale Transporte']:.2f}",
                        "Adiantamento": f"{r['Adiantamento']:.2f}",
                        "Outros Desc.": f"{r['Outros Desc.']:.2f}",
                        "Total Proventos": f"{r['Total Proventos']:.2f}",
                        "Total Descontos": f"{r['Total Descontos']:.2f}",
                        "Salário Líquido": f"{r['Salário Líquido']:.2f}",
                        "FGTS (8%)": f"{r['FGTS (8%)']:.2f}",
                        "Data Fechamento": dt_fech,
                    })
                df_hist_novo = pd.concat(
                    [df_hist_atual, pd.DataFrame(novas_linhas_hist)],
                    ignore_index=True,
                )
                salvar_historico_folha(df_hist_novo)
                st.success(f"Folha de {competencia_label} salva na aba 'Historico_Folha'!")

# ==========================================
# ABA 2: CADASTRO SALARIAL DOS FUNCIONÁRIOS
# ==========================================
with aba_cadastro:
    st.subheader("Cadastro Salarial e Benefícios Fixos")
    st.caption(
        "Importante: O nome do funcionário deve ser **idêntico** ao nome cadastrado nos Secrets (`usuarios_ponto` / `gestores`) do aplicativo de ponto."
    )

    nomes_secrets = sorted(
        list(
            set(
                list(st.secrets.get("usuarios_ponto", {}).keys())
                + list(st.secrets.get("gestores", {}).keys())
                + (df_ponto["Funcionário"].unique().tolist() if not df_ponto.empty else [])
            )
        )
    )

    with st.form("form_cadastrar_funcionario", clear_on_submit=True):
        fc1, fc2, fc3, fc4 = st.columns([2, 1.3, 1.8, 1.2])
        if nomes_secrets:
            nome_cad = fc1.selectbox("Funcionário (do Ponto) *:", options=nomes_secrets)
        else:
            nome_cad = fc1.text_input("Nome do Funcionário *:")
        cpf_cad = fc2.text_input("CPF:", placeholder="000.000.000-00")
        cargo_cad = fc3.text_input("Cargo / Função:", value="Técnico em Eletrotécnica")
        adm_cad = fc4.date_input("Data Admissão:", value=date.today(), format="DD/MM/YYYY")

        fc5, fc6, fc7, fc8, fc9, fc10 = st.columns(6)
        sal_cad = fc5.number_input("Salário Base (R$) *:", min_value=0.0, value=2500.0, step=100.0)
        peric_cad = fc6.selectbox("Periculosidade 30%:", ["Sim", "Não"])
        vt_cad = fc7.selectbox("Vale Transporte 6%:", ["Sim", "Não"])
        dep_cad = fc8.number_input("Dependentes IR:", min_value=0, max_value=15, value=0, step=1)
        adiant_cad = fc9.number_input("Adiantamento Fixo (R$):", min_value=0.0, value=0.0, step=50.0)
        ajuda_cad = fc10.number_input("Ajuda Custo Fixa (R$):", min_value=0.0, value=0.0, step=50.0)

        if st.form_submit_button("Salvar / Atualizar Cadastro do Funcionário", type="primary"):
            if not str(nome_cad).strip():
                st.error("Informe o nome do funcionário.")
            else:
                df_cad_atual = carregar_cadastro_salarial()
                df_cad_atual = df_cad_atual[
                    df_cad_atual["Funcionário"] != str(nome_cad).strip()
                ]
                nova_linha_cad = pd.DataFrame([{
                    "Funcionário": str(nome_cad).strip(),
                    "CPF": cpf_cad.strip(),
                    "Cargo": cargo_cad.strip(),
                    "Data Admissão": adm_cad.strftime("%d/%m/%Y"),
                    "Salário Base": f"{sal_cad:.2f}",
                    "Periculosidade 30%": peric_cad,
                    "Vale Transporte 6%": vt_cad,
                    "Dependentes IR": str(int(dep_cad)),
                    "Adiantamento Fixo": f"{adiant_cad:.2f}",
                    "Ajuda Custo Fixa": f"{ajuda_cad:.2f}",
                    "Ativo": "Sim",
                }])
                df_cad_novo = pd.concat([df_cad_atual, nova_linha_cad], ignore_index=True)
                salvar_cadastro_salarial(df_cad_novo)
                st.success(f"Cadastro de **{nome_cad}** salvo com sucesso!")
                st.rerun()

    st.divider()
    st.markdown("#### Colaboradores Cadastrados")
    if df_cadastro.empty:
        st.info("Nenhum colaborador cadastrado ainda.")
    else:
        st.dataframe(df_cadastro, use_container_width=True, hide_index=True)

        with st.expander("Excluir Cadastro de Colaborador"):
            func_del = st.selectbox(
                "Selecione o colaborador para remover:",
                options=df_cadastro["Funcionário"].tolist(),
            )
            if st.button("Remover Colaborador"):
                df_rest = df_cadastro[df_cadastro["Funcionário"] != func_del].reset_index(drop=True)
                salvar_cadastro_salarial(df_rest)
                st.success(f"{func_del} removido do cadastro salarial.")
                st.rerun()

# ==========================================
# ABA 3: HISTÓRICO DE FOLHAS FECHADAS
# ==========================================
with aba_historico:
    st.subheader("Histórico de Folhas Salvas")
    df_hist = carregar_historico_folha()
    if df_hist.empty:
        st.info("Nenhuma folha fechada salva ainda.")
    else:
        comp_filtro = st.selectbox(
            "Filtrar por Competência:",
            ["Todas"] + sorted(df_hist["Competência"].unique().tolist(), reverse=True),
        )
        df_h_exib = (
            df_hist
            if comp_filtro == "Todas"
            else df_hist[df_hist["Competência"] == comp_filtro]
        )
        st.dataframe(df_h_exib, use_container_width=True, hide_index=True)

        csv_hist = df_h_exib.to_csv(index=False, sep=";").encode("utf-8-sig")
        st.download_button(
            label="Exportar Histórico para Excel (CSV)",
            data=csv_hist,
            file_name="historico_folha_pagamento.csv",
            mime="text/csv",
        )
