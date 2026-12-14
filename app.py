import io
import os
import re
import tempfile
from datetime import datetime
import requests
import pandas as pd
import streamlit as st
from PIL import Image
from fpdf import FPDF
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

LOGO_CRFBA_URL = "https://www.crf-ba.org.br/wp-content/uploads/2022/05/CRF-BA-Logotipo_Prancheta1-3.png"

st.set_page_config(
    page_title="Mapa de Preços CRF-BA — PNCP & Compras.gov.br",
    page_icon="🏛️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==========================================================
# TEMA CLARO INSTITUCIONAL (CORES DA LOGO DO CRF-BA)
# ==========================================================
st.markdown("""
<style>
    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }
    [data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #CBD5E1 !important;
    }
    [data-testid="stSidebar"] *, .stApp label, .stApp p, .stApp span, .stApp div {
        color: #0F172A;
    }
    input, textarea, [data-baseweb="select"] > div, [data-testid="stFileUploaderDropzone"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border-color: #CBD5E1 !important;
    }
    .crfba-header {
        background-color: #FFFFFF !important;
        border: 1px solid #CBD5E1;
        border-left: 6px solid #0F2E52;
        border-radius: 8px;
        padding: 14px 18px;
        margin-bottom: 14px;
    }
    .crfba-title {
        color: #0F2E52 !important;
        font-size: 1.35rem;
        font-weight: 700;
        margin: 0;
    }
    .crfba-sub {
        color: #175275 !important;
        font-size: 0.92rem;
        margin: 2px 0 0 0;
    }
</style>
""", unsafe_allow_html=True)

TABELA_EXEMPLO_CSV = """Data Pub.,UF,Órgão,Qtd,Unid.,Valor Unit. Homologado,Fornecedor,Link PNCP
04/12/2026,BA,Fundo Estadual de Saúde do Estado da Bahia,6,Un,"R$ 699,65",PSJTECH Com Varejista Especializado de E e Serv de Informática Eireli,https://pncp.gov.br/editais/05816630000152/2026/9318
23/11/2026,SE,Conselho Regional de Fisioterapia e Terapia Ocupacional da 17ª Região - CREFITO-17,2,Unidade,"R$ 1.690,00",Marcus Vinicius Ramos Seixas,https://pncp.gov.br/editais/31687131000112/2026/14
17/11/2026,PB,João Pessoa Assembleia Legislativa,2,Unidade,"R$ 1.107,55",Campos Equipamentos e Refrigeração Ltda,https://pncp.gov.br/editais/09283912000192/2026/103
13/11/2026,BA,Fundo Estadual de Saúde do Estado da Bahia,6,Un,"R$ 399,00",S & A Distribuição e Serviços Ltda,https://pncp.gov.br/editais/05816630000152/2026/8630
12/11/2026,BA,Fundação Inst. Bras. de Geografia e Estatística - IBGE,6,Unidade,"R$ 673,99",66.154.432 Thaywane Silva dos Santos,https://pncp.gov.br/editais/33787094000140/2026/607
12/11/2026,BA,Fundação Inst. Bras. de Geografia e Estatística - IBGE,11,Unidade,"R$ 647,00",Nacional Licitações Ltda,https://pncp.gov.br/editais/33787094000140/2026/607
10/11/2026,BA,Companhia de Pesquisa de Recursos Minerais - CPRM,13,Unidade,"R$ 1.480,00",Alta Dimensão Comércio e Representações Ltda,https://pncp.gov.br/editais/00091652000189/2026/607
05/11/2026,BA,Conselho Regional de Enfermagem da Bahia - Coren-BA,5,Unidade,"R$ 709,99",Refinar Empresarial Assessoria em Controles Administrativos Ltda,https://pncp.gov.br/editais/15679277000160/2026/15
13/10/2026,CE,Companhia de Pesquisa de Recursos Minerais - CPRM,1,Unidade,"R$ 1.600,00",R P Celestino de Barros Ltda,https://pncp.gov.br/editais/00091652000189/2026/421
20/10/2026,PE,Fundação de Amparo à Ciência e Tecnologia - FACEPE,2,UN,"R$ 1.389,90",N4 Tecnologia Soluções em Informática Ltda,https://pncp.gov.br/editais/24566440000179/2026/53
21/09/2026,BA,"Instituto Federal de Educação, Ciência e Tecnologia Baiano",4,Unidade,"R$ 478,00",Refinar Empresarial Assessoria em Controles Administrativos Ltda,https://pncp.gov.br/editais/10724903000179/2025/366
10/08/2026,BA,Universidade do Estado da Bahia - UNEB,2,Un,"R$ 641,97",PSJTECH Com Varejista Especializado de E e Serv de Informática Eireli,https://pncp.gov.br/editais/14485841000140/2026/1952
30/07/2026,BA,Conselho Regional de Engenharia e Agronomia da Bahia - CREA-BA,2,Unidade,"R$ 1.330,00",Superbrasil Comércio e Serviços de Purificadores de Água e Artigos do Vestuário e Acessórios Ltda,https://pncp.gov.br/editais/15233026000157/2026/79
10/07/2026,BA,Ministério Público do Estado da Bahia,7,Unidade,"R$ 788,41",DMGR Comércio de Máquinas e Equipamentos Industriais Ltda,https://pncp.gov.br/editais/04142491000166/2026/141
10/07/2026,BA,Ministério Público do Estado da Bahia,3,Unidade,"R$ 790,10",DMGR Comércio de Máquinas e Equipamentos Industriais Ltda,https://pncp.gov.br/editais/04142491000166/2026/141
25/06/2026,BA,Universidade do Estado da Bahia - UNEB,1,Un,"R$ 628,00",67.064.993 Daniele Espírito Santo dos Santos,https://pncp.gov.br/editais/14485841000140/2026/1396
27/04/2026,PE,Justiça Federal de Primeira Instância,25,Unidade,"R$ 814,46",M H Comércio e Serviços Ltda,https://pncp.gov.br/editais/00508903000188/2026/757
30/03/2026,BA,Agência Estadual de Defesa Agropecuária da Bahia - ADAB,3,Un,"R$ 555,89",Lucas Nunes dos Santos 05646992508,https://pncp.gov.br/editais/03057966000153/2026/47
17/03/2026,BA,Conselho Regional de Engenharia e Agronomia da Bahia - CREA-BA,1,Unidade,"R$ 1.299,00",Manprime Soluções Ltda,https://pncp.gov.br/editais/15233026000157/2026/49
08/01/2026,BA,Conselho Regional de Engenharia e Agronomia da Bahia - CREA-BA,2,Unidade,"R$ 1.124,00",Global Fixtech Comércio e Serviços de Informática Ltda,https://pncp.gov.br/editais/15233026000157/2025/125"""

def parse_moeda(val):
    if pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = re.sub(r"[^\d,.-]", "", str(val).strip())
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0

def brl(v):
    return "R$ " + f"{float(v or 0.0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def limpar_latin1(txt):
    s = str(txt or "")
    for k, v in {"—": "-", "–": "-", "“": '"', "”": '"', "’": "'", "≤": "<=", "≥": ">="}.items():
        s = s.replace(k, v)
    return s.encode("latin-1", "replace").decode("latin-1")

@st.cache_data(ttl=86400, show_spinner=False)
def baixar_logo_crfba():
    try:
        r = requests.get(LOGO_CRFBA_URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
        if r.status_code == 200 and r.content:
            img = Image.open(io.BytesIO(r.content)).convert("RGBA")
            bg = Image.new("RGB", img.size, (255, 255, 255))
            bg.paste(img, mask=img.split()[3])
            buf = io.BytesIO()
            bg.save(buf, format="PNG")
            return buf.getvalue()
    except Exception:
        pass
    return None

def normalizar_csv_ou_tabela(df_raw):
    df = df_raw.copy()
    df.columns = [str(c).replace("\ufeff", "").strip() for c in df.columns]

    # Caso seja o export bruto de contratações do PNCP
    if "Descrição do Objeto da Contratação" in df.columns and "Valor Unit. Homologado" not in df.columns:
        out = pd.DataFrame({
            "Compor": True,
            "Item": df.get("Descrição do Objeto da Contratação", ""),
            "Data Pub.": df.get("Data de Publicação no PNCP", ""),
            "UF": df.get("Sigla UF da Unidade Compradora/Vendedora", ""),
            "Órgão": df.get("Razão Social do Órgão/Entidade da Contratação", ""),
            "Qtd": 1,
            "Unid.": "Unidade",
            "Valor_Num": df.get("Valor Total Homologado da Contratação", 0).apply(parse_moeda),
            "Fornecedor": "",
            "Link PNCP": df.get("Link para detalhamento da Contratação no Portal", "")
        })
        return out

    col_val = "Valor Unit. Homologado" if "Valor Unit. Homologado" in df.columns else df.columns[min(5, len(df.columns)-1)]
    out = pd.DataFrame({
        "Compor": True,
        "Item": df.get("Item", "Purificador de água"),
        "Data Pub.": df.get("Data Pub.", ""),
        "UF": df.get("UF", ""),
        "Órgão": df.get("Órgão", ""),
        "Qtd": df.get("Qtd", 1),
        "Unid.": df.get("Unid.", "Unidade"),
        "Valor_Num": df[col_val].apply(parse_moeda),
        "Fornecedor": df.get("Fornecedor", ""),
        "Link PNCP": df.get("Link PNCP", "")
    })
    return out.drop_duplicates(subset=["Órgão", "Data Pub.", "Valor_Num", "Fornecedor"]).reset_index(drop=True)

def buscar_comprasgov_catmat(codigo_catmat, uf=""):
    cod = re.sub(r"\D", "", str(codigo_catmat or ""))
    if not cod:
        return pd.DataFrame()
    url = "https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/1_consultarMaterial"
    for params in [
        {"pagina": 1, "tamanhoPagina": 100, "codigoItemCatalogo": cod},
        {"pagina": 1, "tamanhoPagina": 100, "tipo": "codigoItemCatalogo", "codigo": cod}
    ]:
        try:
            r = requests.get(url, params=params, headers={"User-Agent": "Mozilla/5.0"}, timeout=25)
            if r.status_code == 200 and r.content:
                regs = r.json().get("resultado", [])
                if regs:
                    linhas = []
                    for reg in regs:
                        u_reg = str(reg.get("estado") or reg.get("uf") or "").strip().upper()
                        if uf and u_reg and u_reg != uf.upper():
                            continue
                        p = parse_moeda(reg.get("precoUnitario") or reg.get("valorUnitario") or 0)
                        if p > 0:
                            linhas.append({
                                "Compor": True,
                                "Item": str(reg.get("descricaoItem") or f"CATMAT {cod}")[:80],
                                "Data Pub.": str(reg.get("dataResultado") or reg.get("dataCompra") or "")[:10],
                                "UF": u_reg,
                                "Órgão": str(reg.get("nomeUasg") or reg.get("nomeOrgao") or ""),
                                "Qtd": reg.get("quantidade", 1),
                                "Unid.": str(reg.get("siglaUnidadeFornecimento") or "Unidade"),
                                "Valor_Num": p,
                                "Fornecedor": str(reg.get("nomeFornecedor") or ""),
                                "Link PNCP": "https://pesquisaprecos.compras.gov.br/"
                            })
                    return pd.DataFrame(linhas)
        except Exception:
            continue
    return pd.DataFrame()

def calcular_estatisticas(df_sel):
    if df_sel.empty:
        return {"n": 0, "min": 0.0, "max": 0.0, "media": 0.0, "mediana": 0.0, "std_s": 0.0, "cv_s": 0.0}
    vals = df_sel["Valor_Num"].astype(float)
    n = len(vals)
    media = float(vals.mean())
    mediana = float(vals.median())
    std_s = float(vals.std(ddof=1)) if n > 1 else 0.0
    cv_s = (std_s / media * 100.0) if media > 0 else 0.0
    return {
        "n": n,
        "min": float(vals.min()),
        "max": float(vals.max()),
        "media": media,
        "mediana": mediana,
        "std_s": std_s,
        "cv_s": cv_s
    }

def gerar_justificativa_texto(objeto, cotacao_alvo, stats, df_sel):
    orgaos_qtd = df_sel["Órgão"].nunique() if not df_sel.empty else 0
    ref_sugerida = stats["mediana"] if stats["cv_s"] > 25.0 else stats["media"]
    criterio_nome = "Mediana (CV > 25%)" if stats["cv_s"] > 25.0 else "Média (CV <= 25%)"
    return (
        f"A presente pesquisa de preços instrui a contratação de '{objeto}', em observância ao art. 23 da Lei nº 14.133/2021 "
        f"e à IN SEGES/ME nº 65/2021. Foram reunidas {stats['n']} amostras válidas provenientes de {orgaos_qtd} órgãos/fontes, "
        f"apurando-se menor preço de {brl(stats['min'])}, maior preço de {brl(stats['max'])}, média de {brl(stats['media'])}, "
        f"mediana de {brl(stats['mediana'])} e coeficiente de variação (CV) de {stats['cv_s']:.2f}%. "
        f"O parâmetro estatístico indicado pelo critério de dispersão é {brl(ref_sugerida)} ({criterio_nome}). "
        f"Para o valor pretendido/cotado de {brl(cotacao_alvo)}, registra-se a comparação frente às referências apuradas "
        f"e a necessidade de conferir especificações técnicas, unidade de fornecimento e condições de entrega/instalação nos autos."
    )

def gerar_docx_relatorio(titulo, objeto, processo, stats, df_sel, justificativa, logo_bytes):
    tmp_logo = None
    if logo_bytes:
        f = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        f.write(logo_bytes)
        f.close()
        tmp_logo = f.name
    try:
        doc = Document()
        sec = doc.sections[0]
        sec.top_margin = Inches(0.7)
        sec.bottom_margin = Inches(0.7)
        sec.left_margin = Inches(0.7)
        sec.right_margin = Inches(0.7)

        navy = RGBColor(15, 46, 82)
        dark = RGBColor(30, 41, 59)

        if tmp_logo and os.path.exists(tmp_logo):
            p_img = doc.add_paragraph()
            p_img.add_run().add_picture(tmp_logo, width=Inches(1.4))

        p_h = doc.add_paragraph()
        rh = p_h.add_run("CRF-BA | SETOR DE COMPRAS — MAPA COMPARATIVO E MEMÓRIA DE CÁLCULO")
        rh.bold = True
        rh.font.size = Pt(12)
        rh.font.color.rgb = navy

        p_info = doc.add_paragraph(
            f"Título: {titulo} | Processo: {processo or 'A informar'} | Emitido em: {datetime.now().strftime('%d/%m/%Y %H:%M')}\n"
            f"Objeto: {objeto}"
        )
        p_info.runs[0].font.size = Pt(9.5)
        p_info.runs[0].font.color.rgb = dark

        doc.add_heading("1. Amostras Selecionadas", level=2)
        tbl = doc.add_table(rows=len(df_sel) + 1, cols=6)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdrs = ["Data", "UF", "Órgão", "Fornecedor", "Qtd/Unid.", "Valor Unit."]
        for j, h in enumerate(hdrs):
            cell = tbl.rows[0].cells[j]
            cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="0F2E52"/>'))
            run = cell.paragraphs[0].add_run(h)
            run.bold = True
            run.font.size = Pt(8.5)
            run.font.color.rgb = RGBColor(255, 255, 255)

        for i, (_, r) in enumerate(df_sel.iterrows(), start=1):
            vals = [
                str(r.get("Data Pub.", "")),
                str(r.get("UF", "")),
                str(r.get("Órgão", ""))[:45],
                str(r.get("Fornecedor", ""))[:38],
                f"{r.get('Qtd', 1)} {r.get('Unid.', '')}",
                brl(r.get("Valor_Num", 0))
            ]
            for j, v in enumerate(vals):
                run = tbl.rows[i].cells[j].paragraphs[0].add_run(v)
                run.font.size = Pt(8)

        doc.add_heading("2. Memória de Cálculo (IN SEGES/ME nº 65/2021, Art. 3º, VII)", level=2)
        mc_txt = (
            f"Amostras válidas (n): {stats['n']}\n"
            f"Menor preço: {brl(stats['min'])} | Maior preço: {brl(stats['max'])}\n"
            f"Média aritmética: {brl(stats['media'])} (soma dos valores dividida por n)\n"
            f"Mediana: {brl(stats['mediana'])} (valor central do conjunto ordenado)\n"
            f"Desvio padrão amostral (s, n-1): {brl(stats['std_s'])}\n"
            f"Coeficiente de variação (CV = s / média): {stats['cv_s']:.2f}%"
        )
        p_mc = doc.add_paragraph(mc_txt)
        p_mc.runs[0].font.size = Pt(9.5)

        doc.add_heading("3. Justificativa de Pesquisa de Preços", level=2)
        p_j = doc.add_paragraph(justificativa)
        p_j.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_j.runs[0].font.size = Pt(9.5)

        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()
    finally:
        if tmp_logo and os.path.exists(tmp_logo):
            try:
                os.unlink(tmp_logo)
            except Exception:
                pass

def gerar_pdf_relatorio(titulo, objeto, stats, df_sel, justificativa, logo_bytes):
    tmp_logo = None
    if logo_bytes:
        f = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        f.write(logo_bytes)
        f.close()
        tmp_logo = f.name
    try:
        pdf = FPDF(orientation="P", unit="mm", format="A4")
        pdf.set_margins(10, 10, 10)
        pdf.set_auto_page_break(auto=True, margin=14)
        pdf.add_page()
        if tmp_logo and os.path.exists(tmp_logo):
            try:
                pdf.image(tmp_logo, x=10, y=10, w=32)
                pdf.set_xy(46, 10)
            except Exception:
                pdf.set_xy(10, 10)
        else:
            pdf.set_xy(10, 10)

        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 6, limpar_latin1(f"CRF-BA | {titulo[:65]}"), ln=True)
        pdf.set_x(46 if (tmp_logo and os.path.exists(tmp_logo)) else 10)
        pdf.set_font("Helvetica", "", 8.5)
        pdf.cell(0, 5, limpar_latin1(f"Emitido em {datetime.now().strftime('%d/%m/%Y %H:%M')} | Objeto: {objeto[:75]}"), ln=True)
        pdf.set_y(28)

        pdf.set_font("Helvetica", "B", 9)
        pdf.multi_cell(190, 5, limpar_latin1(
            f"Amostras: {stats['n']} | Menor: {brl(stats['min'])} | Media: {brl(stats['media'])} | "
            f"Mediana: {brl(stats['mediana'])} | Maior: {brl(stats['max'])} | CV: {stats['cv_s']:.2f}%"
        ), border=1)
        pdf.ln(3)

        for idx, (_, r) in enumerate(df_sel.iterrows(), start=1):
            if pdf.get_y() > 265:
                pdf.add_page()
            pdf.set_font("Helvetica", "B", 8)
            pdf.multi_cell(190, 4.5, limpar_latin1(
                f"{idx}. {str(r.get('Órgão',''))[:55]} ({r.get('UF','')}) - {brl(r.get('Valor_Num',0))}"
            ), border="TLR")
            pdf.set_font("Helvetica", "", 7.5)
            pdf.multi_cell(190, 4.2, limpar_latin1(
                f"Data: {r.get('Data Pub.','')} | Qtd: {r.get('Qtd',1)} {r.get('Unid.','')} | Forn: {str(r.get('Fornecedor',''))[:45]} | Link: {r.get('Link PNCP','')}"
            ), border="BLR")
            pdf.ln(1.5)

        if pdf.get_y() > 240:
            pdf.add_page()
        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(0, 6, limpar_latin1("Justificativa e Memoria de Calculo:"), ln=True)
        pdf.set_font("Helvetica", "", 8)
        pdf.multi_cell(190, 4.5, limpar_latin1(justificativa))

        out = pdf.output(dest="S")
        return out.encode("latin-1") if isinstance(out, str) else bytes(out)
    finally:
        if tmp_logo and os.path.exists(tmp_logo):
            try:
                os.unlink(tmp_logo)
            except Exception:
                pass

# ==========================================================
# ESTADO INICIAL
# ==========================================================
if "df_base" not in st.session_state:
    st.session_state["df_base"] = normalizar_csv_ou_tabela(pd.read_csv(io.StringIO(TABELA_EXEMPLO_CSV)))

logo_bytes = baixar_logo_crfba()

# Cabeçalho institucional em modo claro
col_l, col_t = st.columns([1, 5])
with col_l:
    if logo_bytes:
        st.image(logo_bytes, width=145)
with col_t:
    st.markdown("""
    <div class="crfba-header">
        <p class="crfba-title">CRF-BA — Pesquisa de Preços e Mapa Comparativo</p>
        <p class="crfba-sub">Fluxo rápido para PNCP e Compras.gov.br • Lei nº 14.133/2021 e IN SEGES/ME nº 65/2021</p>
    </div>
    """, unsafe_allow_html=True)

# Barra lateral com filtros rápidos e reset
with st.sidebar:
    st.header("Filtros Rápidos")
    if st.button("🧹 Limpar / Resetar Filtros", use_container_width=True):
        st.session_state["filtro_min"] = 0.0
        st.session_state["filtro_uf"] = []
        st.session_state["filtro_texto"] = ""
        st.session_state["max_por_orgao"] = 0
        st.rerun()

    valor_min = st.number_input("Valor Unitário Mínimo (R$):", min_value=0.0, value=st.session_state.get("filtro_min", 1000.0), step=50.0, key="filtro_min")
    ufs_disp = sorted([u for u in st.session_state["df_base"]["UF"].dropna().unique() if str(u).strip()])
    ufs_sel = st.multiselect("Filtrar UF (vazio = todas):", ufs_disp, default=st.session_state.get("filtro_uf", []), key="filtro_uf")
    termo_txt = st.text_input("Buscar texto (órgão/fornecedor/item):", value=st.session_state.get("filtro_texto", ""), key="filtro_texto")
    max_orgao = st.number_input("Máx. amostras por órgão (0 = sem limite):", min_value=0, value=st.session_state.get("max_por_orgao", 0), step=1, key="max_por_orgao")

    st.divider()
    st.subheader("Compras.gov.br (CATMAT)")
    cod_catmat = st.text_input("Código CATMAT (ex.: 602309):")
    if st.button("Buscar CATMAT no Compras.gov.br", use_container_width=True) and cod_catmat.strip():
        with st.spinner("Consultando Compras.gov.br..."):
            df_gov = buscar_comprasgov_catmat(cod_catmat.strip(), uf=ufs_sel[0] if len(ufs_sel) == 1 else "")
            if not df_gov.empty:
                st.session_state["df_base"] = pd.concat([st.session_state["df_base"], df_gov], ignore_index=True).drop_duplicates(subset=["Órgão", "Data Pub.", "Valor_Num", "Fornecedor"])
                st.success(f"{len(df_gov)} registros adicionados!")
                st.rerun()
            else:
                st.warning("Nenhum registro retornado para esse código CATMAT.")

# Passo 1: Carregar CSV / Planilha ou adicionar cotação manual
st.subheader("1. Carregar Dados (CSV do PNCP / Planilha) ou Cotação Local")
c_up, c_man = st.columns([1.2, 1])

with c_up:
    arq_up = st.file_uploader("Suba um CSV do PNCP ou planilha (.xlsx / .csv):", type=["csv", "xlsx"])
    if arq_up is not None and st.button("Carregar Arquivo"):
        df_lido = pd.read_csv(arq_up, sep=None, engine="python") if arq_up.name.endswith(".csv") else pd.read_excel(arq_up)
        st.session_state["df_base"] = normalizar_csv_ou_tabela(df_lido)
        st.success(f"{len(st.session_state['df_base'])} linhas carregadas!")
        st.rerun()

with c_man:
    with st.form("form_cotacao_local"):
        st.caption("Adicionar cotação direta / orçamento local")
        m1, m2, m3 = st.columns(3)
        m_org = m1.text_input("Órgão / Fornecedor", value="CRF-BA — Orçamento Local")
        m_forn = m2.text_input("Fornecedor / CNPJ", value="Altadimensão (01.585.586/0001-66)")
        m_val = m3.number_input("Valor Unit. (R$)", min_value=0.01, value=1299.00, step=10.0)
        if st.form_submit_button("Incluir Cotação"):
            nova = pd.DataFrame([{
                "Compor": True,
                "Item": "Purificador de água",
                "Data Pub.": datetime.now().strftime("%d/%m/%Y"),
                "UF": "BA",
                "Órgão": m_org,
                "Qtd": 1,
                "Unid.": "Unidade",
                "Valor_Num": float(m_val),
                "Fornecedor": m_forn,
                "Link PNCP": "Orçamento Anexo"
            }])
            st.session_state["df_base"] = pd.concat([st.session_state["df_base"], nova], ignore_index=True)
            st.rerun()

# Aplicar filtros na base
df_view = st.session_state["df_base"].copy()
if valor_min > 0:
    df_view = df_view[df_view["Valor_Num"] >= valor_min]
if ufs_sel:
    df_view = df_view[df_view["UF"].isin(ufs_sel)]
if termo_txt.strip():
    t = termo_txt.strip().lower()
    mask_t = (
        df_view["Órgão"].astype(str).str.lower().str.contains(t, na=False)
        | df_view["Fornecedor"].astype(str).str.lower().str.contains(t, na=False)
        | df_view["Item"].astype(str).str.lower().str.contains(t, na=False)
    )
    df_view = df_view[mask_t]
if max_orgao > 0 and not df_view.empty:
    df_view = df_view.groupby("Órgão", sort=False).head(int(max_orgao))

st.subheader("2. Curadoria da Cesta (Marque ou Desmarque Linhas)")
if df_view.empty:
    st.info("Nenhuma amostra corresponde aos filtros atuais. Ajuste os filtros na barra lateral ou clique em Limpar / Resetar Filtros.")
    df_editado = df_view
else:
    df_editado = st.data_editor(
        df_view,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Compor": st.column_config.CheckboxColumn("Compõe?", default=True),
            "Valor_Num": st.column_config.NumberColumn("Valor Unit. (R$)", format="R$ %.2f"),
            "Link PNCP": st.column_config.LinkColumn("Link PNCP", display_text="Abrir Link")
        }
    )

df_compoe = df_editado[df_editado["Compor"] == True].copy() if not df_editado.empty else pd.DataFrame()
stats = calcular_estatisticas(df_compoe)

st.subheader("3. Mapa Comparativo, Memória de Cálculo e Justificativa")
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Amostras Válidas", stats["n"])
k2.metric("Menor Preço", brl(stats["min"]))
k3.metric("Média", brl(stats["media"]))
k4.metric("Mediana", brl(stats["mediana"]))
k5.metric("CV (Amostral)", f"{stats['cv_s']:.2f}%")

p1, p2, p3 = st.columns(3)
titulo_pesq = p1.text_input("Título da Pesquisa:", value="Aquisição de Purificador de Água")
processo_pesq = p2.text_input("Nº do Processo:", value="")
cotacao_alvo = p3.number_input("Preço Pretendido / Cotado (R$):", min_value=0.0, value=1299.00, step=10.0)
objeto_pesq = st.text_input("Objeto / Especificação:", value="Purificador de água (água gelada e natural)")

justificativa_gerada = gerar_justificativa_texto(objeto_pesq, cotacao_alvo, stats, df_compoe)
justificativa_final = st.text_area("Justificativa (gerada automaticamente pelo código — editável):", value=justificativa_gerada, height=130)

st.markdown("**Memória de Cálculo (IN SEGES/ME nº 65/2021, Art. 3º, VII):**")
st.code(
    f"n = {stats['n']} | Menor = {brl(stats['min'])} | Maior = {brl(stats['max'])}\n"
    f"Média = {brl(stats['media'])} | Mediana = {brl(stats['mediana'])}\n"
    f"Desvio Padrão (s, n-1) = {brl(stats['std_s'])} | CV = {stats['cv_s']:.2f}%",
    language="text"
)

if not df_compoe.empty:
    d1, d2, d3 = st.columns(3)
    docx_bytes = gerar_docx_relatorio(titulo_pesq, objeto_pesq, processo_pesq, stats, df_compoe, justificativa_final, logo_bytes)
    d1.download_button(
        "📝 Baixar Relatório Completo (.docx)",
        data=docx_bytes,
        file_name=f"pesquisa_precos_{datetime.now().strftime('%Y%m%d')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )

    pdf_bytes = gerar_pdf_relatorio(titulo_pesq, objeto_pesq, stats, df_compoe, justificativa_final, logo_bytes)
    d2.download_button(
        "📑 Baixar Relatório (.pdf)",
        data=pdf_bytes,
        file_name=f"pesquisa_precos_{datetime.now().strftime('%Y%m%d')}.pdf",
        mime="application/pdf",
        use_container_width=True
    )

    buf_xlsx = io.BytesIO()
    df_resumo = pd.DataFrame([{
        "Objeto": objeto_pesq,
        "Amostras": stats["n"],
        "Menor Preço (R$)": round(stats["min"], 2),
        "Média (R$)": round(stats["media"], 2),
        "Mediana (R$)": round(stats["mediana"], 2),
        "Maior Preço (R$)": round(stats["max"], 2),
        "Desvio Padrão (R$)": round(stats["std_s"], 2),
        "CV (%)": round(stats["cv_s"], 2)
    }])
    with pd.ExcelWriter(buf_xlsx, engine="openpyxl") as writer:
        df_resumo.to_excel(writer, sheet_name="Mapa_Comparativo", index=False)
        df_compoe.to_excel(writer, sheet_name="Amostras_Selecionadas", index=False)
    d3.download_button(
        "📊 Baixar Mapa Excel (.xlsx)",
        data=buf_xlsx.getvalue(),
        file_name=f"mapa_comparativo_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
