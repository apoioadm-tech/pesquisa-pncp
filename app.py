import io
import os
import re
import tempfile
from datetime import datetime
import requests
import pandas as pd
import streamlit as st
from PIL import Image
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

LOGO_CRFBA_URL = "https://www.crf-ba.org.br/wp-content/uploads/2022/05/CRF-BA-Logotipo_Prancheta1-3.png"

st.set_page_config(
    page_title="Pesquisa de Preços — CRF-BA",
    page_icon="🏛️",
    layout="wide"
)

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
    .topo-box {
        background-color: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-left: 6px solid #0F2E52;
        border-radius: 8px;
        padding: 14px 18px;
        margin-bottom: 12px;
    }
    .topo-titulo {
        color: #0F2E52;
        font-size: 1.3rem;
        font-weight: 700;
        margin: 0;
    }
    .topo-sub {
        color: #175275;
        font-size: 0.9rem;
        margin: 2px 0 0 0;
    }
</style>
""", unsafe_allow_html=True)

DADOS_INICIAIS = """Data Pub.,UF,Órgão,Qtd,Unid.,Valor Unit. Homologado,Fornecedor,Link PNCP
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

def brl(v):
    return "R$ " + f"{float(v or 0.0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def parse_valor(v):
    if pd.isna(v):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^\d,.-]", "", str(v).strip())
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0

@st.cache_data(ttl=86400, show_spinner=False)
def carregar_logo():
    try:
        r = requests.get(LOGO_CRFBA_URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=8)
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

def preparar_tabela(df_raw):
    df = df_raw.copy()
    df.columns = [str(c).replace("\ufeff", "").strip() for c in df.columns]
    if "Descrição do Objeto da Contratação" in df.columns and "Valor Unit. Homologado" not in df.columns:
        out = pd.DataFrame({
            "Compor": True,
            "Item": df.get("Descrição do Objeto da Contratação", ""),
            "Data Pub.": df.get("Data de Publicação no PNCP", ""),
            "UF": df.get("Sigla UF da Unidade Compradora/Vendedora", ""),
            "Órgão": df.get("Razão Social do Órgão/Entidade da Contratação", ""),
            "Qtd": 1,
            "Unid.": "Unidade",
            "Valor_Num": df.get("Valor Total Homologado da Contratação", 0).apply(parse_valor),
            "Fornecedor": "",
            "Link PNCP": df.get("Link para detalhamento da Contratação no Portal", "")
        })
        return out

    col_val = "Valor Unit. Homologado" if "Valor Unit. Homologado" in df.columns else df.columns[min(5, len(df.columns) - 1)]
    out = pd.DataFrame({
        "Compor": True,
        "Item": df.get("Item", "Purificador de água"),
        "Data Pub.": df.get("Data Pub.", ""),
        "UF": df.get("UF", ""),
        "Órgão": df.get("Órgão", ""),
        "Qtd": df.get("Qtd", 1),
        "Unid.": df.get("Unid.", "Unidade"),
        "Valor_Num": df[col_val].apply(parse_valor),
        "Fornecedor": df.get("Fornecedor", ""),
        "Link PNCP": df.get("Link PNCP", "")
    })
    return out.drop_duplicates(subset=["Órgão", "Data Pub.", "Valor_Num", "Fornecedor"]).reset_index(drop=True)

def buscar_pncp_online(termo, uf=""):
    url = "https://pncp.gov.br/api/search/"
    params = {
        "q": termo,
        "tipos_documento": "edital",
        "pagina": 1,
        "tam_pagina": 30
    }
    if uf:
        params["ufs"] = uf.upper()
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Referer": "https://pncp.gov.br/"
    }
    r = requests.get(url, params=params, headers=headers, timeout=20)
    r.raise_for_status()
    linhas = []
    for it in r.json().get("items", []):
        val = parse_valor(it.get("valor_global") or 0)
        link_rel = str(it.get("item_url") or "")
        link = f"https://pncp.gov.br{link_rel}" if link_rel.startswith("/") else link_rel
        linhas.append({
            "Compor": True,
            "Item": str(it.get("description") or it.get("title") or termo)[:100],
            "Data Pub.": str(it.get("data_publicacao_pncp") or "")[:10],
            "UF": str(it.get("uf") or ""),
            "Órgão": str(it.get("orgao_nome") or ""),
            "Qtd": 1,
            "Unid.": "Unidade",
            "Valor_Num": val,
            "Fornecedor": "",
            "Link PNCP": link
        })
    return pd.DataFrame(linhas)

def buscar_comprasgov_online(catmat, uf=""):
    cod = re.sub(r"\D", "", str(catmat or ""))
    if not cod:
        return pd.DataFrame()
    url = "https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/1_consultarMaterial"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "application/json"
    }
    for params in [
        {"pagina": 1, "tamanhoPagina": 100, "codigoItemCatalogo": cod},
        {"pagina": 1, "tamanhoPagina": 100, "tipo": "codigoItemCatalogo", "codigo": cod}
    ]:
        r = requests.get(url, params=params, headers=headers, timeout=20)
        if r.status_code == 200 and r.content:
            regs = r.json().get("resultado", [])
            linhas = []
            for reg in regs:
                u = str(reg.get("estado") or reg.get("uf") or "").strip().upper()
                if uf and u and u != uf.upper():
                    continue
                p = parse_valor(reg.get("precoUnitario") or reg.get("valorUnitario") or 0)
                if p > 0:
                    linhas.append({
                        "Compor": True,
                        "Item": str(reg.get("descricaoItem") or f"CATMAT {cod}")[:100],
                        "Data Pub.": str(reg.get("dataResultado") or reg.get("dataCompra") or "")[:10],
                        "UF": u,
                        "Órgão": str(reg.get("nomeUasg") or reg.get("nomeOrgao") or ""),
                        "Qtd": reg.get("quantidade", 1),
                        "Unid.": str(reg.get("siglaUnidadeFornecimento") or "Unidade"),
                        "Valor_Num": p,
                        "Fornecedor": str(reg.get("nomeFornecedor") or ""),
                        "Link PNCP": "https://pesquisaprecos.compras.gov.br/"
                    })
            return pd.DataFrame(linhas)
    return pd.DataFrame()

def calcular_stats(df_ok):
    if df_ok.empty:
        return {"n": 0, "min": 0.0, "max": 0.0, "media": 0.0, "mediana": 0.0, "std": 0.0, "cv": 0.0}
    v = df_ok["Valor_Num"].astype(float)
    n = len(v)
    media = float(v.mean())
    mediana = float(v.median())
    std = float(v.std(ddof=1)) if n > 1 else 0.0
    cv = (std / media * 100.0) if media > 0 else 0.0
    return {"n": n, "min": float(v.min()), "max": float(v.max()), "media": media, "mediana": mediana, "std": std, "cv": cv}

def gerar_docx(titulo, objeto, stats, df_ok, justificativa, logo_bytes):
    tmp_logo = None
    if logo_bytes:
        f = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        f.write(logo_bytes)
        f.close()
        tmp_logo = f.name
    try:
        doc = Document()
        navy = RGBColor(15, 46, 82)
        if tmp_logo and os.path.exists(tmp_logo):
            doc.add_paragraph().add_run().add_picture(tmp_logo, width=Inches(1.3))
        p_t = doc.add_paragraph()
        rt = p_t.add_run(f"CRF-BA — {titulo}")
        rt.bold = True
        rt.font.size = Pt(12)
        rt.font.color.rgb = navy

        doc.add_paragraph(f"Objeto: {objeto} | Emitido em: {datetime.now().strftime('%d/%m/%Y %H:%M')}")

        tbl = doc.add_table(rows=len(df_ok) + 1, cols=5)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for j, h in enumerate(["Data", "UF", "Órgão", "Fornecedor", "Valor Unit."]):
            c = tbl.rows[0].cells[j]
            c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="0F2E52"/>'))
            r = c.paragraphs[0].add_run(h)
            r.bold = True
            r.font.size = Pt(8.5)
            r.font.color.rgb = RGBColor(255, 255, 255)
        for i, (_, row) in enumerate(df_ok.iterrows(), start=1):
            vals = [str(row.get("Data Pub.", "")), str(row.get("UF", "")), str(row.get("Órgão", ""))[:45], str(row.get("Fornecedor", ""))[:35], brl(row.get("Valor_Num", 0))]
            for j, val in enumerate(vals):
                r = tbl.rows[i].cells[j].paragraphs[0].add_run(val)
                r.font.size = Pt(8)

        doc.add_heading("Memória de Cálculo", level=2)
        doc.add_paragraph(
            f"Amostras: {stats['n']} | Menor: {brl(stats['min'])} | Maior: {brl(stats['max'])}\n"
            f"Média: {brl(stats['media'])} | Mediana: {brl(stats['mediana'])}\n"
            f"Desvio Padrão (s): {brl(stats['std'])} | CV: {stats['cv']:.2f}%"
        )

        doc.add_heading("Justificativa", level=2)
        p_j = doc.add_paragraph(justificativa)
        p_j.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()
    finally:
        if tmp_logo and os.path.exists(tmp_logo):
            try:
                os.unlink(tmp_logo)
            except Exception:
                pass

if "df_tabela" not in st.session_state:
    st.session_state["df_tabela"] = preparar_tabela(pd.read_csv(io.StringIO(DADOS_INICIAIS)))

logo_bytes = carregar_logo()
c_logo, c_cab = st.columns([1, 5])
with c_logo:
    if logo_bytes:
        st.image(logo_bytes, width=140)
with c_cab:
    st.markdown("""
    <div class="topo-box">
        <p class="topo-titulo">CRF-BA — Pesquisa de Preços (PNCP e Compras.gov.br)</p>
        <p class="topo-sub">Busque, filtre, calcule média/mediana/CV e baixe o relatório pronto em 3 passos</p>
    </div>
    """, unsafe_allow_html=True)

# ETAPA 1: Onde digitar o termo de busca e aplicar filtros
st.markdown("### 1. Onde buscar e filtrar")
b1, b2, b3, b4 = st.columns([2.5, 1.2, 1.2, 1])
termo_busca = b1.text_input("Termo de busca ou código CATMAT:", placeholder="Ex.: purificador de agua, bebedouro ou 602309")
fonte_busca = b2.selectbox("Fonte da busca:", ["Filtrar tabela atual", "PNCP (online)", "Compras.gov.br (CATMAT)"])
valor_min = b3.number_input("Valor mínimo (R$):", min_value=0.0, value=0.0, step=50.0)
max_orgao = b4.number_input("Máx. por órgão:", min_value=0, value=0, step=1)

f1, f2, f3 = st.columns([1.5, 1.5, 2])
ufs_disp = sorted([u for u in st.session_state["df_tabela"]["UF"].dropna().unique() if str(u).strip()])
ufs_filtro = f1.multiselect("UF:", ufs_disp)
arq_csv = f2.file_uploader("Ou subir CSV / Excel:", type=["csv", "xlsx"])

with f3:
    st.write("")
    st.write("")
    c_btn1, c_btn2 = st.columns(2)
    if c_btn1.button("🔍 Buscar / Aplicar", type="primary", use_container_width=True):
        try:
            if fonte_busca == "PNCP (online)" and termo_busca.strip():
                df_new = buscar_pncp_online(termo_busca.strip(), ufs_filtro[0] if len(ufs_filtro) == 1 else "")
                if not df_new.empty:
                    st.session_state["df_tabela"] = df_new
            elif fonte_busca == "Compras.gov.br (CATMAT)" and termo_busca.strip():
                df_new = buscar_comprasgov_online(termo_busca.strip(), ufs_filtro[0] if len(ufs_filtro) == 1 else "")
                if not df_new.empty:
                    st.session_state["df_tabela"] = df_new
            st.rerun()
        except Exception as e:
            st.warning(f"Não foi possível consultar online agora ({e}). Use o CSV do PNCP ou os filtros da tabela.")

    if c_btn2.button("🧹 Limpar filtros", use_container_width=True):
        st.session_state["df_tabela"] = preparar_tabela(pd.read_csv(io.StringIO(DADOS_INICIAIS)))
        st.rerun()

if arq_csv is not None and st.button("📥 Carregar arquivo enviado"):
    df_up = pd.read_csv(arq_csv, sep=None, engine="python") if arq_csv.name.endswith(".csv") else pd.read_excel(arq_csv)
    st.session_state["df_tabela"] = preparar_tabela(df_up)
    st.rerun()

# Aplica filtros sobre a tabela
df_filt = st.session_state["df_tabela"].copy()
if fonte_busca == "Filtrar tabela atual" and termo_busca.strip():
    t = termo_busca.strip().lower()
    df_filt = df_filt[
        df_filt["Item"].astype(str).str.lower().str.contains(t, na=False)
        | df_filt["Órgão"].astype(str).str.lower().str.contains(t, na=False)
        | df_filt["Fornecedor"].astype(str).str.lower().str.contains(t, na=False)
    ]
if valor_min > 0:
    df_filt = df_filt[df_filt["Valor_Num"] >= valor_min]
if ufs_filtro:
    df_filt = df_filt[df_filt["UF"].isin(ufs_filtro)]
if max_orgao > 0 and not df_filt.empty:
    df_filt = df_filt.groupby("Órgão", sort=False).head(int(max_orgao))

# ETAPA 2: Curadoria e cotação local
st.markdown("### 2. Escolher cotações e incluir orçamento local")
with st.expander("➕ Adicionar cotação local / fornecedor"):
    m1, m2, m3 = st.columns(3)
    m_org = m1.text_input("Órgão / Fornecedor", value="CRF-BA — Cotação Local")
    m_forn = m2.text_input("Fornecedor / CNPJ", value="Altadimensão (01.585.586/0001-66)")
    m_val = m3.number_input("Valor unitário (R$)", min_value=0.01, value=1299.00, step=10.0)
    if st.button("Adicionar na lista"):
        nova = pd.DataFrame([{
            "Compor": True, "Item": termo_busca.strip() or "Purificador de água",
            "Data Pub.": datetime.now().strftime("%d/%m/%Y"), "UF": "BA",
            "Órgão": m_org, "Qtd": 1, "Unid.": "Unidade",
            "Valor_Num": float(m_val), "Fornecedor": m_forn, "Link PNCP": "Orçamento Anexo"
        }])
        st.session_state["df_tabela"] = pd.concat([st.session_state["df_tabela"], nova], ignore_index=True)
        st.rerun()

if df_filt.empty:
    st.info("Nenhuma linha encontrada com esses filtros. Clique em **Limpar filtros** ou reduza o valor mínimo.")
    df_edit = df_filt
else:
    df_edit = st.data_editor(
        df_filt,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Compor": st.column_config.CheckboxColumn("Compõe?", default=True),
            "Valor_Num": st.column_config.NumberColumn("Valor Unit. (R$)", format="R$ %.2f"),
            "Link PNCP": st.column_config.LinkColumn("Link PNCP", display_text="Abrir")
        }
    )

df_ok = df_edit[df_edit["Compor"] == True].copy() if not df_edit.empty else pd.DataFrame()
stats = calcular_stats(df_ok)

# ETAPA 3: Resultado, memória de cálculo, justificativa e download
st.markdown("### 3. Resultado, memória de cálculo e justificativa")
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Amostras", stats["n"])
k2.metric("Menor Preço", brl(stats["min"]))
k3.metric("Média", brl(stats["media"]))
k4.metric("Mediana", brl(stats["mediana"]))
k5.metric("CV", f"{stats['cv']:.2f}%")

c_tit, c_obj, c_cot = st.columns([1.5, 2, 1])
titulo_doc = c_tit.text_input("Título:", value="Pesquisa de Preços — CRF-BA")
objeto_doc = c_obj.text_input("Objeto:", value=termo_busca.strip() or "Aquisição de purificador de água")
preco_cot = c_cot.number_input("Preço cotado (R$):", min_value=0.0, value=1299.00, step=10.0)

ref_txt = "Mediana" if stats["cv"] > 25.0 else "Média"
ref_val = stats["mediana"] if stats["cv"] > 25.0 else stats["media"]
just_padrao = (
    f"Pesquisa de preços para '{objeto_doc}', nos termos da Lei nº 14.133/2021 (art. 23) e da IN SEGES/ME nº 65/2021, "
    f"com {stats['n']} amostras válidas (menor: {brl(stats['min'])}; maior: {brl(stats['max'])}; média: {brl(stats['media'])}; "
    f"mediana: {brl(stats['mediana'])}; CV: {stats['cv']:.2f}%). Parâmetro indicativo pelo CV: {ref_txt} ({brl(ref_val)}). "
    f"Preço cotado de referência: {brl(preco_cot)}."
)
just_texto = st.text_area("Justificativa (editável):", value=just_padrao, height=100)

st.code(
    f"n = {stats['n']} | Menor = {brl(stats['min'])} | Maior = {brl(stats['max'])}\n"
    f"Média = {brl(stats['media'])} | Mediana = {brl(stats['mediana'])} | Desvio Padrão (s) = {brl(stats['std'])} | CV = {stats['cv']:.2f}%",
    language="text"
)

if not df_ok.empty:
    d1, d2 = st.columns(2)
    docx_data = gerar_docx(titulo_doc, objeto_doc, stats, df_ok, just_texto, logo_bytes)
    d1.download_button(
        "📝 Baixar Relatório em Word (.docx)",
        data=docx_data,
        file_name=f"pesquisa_precos_crfba_{datetime.now().strftime('%Y%m%d')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )

    buf_x = io.BytesIO()
    df_map = pd.DataFrame([{
        "Objeto": objeto_doc, "Amostras": stats["n"], "Menor (R$)": round(stats["min"], 2),
        "Média (R$)": round(stats["media"], 2), "Mediana (R$)": round(stats["mediana"], 2),
        "Maior (R$)": round(stats["max"], 2), "CV (%)": round(stats["cv"], 2)
    }])
    with pd.ExcelWriter(buf_x, engine="openpyxl") as writer:
        df_map.to_excel(writer, sheet_name="Mapa_Comparativo", index=False)
        df_ok.to_excel(writer, sheet_name="Amostras", index=False)
    d2.download_button(
        "📊 Baixar Mapa em Excel (.xlsx)",
        data=buf_x.getvalue(),
        file_name=f"mapa_comparativo_crfba_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
