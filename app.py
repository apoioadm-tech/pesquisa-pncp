import io
import os
import re
import json
import time
import tempfile
from datetime import datetime, timedelta
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import pandas as pd
import streamlit as st
from PIL import Image
from fpdf import FPDF
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

LOGO_CRFBA_URL = "https://www.crf-ba.org.br/wp-content/uploads/2022/05/CRF-BA-Logotipo_Prancheta1-3.png"

st.set_page_config(
    page_title="Pesquisa de Preços CRF-BA — PNCP + Compras.gov.br",
    page_icon="🏛️",
    layout="wide"
)

if "df_pncp_csv" not in st.session_state:
    st.session_state["df_pncp_csv"] = pd.DataFrame()
if "df_itens" not in st.session_state:
    st.session_state["df_itens"] = pd.DataFrame([
        {
            "Item": 1,
            "Tipo": "M",
            "Codigo_CATMAT_CATSER": "602309",
            "Descricao_Interna": "Purificador de água branco, água gelada e natural",
            "Termo_Busca_PNCP": "purificador",
            "Palavras_Excluir_PNCP": "manutencao, refil, filtro, peca, conserto, locacao",
            "Unidade_Esperada": "Unidade",
            "Qtd_Demanda": 1.0
        }
    ])
if "df_amostras" not in st.session_state:
    st.session_state["df_amostras"] = pd.DataFrame()
if "info_pesquisa" not in st.session_state:
    st.session_state["info_pesquisa"] = {
        "titulo": "Aquisição de Purificador de Água (Branco — Gelada e Natural)",
        "processo": "",
        "uasg_orgao": "Conselho Regional de Farmácia do Estado da Bahia (CRF-BA)",
        "responsavel": "Setor de Compras - CRF-BA",
        "observacoes": "Contratação direta — Pesquisa de preços conforme Lei nº 14.133/2021 (Art. 23) e IN SEGES/ME nº 65/2021."
    }

def criar_sessao():
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*"
    })
    retry = Retry(total=3, backoff_factor=1.0, status_forcelist=[429, 500, 502, 503, 504])
    s.mount("https://", HTTPAdapter(max_retries=retry))
    return s

@st.cache_data(ttl=86400, show_spinner=False)
def obter_logo_crfba():
    try:
        r = criar_sessao().get(LOGO_CRFBA_URL, timeout=15)
        if r.status_code == 200 and r.content:
            img = Image.open(io.BytesIO(r.content)).convert("RGBA")
            fundo = Image.new("RGB", img.size, (255, 255, 255))
            fundo.paste(img, mask=img.split()[3])
            buf = io.BytesIO()
            fundo.save(buf, format="PNG")
            return buf.getvalue()
    except Exception:
        return None
    return None

def moeda_br(v):
    try:
        val = float(v or 0.0)
    except Exception:
        val = 0.0
    return "R$ " + f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def limpar_excel_df(df):
    if df is None or df.empty:
        return df
    out = df.copy()
    for col in out.select_dtypes(include=["object", "string"]).columns:
        out[col] = out[col].apply(lambda x: ILLEGAL_CHARACTERS_RE.sub("", str(x)) if pd.notna(x) else x)
    return out

def carregar_csv_pncp(file_bytes):
    df = pd.read_csv(io.BytesIO(file_bytes), sep=None, engine="python")
    df.columns = [c.replace("\ufeff", "").strip().strip('"') for c in df.columns]

    def parse_chave(linha):
        ctrl = str(linha.get("Número de Controle PNCP da Contratação") or "").strip()
        m = re.match(r"(\d{14})-\d+-0*(\d+)/(\d{4})", ctrl)
        if m:
            return m.group(1), m.group(3), int(m.group(2))
        cnpj = re.sub(r"\D", "", str(linha.get("CNPJ do Órgão/Entidade da Contratação") or ""))
        ano = str(linha.get("Ano da Contratação") or "").strip()
        seq = re.sub(r"\D", "", str(linha.get("Número Sequencial da Contratação") or ""))
        if len(cnpj) == 14 and ano.isdigit() and seq.isdigit():
            return cnpj, ano, int(seq)
        return "", "", 0

    chaves = df.apply(parse_chave, axis=1)
    df["_cnpj"] = [c[0] for c in chaves]
    df["_ano"] = [c[1] for c in chaves]
    df["_seq"] = [c[2] for c in chaves]
    df["_link"] = df.apply(
        lambda r: str(r.get("Link para detalhamento da Contratação no Portal") or "").strip()
        or (f"https://pncp.gov.br/editais/{r['_cnpj']}/{r['_ano']}/{r['_seq']}" if r["_cnpj"] else ""),
        axis=1
    )
    return df

def buscar_itens_linhas_pncp(df_linhas, item_num=1, palavras_excluir=""):
    sessao = criar_sessao()
    excl = [p.strip().lower() for p in palavras_excluir.split(",") if p.strip()]
    amostras = []
    barra = st.progress(0)
    status = st.empty()

    total = len(df_linhas)
    for idx, (_, r) in enumerate(df_linhas.iterrows()):
        cnpj, ano, seq = r.get("_cnpj", ""), r.get("_ano", ""), int(r.get("_seq") or 0)
        orgao = str(r.get("Razão Social do Órgão/Entidade da Contratação") or "")
        uf = str(r.get("Sigla UF da Unidade Compradora/Vendedora") or "")
        mun = str(r.get("Nome do Município da Unidade") or "")
        mod = str(r.get("Nome da Modalidade da Contratação") or "")
        obj = str(r.get("Descrição do Objeto da Contratação") or "")
        dt_pub = str(r.get("Data de Publicação no PNCP") or "")
        link = str(r.get("_link") or (f"https://pncp.gov.br/editais/{cnpj}/{ano}/{seq}" if cnpj and ano and seq else ""))

        # Pula a contratação se o próprio objeto já for refil, filtro, manutenção, etc.
        if not (cnpj and ano and seq) or any(ex in obj.lower() for ex in excl):
            barra.progress((idx + 1) / max(1, total))
            continue

        status.info(f"Lendo itens do PNCP ({idx + 1}/{total}): {orgao[:45]}...")
        url_itens = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
        try:
            ri = sessao.get(url_itens, params={"pagina": 1, "tamanhoPagina": 100}, timeout=20)
            if ri.status_code != 200 or not ri.content:
                barra.progress((idx + 1) / max(1, total))
                continue
            for it in ri.json():
                desc = str(it.get("descricao") or "").strip()
                desc_l = desc.lower()
                if any(ex in desc_l for ex in excl):
                    continue
                num_it = it.get("numeroItem")
                val = None
                forn = ""
                marca = ""
                dt_res = dt_pub
                if it.get("temResultado"):
                    ur = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens/{num_it}/resultados"
                    try:
                        rr = sessao.get(ur, timeout=15)
                        if rr.status_code == 200 and rr.content and rr.json():
                            rv = rr.json()[0]
                            vh = rv.get("valorUnitarioHomologado")
                            if vh and float(vh) > 0:
                                val = float(vh)
                                forn = str(rv.get("nomeRazaoSocialFornecedor") or "")
                                marca = str(rv.get("marca") or "")
                                if rv.get("dataResultado"):
                                    dt_res = str(rv.get("dataResultado"))[:10]
                    except Exception:
                        pass
                if val and val > 0:
                    amostras.append({
                        "Compor": True,
                        "Item": item_num,
                        "Fonte": "PNCP (CSV Filtrado)",
                        "Órgão / UASG": orgao,
                        "UF": uf,
                        "Município": mun,
                        "Modalidade": mod,
                        "Unidade": str(it.get("unidadeMedida") or "Unidade"),
                        "Quantidade": float(it.get("quantidade") or 1),
                        "Valor Unitário (R$)": round(val, 4),
                        "Data Cotação": dt_res,
                        "Marca": marca,
                        "Fornecedor": forn,
                        "Descrição Encontrada": desc,
                        "Objeto da Compra": obj,
                        "Link PNCP / Compra": link
                    })
        except Exception:
            pass
        time.sleep(0.15)
        barra.progress((idx + 1) / max(1, total))

    status.empty()
    return pd.DataFrame(amostras)

def limpar_pdf(texto):
    t = str(texto or "")
    trocas = {
        "—": "-", "–": "-", "“": '"', "”": '"', "’": "'", "•": "-",
        "🟢": "[OK]", "🟡": "[ATENCAO]", "🔴": "[PENDENTE]", "⚠️": "[!]"
    }
    for k, v in trocas.items():
        t = t.replace(k, v)
    return t.encode("latin-1", "replace").decode("latin-1")

def gerar_pdf_simples_crfba(info, df_amostras, logo_bytes):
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
                pdf.image(tmp_logo, x=10, y=10, w=34)
                pdf.set_xy(48, 10)
            except Exception:
                pdf.set_xy(10, 10)
        else:
            pdf.set_xy(10, 10)

        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 6, limpar_pdf("CRF-BA | RELATORIO DE PESQUISA DE PRECOS"), ln=True)
        pdf.set_font("Helvetica", "", 8.5)
        pdf.set_x(48 if (tmp_logo and os.path.exists(tmp_logo)) else 10)
        titulo_seguro = limpar_pdf(info.get("titulo", ""))[:60]
        pdf.cell(0, 5, limpar_pdf(f"Emitido em: {datetime.now().strftime('%d/%m/%Y %H:%M')} | Titulo: {titulo_seguro}"), ln=True)
        pdf.set_y(28)

        if not df_amostras.empty:
            ativas = df_amostras[df_amostras["Compor"] == True]
            if not ativas.empty:
                p = ativas["Valor Unitário (R$)"]
                pdf.set_font("Helvetica", "B", 9)
                pdf.cell(0, 6, limpar_pdf(f"Amostras: {len(p)} | Menor: {moeda_br(p.min())} | Media: {moeda_br(p.mean())} | Mediana: {moeda_br(p.median())}"), ln=True)
                pdf.ln(2)
            for idx, (_, r) in enumerate(df_amostras.iterrows(), start=1):
                if pdf.get_y() > 265:
                    pdf.add_page()
                pdf.set_font("Helvetica", "B", 8)
                cab_linha = limpar_pdf(f"{idx}. {str(r.get('Órgão / UASG',''))[:65]} ({r.get('UF','')}) - {moeda_br(r.get('Valor Unitário (R$)',0))}")
                pdf.multi_cell(190, 4.5, cab_linha, border="TLR")
                pdf.set_font("Helvetica", "", 7.5)
                det_linha = limpar_pdf(f"Item: {str(r.get('Descrição Encontrada',''))[:130]} | Marca: {r.get('Marca') or '-'} | Link: {r.get('Link PNCP / Compra') or '-'}")
                pdf.multi_cell(190, 4.2, det_linha, border="BLR")
                pdf.ln(1.5)
        out = pdf.output(dest="S")
        return out.encode("latin-1") if isinstance(out, str) else bytes(out)
    finally:
        if tmp_logo and os.path.exists(tmp_logo):
            try:
                os.unlink(tmp_logo)
            except Exception:
                pass

logo_crfba = obter_logo_crfba()
if logo_crfba:
    st.image(logo_crfba, width=170)
st.title("Pesquisa de Preços CRF-BA — Filtro do CSV do PNCP + Cotações")

aba_csv, aba_cur, aba_rel = st.tabs([
    "1. Filtrar CSV do PNCP (1.138 contratações)",
    "2. Curadoria, Orçamento Anexo e Cotações",
    "3. Mapa Comparativo, Excel e PDF CRF-BA"
])

with aba_csv:
    st.markdown("Envie o arquivo **`consulta-contratacoes-*.csv`** exportado do PNCP para filtrar as contratações sem precisar repetir a busca do zero.")
    up_pncp = st.file_uploader("Arquivo CSV do PNCP:", type=["csv"])
    if up_pncp is not None and st.button("Carregar CSV do PNCP"):
        st.session_state["df_pncp_csv"] = carregar_csv_pncp(up_pncp.getvalue())
        st.success(f"{len(st.session_state['df_pncp_csv'])} contratações carregadas!")

    df_c = st.session_state["df_pncp_csv"]
    if not df_c.empty:
        c1, c2, c3, c4 = st.columns(4)
        f_texto = c1.text_input("Filtrar no Objeto/Obs. (ex: purificador):")
        f_sit = c2.selectbox("Situação:", ["Todas", "Divulgada no PNCP"])
        f_res = c3.selectbox("Possui Resultado?", ["Todos", "sim", "não"])
        f_mod = c4.multiselect("Modalidade:", sorted(df_c["Nome da Modalidade da Contratação"].dropna().unique().tolist()))

        mask = pd.Series(True, index=df_c.index)
        if f_texto.strip():
            t = f_texto.strip().lower()
            mask &= (
                df_c["Descrição do Objeto da Contratação"].astype(str).str.lower().str.contains(t, na=False)
                | df_c["Informação Complementar da Contratação"].astype(str).str.lower().str.contains(t, na=False)
            )
        if f_sit != "Todas":
            mask &= df_c["Nome da Situação da Contratação"] == f_sit
        if f_res != "Todos":
            mask &= df_c["Indicador de existência de Resultado"].astype(str).str.lower() == f_res
        if f_mod:
            mask &= df_c["Nome da Modalidade da Contratação"].isin(f_mod)

        df_filt = df_c[mask].copy()
        st.info(f"Total no arquivo: **{len(df_c)}** | Após filtro: **{len(df_filt)}** contratações.")

        cols_show = [
            "Data de Publicação no PNCP", "Sigla UF da Unidade Compradora/Vendedora",
            "Nome da Modalidade da Contratação", "Razão Social do Órgão/Entidade da Contratação",
            "Indicador de existência de Resultado", "Descrição do Objeto da Contratação", "_link"
        ]
        st.dataframe(df_filt[[c for c in cols_show if c in df_filt.columns]], use_container_width=True, hide_index=True)

        max_ler = st.slider("Quantas contratações filtradas abrir para extrair itens/preços?", 1, max(1, min(60, len(df_filt))), min(15, max(1, len(df_filt))))
        excl_txt = st.text_input("Excluir itens que contenham (vírgula):", value="manutencao, refil, filtro, peca, conserto, locacao")
        if st.button("Buscar Itens e Preços Unitários nas Linhas Filtradas", type="primary"):
            novas = buscar_itens_linhas_pncp(df_filt.head(max_ler), item_num=1, palavras_excluir=excl_txt)
            if not novas.empty:
                st.session_state["df_amostras"] = pd.concat([st.session_state["df_amostras"], novas], ignore_index=True)
                st.success(f"{len(novas)} itens com preço unitário extraídos!")
            else:
                st.warning("Nenhum item homologado encontrado nessas linhas filtradas. Aumente o limite ou ajuste o filtro.")

with aba_cur:
    st.subheader("Incluir Orçamento Anexo / Cotação Manual (Inc. IV - IN 65/2021)")
    with st.form("form_manual"):
        fc1, fc2, fc3, fc4 = st.columns(4)
        fn = fc1.text_input("Fornecedor", value="ALTADIMENSÃO REPRESENTAÇÕES LTDA-ME")
        fcj = fc2.text_input("CNPJ", value="01.585.586/0001-66")
        fpr = fc3.number_input("Preço Unitário (R$)", min_value=0.01, value=1299.00, step=1.0)
        fdesc = fc4.text_input("Descrição / Obs.", value="Purificador branco água gelada e natural")
        if st.form_submit_button("Adicionar Cotação"):
            nova_linha = pd.DataFrame([{
                "Compor": True, "Item": 1, "Fonte": "Cotação Manual / Orçamento",
                "Órgão / UASG": fn, "UF": "BA", "Município": "Salvador",
                "Modalidade": "Orçamento / Contratação Direta", "Unidade": "Unidade",
                "Quantidade": 1.0, "Valor Unitário (R$)": fpr,
                "Data Cotação": datetime.now().strftime("%Y-%m-%d"),
                "Marca": "", "Fornecedor": f"{fn} ({fcj})",
                "Descrição Encontrada": fdesc, "Objeto da Compra": fdesc,
                "Link PNCP / Compra": ""
            }])
            st.session_state["df_amostras"] = pd.concat([st.session_state["df_amostras"], nova_linha], ignore_index=True)
            st.rerun()

    if not st.session_state["df_amostras"].empty:
        ed = st.data_editor(
            st.session_state["df_amostras"],
            use_container_width=True,
            hide_index=True,
            column_config={
                "Compor": st.column_config.CheckboxColumn("Compõe?", default=True),
                "Valor Unitário (R$)": st.column_config.NumberColumn("Valor Unit. (R$)", format="R$ %.2f"),
                "Link PNCP / Compra": st.column_config.LinkColumn("Link PNCP", display_text="Abrir PNCP")
            }
        )
        st.session_state["df_amostras"] = ed

with aba_rel:
    am = st.session_state["df_amostras"]
    if am.empty:
        st.info("Extraia itens na Aba 1 ou adicione cotações na Aba 2 para gerar os relatórios.")
    else:
        ativas = am[am["Compor"] == True]
        if not ativas.empty:
            p = ativas["Valor Unitário (R$)"]
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Amostras Válidas", len(p))
            c2.metric("Menor Preço", moeda_br(p.min()))
            c3.metric("Média", moeda_br(p.mean()))
            c4.metric("Mediana", moeda_br(p.median()))

        pdf_bytes = gerar_pdf_simples_crfba(st.session_state["info_pesquisa"], am, logo_crfba)
        st.download_button("Baixar PDF CRF-BA", data=pdf_bytes, file_name="pesquisa_purificador_crfba.pdf", mime="application/pdf", type="primary")

        buf_x = io.BytesIO()
        with pd.ExcelWriter(buf_x, engine="openpyxl") as writer:
            limpar_excel_df(am).to_excel(writer, sheet_name="Amostras_PNCP", index=False)
        st.download_button("Baixar Excel (.xlsx)", data=buf_x.getvalue(), file_name="pesquisa_purificador_crfba.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
