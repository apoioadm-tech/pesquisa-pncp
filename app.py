import io
import json
import re
import time
from datetime import datetime, timedelta
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment

try:
    from fpdf import FPDF
except ImportError:
    FPDF = None

# ==========================================================
# CONFIGURAÇÃO DA PÁGINA
# ==========================================================
st.set_page_config(
    page_title="Pesquisa de Preços Unificada — Compras.gov.br + PNCP",
    page_icon="🏛️",
    layout="wide"
)

REGIOES = {
    "Brasil (Todas as UFs)": [],
    "Nordeste": ["AL", "BA", "CE", "MA", "PB", "PE", "PI", "RN", "SE"],
    "Sudeste": ["ES", "MG", "RJ", "SP"],
    "Sul": ["PR", "RS", "SC"],
    "Centro-Oeste": ["DF", "GO", "MT", "MS"],
    "Norte": ["AC", "AM", "AP", "PA", "RO", "RR", "TO"]
}
TODAS_UFS = sorted([uf for lista in REGIOES.values() for uf in lista])

# ==========================================================
# ESTADO INICIAL DA SESSÃO
# ==========================================================
if "info_pesquisa" not in st.session_state:
    st.session_state["info_pesquisa"] = {
        "titulo": "Aquisição de Material de Expediente 2027",
        "processo": "",
        "uasg_orgao": "",
        "responsavel": "",
        "observacoes": "Pesquisa realizada nos termos do Art. 23 da Lei nº 14.133/2021 e IN SEGES/ME nº 65/2021."
    }
if "df_itens" not in st.session_state:
    st.session_state["df_itens"] = pd.DataFrame()
if "df_amostras" not in st.session_state:
    st.session_state["df_amostras"] = pd.DataFrame()
if "metodos_item" not in st.session_state:
    st.session_state["metodos_item"] = {}  # {item_id: metodo}

# ==========================================================
# CONEXÃO HTTP E UTILITÁRIOS
# ==========================================================
def criar_sessao():
    sessao = requests.Session()
    sessao.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "pt-BR,pt;q=0.9"
    })
    retry = Retry(total=3, backoff_factor=1.0, status_forcelist=[429, 500, 502, 503, 504])
    sessao.mount("https://", HTTPAdapter(max_retries=retry))
    return sessao

def normalizar_unidade(u):
    if not u:
        return "N/I"
    u = str(u).strip().upper()
    mapa = {
        "UNIDADE": "UN", "UND": "UN", "UNID": "UN", "PC": "UN", "PECA": "UN",
        "CAIXA": "CX", "PACOTE": "PCT", "RESMA": "RESMA", "RSM": "RESMA",
        "FRASCO": "FR", "GALAO": "GL", "LITRO": "L", "ROLO": "RL"
    }
    return mapa.get(u, u)

def parse_data_flex(valor):
    if not valor:
        return None
    txt = str(valor).strip()[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(txt, fmt)
        except ValueError:
            continue
    return None

def gerar_modelo_planilha():
    df_mod = pd.DataFrame([
        {
            "Item": 1,
            "Tipo": "M",
            "Codigo_CATMAT_CATSER": "461889",
            "Descricao_Interna": "Papel Sulfite A4 75g/m² branco, resma com 500 folhas",
            "Termo_Busca_PNCP": "papel a4 75g",
            "Palavras_Excluir_PNCP": "adesivo, fotografico, etiqueta, colorido",
            "Unidade_Esperada": "RESMA",
            "Qtd_Demanda": 200
        },
        {
            "Item": 2,
            "Tipo": "M",
            "Codigo_CATMAT_CATSER": "405647",
            "Descricao_Interna": "Bebedouro industrial coluna inox 50 litros",
            "Termo_Busca_PNCP": "bebedouro industrial 50",
            "Palavras_Excluir_PNCP": "manutencao, filtro, refil, peca",
            "Unidade_Esperada": "UN",
            "Qtd_Demanda": 2
        }
    ])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_mod.to_excel(writer, sheet_name="Itens_Pesquisa", index=False)
    return buf.getvalue()

# ==========================================================
# CONSULTA CATÁLOGO CATMAT / CATSER (DADOS ABERTOS)
# ==========================================================
def consultar_catalogo_comprasgov(termo_ou_cod, tipo="M"):
    sessao = criar_sessao()
    termo_ou_cod = str(termo_ou_cod).strip()
    eh_codigo = termo_ou_cod.isdigit()

    if tipo == "M":
        url = "https://dadosabertos.compras.gov.br/modulo-material/4_consultarItemMaterial"
        params = {"pagina": 1, "tamanhoPagina": 25, "statusItem": 1}
        params["codigoItem" if eh_codigo else "descricaoItem"] = termo_ou_cod
    else:
        url = "https://dadosabertos.compras.gov.br/modulo-servico/6_consultarItemServico"
        params = {"pagina": 1, "tamanhoPagina": 25, "statusItem": 1}
        params["codigoServico" if eh_codigo else "descricaoServico"] = termo_ou_cod

    r = sessao.get(url, params=params, timeout=25)
    if r.status_code != 200 or not r.content:
        return pd.DataFrame()
    lista = r.json().get("resultado", [])
    if not lista:
        return pd.DataFrame()

    saida = []
    for reg in lista:
        cod = reg.get("codigoItem") or reg.get("codigoServico") or ""
        desc = reg.get("descricaoItem") or reg.get("descricaoServico") or ""
        grupo = reg.get("nomeClasse") or reg.get("nomeGrupo") or ""
        saida.append({"Código": str(cod), "Tipo": tipo, "Descrição Padronizada": desc, "Classe/Grupo": grupo})
    return pd.DataFrame(saida)

# ==========================================================
# MOTOR 1: COMPRAS.GOV.BR (DADOS ABERTOS PREÇOS PRATICADOS)
# ==========================================================
def buscar_compras_gov(sessao, linha_item, ufs_filtro, meses_validade, tam_pagina=200):
    cod_raw = str(linha_item.get("Codigo_CATMAT_CATSER", "") or "").strip()
    cod = re.sub(r"\D", "", cod_raw)
    if not cod:
        return []

    tipo = str(linha_item.get("Tipo", "M") or "M").strip().upper()
    num_item = linha_item["Item"]
    data_corte = datetime.now() - timedelta(days=meses_validade * 30)

    if tipo.startswith("S"):
        url = "https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/3_consultarServico"
        tentativas = [
            {"pagina": 1, "tamanhoPagina": tam_pagina, "codigoItemCatalogo": cod},
            {"pagina": 1, "tamanhoPagina": tam_pagina, "tipo": "codigoItemCatalogo", "codigo": cod}
        ]
    else:
        url = "https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/1_consultarMaterial"
        tentativas = [
            {"pagina": 1, "tamanhoPagina": tam_pagina, "tipo": "codigoItemCatalogo", "codigo": cod},
            {"pagina": 1, "tamanhoPagina": tam_pagina, "codigoItemCatalogo": cod}
        ]

    registros = []
    for params in tentativas:
        try:
            r = sessao.get(url, params=params, timeout=35)
            if r.status_code == 200 and r.content:
                dados = r.json()
                registros = dados.get("resultado", [])
                if registros:
                    break
        except Exception:
            continue

    amostras = []
    for reg in registros:
        preco = reg.get("precoUnitario") or reg.get("valorUnitario") or 0
        try:
            preco = float(preco)
        except Exception:
            preco = 0.0
        if preco <= 0:
            continue

        uf = str(reg.get("estado") or reg.get("uf") or reg.get("ufUasg") or "").strip().upper()
        if ufs_filtro and uf and uf not in ufs_filtro:
            continue

        dt_raw = reg.get("dataResultado") or reg.get("dataCompra") or reg.get("dataHoraAtualizacao") or ""
        dt_obj = parse_data_flex(dt_raw)
        if dt_obj and dt_obj < data_corte:
            continue
        dt_fmt = dt_obj.strftime("%Y-%m-%d") if dt_obj else str(dt_raw)[:10]

        sigla_u = str(reg.get("siglaUnidadeFornecimento") or reg.get("nomeUnidadeFornecimento") or reg.get("siglaUnidadeMedida") or "UN").strip()
        cap = reg.get("capacidadeUnidadeFornecimento")
        if cap and str(cap) not in ("0", "1", "1.0", "None", ""):
            unid_completa = f"{normalizar_unidade(sigla_u)} ({cap})"
        else:
            unid_completa = normalizar_unidade(sigla_u)

        qtd = float(reg.get("quantidade") or 0)
        orgao = reg.get("nomeUasg") or reg.get("nomeOrgao") or f"UASG {reg.get('codigoUasg', '')}"
        cnpj_org = str(reg.get("cnpjOrgao") or reg.get("codigoUasg") or "")
        municipio = str(reg.get("municipio") or reg.get("nomeMunicipio") or "")
        fornecedor = str(reg.get("nomeFornecedor") or "")
        ni_forn = str(reg.get("niFornecedor") or "")
        marca = str(reg.get("marca") or "")
        id_compra = str(reg.get("idCompra") or reg.get("numeroCompra") or "")
        desc_cat = str(reg.get("descricaoItem") or linha_item.get("Descricao_Interna", f"CATMAT {cod}"))

        desatualizada = bool(dt_obj and dt_obj < (datetime.now() - timedelta(days=180)))

        amostras.append({
            "Compor": True,
            "Item": num_item,
            "Fonte": "Compras.gov.br (Inc. I)",
            "Código/Ref": f"CATMAT/SER {cod}",
            "Descrição Encontrada": desc_cat,
            "Unidade": unid_completa,
            "Quantidade": qtd,
            "Valor Unitário (R$)": round(preco, 4),
            "Data Cotação": dt_fmt,
            "Alerta Prazo": "⚠️ > 6 meses" if desatualizada else "OK",
            "UF": uf,
            "Município": municipio,
            "Órgão / UASG": orgao,
            "CNPJ / UASG": cnpj_org,
            "Fornecedor": f"{fornecedor} ({ni_forn})".strip(" ()"),
            "Marca": marca,
            "Processo / Compra": id_compra,
            "Motivo Saneamento": "Aceito",
            "Link": "https://pesquisaprecos.compras.gov.br/"
        })

    return amostras

# ==========================================================
# MOTOR 2: PNCP (API OFICIAL DE CONSULTAS)
# ==========================================================
def extrair_compra_pncp(lic):
    cnpj = lic.get("orgao_cnpj")
    ano = lic.get("ano")
    seq = lic.get("numero_sequencial")
    if cnpj and ano and seq:
        return str(cnpj), str(ano), str(seq)
    m = re.search(r"/compras/(\d+)/(\d+)/(\d+)", str(lic.get("item_url", "")))
    if m:
        return m.group(1), m.group(2), m.group(3)
    return None, None, None

def buscar_pncp(sessao, linha_item, ufs_filtro, meses_validade, limite_lic=10, apenas_homologados=True):
    termo = str(linha_item.get("Termo_Busca_PNCP", "") or "").strip()
    if not termo:
        return []

    num_item = linha_item["Item"]
    excluir_raw = str(linha_item.get("Palavras_Excluir_PNCP", "") or "")
    palavras_excluir = [p.strip().lower() for p in excluir_raw.split(",") if p.strip()]
    palavras_chave = [p.lower() for p in termo.split() if len(p) > 1]
    data_corte = datetime.now() - timedelta(days=meses_validade * 30)

    params = {"q": termo, "tipos_documento": "edital", "ordenacao": "-data", "pagina": 1, "tam_pagina": limite_lic}
    if ufs_filtro:
        params["ufs"] = "|".join(ufs_filtro)

    amostras = []
    r = sessao.get("https://pncp.gov.br/api/search/", params=params, timeout=30)
    if r.status_code != 200 or not r.content:
        return amostras

    for lic in r.json().get("items", []):
        cnpj, ano, seq = extrair_compra_pncp(lic)
        if not cnpj:
            continue

        dt_pub_str = str(lic.get("data_publicacao_pncp", ""))[:10]
        dt_pub = parse_data_flex(dt_pub_str)
        if dt_pub and dt_pub < data_corte:
            continue

        link_pncp = f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"
        orgao = lic.get("orgao_nome", "")
        uf_org = lic.get("uf", "")
        mun = lic.get("municipio_nome", "")

        url_itens = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
        try:
            ri = sessao.get(url_itens, params={"pagina": 1, "tamanhoPagina": 100}, timeout=20)
            if ri.status_code != 200 or not ri.content:
                continue
            itens = ri.json()
        except Exception:
            continue

        for it in itens:
            desc = str(it.get("descricao", ""))
            desc_l = desc.lower()
            if not all(p in desc_l for p in palavras_chave):
                continue
            if any(ex in desc_l for ex in palavras_excluir):
                continue

            num_it_lic = it.get("numeroItem")
            unid = normalizar_unidade(it.get("unidadeMedida", "UN"))
            qtd = float(it.get("quantidade") or 0)
            val = it.get("valorUnitarioEstimado")
            eh_homologado = False
            forn = ""
            marca = ""
            dt_preco_str = dt_pub_str

            if it.get("temResultado"):
                url_res = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens/{num_it_lic}/resultados"
                try:
                    rr = sessao.get(url_res, timeout=15)
                    if rr.status_code == 200 and rr.content and rr.json():
                        rv = rr.json()[0]
                        vh = rv.get("valorUnitarioHomologado")
                        if vh and float(vh) > 0:
                            val = float(vh)
                            eh_homologado = True
                            forn = f"{rv.get('nomeRazaoSocialFornecedor', '')} ({rv.get('niFornecedor', '')})".strip(" ()")
                            marca = str(rv.get("marca") or "")
                            if rv.get("dataResultado"):
                                dt_preco_str = str(rv.get("dataResultado"))[:10]
                except Exception:
                    pass

            if apenas_homologados and not eh_homologado:
                continue
            if not val or float(val) <= 0:
                continue

            dt_p = parse_data_flex(dt_preco_str)
            if dt_p and dt_p < data_corte:
                continue
            desatualizada = bool(dt_p and dt_p < (datetime.now() - timedelta(days=180)))

            amostras.append({
                "Compor": True,
                "Item": num_item,
                "Fonte": "PNCP (Inc. II)" if eh_homologado else "PNCP Estimado",
                "Código/Ref": f"Item {num_it_lic}",
                "Descrição Encontrada": desc,
                "Unidade": unid,
                "Quantidade": qtd,
                "Valor Unitário (R$)": round(float(val), 4),
                "Data Cotação": dt_preco_str,
                "Alerta Prazo": "⚠️ > 6 meses" if desatualizada else "OK",
                "UF": uf_org,
                "Município": mun,
                "Órgão / UASG": orgao,
                "CNPJ / UASG": cnpj,
                "Fornecedor": forn,
                "Marca": marca,
                "Processo / Compra": f"{ano}/{seq}",
                "Motivo Saneamento": "Aceito",
                "Link": link_pncp
            })

        time.sleep(0.2)
    return amostras

# ==========================================================
# SANEAMENTO ESTATÍSTICO E CONSOLIDAÇÃO
# ==========================================================
def sanear_amostras(df):
    if df.empty:
        return df
    df = df.copy()
    for item_id, grupo in df.groupby("Item"):
        # Preserva cotações manuais intactas
        mask_auto = ~grupo["Fonte"].str.contains("Manual", na=False)
        precos = grupo["Valor Unitário (R$)"]
        if len(precos) < 3:
            continue
        mediana = precos.median()
        q1, q3 = precos.quantile(0.25), precos.quantile(0.75)
        iqr = q3 - q1
        for idx, row in grupo[mask_auto].iterrows():
            v = row["Valor Unitário (R$)"]
            if v < 0.5 * mediana:
                df.at[idx, "Compor"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Inexequível (<50% mediana)"
            elif iqr > 0 and v > (q3 + 1.5 * iqr):
                df.at[idx, "Compor"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Sobrepreço (Outlier IQR)"
            elif iqr > 0 and v < (q1 - 1.5 * iqr):
                df.at[idx, "Compor"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Outlier Inferior (IQR)"
    return df

def consolidar_mapa(df_itens, df_amostras, criterio_padrao):
    linhas = []
    for _, it in df_itens.iterrows():
        item_id = it["Item"]
        desc = it.get("Descricao_Interna") or it.get("Termo_Busca_PNCP") or f"Item {item_id}"
        unid = it.get("Unidade_Esperada", "UN")
        qtd = float(it.get("Qtd_Demanda") or 1)
        cod_cat = str(it.get("Codigo_CATMAT_CATSER") or "-")

        metodo_escolhido = st.session_state["metodos_item"].get(item_id, criterio_padrao)

        if not df_amostras.empty:
            todas_it = df_amostras[df_amostras["Item"] == item_id]
            validas = todas_it[todas_it["Compor"] == True]
        else:
            todas_it = pd.DataFrame()
            validas = pd.DataFrame()

        n_val = len(validas)
        if n_val == 0:
            linhas.append({
                "Item": item_id, "CATMAT/SER": cod_cat, "Descrição": desc, "Unid.": unid,
                "Qtd": qtd, "Amostras Válidas": 0, "Menor Preço (R$)": 0.0, "Média (R$)": 0.0,
                "Mediana (R$)": 0.0, "Maior Preço (R$)": 0.0, "Desvio Padrão": 0.0, "CV (%)": 0.0,
                "Método Adotado": "-", "Valor Unit. Ref. (R$)": 0.0, "Valor Total (R$)": 0.0,
                "Status": "🔴 Sem amostras"
            })
            continue

        p = validas["Valor Unitário (R$)"]
        menor, maior, media, mediana = p.min(), p.max(), p.mean(), p.median()
        desvio = p.std(ddof=1) if n_val > 1 else 0.0
        cv = (desvio / media) if media > 0 else 0.0

        if metodo_escolhido.startswith("Automático"):
            val_ref, met_txt = (media, "Média (CV≤25%)") if cv <= 0.25 else (mediana, "Mediana (CV>25%)")
        elif metodo_escolhido == "Mediana":
            val_ref, met_txt = mediana, "Mediana"
        elif metodo_escolhido == "Média":
            val_ref, met_txt = media, "Média"
        else:
            val_ref, met_txt = menor, "Menor Preço"

        tem_desatualizada = any(validas["Alerta Prazo"].str.contains("⚠️", na=False))
        if n_val < 3:
            status = "🟡 Atenção (<3 amostras)"
        elif cv > 0.25:
            status = "🟡 Atenção (CV > 25%)"
        elif tem_desatualizada:
            status = "🟡 Atenção (Cotação > 6m)"
        else:
            status = "🟢 Conforme"

        linhas.append({
            "Item": item_id, "CATMAT/SER": cod_cat, "Descrição": desc, "Unid.": unid,
            "Qtd": qtd, "Amostras Válidas": n_val, "Menor Preço (R$)": round(menor, 2),
            "Média (R$)": round(media, 2), "Mediana (R$)": round(mediana, 2),
            "Maior Preço (R$)": round(maior, 2), "Desvio Padrão": round(desvio, 2),
            "CV (%)": round(cv * 100, 2), "Método Adotado": met_txt,
            "Valor Unit. Ref. (R$)": round(val_ref, 2),
            "Valor Total (R$)": round(val_ref * qtd, 2),
            "Status": status
        })
    return pd.DataFrame(linhas)

# ==========================================================
# GERADORES DE ARQUIVOS (EXCEL E PDF ESTILO COMPRAS.GOV)
# ==========================================================
def limpar_latin1(texto):
    txt = str(texto or "")
    substituicoes = {"🟢": "[OK]", "🟡": "[ATENCAO]", "🔴": "[PENDENTE]", "⚠️": "[!]", "≤": "<=", "≥": ">=", "—": "-"}
    for k, v in substituicoes.items():
        txt = txt.replace(k, v)
    return txt.encode("latin-1", "ignore").decode("latin-1")

def gerar_pdf_relatorio(info, df_mapa, df_amostras, detalhado=False):
    if FPDF is None:
        return None
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 14)
    titulo_rel = "Relatorio Detalhado de Pesquisa de Precos" if detalhado else "Relatorio Resumido de Pesquisa de Precos"
    pdf.cell(0, 8, limpar_latin1(titulo_rel), ln=True)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 5, limpar_latin1(f"Emitido em: {datetime.now().strftime('%d/%m/%Y %H:%M')} | Base Legal: Lei 14.133/2021 e IN SEGES/ME 65/2021"), ln=True)
    pdf.ln(3)

    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(0, 6, limpar_latin1(f"Titulo: {info['titulo']} | Processo: {info['processo']}"), ln=True)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 5, limpar_latin1(f"Orgao/UASG: {info['uasg_orgao']} | Responsavel: {info['responsavel']}"), ln=True)
    pdf.multi_cell(0, 5, limpar_latin1(f"Observacoes: {info['observacoes']}"))
    pdf.ln(2)

    total_geral = df_mapa["Valor Total (R$)"].sum()
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(0, 7, limpar_latin1(f"Total de Itens: {len(df_mapa)} | Valor Global Estimado: R$ {total_geral:,.2f}"), ln=True)
    pdf.ln(3)

    for _, row in df_mapa.iterrows():
        pdf.set_fill_color(235, 241, 248)
        pdf.set_font("Helvetica", "B", 9)
        pdf.multi_cell(0, 6, limpar_latin1(f"Item {row['Item']} ({row['CATMAT/SER']}) - {row['Descrição']}"), fill=True)
        pdf.set_font("Helvetica", "", 8)
        pdf.cell(0, 5, limpar_latin1(
            f"Unid: {row['Unid.']} | Qtd: {row['Qtd']} | Amostras Validas: {row['Amostras Válidas']} | "
            f"Menor: R$ {row['Menor Preço (R$)']:,.2f} | Media: R$ {row['Média (R$)']:,.2f} | Mediana: R$ {row['Mediana (R$)']:,.2f} | CV: {row['CV (%)']:.2f}%"
        ), ln=True)
        pdf.set_font("Helvetica", "B", 8)
        pdf.cell(0, 5, limpar_latin1(
            f"Metodo Adotado: {row['Método Adotado']} -> Unitario Ref.: R$ {row['Valor Unit. Ref. (R$)']:,.2f} | "
            f"Total Item: R$ {row['Valor Total (R$)']:,.2f} | {row['Status']}"
        ), ln=True)

        if detalhado and not df_amostras.empty:
            sub = df_amostras[(df_amostras["Item"] == row["Item"]) & (df_amostras["Compor"] == True)]
            pdf.set_font("Helvetica", "", 7)
            for _, am in sub.iterrows():
                pdf.cell(0, 4, limpar_latin1(
                    f"   * [{am['Fonte']}] {am['Órgão / UASG']} ({am['UF']}) | Data: {am['Data Cotação']} | "
                    f"Unid: {am['Unidade']} | Qtd: {am['Quantidade']} | R$ {am['Valor Unitário (R$)']:,.2f} | Forn: {am['Fornecedor'][:35]}"
                ), ln=True)
        pdf.ln(2)

    return bytes(pdf.output())

def gerar_excel_completo(info, df_mapa, df_amostras):
    buf = io.BytesIO()
    df_nota = pd.DataFrame([
        {"Campo": "Título da Pesquisa", "Valor": info["titulo"]},
        {"Campo": "Processo Administrativo", "Valor": info["processo"]},
        {"Campo": "Órgão / UASG", "Valor": info["uasg_orgao"]},
        {"Campo": "Responsável pela Pesquisa", "Valor": info["responsavel"]},
        {"Campo": "Data de Emissão", "Valor": datetime.now().strftime("%d/%m/%Y %H:%M")},
        {"Campo": "Fundamentação Legal", "Valor": "Lei nº 14.133/2021 (Art. 23) e IN SEGES/ME nº 65/2021"},
        {"Campo": "Observações / Metodologia", "Valor": info["observacoes"]},
        {"Campo": "Valor Global Estimado (R$)", "Valor": f"R$ {df_mapa['Valor Total (R$)'].sum():,.2f}"}
    ])
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_mapa.to_excel(writer, sheet_name="Mapa_Comparativo", index=False)
        df_amostras.to_excel(writer, sheet_name="Memoria_Calculo_Amostras", index=False)
        df_nota.to_excel(writer, sheet_name="Nota_Tecnica", index=False)

        fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        font = Font(color="FFFFFF", bold=True)
        for nome in writer.sheets:
            ws = writer.sheets[nome]
            ws.freeze_panes = "A2"
            for c in ws[1]:
                c.fill = fill
                c.font = font
                c.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                letra = col[0].column_letter
                larg = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[letra].width = min(max(larg + 3, 12), 55)
    return buf.getvalue()

# ==========================================================
# BARRA LATERAL: SALVAR/ABRIR PESQUISA E PARÂMETROS GLOBAIS
# ==========================================================
with st.sidebar:
    st.header("💾 Salvar / Copiar Pesquisa")
    arq_json = st.file_uploader("Reabrir ou Duplicar Pesquisa (.json):", type=["json"])
    if arq_json is not None and st.button("Carregar Pesquisa Salva", use_container_width=True):
        dados_salvos = json.load(arq_json)
        st.session_state["info_pesquisa"] = dados_salvos.get("info_pesquisa", st.session_state["info_pesquisa"])
        st.session_state["df_itens"] = pd.DataFrame(dados_salvos.get("itens", []))
        st.session_state["df_amostras"] = pd.DataFrame(dados_salvos.get("amostras", []))
        st.session_state["metodos_item"] = {int(k): v for k, v in dados_salvos.get("metodos_item", {}).items()}
        st.success("Pesquisa restaurada com sucesso!")

    st.divider()
    st.header("⚙️ Fontes e Filtros Globais")
    usar_comprasgov = st.checkbox("Consultar Compras.gov.br (CATMAT/SER)", value=True)
    usar_pncp = st.checkbox("Consultar PNCP (Editais Homologados)", value=True)
    meses_val = st.selectbox("Período das Compras:", [6, 12, 18], index=1, format_func=lambda m: f"Últimos {m} meses")
    reg_sel = st.selectbox("Atalho de Região:", list(REGIOES.keys()), index=0)
    ufs_sel = st.multiselect("Filtrar UFs específicas:", TODAS_UFS, default=REGIOES[reg_sel])
    criterio_global = st.selectbox(
        "Método Padrão de Cálculo:",
        ["Automático (Média se CV≤25%, senão Mediana)", "Mediana", "Média", "Menor Preço"]
    )
    limite_pncp = st.slider("Editais PNCP por item:", 5, 25, 10)

# ==========================================================
# NAVEGAÇÃO PRINCIPAL (ESTILO PESQUISA DE PREÇOS LITE)
# ==========================================================
st.title("🏛️ Pesquisa de Preços Unificada — Compras.gov.br + PNCP")

aba_info, aba_cat, aba_itens, aba_analise, aba_resumo = st.tabs([
    "1️⃣ Informações Básicas",
    "🔎 Catálogo CATMAT/CATSER",
    "2️⃣ Lista de Itens e Busca em Lote",
    "3️⃣ Análise e Curadoria por Item",
    "4️⃣ Resumo e Relatórios (PDF / Excel)"
])

# --- ABA 1: INFORMAÇÕES BÁSICAS ---
with aba_info:
    st.subheader("Identificação da Pesquisa de Preços (Nota Técnica)")
    c1, c2 = st.columns(2)
    st.session_state["info_pesquisa"]["titulo"] = c1.text_input("Título da Cotação *", st.session_state["info_pesquisa"]["titulo"])
    st.session_state["info_pesquisa"]["processo"] = c2.text_input("Nº do Processo / ETP", st.session_state["info_pesquisa"]["processo"])
    c3, c4 = st.columns(2)
    st.session_state["info_pesquisa"]["uasg_orgao"] = c3.text_input("Órgão / UASG", st.session_state["info_pesquisa"]["uasg_orgao"])
    st.session_state["info_pesquisa"]["responsavel"] = c4.text_input("Agente Responsável", st.session_state["info_pesquisa"]["responsavel"])
    st.session_state["info_pesquisa"]["observacoes"] = st.text_area("Observações e Justificativa Metodológica", st.session_state["info_pesquisa"]["observacoes"], height=100)

# --- ABA CATÁLOGO CATMAT/CATSER ---
with aba_cat:
    st.subheader("Localizador Rápido de Código CATMAT / CATSER (Dados Abertos)")
    col_t, col_q, col_b = st.columns([1, 3, 1])
    tipo_cat = col_t.selectbox("Tipo:", ["M", "S"], format_func=lambda x: "Material (CATMAT)" if x == "M" else "Serviço (CATSER)")
    termo_cat = col_q.text_input("Digite nome do item ou código (ex: bebedouro, caneta, 461889):")
    if col_b.button("Buscar no Catálogo", use_container_width=True) and termo_cat:
        with st.spinner("Consultando catálogo oficial do Compras.gov.br..."):
            df_cat_res = consultar_catalogo_comprasgov(termo_cat, tipo_cat)
            if df_cat_res.empty:
                st.warning("Nenhum item retornado pela API do catálogo. Tente uma palavra mais simples ou consulte catalogo.compras.gov.br.")
            else:
                st.dataframe(df_cat_res, use_container_width=True, hide_index=True)

# --- ABA 2: LISTA DE ITENS E EXECUÇÃO EM LOTE ---
with aba_itens:
    st.subheader("Cadastro dos Itens (Suporta Planilha com os 94 Itens)")
    col_dl, col_up = st.columns([1, 2])
    col_dl.download_button(
        "📄 Baixar Planilha Modelo (.xlsx)",
        data=gerar_modelo_planilha(),
        file_name="modelo_94_itens_hibrido.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
    up_plan = col_up.file_uploader("Suba sua planilha preenchida (CATMAT e/ou Termo PNCP):", type=["xlsx", "csv"])
    if up_plan is not None and st.button("📥 Carregar Planilha na Pesquisa"):
        df_lido = pd.read_csv(up_plan) if up_plan.name.endswith(".csv") else pd.read_excel(up_plan)
        st.session_state["df_itens"] = df_lido
        st.success(f"{len(df_lido)} itens carregados!")

    with st.expander("➕ Ou adicionar um item avulso manualmente"):
        f1, f2, f3, f4 = st.columns([1, 1, 2, 1])
        nv_tipo = f1.selectbox("Tipo", ["M", "S"])
        nv_cat = f2.text_input("Código CATMAT/SER")
        nv_desc = f3.text_input("Descrição Interna do Item")
        nv_qtd = f4.number_input("Quantidade", min_value=1.0, value=10.0)
        f5, f6, f7 = st.columns([2, 2, 1])
        nv_pncp = f5.text_input("Termo de Busca no PNCP")
        nv_excl = f6.text_input("Palavras Excluir PNCP (separadas por vírgula)")
        nv_unid = f7.text_input("Unidade Esperada", value="UN")
        if st.button("Incluir Item na Lista"):
            prox_id = int(st.session_state["df_itens"]["Item"].max() + 1) if not st.session_state["df_itens"].empty else 1
            nova_linha = pd.DataFrame([{
                "Item": prox_id, "Tipo": nv_tipo, "Codigo_CATMAT_CATSER": nv_cat,
                "Descricao_Interna": nv_desc or nv_pncp, "Termo_Busca_PNCP": nv_pncp,
                "Palavras_Excluir_PNCP": nv_excl, "Unidade_Esperada": nv_unid, "Qtd_Demanda": nv_qtd
            }])
            st.session_state["df_itens"] = pd.concat([st.session_state["df_itens"], nova_linha], ignore_index=True)
            st.rerun()

    if not st.session_state["df_itens"].empty:
        st.dataframe(st.session_state["df_itens"], use_container_width=True, hide_index=True)
        qtd_tot = len(st.session_state["df_itens"])
        faixa_exec = st.slider("Selecionar faixa de itens para pesquisar agora:", 1, qtd_tot, (1, min(30, qtd_tot))) if qtd_tot > 1 else (1, 1)

        if st.button("🚀 Executar Pesquisa Unificada (Compras.gov.br + PNCP)", type="primary"):
            sessao = criar_sessao()
            fatia = st.session_state["df_itens"].iloc[faixa_exec[0] - 1 : faixa_exec[1]]
            novas_amostras = []
            barra = st.progress(0)
            msg = st.empty()

            for idx, (_, row_it) in enumerate(fatia.iterrows()):
                msg.info(f"Consultando Item {row_it['Item']}: {row_it.get('Descricao_Interna', '')}...")
                if usar_comprasgov:
                    novas_amostras.extend(buscar_compras_gov(sessao, row_it, ufs_sel, meses_val))
                if usar_pncp:
                    novas_amostras.extend(buscar_pncp(sessao, row_it, ufs_sel, meses_val, limite_pncp))
                barra.progress((idx + 1) / len(fatia))

            msg.empty()
            df_novas = sanear_amostras(pd.DataFrame(novas_amostras))

            # Mantém amostras de outros lotes e cotações manuais já existentes
            itens_rodados = set(fatia["Item"].tolist())
            if not st.session_state["df_amostras"].empty:
                antigas = st.session_state["df_amostras"]
                preservar = antigas[(~antigas["Item"].isin(itens_rodados)) | (antigas["Fonte"].str.contains("Manual", na=False))]
                st.session_state["df_amostras"] = pd.concat([preservar, df_novas], ignore_index=True)
            else:
                st.session_state["df_amostras"] = df_novas
            st.success(f"Lote concluído! {len(df_novas)} amostras públicas coletadas.")

# --- ABA 3: ANÁLISE E CURADORIA POR ITEM (ESTILO LITE) ---
with aba_analise:
    if st.session_state["df_itens"].empty:
        st.info("Cadastre ou carregue os itens na Aba 2 primeiro.")
    else:
        opcoes_it = st.session_state["df_itens"]["Item"].tolist()
        it_sel = st.selectbox(
            "Selecione o Item para Análise Crítica:",
            opcoes_it,
            format_func=lambda x: f"Item {x} — {st.session_state['df_itens'].loc[st.session_state['df_itens']['Item']==x, 'Descricao_Interna'].values[0]}"
        )

        row_item_atual = st.session_state["df_itens"][st.session_state["df_itens"]["Item"] == it_sel].iloc[0]
        df_am = st.session_state["df_amostras"]
        am_item = df_am[df_am["Item"] == it_sel] if not df_am.empty else pd.DataFrame()

        # Botão Atualizar Cotação (preserva manuais, igual ao tutorial Compras.gov)
        col_head1, col_head2 = st.columns([3, 1])
        col_head1.markdown(f"**Unidade Esperada:** `{row_item_atual.get('Unidade_Esperada', 'UN')}` | **Quantidade Demanda:** `{row_item_atual.get('Qtd_Demanda', 1)}`")
        if col_head2.button("🔄 Atualizar Cotação deste Item", use_container_width=True):
            sessao = criar_sessao()
            rec = []
            if usar_comprasgov:
                rec.extend(buscar_compras_gov(sessao, row_item_atual, ufs_sel, meses_val))
            if usar_pncp:
                rec.extend(buscar_pncp(sessao, row_item_atual, ufs_sel, meses_val, limite_pncp))
            df_rec = sanear_amostras(pd.DataFrame(rec))
            restante = df_am[(df_am["Item"] != it_sel) | (df_am["Fonte"].str.contains("Manual", na=False))] if not df_am.empty else pd.DataFrame()
            st.session_state["df_amostras"] = pd.concat([restante, df_rec], ignore_index=True)
            st.rerun()

        # Filtro de Unidades de Fornecimento com Contagem de Ocorrências (Compras.gov + PNCP)
        if not am_item.empty:
            contagem_unid = am_item["Unidade"].value_counts().to_dict()
            opcoes_unid = list(contagem_unid.keys())
            unids_ativas = st.multiselect(
                "📦 Filtrar Unidades de Fornecimento encontradas (Compras.gov.br + PNCP):",
                options=opcoes_unid,
                default=opcoes_unid,
                format_func=lambda u: f"{u} ({contagem_unid[u]} ocorrências)"
            )
            if st.button("Aplicar Filtro de Unidades nas Amostras deste Item"):
                for idx_u in am_item.index:
                    st.session_state["df_amostras"].at[idx_u, "Compor"] = st.session_state["df_amostras"].at[idx_u, "Unidade"] in unids_ativas
                st.rerun()

        # Método de Cálculo do Item + Painel Estatístico em Tempo Real
        opcoes_met = ["Automático (Média se CV≤25%, senão Mediana)", "Menor Preço", "Média", "Mediana"]
        met_atual = st.session_state["metodos_item"].get(it_sel, criterio_global)
        novo_met = st.radio("Método de Cálculo para este Item:", opcoes_met, index=opcoes_met.index(met_atual) if met_atual in opcoes_met else 0, horizontal=True)
        st.session_state["metodos_item"][it_sel] = novo_met

        validas_it = am_item[am_item["Compor"] == True] if not am_item.empty else pd.DataFrame()
        m1, m2, m3, m4, m5 = st.columns(5)
        if not validas_it.empty:
            pv = validas_it["Valor Unitário (R$)"]
            med_v, mdn_v = pv.mean(), pv.median()
            std_v = pv.std(ddof=1) if len(pv) > 1 else 0.0
            cv_v = (std_v / med_v * 100) if med_v > 0 else 0.0
            m1.metric("Menor Preço", f"R$ {pv.min():,.2f}")
            m2.metric("Média", f"R$ {med_v:,.2f}")
            m3.metric("Mediana", f"R$ {mdn_v:,.2f}")
            m4.metric("Coef. Variação (CV)", f"{cv_v:.2f}%")
            m5.metric("Desvio Padrão / Maior", f"R$ {std_v:,.2f} / R$ {pv.max():,.2f}")

        # Inclusão de Cotação Manual (Fornecedor Direto / Mídia Especializada)
        with st.expander("➕ Incluir Cotação Manual (Pesquisa com Fornecedor — Inc. IV IN 65/2021)"):
            cm1, cm2, cm3, cm4 = st.columns([2, 1, 1, 1])
            m_forn = cm1.text_input("Razão Social e CNPJ do Fornecedor")
            m_val = cm2.number_input("Preço Unitário (R$)", min_value=0.01, value=10.0)
            m_unid = cm3.text_input("Unidade", value=str(row_item_atual.get("Unidade_Esperada", "UN")))
            m_uf = cm4.selectbox("UF Fornecedor", TODAS_UFS, index=TODAS_UFS.index("BA") if "BA" in TODAS_UFS else 0)
            if st.button("Salvar Cotação Manual"):
                nova_cot = pd.DataFrame([{
                    "Compor": True, "Item": it_sel, "Fonte": "Cotação Manual (Inc. IV)",
                    "Código/Ref": "Proposta Direta", "Descrição Encontrada": row_item_atual.get("Descricao_Interna", ""),
                    "Unidade": normalizar_unidade(m_unid), "Quantidade": float(row_item_atual.get("Qtd_Demanda", 1)),
                    "Valor Unitário (R$)": round(m_val, 4), "Data Cotação": datetime.now().strftime("%Y-%m-%d"),
                    "Alerta Prazo": "OK", "UF": m_uf, "Município": "", "Órgão / UASG": "Pesquisa Direta",
                    "CNPJ / UASG": "", "Fornecedor": m_forn, "Marca": "", "Processo / Compra": "Proposta Comercial",
                    "Motivo Saneamento": "Inserido pelo Gestor", "Link": ""
                }])
                st.session_state["df_amostras"] = pd.concat([st.session_state["df_amostras"], nova_cot], ignore_index=True)
                st.rerun()

        # Tabela Interativa "Compor" + Detalhes
        if not am_item.empty:
            ed_view = st.data_editor(
                am_item,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Compor": st.column_config.CheckboxColumn("Compor?", default=True),
                    "Valor Unitário (R$)": st.column_config.NumberColumn("Preço Unit. (R$)", format="R$ %.2f"),
                    "Link": st.column_config.LinkColumn("Link Oficial", display_text="Abrir Fonte")
                },
                disabled=[c for c in am_item.columns if c != "Compor"]
            )
            st.session_state["df_amostras"].loc[ed_view.index, "Compor"] = ed_view["Compor"]

# --- ABA 4: RESUMO E RELATÓRIOS ---
with aba_resumo:
    if st.session_state["df_itens"].empty:
        st.info("Nenhum item cadastrado para consolidar.")
    else:
        df_mapa_final = consolidar_mapa(st.session_state["df_itens"], st.session_state["df_amostras"], criterio_global)

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total de Itens", len(df_mapa_final))
        k2.metric("🟢 Itens Conformes", len(df_mapa_final[df_mapa_final["Status"] == "🟢 Conforme"]))
        k3.metric("🟡 Atenção / 🔴 Pendentes", len(df_mapa_final[df_mapa_final["Status"] != "🟢 Conforme"]))
        k4.metric("Valor Global da Pesquisa", f"R$ {df_mapa_final['Valor Total (R$)'].sum():,.2f}")

        # Barra de Botões igual ao Pesquisa de Preços Lite
        b1, b2, b3, b4, b5 = st.columns(5)

        excel_out = gerar_excel_completo(st.session_state["info_pesquisa"], df_mapa_final, st.session_state["df_amostras"])
        b1.download_button("📥 Mapa Excel (.xlsx)", data=excel_out, file_name="mapa_comparativo_unificado.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)

        csv_out = df_mapa_final.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
        b2.download_button("📄 Exportar CSV", data=csv_out, file_name="resumo_pesquisa.csv", mime="text/csv", use_container_width=True)

        pdf_res = gerar_pdf_relatorio(st.session_state["info_pesquisa"], df_mapa_final, st.session_state["df_amostras"], detalhado=False)
        if pdf_res:
            b3.download_button("📑 PDF Resumido", data=pdf_res, file_name="relatorio_resumido.pdf", mime="application/pdf", use_container_width=True)

        pdf_det = gerar_pdf_relatorio(st.session_state["info_pesquisa"], df_mapa_final, st.session_state["df_amostras"], detalhado=True)
        if pdf_det:
            b4.download_button("🖨️ PDF Detalhado", data=pdf_det, file_name="relatorio_detalhado.pdf", mime="application/pdf", use_container_width=True)

        projeto_json = json.dumps({
            "info_pesquisa": st.session_state["info_pesquisa"],
            "itens": st.session_state["df_itens"].to_dict(orient="records"),
            "amostras": st.session_state["df_amostras"].to_dict(orient="records"),
            "metodos_item": st.session_state["metodos_item"]
        }, ensure_ascii=False, indent=2).encode("utf-8")
        b5.download_button("💾 Salvar Projeto (.json)", data=projeto_json, file_name="pesquisa_salva.json", mime="application/json", use_container_width=True)

        st.dataframe(df_mapa_final, use_container_width=True, hide_index=True)
