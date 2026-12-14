import io
import os
import json
import re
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

# ==========================================================
# CONFIGURAÇÃO DA PÁGINA E CONSTANTES CRF-BA
# ==========================================================
LOGO_CRFBA_URL = "https://www.crf-ba.org.br/wp-content/uploads/2022/05/CRF-BA-Logotipo_Prancheta1-3.png"

st.set_page_config(
    page_title="Sistema de Pesquisa de Preços — CRF-BA",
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
# ESTADO INICIAL E FUNÇÕES DE RESET / LIMPEZA DE FILTROS
# ==========================================================
def info_padrao():
    return {
        "titulo": "Aquisição de Material / Equipamento",
        "processo": "",
        "uasg_orgao": "Conselho Regional de Farmácia do Estado da Bahia (CRF-BA) - UASG 389445",
        "responsavel": "Setor de Compras e Licitações - CRF-BA",
        "observacoes": "Pesquisa de preços realizada nos termos do Art. 23 da Lei nº 14.133/2021 e IN SEGES/ME nº 65/2021."
    }

def inicializar_estado():
    if "info_pesquisa" not in st.session_state:
        st.session_state["info_pesquisa"] = info_padrao()
    if "df_itens" not in st.session_state:
        st.session_state["df_itens"] = pd.DataFrame()
    if "df_amostras" not in st.session_state:
        st.session_state["df_amostras"] = pd.DataFrame()
    if "metodos_item" not in st.session_state:
        st.session_state["metodos_item"] = {}
    if "f_comprasgov" not in st.session_state:
        st.session_state["f_comprasgov"] = True
    if "f_pncp" not in st.session_state:
        st.session_state["f_pncp"] = True
    if "f_meses" not in st.session_state:
        st.session_state["f_meses"] = 12
    if "f_regiao" not in st.session_state:
        st.session_state["f_regiao"] = "Brasil (Todas as UFs)"
    if "f_ufs" not in st.session_state:
        st.session_state["f_ufs"] = []
    if "f_criterio" not in st.session_state:
        st.session_state["f_criterio"] = "Mediana"
    if "f_limite_pncp" not in st.session_state:
        st.session_state["f_limite_pncp"] = 15
    if "f_saneamento_auto" not in st.session_state:
        st.session_state["f_saneamento_auto"] = False

def callback_mudar_regiao():
    reg = st.session_state["f_regiao"]
    st.session_state["f_ufs"] = list(REGIOES.get(reg, []))

def callback_limpar_filtros():
    st.session_state["f_comprasgov"] = True
    st.session_state["f_pncp"] = True
    st.session_state["f_meses"] = 12
    st.session_state["f_regiao"] = "Brasil (Todas as UFs)"
    st.session_state["f_ufs"] = []
    st.session_state["f_criterio"] = "Mediana"
    st.session_state["f_limite_pncp"] = 15
    st.session_state["f_saneamento_auto"] = False

def callback_resetar_busca():
    callback_limpar_filtros()
    st.session_state["info_pesquisa"] = info_padrao()
    st.session_state["df_itens"] = pd.DataFrame()
    st.session_state["df_amostras"] = pd.DataFrame()
    st.session_state["metodos_item"] = {}

inicializar_estado()

# ==========================================================
# SESSÃO HTTP, FORMATAÇÃO BR E LOGO CRF-BA
# ==========================================================
def criar_sessao():
    sessao = requests.Session()
    sessao.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "pt-BR,pt;q=0.9"
    })
    retry = Retry(total=3, backoff_factor=1.0, status_forcelist=[429, 500, 502, 503, 504])
    sessao.mount("https://", HTTPAdapter(max_retries=retry))
    return sessao

@st.cache_data(ttl=86400, show_spinner=False)
def obter_logo_crfba_rgb(url_logo):
    try:
        s = criar_sessao()
        r = s.get(url_logo, timeout=15)
        if r.status_code == 200 and r.content:
            img = Image.open(io.BytesIO(r.content)).convert("RGBA")
            fundo = Image.new("RGB", img.size, (255, 255, 255))
            fundo.paste(img, mask=img.split()[3])
            buf = io.BytesIO()
            fundo.save(buf, format="PNG")
            return buf.getvalue()
    except Exception:
        pass
    return None

def moeda_br(valor, casas=2):
    try:
        v = float(valor or 0.0)
    except Exception:
        v = 0.0
    txt = f"{v:,.{casas}f}"
    return "R$ " + txt.replace(",", "X").replace(".", ",").replace("X", ".")

def num_br(valor, casas=2):
    try:
        v = float(valor or 0.0)
    except Exception:
        v = 0.0
    if float(v).is_integer() and casas == 0:
        return str(int(v))
    txt = f"{v:,.{casas}f}"
    return txt.replace(",", "X").replace(".", ",").replace("X", ".")

def data_br(data_str):
    dt = parse_data_flex(data_str)
    return dt.strftime("%d/%m/%Y") if dt else str(data_str or "")[:10]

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

def normalizar_unidade(u):
    if not u:
        return "Unidade"
    u_clean = str(u).strip().upper()
    mapa = {
        "UN": "Unidade", "UNIDADE": "Unidade", "UND": "Unidade", "UNID": "Unidade",
        "CX": "Caixa", "CAIXA": "Caixa", "PCT": "Pacote", "PACOTE": "Pacote",
        "RESMA": "Resma", "RSM": "Resma", "FR": "Frasco", "FRASCO": "Frasco",
        "GL": "Galão", "GALAO": "Galão", "L": "Litro", "LITRO": "Litro", "RL": "Rolo"
    }
    return mapa.get(u_clean, str(u).strip())

def formatar_cnpj_cpf(doc):
    d = re.sub(r"\D", "", str(doc or ""))
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(doc or "")

def construir_link_compra(reg_dict=None, cnpj="", ano="", seq="", id_compra=""):
    if reg_dict:
        for campo_link in ("linkPncp", "urlPncp", "uriPncp", "referencia"):
            val = str(reg_dict.get(campo_link) or "").strip()
            if val.startswith("http"):
                return val

        id_c_pncp = str(reg_dict.get("numeroControlePNCP") or reg_dict.get("idCompraPncp") or "").strip()
        m_ctrl = re.match(r"(\d{14})-\d+-(\d+)/(\d{4})", id_c_pncp)
        if m_ctrl:
            return f"https://pncp.gov.br/app/editais/{m_ctrl.group(1)}/{m_ctrl.group(3)}/{int(m_ctrl.group(2))}"

        cnpj_r = re.sub(r"\D", "", str(reg_dict.get("orgaoEntidadeCnpj") or reg_dict.get("cnpjOrgao") or cnpj))
        ano_r = str(reg_dict.get("anoCompraPncp") or reg_dict.get("anoCompra") or ano).strip()
        seq_r = str(reg_dict.get("sequencialCompraPncp") or seq).strip()
        if len(cnpj_r) == 14 and ano_r.isdigit() and seq_r.isdigit():
            return f"https://pncp.gov.br/app/editais/{cnpj_r}/{ano_r}/{int(seq_r)}"

        id_compra = str(reg_dict.get("idCompra") or id_compra or "").strip()

    if cnpj and ano and seq:
        cnpj_limpo = re.sub(r"\D", "", str(cnpj))
        if len(cnpj_limpo) == 14:
            return f"https://pncp.gov.br/app/editais/{cnpj_limpo}/{ano}/{int(seq)}"

    if id_compra and len(re.sub(r"\D", "", str(id_compra))) >= 15:
        id_limpo = re.sub(r"\D", "", str(id_compra))
        return f"https://cnetmobile.estaleiro.serpro.gov.br/comprasnet-web/public/landing?destino=acompanhamento-compra&compra={id_limpo}"

    return "https://pncp.gov.br/app/editais"

def gerar_modelo_planilha():
    df_mod = pd.DataFrame([
        {
            "Item": 1,
            "Tipo": "M",
            "Codigo_CATMAT_CATSER": "602309",
            "Descricao_Interna": "Aparelho Purificador de Água Dupla Filtragem 110V Parede/Bancada",
            "Termo_Busca_PNCP": "purificador agua",
            "Palavras_Excluir_PNCP": "garrafao, coluna, refil, filtro, manutencao",
            "Unidade_Esperada": "Unidade",
            "Qtd_Demanda": 1
        },
        {
            "Item": 2,
            "Tipo": "M",
            "Codigo_CATMAT_CATSER": "461889",
            "Descricao_Interna": "Papel Sulfite A4 75g/m² branco, resma com 500 folhas",
            "Termo_Busca_PNCP": "papel a4 75g",
            "Palavras_Excluir_PNCP": "adesivo, fotografico, etiqueta, colorido",
            "Unidade_Esperada": "Resma",
            "Qtd_Demanda": 200
        }
    ])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_mod.to_excel(writer, sheet_name="Itens_Pesquisa", index=False)
    return buf.getvalue()

# ==========================================================
# CATÁLOGO OFICIAL CATMAT / CATSER
# ==========================================================
def consultar_catalogo_comprasgov(termo_ou_cod, tipo="M"):
    sessao = criar_sessao()
    termo_ou_cod = str(termo_ou_cod).strip()
    eh_codigo = termo_ou_cod.isdigit()

    if tipo == "M":
        url = "https://dadosabertos.compras.gov.br/modulo-material/4_consultarItemMaterial"
        params = {"pagina": 1, "tamanhoPagina": 30, "statusItem": 1}
        params["codigoItem" if eh_codigo else "descricaoItem"] = termo_ou_cod
    else:
        url = "https://dadosabertos.compras.gov.br/modulo-servico/6_consultarItemServico"
        params = {"pagina": 1, "tamanhoPagina": 30, "statusItem": 1}
        params["codigoServico" if eh_codigo else "descricaoServico"] = termo_ou_cod

    try:
        r = sessao.get(url, params=params, timeout=25)
        if r.status_code != 200 or not r.content:
            return pd.DataFrame()
        lista = r.json().get("resultado", [])
    except Exception:
        return pd.DataFrame()

    saida = []
    for reg in lista:
        cod = reg.get("codigoItem") or reg.get("codigoServico") or ""
        desc = reg.get("descricaoItem") or reg.get("descricaoServico") or ""
        grupo = reg.get("nomeClasse") or reg.get("nomeGrupo") or ""
        saida.append({"Código": str(cod), "Tipo": tipo, "Descrição Padronizada": desc, "Classe/Grupo": grupo})
    return pd.DataFrame(saida)

# ==========================================================
# MOTOR 1: COMPRAS.GOV.BR (PAGINAÇÃO COMPLETA + METADADOS RICOS)
# ==========================================================
def buscar_compras_gov(sessao, linha_item, ufs_filtro, meses_validade):
    cod_raw = str(linha_item.get("Codigo_CATMAT_CATSER", "") or "").strip()
    cod = re.sub(r"\D", "", cod_raw)
    if not cod:
        return [], ""

    tipo = str(linha_item.get("Tipo", "M") or "M").strip().upper()
    num_item = int(linha_item["Item"])
    data_corte = datetime.now() - timedelta(days=meses_validade * 30)

    if tipo.startswith("S"):
        url = "https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/3_consultarServico"
    else:
        url = "https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/1_consultarMaterial"

    registros = []
    # Paginação real de até 3 páginas de 500 itens (1.500 registros) para capturar todas as amostras do ano
    for pagina in range(1, 4):
        lote_pag = []
        formatos_params = [
            {"pagina": pagina, "tamanhoPagina": 500, "codigoItemCatalogo": cod},
            {"pagina": pagina, "tamanhoPagina": 500, "tipo": "codigoItemCatalogo", "codigo": cod}
        ]
        total_pags = 1
        for p_try in formatos_params:
            try:
                r = sessao.get(url, params=p_try, timeout=40)
                if r.status_code == 200 and r.content:
                    js = r.json()
                    res_p = js.get("resultado", [])
                    total_pags = int(js.get("totalPaginas") or 1)
                    if res_p:
                        lote_pag = res_p
                        break
            except Exception:
                continue
        if not lote_pag:
            break
        registros.extend(lote_pag)
        if pagina >= total_pags or len(lote_pag) < 500:
            break

    amostras = []
    descricao_oficial_encontrada = ""

    for reg in registros:
        preco = reg.get("precoUnitario") or reg.get("valorUnitario") or 0
        try:
            preco = float(preco)
        except Exception:
            preco = 0.0
        if preco <= 0:
            continue

        uf = str(reg.get("estado") or reg.get("uf") or reg.get("siglaUf") or reg.get("ufUasg") or "").strip().upper()
        if ufs_filtro and uf and uf not in ufs_filtro:
            continue

        dt_raw = reg.get("dataResultado") or reg.get("dataCompra") or reg.get("dataHoraAtualizacao") or ""
        dt_obj = parse_data_flex(dt_raw)
        if dt_obj and dt_obj.date() < data_corte.date():
            continue
        dt_iso = dt_obj.strftime("%Y-%m-%d") if dt_obj else str(dt_raw)[:10]

        desc_cat = str(reg.get("descricaoItem") or "").strip()
        if desc_cat and not descricao_oficial_encontrada:
            descricao_oficial_encontrada = f"{cod} - {desc_cat}"

        sigla_u = str(reg.get("nomeUnidadeFornecimento") or reg.get("siglaUnidadeFornecimento") or reg.get("siglaUnidadeMedida") or "Unidade").strip()
        cap = reg.get("capacidadeUnidadeFornecimento")
        if cap and str(cap) not in ("0", "1", "1.0", "None", ""):
            unid_completa = f"{normalizar_unidade(sigla_u)} ({cap})"
        else:
            unid_completa = normalizar_unidade(sigla_u)

        qtd = float(reg.get("quantidade") or 0)
        uasg = str(reg.get("codigoUasg") or "").strip()
        nome_uasg = str(reg.get("nomeUasg") or "").strip()
        nome_orgao = str(reg.get("nomeOrgao") or nome_uasg or f"UASG {uasg}").strip()
        esfera = str(reg.get("esfera") or reg.get("nomeEsfera") or "").strip()
        modalidade = str(reg.get("nomeModalidadeCompra") or reg.get("modalidade") or "").strip()
        forma = str(reg.get("forma") or reg.get("formaCompra") or "").strip()
        criterio_julg = str(reg.get("criterioJulgamento") or "Menor Preço").strip()
        objeto_compra = str(reg.get("objetoCompra") or reg.get("descricaoObjeto") or desc_cat).strip()
        id_compra = str(reg.get("idCompra") or reg.get("numeroCompra") or "").strip()
        num_item_compra = str(reg.get("numeroItemCompra") or reg.get("numeroItem") or "").strip()

        fornecedor = str(reg.get("nomeFornecedor") or "").strip()
        ni_forn = formatar_cnpj_cpf(reg.get("niFornecedor") or "")
        marca = str(reg.get("marca") or "").strip()
        municipio = str(reg.get("municipio") or reg.get("nomeMunicipio") or "").strip()

        link_direto = construir_link_compra(reg_dict=reg, id_compra=id_compra)
        desatualizada = bool(dt_obj and dt_obj < (datetime.now() - timedelta(days=180)))

        amostras.append({
            "Compor": True,
            "Item": num_item,
            "Inciso": "I",
            "Fonte": "I - Compras.gov.br",
            "Código/Ref": cod,
            "Descrição Encontrada": desc_cat or linha_item.get("Descricao_Interna", f"CATMAT {cod}"),
            "Unidade": unid_completa,
            "Quantidade": qtd,
            "Valor Unitário (R$)": round(preco, 4),
            "Data Cotação": dt_iso,
            "Alerta Prazo": "⚠️ > 6 meses" if desatualizada else "OK",
            "UF": uf,
            "Município": municipio,
            "Esfera": esfera,
            "UASG": uasg,
            "Nome UASG": nome_uasg or nome_orgao,
            "Órgão / UASG": nome_orgao,
            "Modalidade": modalidade,
            "Forma": forma,
            "Critério Julgamento": criterio_julg,
            "Número Item Compra": num_item_compra,
            "Processo / Compra": id_compra,
            "Objeto da Compra": objeto_compra,
            "Fornecedor": fornecedor,
            "CNPJ Fornecedor": ni_forn,
            "Marca": marca,
            "Motivo Saneamento": "Aceito",
            "Link PNCP / Compra": link_direto
        })

    return amostras, descricao_oficial_encontrada

# ==========================================================
# MOTOR 2: PNCP (EDITAIS, DISPENSAS E ATAS COM LINK DIRETO)
# ==========================================================
def extrair_compra_pncp(lic):
    cnpj = lic.get("orgao_cnpj")
    ano = lic.get("ano")
    seq = lic.get("numero_sequencial")
    if cnpj and ano and seq:
        return str(cnpj), str(ano), str(seq)
    url_it = str(lic.get("item_url", ""))
    for padrao in (r"/compras/(\d+)/(\d+)/(\d+)", r"/editais/(\d+)/(\d+)/(\d+)"):
        m = re.search(padrao, url_it)
        if m:
            return m.group(1), m.group(2), m.group(3)
    return None, None, None

def buscar_pncp(sessao, linha_item, ufs_filtro, meses_validade, limite_lic=15):
    termo = str(linha_item.get("Termo_Busca_PNCP", "") or "").strip()
    if not termo:
        return []

    num_item = int(linha_item["Item"])
    excluir_raw = str(linha_item.get("Palavras_Excluir_PNCP", "") or "")
    palavras_excluir = [p.strip().lower() for p in excluir_raw.split(",") if p.strip()]
    palavras_chave = [p.lower() for p in termo.split() if len(p) > 1]
    data_corte = datetime.now() - timedelta(days=meses_validade * 30)

    licitacoes_vistas = {}
    for tipo_doc in ("edital", "ata"):
        params = {
            "q": termo,
            "tipos_documento": tipo_doc,
            "ordenacao": "-data",
            "pagina": 1,
            "tam_pagina": limite_lic
        }
        if ufs_filtro:
            params["ufs"] = "|".join(ufs_filtro)
        try:
            r = sessao.get("https://pncp.gov.br/api/search/", params=params, timeout=30)
            if r.status_code == 200 and r.content:
                for it_b in r.json().get("items", []):
                    c, a, s = extrair_compra_pncp(it_b)
                    if c and a and s:
                        licitacoes_vistas[f"{c}-{a}-{s}"] = (c, a, s, it_b)
        except Exception:
            continue

    amostras = []
    for _, (cnpj, ano, seq, lic) in list(licitacoes_vistas.items())[:limite_lic]:
        dt_pub_str = str(lic.get("data_publicacao_pncp", ""))[:10]
        dt_pub = parse_data_flex(dt_pub_str)
        if dt_pub and dt_pub.date() < data_corte.date():
            continue

        link_pncp = f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{int(seq)}"
        orgao = str(lic.get("orgao_nome") or "").strip()
        uf_org = str(lic.get("uf") or "").strip().upper()
        mun = str(lic.get("municipio_nome") or "").strip()
        esfera = str(lic.get("esfera_nome") or "").strip()
        modalidade = str(lic.get("modalidade_licitacao_nome") or "Contratação PNCP").strip()
        objeto_lic = str(lic.get("description") or lic.get("title") or "").strip()
        uasg_cod = str(lic.get("unidade_codigo") or "").strip()
        uasg_nome = str(lic.get("unidade_nome") or orgao).strip()

        url_itens = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{int(seq)}/itens"
        try:
            ri = sessao.get(url_itens, params={"pagina": 1, "tamanhoPagina": 100}, timeout=20)
            if ri.status_code != 200 or not ri.content:
                continue
            itens = ri.json()
        except Exception:
            continue

        for it in itens:
            desc = str(it.get("descricao", "")).strip()
            desc_l = desc.lower()
            if not all(p in desc_l for p in palavras_chave):
                continue
            if any(ex in desc_l for ex in palavras_excluir):
                continue

            num_it_lic = it.get("numeroItem")
            unid = normalizar_unidade(it.get("unidadeMedida", "Unidade"))
            qtd = float(it.get("quantidade") or 0)
            criterio_j = str(it.get("criterioJulgamentoNome") or "Menor Preço").strip()
            val = None
            forn = ""
            ni_forn = ""
            marca = ""
            dt_preco_str = dt_pub_str

            if it.get("temResultado"):
                url_res = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{int(seq)}/itens/{num_it_lic}/resultados"
                try:
                    rr = sessao.get(url_res, timeout=15)
                    if rr.status_code == 200 and rr.content and rr.json():
                        rv = rr.json()[0]
                        vh = rv.get("valorUnitarioHomologado")
                        if vh and float(vh) > 0:
                            val = float(vh)
                            forn = str(rv.get("nomeRazaoSocialFornecedor") or "").strip()
                            ni_forn = formatar_cnpj_cpf(rv.get("niFornecedor") or "")
                            marca = str(rv.get("marca") or "").strip()
                            if rv.get("dataResultado"):
                                dt_preco_str = str(rv.get("dataResultado"))[:10]
                except Exception:
                    pass

            if not val or val <= 0:
                continue

            dt_p = parse_data_flex(dt_preco_str)
            if dt_p and dt_p.date() < data_corte.date():
                continue
            desatualizada = bool(dt_p and dt_p < (datetime.now() - timedelta(days=180)))

            amostras.append({
                "Compor": True,
                "Item": num_item,
                "Inciso": "II",
                "Fonte": "II - PNCP",
                "Código/Ref": f"PNCP Item {num_it_lic}",
                "Descrição Encontrada": desc,
                "Unidade": unid,
                "Quantidade": qtd,
                "Valor Unitário (R$)": round(float(val), 4),
                "Data Cotação": dt_preco_str,
                "Alerta Prazo": "⚠️ > 6 meses" if desatualizada else "OK",
                "UF": uf_org,
                "Município": mun,
                "Esfera": esfera,
                "UASG": uasg_cod,
                "Nome UASG": uasg_nome,
                "Órgão / UASG": orgao,
                "Modalidade": modalidade,
                "Forma": "PNCP",
                "Critério Julgamento": criterio_j,
                "Número Item Compra": str(num_it_lic),
                "Processo / Compra": f"{cnpj}/{ano}/{int(seq)}",
                "Objeto da Compra": objeto_lic,
                "Fornecedor": forn,
                "CNPJ Fornecedor": ni_forn,
                "Marca": marca,
                "Motivo Saneamento": "Aceito",
                "Link PNCP / Compra": link_pncp
            })
        time.sleep(0.2)

    return amostras

# ==========================================================
# IMPORTADOR DIRETO DO CSV OFICIAL DO COMPRAS.GOV.BR (cotacao.csv)
# ==========================================================
def importar_csv_oficial_comprasgov(conteudo_bytes):
    texto = conteudo_bytes.decode("utf-8-sig", errors="replace")
    linhas = texto.splitlines()
    idx_cabecalho = 0
    for i, ln in enumerate(linhas[:10]):
        if "Número do Item da Pesquisa" in ln or "Fonte da Pesquisa" in ln:
            idx_cabecalho = i
            break

    df_raw = pd.read_csv(io.StringIO("\n".join(linhas[idx_cabecalho:])), sep=";")
    itens_dict = {}
    amostras_imp = []

    for _, r in df_raw.iterrows():
        if pd.isna(r.get("Número do Item da Pesquisa")):
            continue
        num_it = int(r["Número do Item da Pesquisa"])
        cod_it = str(r.get("Código do Item") or "").strip()
        desc_it = str(r.get("Descrição do Item") or "").strip()
        unid_it = str(r.get("Unidade de Fornecimento") or "Unidade").strip()

        if num_it not in itens_dict:
            itens_dict[num_it] = {
                "Item": num_it,
                "Tipo": "M",
                "Codigo_CATMAT_CATSER": cod_it,
                "Descricao_Interna": f"{cod_it} - {desc_it}" if cod_it else desc_it,
                "Termo_Busca_PNCP": "",
                "Palavras_Excluir_PNCP": "",
                "Unidade_Esperada": unid_it,
                "Qtd_Demanda": 1.0
            }

        preco_str = str(r.get("Preço Unitário") or "0").replace(".", "").replace(",", ".")
        try:
            preco_v = float(preco_str)
        except Exception:
            preco_v = 0.0

        qtd_str = str(r.get("Quantidade Ofertada") or "1").replace(".", "").replace(",", ".")
        try:
            qtd_v = float(qtd_str)
        except Exception:
            qtd_v = 1.0

        dt_c = parse_data_flex(r.get("Data da Compra"))
        dt_iso = dt_c.strftime("%Y-%m-%d") if dt_c else str(r.get("Data da Compra") or "")
        compoe = str(r.get("Compõe") or "Sim").strip().lower() == "sim"
        ref_link = str(r.get("Referência") or "").strip()

        amostras_imp.append({
            "Compor": compoe,
            "Item": num_it,
            "Inciso": "I",
            "Fonte": str(r.get("Fonte da Pesquisa") or "I - Compras.gov.br"),
            "Código/Ref": cod_it,
            "Descrição Encontrada": desc_it,
            "Unidade": unid_it,
            "Quantidade": qtd_v,
            "Valor Unitário (R$)": preco_v,
            "Data Cotação": dt_iso,
            "Alerta Prazo": "OK",
            "UF": "",
            "Município": "",
            "Esfera": "",
            "UASG": str(r.get("UASG") or ""),
            "Nome UASG": str(r.get("Nome UASG") or ""),
            "Órgão / UASG": str(r.get("Órgão") or ""),
            "Modalidade": str(r.get("Modalidade") or ""),
            "Forma": "",
            "Critério Julgamento": str(r.get("Critério Julgamento Item") or "Menor Preço"),
            "Número Item Compra": str(r.get("Número do Item da Compra") or ""),
            "Processo / Compra": str(r.get("Número da Compra") or ""),
            "Objeto da Compra": desc_it,
            "Fornecedor": str(r.get("Nome do Fornecedor / Identificação da Fonte") or ""),
            "CNPJ Fornecedor": str(r.get("Identificação do Fornecedor") or ""),
            "Marca": "",
            "Motivo Saneamento": "Aceito" if compoe else "Descartado na origem",
            "Link PNCP / Compra": ref_link if ref_link.startswith("http") else "https://pncp.gov.br/app/editais"
        })

    return pd.DataFrame(list(itens_dict.values())), pd.DataFrame(amostras_imp)

# ==========================================================
# SANEAMENTO OPCIONAL E CONSOLIDAÇÃO DO MAPA
# ==========================================================
def sanear_amostras(df, ativar_saneamento=True):
    if df.empty or not ativar_saneamento:
        return df
    df = df.copy()
    for _, grupo in df.groupby("Item"):
        mask_auto = ~grupo["Fonte"].str.contains("Manual", na=False)
        precos = grupo["Valor Unitário (R$)"]
        if len(precos) < 4:
            continue
        mediana = precos.median()
        q1, q3 = precos.quantile(0.25), precos.quantile(0.75)
        iqr = q3 - q1
        for idx, row in grupo[mask_auto].iterrows():
            v = row["Valor Unitário (R$)"]
            if v < 0.4 * mediana:
                df.at[idx, "Compor"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Inexequível (<40% mediana)"
            elif iqr > 0 and v > (q3 + 1.5 * iqr):
                df.at[idx, "Compor"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Sobrepreço (Outlier IQR)"
            else:
                df.at[idx, "Compor"] = True
                df.at[idx, "Motivo Saneamento"] = "Aceito"
    return df

def consolidar_mapa(df_itens, df_amostras, criterio_padrao):
    linhas = []
    for _, it in df_itens.iterrows():
        item_id = int(it["Item"])
        cod_cat = str(it.get("Codigo_CATMAT_CATSER") or "").strip()
        desc_int = str(it.get("Descricao_Interna") or "").strip()
        termo_p = str(it.get("Termo_Busca_PNCP") or "").strip()

        if not desc_int and not df_amostras.empty:
            sub_desc = df_amostras[df_amostras["Item"] == item_id]
            if not sub_desc.empty:
                desc_int = str(sub_desc.iloc[0]["Descrição Encontrada"])
        desc_final = desc_int or termo_p or f"Item {item_id}"

        unid = str(it.get("Unidade_Esperada") or "Unidade").strip() or "Unidade"
        qtd = float(it.get("Qtd_Demanda") or 1.0)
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
                "Item": item_id, "CATMAT/SER": cod_cat or "-", "Descrição": desc_final, "Unid.": unid,
                "Qtd": qtd, "Total Amostras": len(todas_it), "Amostras Válidas": 0,
                "Menor Preço (R$)": 0.0, "Média (R$)": 0.0, "Mediana (R$)": 0.0,
                "Maior Preço (R$)": 0.0, "Desvio Padrão": 0.0, "CV (%)": 0.0,
                "Método Adotado": "-", "Valor Unit. Ref. (R$)": 0.0, "Valor Total (R$)": 0.0,
                "Status": "🔴 Sem amostras"
            })
            continue

        p = validas["Valor Unitário (R$)"]
        menor, maior, media, mediana = p.min(), p.max(), p.mean(), p.median()
        # Desvio padrão populacional (ddof=0) igual à fórmula oficial do relatório Compras.gov.br
        desvio = float(p.std(ddof=0)) if n_val > 1 else 0.0
        cv = (desvio / media * 100.0) if media > 0 else 0.0

        if metodo_escolhido.startswith("Automático"):
            val_ref, met_txt = (media, "Média (CV≤25%)") if cv <= 25.0 else (mediana, "Mediana (CV>25%)")
        elif metodo_escolhido == "Mediana":
            val_ref, met_txt = mediana, "Mediana"
        elif metodo_escolhido == "Média":
            val_ref, met_txt = media, "Média"
        else:
            val_ref, met_txt = menor, "Menor Preço"

        if n_val < 3:
            status = "🟡 Atenção (<3 amostras)"
        elif cv > 25.0 and "Média" in met_txt:
            status = "🟡 Atenção (CV > 25%)"
        else:
            status = "🟢 Conforme"

        linhas.append({
            "Item": item_id, "CATMAT/SER": cod_cat or "-", "Descrição": desc_final, "Unid.": unid,
            "Qtd": qtd, "Total Amostras": len(todas_it), "Amostras Válidas": n_val,
            "Menor Preço (R$)": round(menor, 2), "Média (R$)": round(media, 2),
            "Mediana (R$)": round(mediana, 2), "Maior Preço (R$)": round(maior, 2),
            "Desvio Padrão": round(desvio, 2), "CV (%)": round(cv, 2),
            "Método Adotado": met_txt, "Valor Unit. Ref. (R$)": round(val_ref, 2),
            "Valor Total (R$)": round(val_ref * qtd, 2), "Status": status
        })
    return pd.DataFrame(linhas)

# ==========================================================
# MOTOR PDF PADRÃO OFICIAL COMPRAS.GOV.BR + LOGO CRF-BA
# ==========================================================
def txt_pdf(texto):
    t = str(texto or "").strip()
    trocas = {
        "🟢": "[OK]", "🟡": "[ATENCAO]", "🔴": "[PENDENTE]", "⚠️": "[!]",
        "≤": "<=", "≥": ">=", "–": "-", "—": "-", "“": '"', "”": '"', "’": "'", "•": "-"
    }
    for k, v in trocas.items():
        t = t.replace(k, v)
    return t.encode("latin-1", "replace").decode("latin-1")

class RelatorioCRFBA(FPDF):
    def __init__(self, logo_path=None, tipo_relatorio="Relatório Resumido"):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.logo_path = logo_path
        self.tipo_relatorio = tipo_relatorio
        self.set_margins(10, 10, 10)
        self.set_auto_page_break(auto=True, margin=15)

    def header(self):
        y0 = 9
        x_texto = 10
        if self.logo_path and os.path.exists(self.logo_path):
            try:
                self.image(self.logo_path, x=10, y=y0, w=36)
                x_texto = 49
            except Exception:
                x_texto = 10

        self.set_xy(x_texto, y0)
        self.set_font("Helvetica", "B", 10.5)
        self.set_text_color(18, 53, 91)
        self.cell(0, 5, txt_pdf("CONSELHO REGIONAL DE FARMÁCIA DO ESTADO DA BAHIA - CRF-BA"), ln=True)

        self.set_x(x_texto)
        self.set_font("Helvetica", "B", 12)
        self.set_text_color(30, 30, 30)
        self.cell(0, 5.5, txt_pdf(f"Relatório de Pesquisa de Preços - {self.tipo_relatorio}"), ln=True)

        self.set_x(x_texto)
        self.set_font("Helvetica", "", 8)
        self.set_text_color(90, 90, 90)
        self.cell(0, 4.5, txt_pdf(f"Relatório emitido em {datetime.now().strftime('%d/%m/%Y às %H:%M')} | Lei nº 14.133/2021 e IN SEGES/ME nº 65/2021"), ln=True)

        y_linha = max(self.get_y() + 2, 26)
        self.set_draw_color(18, 53, 91)
        self.set_line_width(0.4)
        self.line(10, y_linha, 200, y_linha)
        self.set_y(y_linha + 3)

    def footer(self):
        self.set_y(-11)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(110, 110, 110)
        self.cell(0, 6, txt_pdf(f"CRF-BA | Sistema Unificado de Pesquisa de Preços (Compras.gov.br + PNCP) - Página {self.page_no()}/{{nb}}"), align="C")

def desenhar_cabecalho_tabela_amostras(pdf):
    pdf.set_fill_color(18, 53, 91)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 7.5)
    larguras = [8, 12, 74, 16, 22, 24, 19, 15]
    titulos = ["Nº", "Inciso", "Órgão / UASG / Fornecedor", "Qtd", "Unidade", "Preço Unit.", "Data", "Compõe"]
    alinhamentos = ["C", "C", "L", "R", "C", "R", "C", "C"]
    for w, t, al in zip(larguras, titulos, alinhamentos):
        pdf.cell(w, 6, txt_pdf(t), border=1, align=al, fill=True)
    pdf.ln()
    pdf.set_text_color(20, 20, 20)
    return larguras

def gerar_pdf_crfba(info, df_mapa, df_amostras, meses_filtro, ufs_filtro, logo_bytes, detalhado=False):
    tmp_logo = None
    if logo_bytes:
        f_tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        f_tmp.write(logo_bytes)
        f_tmp.close()
        tmp_logo = f_tmp.name

    try:
        subtit = "Relatório Detalhado" if detalhado else "Relatório Resumido"
        pdf = RelatorioCRFBA(logo_path=tmp_logo, tipo_relatorio=subtit)
        pdf.alias_nb_pages()
        pdf.add_page()

        # Bloco: Informações Básicas
        pdf.set_fill_color(242, 245, 249)
        pdf.set_draw_color(200, 210, 220)
        pdf.set_font("Helvetica", "B", 10)
        pdf.set_text_color(18, 53, 91)
        pdf.cell(190, 6.5, txt_pdf("  Informações Básicas"), border="TLR", ln=True, fill=True)

        pdf.set_font("Helvetica", "", 8.5)
        pdf.set_text_color(30, 30, 30)
        pdf.multi_cell(190, 5, txt_pdf(
            f"Título: {info['titulo']}   |   Processo/ETP: {info['processo'] or 'Não informado'}\n"
            f"Órgão/UASG: {info['uasg_orgao']}\n"
            f"Responsável: {info['responsavel']}\n"
            f"Observações: {info['observacoes']}"
        ), border="BLR", fill=True)
        pdf.ln(2)

        valor_global = df_mapa["Valor Total (R$)"].sum()
        pdf.set_fill_color(228, 238, 248)
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.cell(95, 7, txt_pdf(f"  Total de itens cotados: {len(df_mapa)}"), border="TLB", fill=True)
        pdf.cell(95, 7, txt_pdf(f"Valor Total da Pesquisa: {moeda_br(valor_global)}  "), border="TRB", align="R", ln=True, fill=True)
        pdf.ln(3)

        filtro_txt = f"Período: últimos {meses_filtro} meses | UFs: {', '.join(ufs_filtro) if ufs_filtro else 'Brasil (Todas)'}"

        # Loop de Itens Cotados
        for _, row in df_mapa.iterrows():
            if pdf.get_y() > 235:
                pdf.add_page()

            item_id = int(row["Item"])
            pdf.set_fill_color(18, 53, 91)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font("Helvetica", "B", 9.5)
            cab_item = f"  Item {item_id}  |  Código Catálogo: {row['CATMAT/SER']}  |  Unid.: {row['Unid.']}  |  Qtd Demanda: {num_br(row['Qtd'], 0)}"
            pdf.cell(190, 6.5, txt_pdf(cab_item), border=1, ln=True, fill=True)

            pdf.set_text_color(25, 25, 25)
            pdf.set_fill_color(248, 250, 252)
            pdf.set_font("Helvetica", "", 8)
            pdf.multi_cell(190, 4.8, txt_pdf(f"Descrição do Item: {row['Descrição']}"), border="LRB", fill=True)

            # Quadro de Consolidação Estatística (igual ao Pesquisa de Preços Lite)
            pdf.set_font("Helvetica", "B", 8)
            pdf.set_fill_color(235, 241, 248)
            pdf.cell(31, 5.5, txt_pdf("Menor Preço"), border=1, align="C", fill=True)
            pdf.cell(31, 5.5, txt_pdf("Média"), border=1, align="C", fill=True)
            pdf.cell(31, 5.5, txt_pdf("Mediana"), border=1, align="C", fill=True)
            pdf.cell(31, 5.5, txt_pdf("Maior Preço"), border=1, align="C", fill=True)
            pdf.cell(33, 5.5, txt_pdf("Desvio Padrão / CV"), border=1, align="C", fill=True)
            pdf.cell(33, 5.5, txt_pdf("Valor Ref. Adotado"), border=1, align="C", ln=True, fill=True)

            pdf.set_font("Helvetica", "", 8)
            pdf.cell(31, 5.5, txt_pdf(moeda_br(row["Menor Preço (R$)"])), border=1, align="C")
            pdf.cell(31, 5.5, txt_pdf(moeda_br(row["Média (R$)"])), border=1, align="C")
            pdf.cell(31, 5.5, txt_pdf(moeda_br(row["Mediana (R$)"])), border=1, align="C")
            pdf.cell(31, 5.5, txt_pdf(moeda_br(row["Maior Preço (R$)"])), border=1, align="C")
            pdf.cell(33, 5.5, txt_pdf(f"{num_br(row['Desvio Padrão'])} ({num_br(row['CV (%)'])}%)"), border=1, align="C")
            pdf.set_font("Helvetica", "B", 8)
            pdf.cell(33, 5.5, txt_pdf(moeda_br(row["Valor Unit. Ref. (R$)"])), border=1, align="C", ln=True)

            pdf.set_font("Helvetica", "", 7.8)
            pdf.cell(190, 5, txt_pdf(
                f"Método adotado: {row['Método Adotado']}  |  Valor Total Estimado do Item: {moeda_br(row['Valor Total (R$)'])}  |  { filtro_txt }"
            ), border="LRB", ln=True)
            pdf.ln(1.5)

            am_it = df_amostras[df_amostras["Item"] == item_id] if not df_amostras.empty else pd.DataFrame()
            if am_it.empty:
                pdf.set_font("Helvetica", "I", 8)
                pdf.cell(190, 5.5, txt_pdf("Nenhuma amostra registrada para este item."), border=1, ln=True)
                pdf.ln(3)
                continue

            larguras = desenhar_cabecalho_tabela_amostras(pdf)

            for idx_seq, (_, am) in enumerate(am_it.iterrows(), start=1):
                altura_bloco = 30 if detalhado else 6
                if pdf.get_y() + altura_bloco > 276:
                    pdf.add_page()
                    larguras = desenhar_cabecalho_tabela_amostras(pdf)

                comp_sim = "Sim" if am.get("Compor", True) else "Não"
                org_txt = str(am.get("Órgão / UASG") or am.get("Nome UASG") or am.get("Fornecedor") or "")[:44]
                inc_txt = str(am.get("Inciso") or "I")
                unid_txt = str(am.get("Unidade") or "Unidade")[:13]

                pdf.set_fill_color(245, 248, 252) if detalhado else pdf.set_fill_color(255, 255, 255)
                pdf.set_font("Helvetica", "B" if detalhado else "", 7.3)
                pdf.cell(larguras[0], 5.5, txt_pdf(str(idx_seq)), border=1, align="C", fill=detalhado)
                pdf.cell(larguras[1], 5.5, txt_pdf(inc_txt), border=1, align="C", fill=detalhado)
                pdf.cell(larguras[2], 5.5, txt_pdf(org_txt), border=1, align="L", fill=detalhado)
                pdf.cell(larguras[3], 5.5, txt_pdf(num_br(am.get("Quantidade", 0), 0)), border=1, align="R", fill=detalhado)
                pdf.cell(larguras[4], 5.5, txt_pdf(unid_txt), border=1, align="C", fill=detalhado)
                pdf.cell(larguras[5], 5.5, txt_pdf(moeda_br(am.get("Valor Unitário (R$)", 0))), border=1, align="R", fill=detalhado)
                pdf.cell(larguras[6], 5.5, txt_pdf(data_br(am.get("Data Cotação", ""))), border=1, align="C", fill=detalhado)
                pdf.cell(larguras[7], 5.5, txt_pdf(comp_sim), border=1, align="C", ln=True, fill=detalhado)

                if detalhado:
                    pdf.set_font("Helvetica", "", 7.2)
                    compra_id = am.get("Processo / Compra") or "-"
                    n_it_c = am.get("Número Item Compra") or "-"
                    esf = am.get("Esfera") or "-"
                    uasg_c = am.get("UASG") or "-"
                    nome_u = str(am.get("Nome UASG") or am.get("Órgão / UASG") or "-")[:52]
                    mod = am.get("Modalidade") or "-"
                    crit_j = am.get("Critério Julgamento") or "Menor Preço"
                    forn_n = str(am.get("Fornecedor") or "-")[:55]
                    cnpj_f = am.get("CNPJ Fornecedor") or "-"
                    marca_m = str(am.get("Marca") or "-")[:35]
                    loc_m = f"{am.get('UF', '')}/{am.get('Município', '')}".strip("/") or "-"
                    obj_c = str(am.get("Objeto da Compra") or am.get("Descrição Encontrada") or "-")[:260]
                    link_c = str(am.get("Link PNCP / Compra") or "")

                    pdf.multi_cell(190, 4.3, txt_pdf(
                        f"Compra/Edital: {compra_id}  |  Item da Compra: {n_it_c}  |  Modalidade: {mod}  |  Critério: {crit_j}\n"
                        f"Esfera: {esf}  |  UASG: {uasg_c} - {nome_u}  |  Local/UF: {loc_m}\n"
                        f"Fornecedor Vencedor: {forn_n}  |  CNPJ/CPF: {cnpj_f}  |  Marca: {marca_m}\n"
                        f"Objeto: {obj_c}"
                    ), border="LR")

                    pdf.set_font("Helvetica", "B", 7.2)
                    pdf.set_text_color(0, 82, 155)
                    texto_link = f"Acesse a compra oficial no PNCP / Compras.gov.br: {link_c}"
                    pdf.cell(190, 4.8, txt_pdf(texto_link[:115]), border="LRB", ln=True, link=link_c if link_c.startswith("http") else "")
                    pdf.set_text_color(20, 20, 20)

            pdf.ln(4)

        # Rodapé Legal: Memória de Cálculo (idêntico ao PDF oficial do Compras.gov.br)
        if pdf.get_y() > 240:
            pdf.add_page()
        pdf.set_fill_color(245, 247, 250)
        pdf.set_font("Helvetica", "B", 8.5)
        pdf.cell(190, 5.5, txt_pdf("Memória de Cálculo (Art. 3º, inciso VII - IN SEGES/ME nº 65, de 7 de julho de 2021):"), border="TLR", ln=True, fill=True)
        pdf.set_font("Helvetica", "", 7.5)
        pdf.multi_cell(190, 4.3, txt_pdf(
            "- Média: corresponde à soma dos valores das amostras que compõem a pesquisa, dividida pelo número de amostras válidas.\n"
            "- Mediana: medida de tendência central das amostras que compõem a pesquisa que corresponde ao valor central do conjunto.\n"
            "- Desvio Padrão (D): raiz quadrada da variância dos valores que compõem a pesquisa. Fórmula: D² = Soma[(xi - média)²] / n.\n"
            "- Coeficiente de Variação (CV): medida de dispersão calculada pela divisão entre o desvio padrão e a média aritmética (CV = D / média)."
        ), border="BLR", fill=True)

        saida = pdf.output(dest="S")
        return saida.encode("latin-1") if isinstance(saida, str) else bytes(saida)
    finally:
        if tmp_logo and os.path.exists(tmp_logo):
            try:
                os.unlink(tmp_logo)
            except Exception:
                pass

# ==========================================================
# EXPORTAÇÃO EXCEL COM LINKS CLICÁVEIS
# ==========================================================
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

def limpar_dataframe_excel(df):
    """Remove caracteres invisíveis de controle proibidos pelo Excel (.xlsx)."""
    if df is None or df.empty:
        return df
    df_limpo = df.copy()
    for col in df_limpo.select_dtypes(include=["object", "string"]).columns:
        df_limpo[col] = df_limpo[col].apply(
            lambda x: ILLEGAL_CHARACTERS_RE.sub("", str(x)) if pd.notna(x) and isinstance(x, str) else x
        )
    return df_limpo

def gerar_excel_completo(info, df_mapa, df_amostras):
    buf = io.BytesIO()
    df_nota = pd.DataFrame([
        {"Campo": "Instituição", "Valor": "Conselho Regional de Farmácia do Estado da Bahia (CRF-BA)"},
        {"Campo": "Título da Pesquisa", "Valor": info["titulo"]},
        {"Campo": "Processo Administrativo", "Valor": info["processo"]},
        {"Campo": "Órgão / UASG", "Valor": info["uasg_orgao"]},
        {"Campo": "Responsável pela Pesquisa", "Valor": info["responsavel"]},
        {"Campo": "Data de Emissão", "Valor": datetime.now().strftime("%d/%m/%Y %H:%M")},
        {"Campo": "Fundamentação Legal", "Valor": "Lei nº 14.133/2021 (Art. 23) e IN SEGES/ME nº 65/2021"},
        {"Campo": "Observações / Metodologia", "Valor": info["observacoes"]},
        {"Campo": "Valor Global Estimado (R$)", "Valor": moeda_br(df_mapa["Valor Total (R$)"].sum())}
    ])

    # Higieniza todos os textos antes de enviar para o openpyxl
    df_mapa_limpo = limpar_dataframe_excel(df_mapa)
    df_amostras_limpo = limpar_dataframe_excel(df_amostras)
    df_nota_limpo = limpar_dataframe_excel(df_nota)

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_mapa_limpo.to_excel(writer, sheet_name="Mapa_Comparativo", index=False)
        df_amostras_limpo.to_excel(writer, sheet_name="Memoria_Calculo_Amostras", index=False)
        df_nota_limpo.to_excel(writer, sheet_name="Nota_Tecnica_CRFBA", index=False)

        fill = PatternFill(start_color="12355B", end_color="12355B", fill_type="solid")
        font = Font(color="FFFFFF", bold=True)
        link_font = Font(color="0563C1", underline="single")

        for nome in writer.sheets:
            ws = writer.sheets[nome]
            ws.freeze_panes = "A2"
            for c in ws[1]:
                c.fill = fill
                c.font = font
                c.alignment = Alignment(horizontal="center", vertical="center")
            for col in ws.columns:
                letra = col[0].column_letter
                titulo_col = str(col[0].value or "")
                larg = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[letra].width = min(max(larg + 3, 12), 55)

                if "(R$)" in titulo_col:
                    for cell in col[1:]:
                        cell.number_format = 'R$ #,##0.00'
                elif "Link PNCP" in titulo_col:
                    for cell in col[1:]:
                        val_l = str(cell.value or "")
                        if val_l.startswith("http"):
                            cell.hyperlink = val_l
                            cell.font = link_font

    return buf.getvalue()

# ==========================================================
# CARREGAMENTO DA LOGO E BARRA LATERAL
# ==========================================================
logo_bytes_padrao = obter_logo_crfba_rgb(LOGO_CRFBA_URL)

with st.sidebar:
    if logo_bytes_padrao:
        st.image(logo_bytes_padrao, use_container_width=True)
    else:
        st.markdown("### 🏛️ CRF-BA")

    # Botões rápidos de Limpar Filtros e Resetar Busca Atual
    c_limp, c_rst = st.columns(2)
    c_limp.button("🧹 Limpar Filtros", on_click=callback_limpar_filtros, use_container_width=True, help="Volta os filtros para Brasil (Todas as UFs), 12 meses e Mediana.")
    c_rst.button("🗑️ Resetar Tudo", on_click=callback_resetar_busca, use_container_width=True, help="Apaga os itens e resultados da busca atual para iniciar uma nova.")

    st.divider()
    st.header("⚙️ Fontes e Filtros Globais")
    st.checkbox("Consultar Compras.gov.br (CATMAT/SER)", key="f_comprasgov")
    st.checkbox("Consultar PNCP (Editais e Atas)", key="f_pncp")
    st.selectbox("Período das Compras:", [6, 12, 18], key="f_meses", format_func=lambda m: f"Últimos {m} meses")
    st.selectbox("Atalho de Região:", list(REGIOES.keys()), key="f_regiao", on_change=callback_mudar_regiao)
    st.multiselect("Filtrar UFs específicas (vazio = Brasil todo):", TODAS_UFS, key="f_ufs")
    st.selectbox(
        "Método Padrão de Cálculo:",
        ["Mediana", "Automático (Média se CV≤25%, senão Mediana)", "Média", "Menor Preço"],
        key="f_criterio"
    )
    st.checkbox("Descartar outliers automaticamente (IQR)", key="f_saneamento_auto", help="Desmarcado por padrão para manter 100% das amostras iguais ao Compras.gov.br. Você pode ativar ou curar manualmente.")
    st.slider("Limite de contratações PNCP por item:", 5, 30, key="f_limite_pncp")

    st.divider()
    st.header("💾 Salvar / Importar Dados")
    arq_json = st.file_uploader("Reabrir Projeto (.json):", type=["json"])
    if arq_json is not None and st.button("Carregar Projeto .json", use_container_width=True):
        dados_salvos = json.load(arq_json)
        st.session_state["info_pesquisa"] = dados_salvos.get("info_pesquisa", info_padrao())
        st.session_state["df_itens"] = pd.DataFrame(dados_salvos.get("itens", []))
        st.session_state["df_amostras"] = pd.DataFrame(dados_salvos.get("amostras", []))
        st.session_state["metodos_item"] = {int(k): v for k, v in dados_salvos.get("metodos_item", {}).items()}
        st.success("Projeto restaurado!")

    arq_csv_gov = st.file_uploader("Ou importar cotacao.csv do Compras.gov:", type=["csv"])
    if arq_csv_gov is not None and st.button("Importar cotacao.csv Oficial", use_container_width=True):
        df_it_imp, df_am_imp = importar_csv_oficial_comprasgov(arq_csv_gov.getvalue())
        st.session_state["df_itens"] = df_it_imp
        st.session_state["df_amostras"] = df_am_imp
        st.success(f"Importados {len(df_it_imp)} itens e {len(df_am_imp)} amostras com links do PNCP!")

# ==========================================================
# CABEÇALHO PRINCIPAL E ABAS DO SISTEMA
# ==========================================================
col_logo_top, col_tit_top = st.columns([1, 4])
if logo_bytes_padrao:
    col_logo_top.image(logo_bytes_padrao, width=180)
col_tit_top.title("Sistema de Pesquisa de Preços e Mapa Comparativo")
col_tit_top.caption("Padronizado para o CRF-BA | Integração Oficial Compras.gov.br + PNCP (Lei nº 14.133/2021 e IN SEGES/ME nº 65/2021)")

aba_info, aba_cat, aba_itens, aba_analise, aba_resumo = st.tabs([
    "1️⃣ Informações Básicas",
    "🔎 Catálogo CATMAT/CATSER",
    "2️⃣ Lista de Itens e Busca",
    "3️⃣ Análise e Curadoria por Item",
    "4️⃣ Resumo e Relatórios CRF-BA"
])

# --- ABA 1: INFORMAÇÕES BÁSICAS ---
with aba_info:
    st.subheader("Identificação do Processo Administrativo (CRF-BA)")
    c1, c2 = st.columns(2)
    st.session_state["info_pesquisa"]["titulo"] = c1.text_input("Título da Pesquisa *", st.session_state["info_pesquisa"]["titulo"])
    st.session_state["info_pesquisa"]["processo"] = c2.text_input("Nº do Processo Administrativo / SEI / ETP", st.session_state["info_pesquisa"]["processo"])
    c3, c4 = st.columns(2)
    st.session_state["info_pesquisa"]["uasg_orgao"] = c3.text_input("Órgão / UASG", st.session_state["info_pesquisa"]["uasg_orgao"])
    st.session_state["info_pesquisa"]["responsavel"] = c4.text_input("Setor / Servidor Responsável", st.session_state["info_pesquisa"]["responsavel"])
    st.session_state["info_pesquisa"]["observacoes"] = st.text_area("Objetivo / Observações da Contratação", st.session_state["info_pesquisa"]["observacoes"], height=90)

# --- ABA CATÁLOGO ---
with aba_cat:
    st.subheader("Consulta Rápida de Códigos CATMAT / CATSER")
    ct1, ct2, ct3 = st.columns([1, 3, 1])
    tipo_c = ct1.selectbox("Catálogo:", ["M", "S"], format_func=lambda x: "Material (CATMAT)" if x == "M" else "Serviço (CATSER)")
    termo_c = ct2.text_input("Digite nome ou código (ex: purificador agua, 602309, 245186, papel a4):")
    if ct3.button("Consultar Catálogo", use_container_width=True) and termo_c:
        with st.spinner("Consultando base de catálogo do Compras.gov.br..."):
            df_res_cat = consultar_catalogo_comprasgov(termo_c, tipo_c)
            if df_res_cat.empty:
                st.warning("Nenhum item retornado. Tente termos mais simples sem acento.")
            else:
                st.dataframe(df_res_cat, use_container_width=True, hide_index=True)

# --- ABA 2: CADASTRO DOS ITENS E EXECUÇÃO ---
with aba_itens:
    st.subheader("Itens da Contratação (Individual ou Planilha de até 94+ Itens)")
    cd1, cd2 = st.columns([1, 2])
    cd1.download_button(
        "📄 Baixar Planilha Modelo (.xlsx)",
        data=gerar_modelo_planilha(),
        file_name="modelo_itens_crfba.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
    arq_plan = cd2.file_uploader("Enviar planilha de itens preenchida (.xlsx ou .csv):", type=["xlsx", "csv"])
    if arq_plan is not None and st.button("📥 Carregar Planilha de Itens"):
        df_lido = pd.read_csv(arq_plan) if arq_plan.name.endswith(".csv") else pd.read_excel(arq_plan)
        st.session_state["df_itens"] = df_lido
        st.success(f"{len(df_lido)} itens carregados na pesquisa!")

    with st.expander("➕ Adicionar Item Manualmente", expanded=st.session_state["df_itens"].empty):
        a1, a2, a3, a4 = st.columns([1, 1, 2, 1])
        nv_tipo = a1.selectbox("Tipo", ["M", "S"])
        nv_cat = a2.text_input("Código CATMAT/SER (ex: 602309)")
        nv_desc = a3.text_input("Descrição Interna (opcional — puxa automático do CATMAT se vazio)")
        nv_qtd = a4.number_input("Qtd Demanda", min_value=1.0, value=1.0, step=1.0)
        a5, a6, a7 = st.columns([2, 2, 1])
        nv_pncp = a5.text_input("Termo p/ Busca Complementar no PNCP (ex: purificador agua)")
        nv_excl = a6.text_input("Palavras Excluir PNCP (ex: garrafao, coluna, filtro)")
        nv_unid = a7.text_input("Unidade", value="Unidade")

        if st.button("➕ Incluir Item na Lista"):
            prox_id = int(st.session_state["df_itens"]["Item"].max() + 1) if not st.session_state["df_itens"].empty else 1
            novo_df = pd.DataFrame([{
                "Item": prox_id, "Tipo": nv_tipo, "Codigo_CATMAT_CATSER": nv_cat.strip(),
                "Descricao_Interna": nv_desc.strip(), "Termo_Busca_PNCP": nv_pncp.strip(),
                "Palavras_Excluir_PNCP": nv_excl.strip(), "Unidade_Esperada": nv_unid.strip() or "Unidade",
                "Qtd_Demanda": nv_qtd
            }])
            st.session_state["df_itens"] = pd.concat([st.session_state["df_itens"], novo_df], ignore_index=True)
            st.rerun()

    if not st.session_state["df_itens"].empty:
        st.markdown("##### Itens Cadastrados (você pode editar células diretamente na tabela abaixo):")
        df_it_edit = st.data_editor(st.session_state["df_itens"], use_container_width=True, hide_index=True, num_rows="dynamic")
        st.session_state["df_itens"] = df_it_edit

        qtd_tot = len(df_it_edit)
        faixa = st.slider("Faixa de itens para pesquisar agora:", 1, qtd_tot, (1, min(30, qtd_tot))) if qtd_tot > 1 else (1, 1)

        if st.button("🚀 Executar Pesquisa Oficial (Compras.gov.br + PNCP)", type="primary"):
            sessao = criar_sessao()
            fatia = st.session_state["df_itens"].iloc[faixa[0] - 1 : faixa[1]].copy()
            coletadas = []
            barra = st.progress(0)
            status_box = st.empty()

            for idx, (idx_df, row_it) in enumerate(fatia.iterrows()):
                status_box.info(f"Pesquisando Item {row_it['Item']} ({idx + 1}/{len(fatia)})...")
                if st.session_state["f_comprasgov"]:
                    am_gov, desc_auto = buscar_compras_gov(sessao, row_it, st.session_state["f_ufs"], st.session_state["f_meses"])
                    coletadas.extend(am_gov)
                    if desc_auto and not str(row_it.get("Descricao_Interna") or "").strip():
                        st.session_state["df_itens"].at[idx_df, "Descricao_Interna"] = desc_auto
                if st.session_state["f_pncp"]:
                    am_pncp = buscar_pncp(sessao, row_it, st.session_state["f_ufs"], st.session_state["f_meses"], st.session_state["f_limite_pncp"])
                    coletadas.extend(am_pncp)
                barra.progress((idx + 1) / len(fatia))

            status_box.empty()
            df_novas = sanear_amostras(pd.DataFrame(coletadas), st.session_state["f_saneamento_auto"])

            itens_rodados = set(fatia["Item"].astype(int).tolist())
            if not st.session_state["df_amostras"].empty:
                ant = st.session_state["df_amostras"]
                manter = ant[(~ant["Item"].isin(itens_rodados)) | (ant["Fonte"].str.contains("Manual", na=False))]
                st.session_state["df_amostras"] = pd.concat([manter, df_novas], ignore_index=True)
            else:
                st.session_state["df_amostras"] = df_novas

            st.success(f"Busca concluída! {len(df_novas)} amostras localizadas.")

# --- ABA 3: ANÁLISE CRÍTICA E LINK DIRETO PNCP ---
with aba_analise:
    if st.session_state["df_itens"].empty:
        st.info("Cadastre e pesquise os itens na Aba 2 primeiro.")
    else:
        lista_ids = st.session_state["df_itens"]["Item"].astype(int).tolist()
        it_sel = st.selectbox(
            "Selecione o Item para Conferência:",
            lista_ids,
            format_func=lambda x: f"Item {x} — {st.session_state['df_itens'].loc[st.session_state['df_itens']['Item']==x, 'Descricao_Interna'].values[0] or 'Sem descrição'}"
        )

        row_at = st.session_state["df_itens"][st.session_state["df_itens"]["Item"] == it_sel].iloc[0]
        df_am_all = st.session_state["df_amostras"]
        am_it = df_am_all[df_am_all["Item"] == it_sel] if not df_am_all.empty else pd.DataFrame()

        ch1, ch2, ch3 = st.columns([2, 1, 1])
        ch1.markdown(f"**CATMAT/SER:** `{row_at.get('Codigo_CATMAT_CATSER') or '-'}` | **Unid.:** `{row_at.get('Unidade_Esperada')}` | **Qtd:** `{row_at.get('Qtd_Demanda')}`")
        if ch2.button("⚖️ Aplicar Saneamento IQR neste Item", use_container_width=True) and not am_it.empty:
            df_san = sanear_amostras(am_it, ativar_saneamento=True)
            st.session_state["df_amostras"].loc[df_san.index, ["Compor", "Motivo Saneamento"]] = df_san[["Compor", "Motivo Saneamento"]]
            st.rerun()
        if ch3.button("✅ Marcar Todas deste Item", use_container_width=True) and not am_it.empty:
            st.session_state["df_amostras"].loc[am_it.index, "Compor"] = True
            st.session_state["df_amostras"].loc[am_it.index, "Motivo Saneamento"] = "Aceito"
            st.rerun()

        if not am_it.empty:
            cont_u = am_it["Unidade"].value_counts().to_dict()
            unids_disp = list(cont_u.keys())
            unids_escolhidas = st.multiselect(
                "📦 Filtrar por Unidade de Fornecimento:",
                options=unids_disp,
                default=unids_disp,
                format_func=lambda u: f"{u} ({cont_u[u]} ocorrências)"
            )
            if set(unids_escolhidas) != set(unids_disp) and st.button("Aplicar Filtro de Unidades"):
                for idx_u in am_it.index:
                    st.session_state["df_amostras"].at[idx_u, "Compor"] = st.session_state["df_amostras"].at[idx_u, "Unidade"] in unids_escolhidas
                st.rerun()

        op_met = ["Mediana", "Automático (Média se CV≤25%, senão Mediana)", "Média", "Menor Preço"]
        met_at = st.session_state["metodos_item"].get(it_sel, st.session_state["f_criterio"])
        esc_met = st.radio("Método de Cálculo Adotado para o Item:", op_met, index=op_met.index(met_at) if met_at in op_met else 0, horizontal=True)
        st.session_state["metodos_item"][it_sel] = esc_met

        val_ativas = am_it[am_it["Compor"] == True] if not am_it.empty else pd.DataFrame()
        k1, k2, k3, k4, k5 = st.columns(5)
        if not val_ativas.empty:
            pv = val_ativas["Valor Unitário (R$)"]
            med, mdn = pv.mean(), pv.median()
            std = float(pv.std(ddof=0)) if len(pv) > 1 else 0.0
            cv = (std / med * 100.0) if med > 0 else 0.0
            k1.metric("Amostras Válidas", f"{len(pv)} de {len(am_it)}")
            k2.metric("Menor Preço", moeda_br(pv.min()))
            k3.metric("Média", moeda_br(med))
            k4.metric("Mediana", moeda_br(mdn))
            k5.metric("CV (%) / Maior", f"{num_br(cv)}% | {moeda_br(pv.max())}")

        with st.expander("➕ Incluir Cotação Direta com Fornecedor (Inc. IV - IN 65/2021)"):
            m1, m2, m3, m4 = st.columns([2, 1, 1, 1])
            f_nome = m1.text_input("Razão Social do Fornecedor")
            f_cnpj = m2.text_input("CNPJ do Fornecedor")
            f_preco = m3.number_input("Valor Unitário (R$)", min_value=0.01, value=100.0)
            f_uf = m4.selectbox("UF", TODAS_UFS, index=TODAS_UFS.index("BA") if "BA" in TODAS_UFS else 0)
            if st.button("Salvar Cotação Manual"):
                nova_m = pd.DataFrame([{
                    "Compor": True, "Item": it_sel, "Inciso": "IV", "Fonte": "IV - Cotação Fornecedor",
                    "Código/Ref": "Proposta", "Descrição Encontrada": row_at.get("Descricao_Interna", ""),
                    "Unidade": row_at.get("Unidade_Esperada", "Unidade"), "Quantidade": float(row_at.get("Qtd_Demanda", 1)),
                    "Valor Unitário (R$)": round(f_preco, 4), "Data Cotação": datetime.now().strftime("%Y-%m-%d"),
                    "Alerta Prazo": "OK", "UF": f_uf, "Município": "", "Esfera": "Privada", "UASG": "-",
                    "Nome UASG": "Pesquisa Direta CRF-BA", "Órgão / UASG": f_nome, "Modalidade": "Cotação Direta",
                    "Forma": "Proposta Comercial", "Critério Julgamento": "-", "Número Item Compra": "-",
                    "Processo / Compra": "Cotação Direta", "Objeto da Compra": row_at.get("Descricao_Interna", ""),
                    "Fornecedor": f_nome, "CNPJ Fornecedor": formatar_cnpj_cpf(f_cnpj), "Marca": "",
                    "Motivo Saneamento": "Inserido pelo Gestor", "Link PNCP / Compra": ""
                }])
                st.session_state["df_amostras"] = pd.concat([st.session_state["df_amostras"], nova_m], ignore_index=True)
                st.rerun()

        if not am_it.empty:
            colunas_ordem = [
                "Compor", "Fonte", "Órgão / UASG", "UF", "Quantidade", "Unidade",
                "Valor Unitário (R$)", "Data Cotação", "Marca", "Fornecedor",
                "CNPJ Fornecedor", "Modalidade", "Link PNCP / Compra", "Motivo Saneamento"
            ]
            cols_presentes = [c for c in colunas_ordem if c in am_it.columns]
            ed_tab = st.data_editor(
                am_it[cols_presentes],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Compor": st.column_config.CheckboxColumn("Compõe?", default=True),
                    "Valor Unitário (R$)": st.column_config.NumberColumn("Preço Unit. (R$)", format="R$ %.2f"),
                    "Link PNCP / Compra": st.column_config.LinkColumn("Página Oficial PNCP", display_text="🔗 Abrir no PNCP")
                },
                disabled=[c for c in cols_presentes if c != "Compor"]
            )
            st.session_state["df_amostras"].loc[ed_tab.index, "Compor"] = ed_tab["Compor"]

# --- ABA 4: RESUMO E RELATÓRIOS OFICIAIS CRF-BA ---
with aba_resumo:
    if st.session_state["df_itens"].empty:
        st.info("Nenhum item cadastrado para emitir relatórios.")
    else:
        df_mapa_final = consolidar_mapa(st.session_state["df_itens"], st.session_state["df_amostras"], st.session_state["f_criterio"])

        r1, r2, r3, r4 = st.columns(4)
        r1.metric("Total de Itens", len(df_mapa_final))
        r2.metric("🟢 Itens Conformes", len(df_mapa_final[df_mapa_final["Status"] == "🟢 Conforme"]))
        r3.metric("🟡 Atenção / 🔴 Pendentes", len(df_mapa_final[df_mapa_final["Status"] != "🟢 Conforme"]))
        r4.metric("Valor Global Estimado", moeda_br(df_mapa_final["Valor Total (R$)"].sum()))

        b1, b2, b3, b4, b5 = st.columns(5)

        pdf_res_bytes = gerar_pdf_crfba(
            st.session_state["info_pesquisa"], df_mapa_final, st.session_state["df_amostras"],
            st.session_state["f_meses"], st.session_state["f_ufs"], logo_bytes_padrao, detalhado=False
        )
        b1.download_button(
            "📑 PDF Resumido (CRF-BA)",
            data=pdf_res_bytes,
            file_name=f"relatorio_resumido_crfba_{datetime.now().strftime('%Y-%m-%d')}.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True
        )

        pdf_det_bytes = gerar_pdf_crfba(
            st.session_state["info_pesquisa"], df_mapa_final, st.session_state["df_amostras"],
            st.session_state["f_meses"], st.session_state["f_ufs"], logo_bytes_padrao, detalhado=True
        )
        b2.download_button(
            "🖨️ PDF Detalhado (CRF-BA)",
            data=pdf_det_bytes,
            file_name=f"relatorio_detalhado_crfba_{datetime.now().strftime('%Y-%m-%d')}.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True
        )

        xlsx_bytes = gerar_excel_completo(st.session_state["info_pesquisa"], df_mapa_final, st.session_state["df_amostras"])
        b3.download_button(
            "📥 Mapa Excel (.xlsx)",
            data=xlsx_bytes,
            file_name=f"mapa_comparativo_crfba_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

        csv_bytes = df_mapa_final.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
        b4.download_button(
            "📄 Exportar CSV",
            data=csv_bytes,
            file_name="resumo_pesquisa_crfba.csv",
            mime="text/csv",
            use_container_width=True
        )

        proj_bytes = json.dumps({
            "info_pesquisa": st.session_state["info_pesquisa"],
            "itens": st.session_state["df_itens"].to_dict(orient="records"),
            "amostras": st.session_state["df_amostras"].to_dict(orient="records"),
            "metodos_item": st.session_state["metodos_item"]
        }, ensure_ascii=False, indent=2).encode("utf-8")
        b5.download_button(
            "💾 Salvar Projeto (.json)",
            data=proj_bytes,
            file_name="pesquisa_salva_crfba.json",
            mime="application/json",
            use_container_width=True
        )

        st.dataframe(
            df_mapa_final,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Menor Preço (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Média (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Mediana (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Maior Preço (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Valor Unit. Ref. (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Valor Total (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "CV (%)": st.column_config.NumberColumn(format="%.2f%%")
            }
        )
