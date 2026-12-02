import io
import re
import time
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import pandas as pd
import streamlit as st

# ==========================================================
# CONFIGURAÇÃO DA PÁGINA
# ==========================================================
st.set_page_config(page_title="Pesquisa de Preços PNCP", page_icon="📊", layout="wide")

st.title("📊 Pesquisa de Preços — PNCP")
st.markdown("Busque valores unitários homologados em licitações públicas e gere a planilha de composição de preços.")

# ==========================================================
# SESSÃO HTTP (Se identifica como navegador para evitar bloqueio)
# ==========================================================
def criar_sessao():
    sessao = requests.Session()
    sessao.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": "https://pncp.gov.br/"
    })
    retry = Retry(total=3, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504])
    adapter = HTTPAdapter(max_retries=retry)
    sessao.mount("https://", adapter)
    return sessao

def extrair_dados_compra(item_busca):
    cnpj = item_busca.get("orgao_cnpj")
    ano = item_busca.get("ano")
    seq = item_busca.get("numero_sequencial")
    if cnpj and ano and seq:
        return str(cnpj), str(ano), str(seq)

    url_item = item_busca.get("item_url", "")
    match = re.search(r"/compras/(\d+)/(\d+)/(\d+)", url_item)
    if match:
        return match.group(1), match.group(2), match.group(3)
    return None, None, None

def buscar_itens_e_precos(sessao, termo, uf, limite_licitacoes):
    url_busca = "https://pncp.gov.br/api/search/"
    params = {
        "q": termo,
        "tipos_documento": "edital",
        "pagina": 1,
        "tam_pagina": limite_licitacoes
    }
    if uf and uf != "Todas":
        params["ufs"] = uf

    resultados_item = []
    palavras_chave = [p.lower() for p in termo.split() if len(p) > 2]

    resp = sessao.get(url_busca, params=params, timeout=30)
    resp.raise_for_status()
    licitacoes = resp.json().get("items", [])

    for lic in licitacoes:
        cnpj, ano, seq = extrair_dados_compra(lic)
        if not cnpj:
            continue

        link_pncp = f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"
        orgao = lic.get("orgao_nome", "")
        uf_orgao = lic.get("uf", "")
        municipio = lic.get("municipio_nome", "")
        data_pub = str(lic.get("data_publicacao_pncp", ""))[:10]

        url_itens = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
        try:
            r_itens = sessao.get(url_itens, params={"pagina": 1, "tamanhoPagina": 100}, timeout=20)
            if r_itens.status_code != 200:
                continue
            itens = r_itens.json()
        except Exception:
            continue

        for it in itens:
            descricao = str(it.get("descricao", ""))
            desc_lower = descricao.lower()

            if not all(p in desc_lower for p in palavras_chave):
                continue

            num_item = it.get("numeroItem")
            unidade = it.get("unidadeMedida", "")
            qtd = it.get("quantidade", 0)
            valor_unitario = it.get("valorUnitarioEstimado")
            tipo_preco = "Estimado"
            fornecedor = ""

            if it.get("temResultado"):
                url_res = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens/{num_item}/resultados"
                try:
                    r_res = sessao.get(url_res, timeout=15)
                    if r_res.status_code == 200 and r_res.json():
                        res_vencedor = r_res.json()[0]
                        val_hom = res_vencedor.get("valorUnitarioHomologado")
                        if val_hom and val_hom > 0:
                            valor_unitario = val_hom
                            tipo_preco = "Homologado"
                            fornecedor = res_vencedor.get("nomeRazaoSocialFornecedor", "")
                except Exception:
                    pass

            if valor_unitario and valor_unitario > 0:
                resultados_item.append({
                    "Material Pesquisado": termo,
                    "Descrição do Item no PNCP": descricao,
                    "Unidade": unidade,
                    "Quantidade": qtd,
                    "Valor Unitário (R$)": float(valor_unitario),
                    "Tipo de Preço": tipo_preco,
                    "Fornecedor Vencedor": fornecedor,
                    "Órgão": orgao,
                    "UF": uf_orgao,
                    "Município": municipio,
                    "Data Publicação": data_pub,
                    "Link PNCP": link_pncp
                })

        time.sleep(0.3)

    return resultados_item

# ==========================================================
# INTERFACE LATERAL (FILTROS)
# ==========================================================
with st.sidebar:
    st.header("Configurações da Busca")
    materiais_texto = st.text_area(
        "Lista de materiais (um por linha):",
        value="bebedouro\npapel a4\nagua sanitaria",
        height=180
    )
    ufs = ["Todas", "AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA",
           "MT", "MS", "MG", "PA", "PB", "PR", "PE", "PI", "RJ", "RN", "RS",
           "RO", "RR", "SC", "SP", "SE", "TO"]
    uf_selecionada = st.selectbox("Estado (UF):", ufs, index=0)
    limite_lic = st.slider("Licitações analisadas por material:", min_value=5, max_value=30, value=10)
    botao_buscar = st.button("🔍 Iniciar Pesquisa", type="primary", use_container_width=True)

# ==========================================================
# EXECUÇÃO
# ==========================================================
if botao_buscar:
    lista_materiais = [m.strip() for m in materiais_texto.splitlines() if m.strip()]

    if not lista_materiais:
        st.warning("Digite pelo menos um material na barra lateral.")
    else:
        sessao = criar_sessao()
        todos_resultados = []
        barra = st.progress(0)
        status = st.empty()

        for i, material in enumerate(lista_materiais):
            status.info(f"Pesquisando '{material}' ({i + 1}/{len(lista_materiais)})...")
            try:
                encontrados = buscar_itens_e_precos(sessao, material, uf_selecionada, limite_lic)
                todos_resultados.extend(encontrados)
            except Exception as e:
                st.error(f"Erro ao buscar '{material}': {e}")
            barra.progress((i + 1) / len(lista_materiais))

        status.empty()

        if not todos_resultados:
            st.warning("Nenhum item encontrado. Tente termos mais simples ou verifique se o PNCP está bloqueando o servidor.")
        else:
            df_detalhes = pd.DataFrame(todos_resultados)

            resumo_lista = []
            for material, grupo in df_detalhes.groupby("Material Pesquisado"):
                precos = grupo["Valor Unitário (R$)"]
                q1, q3 = precos.quantile(0.25), precos.quantile(0.75)
                iqr = q3 - q1
                saneados = precos[(precos >= q1 - 1.5 * iqr) & (precos <= q3 + 1.5 * iqr)]
                if saneados.empty:
                    saneados = precos

                resumo_lista.append({
                    "Material Pesquisado": material,
                    "Amostras (Total)": len(precos),
                    "Amostras (Saneadas)": len(saneados),
                    "Menor Preço (R$)": round(saneados.min(), 2),
                    "Média Saneada (R$)": round(saneados.mean(), 2),
                    "Mediana Saneada (R$)": round(saneados.median(), 2),
                    "Média Bruta (R$)": round(precos.mean(), 2),
                    "Maior Preço Bruto (R$)": round(precos.max(), 2)
                })

            df_resumo = pd.DataFrame(resumo_lista)

            st.success(f"Pesquisa concluída! {len(df_detalhes)} itens encontrados.")

            # Gera Excel em memória para download
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                df_resumo.to_excel(writer, sheet_name="Resumo_Precos", index=False)
                df_detalhes.to_excel(writer, sheet_name="Detalhamento_Itens", index=False)

            st.download_button(
                label="📥 Baixar Planilha Excel (.xlsx)",
                data=buffer.getvalue(),
                file_name="composicao_precos_pncp.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )

            aba1, aba2 = st.tabs(["📈 Resumo Estatístico", "📋 Detalhamento dos Itens"])
            with aba1:
                st.dataframe(df_resumo, use_container_width=True)
            with aba2:
                st.dataframe(df_detalhes, use_container_width=True)
