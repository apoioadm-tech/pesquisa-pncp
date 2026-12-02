import io
import re
import time
from datetime import datetime, timedelta
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment

# ==========================================================
# CONFIGURAÇÃO DA PÁGINA
# ==========================================================
st.set_page_config(
    page_title="Mapa Comparativo PNCP — Lei 14.133/2021",
    page_icon="⚖️",
    layout="wide"
)

st.title("⚖️ Sistema de Pesquisa de Preços e Mapa Comparativo (PNCP)")
st.caption("Estruturado para conformidade com a Lei nº 14.133/2021 (Art. 23) e IN SEGES/ME nº 65/2021.")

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
# FUNÇÕES AUXILIARES E PLANILHA MODELO
# ==========================================================
def criar_sessao():
    sessao = requests.Session()
    sessao.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "pt-BR,pt;q=0.9",
        "Referer": "https://pncp.gov.br/"
    })
    retry = Retry(total=4, backoff_factor=1.2, status_forcelist=[429, 500, 502, 503, 504])
    adapter = HTTPAdapter(max_retries=retry)
    sessao.mount("https://", adapter)
    return sessao

def gerar_modelo_entrada():
    df_modelo = pd.DataFrame([
        {
            "Item": 1,
            "Descricao_Interna": "Papel Sulfite A4 75g/m² branco, resma com 500 folhas",
            "Termo_Busca": "papel a4 75g",
            "Palavras_Excluir": "adesivo, fotografico, etiqueta, reciclado, colorido",
            "Unidade_Esperada": "RESMA",
            "Qtd_Demanda": 200
        },
        {
            "Item": 2,
            "Descricao_Interna": "Caneta esferográfica azul ponta média 1.0mm",
            "Termo_Busca": "caneta esferografica azul",
            "Palavras_Excluir": "gel, quadro, marcador, porta, estojo",
            "Unidade_Esperada": "UN",
            "Qtd_Demanda": 500
        },
        {
            "Item": 3,
            "Descricao_Interna": "Bebedouro industrial em aço inox 50 litros",
            "Termo_Busca": "bebedouro industrial 50",
            "Palavras_Excluir": "manutencao, filtro, refil, peca, conserto",
            "Unidade_Esperada": "UN",
            "Qtd_Demanda": 2
        }
    ])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_modelo.to_excel(writer, sheet_name="Lista_Itens", index=False)
    return buffer.getvalue()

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

def normalizar_unidade(u):
    if not u:
        return ""
    u = str(u).strip().upper()
    mapa = {
        "UNIDADE": "UN", "UND": "UN", "UNID": "UN", "PC": "UN", "PECA": "UN",
        "CAIXA": "CX", "PACOTE": "PCT", "RESMA": "RESMA", "RSM": "RESMA",
        "FRASCO": "FR", "GALAO": "GL", "LITRO": "L", "ROLO": "RL", "BLOCO": "BL"
    }
    return mapa.get(u, u)

def parse_data(data_str):
    if not data_str:
        return None
    try:
        return datetime.strptime(str(data_str)[:10], "%Y-%m-%d")
    except Exception:
        return None

# ==========================================================
# MOTOR DE BUSCA PNCP
# ==========================================================
def buscar_amostras_item(sessao, linha_item, ufs_filtro, limite_lic, meses_validade, apenas_homologados):
    num_item_planilha = linha_item["Item"]
    termo = str(linha_item["Termo_Busca"]).strip()
    excluir_raw = str(linha_item.get("Palavras_Excluir", "") or "")
    palavras_excluir = [p.strip().lower() for p in excluir_raw.split(",") if p.strip()]
    unid_esperada = normalizar_unidade(linha_item.get("Unidade_Esperada", ""))
    qtd_demanda = float(linha_item.get("Qtd_Demanda", 0) or 0)

    data_corte = datetime.now() - timedelta(days=meses_validade * 30)
    palavras_chave = [p.lower() for p in termo.split() if len(p) > 1]

    url_busca = "https://pncp.gov.br/api/search/"
    params = {
        "q": termo,
        "tipos_documento": "edital",
        "ordenacao": "-data",
        "pagina": 1,
        "tam_pagina": limite_lic
    }
    if ufs_filtro:
        params["ufs"] = "|".join(ufs_filtro)

    amostras = []
    resp = sessao.get(url_busca, params=params, timeout=30)
    if resp.status_code == 204:
        return amostras
    resp.raise_for_status()
    licitacoes = resp.json().get("items", [])

    for lic in licitacoes:
        cnpj, ano, seq = extrair_dados_compra(lic)
        if not cnpj:
            continue

        data_pub_str = str(lic.get("data_publicacao_pncp", ""))[:10]
        dt_pub = parse_data(data_pub_str)
        if dt_pub and dt_pub < data_corte:
            continue

        link_pncp = f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"
        orgao = lic.get("orgao_nome", "")
        uf_orgao = lic.get("uf", "")
        municipio = lic.get("municipio_nome", "")

        url_itens = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
        try:
            r_itens = sessao.get(url_itens, params={"pagina": 1, "tamanhoPagina": 100}, timeout=20)
            if r_itens.status_code != 200 or not r_itens.content:
                continue
            itens = r_itens.json()
        except Exception:
            continue

        for it in itens:
            descricao = str(it.get("descricao", ""))
            desc_lower = descricao.lower()

            if not all(p in desc_lower for p in palavras_chave):
                continue
            if any(ex in desc_lower for ex in palavras_excluir):
                continue

            num_item_lic = it.get("numeroItem")
            unid_pncp = str(it.get("unidadeMedida", "")).strip()
            unid_norm = normalizar_unidade(unid_pncp)
            qtd_lic = float(it.get("quantidade", 0) or 0)

            valor_unitario = it.get("valorUnitarioEstimado")
            tipo_preco = "Estimado"
            fornecedor = ""
            marca = ""
            data_preco = data_pub_str

            if it.get("temResultado"):
                url_res = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens/{num_item_lic}/resultados"
                try:
                    r_res = sessao.get(url_res, timeout=15)
                    if r_res.status_code == 200 and r_res.content and r_res.json():
                        res_v = r_res.json()[0]
                        val_hom = res_v.get("valorUnitarioHomologado")
                        if val_hom and float(val_hom) > 0:
                            valor_unitario = float(val_hom)
                            tipo_preco = "Homologado"
                            fornecedor = res_v.get("nomeRazaoSocialFornecedor", "")
                            marca = res_v.get("marca", "") or ""
                            dt_res_str = str(res_v.get("dataResultado", ""))[:10]
                            if dt_res_str:
                                data_preco = dt_res_str
                except Exception:
                    pass

            if apenas_homologados and tipo_preco != "Homologado":
                continue

            dt_preco = parse_data(data_preco)
            if dt_preco and dt_preco < data_corte:
                continue

            if not valor_unitario or float(valor_unitario) <= 0:
                continue

            # Alertas de unidade e escala
            alerta_unid = "OK"
            if unid_esperada and unid_norm and unid_esperada != unid_norm:
                alerta_unid = f"⚠️ Diferente ({unid_pncp} vs {unid_esperada})"

            alerta_escala = "OK"
            if qtd_demanda > 0 and qtd_lic > 0:
                if qtd_lic < 0.1 * qtd_demanda or qtd_lic > 10 * qtd_demanda:
                    alerta_escala = "⚠️ Escala Distante"

            amostras.append({
                "Usar na Cesta": True,
                "Item": num_item_planilha,
                "Termo Buscado": termo,
                "Descrição no PNCP": descricao,
                "Unidade PNCP": unid_pncp,
                "Alerta Unidade": alerta_unid,
                "Qtd Licitada": qtd_lic,
                "Alerta Escala": alerta_escala,
                "Valor Unitário (R$)": round(float(valor_unitario), 4),
                "Tipo Preço": tipo_preco,
                "Data Preço": data_preco,
                "UF": uf_orgao,
                "Município": municipio,
                "Órgão": orgao,
                "CNPJ Órgão": cnpj,
                "Fornecedor": fornecedor,
                "Marca": marca,
                "Motivo Saneamento": "Aceito",
                "Link PNCP": link_pncp
            })

        time.sleep(0.25)

    return amostras

# ==========================================================
# SANEAMENTO ESTATÍSTICO (EXEQUIBILIDADE + IQR)
# ==========================================================
def aplicar_saneamento_automatico(df):
    if df.empty:
        return df

    df = df.copy()
    for item_id, grupo in df.groupby("Item"):
        precos = grupo["Valor Unitário (R$)"]
        if len(precos) < 3:
            continue

        mediana = precos.median()
        q1 = precos.quantile(0.25)
        q3 = precos.quantile(0.75)
        iqr = q3 - q1
        lim_inf = q1 - 1.5 * iqr
        lim_sup = q3 + 1.5 * iqr

        for idx, row in grupo.iterrows():
            v = row["Valor Unitário (R$)"]
            if v < 0.5 * mediana:
                df.at[idx, "Usar na Cesta"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Indício de Inexequibilidade (<50% mediana)"
            elif iqr > 0 and v < lim_inf:
                df.at[idx, "Usar na Cesta"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Outlier Inferior (IQR)"
            elif iqr > 0 and v > lim_sup:
                df.at[idx, "Usar na Cesta"] = False
                df.at[idx, "Motivo Saneamento"] = "Descartado: Sobrepreço / Outlier Superior (IQR)"
            else:
                df.at[idx, "Usar na Cesta"] = True
                df.at[idx, "Motivo Saneamento"] = "Aceito"

    return df

# ==========================================================
# CÁLCULO DO MAPA COMPARATIVO
# ==========================================================
def calcular_mapa_comparativo(df_entrada, df_amostras, criterio_ref):
    linhas_mapa = []

    for _, item_row in df_entrada.iterrows():
        item_id = item_row["Item"]
        desc_int = item_row.get("Descricao_Interna", item_row["Termo_Busca"])
        unid_esp = item_row.get("Unidade_Esperada", "")
        qtd_dem = float(item_row.get("Qtd_Demanda", 0) or 0)

        if not df_amostras.empty:
            sub = df_amostras[(df_amostras["Item"] == item_id) & (df_amostras["Usar na Cesta"] == True)]
            total_coletado = len(df_amostras[df_amostras["Item"] == item_id])
        else:
            sub = pd.DataFrame()
            total_coletado = 0

        qtd_validas = len(sub)

        if qtd_validas == 0:
            linhas_mapa.append({
                "Item": item_id,
                "Descrição": desc_int,
                "Unid.": unid_esp,
                "Qtd Demanda": qtd_dem,
                "Amostras Coletadas": total_coletado,
                "Amostras Válidas": 0,
                "Menor Preço (R$)": 0.0,
                "Média (R$)": 0.0,
                "Mediana (R$)": 0.0,
                "CV (%)": 0.0,
                "Critério Aplicado": "-",
                "Valor Unit. Referência (R$)": 0.0,
                "Valor Total Estimado (R$)": 0.0,
                "Status Conformidade": "🔴 Sem amostras (Pesquisa complementar)"
            })
            continue

        precos = sub["Valor Unitário (R$)"]
        menor = precos.min()
        media = precos.mean()
        mediana = precos.median()
        desvio = precos.std(ddof=1) if qtd_validas > 1 else 0.0
        cv = (desvio / media) if media > 0 else 0.0

        if criterio_ref == "Automático (Média se CV ≤ 25%, senão Mediana)":
            if cv <= 0.25:
                val_ref, crit_usado = media, "Média (CV ≤ 25%)"
            else:
                val_ref, crit_usado = mediana, "Mediana (CV > 25%)"
        elif criterio_ref == "Sempre Mediana":
            val_ref, crit_usado = mediana, "Mediana"
        elif criterio_ref == "Sempre Média":
            val_ref, crit_usado = media, "Média"
        else:
            val_ref, crit_usado = menor, "Menor Preço"

        if qtd_validas < 3:
            status = "🟡 Atenção: Menos de 3 preços válidos"
        elif cv > 0.25:
            status = "🟡 Atenção: CV > 25% (Revisar cesta)"
        else:
            status = "🟢 Conforme (≥3 preços e CV ≤ 25%)"

        linhas_mapa.append({
            "Item": item_id,
            "Descrição": desc_int,
            "Unid.": unid_esp,
            "Qtd Demanda": qtd_dem,
            "Amostras Coletadas": total_coletado,
            "Amostras Válidas": qtd_validas,
            "Menor Preço (R$)": round(menor, 2),
            "Média (R$)": round(media, 2),
            "Mediana (R$)": round(mediana, 2),
            "CV (%)": round(cv, 4),
            "Critério Aplicado": crit_usado,
            "Valor Unit. Referência (R$)": round(val_ref, 2),
            "Valor Total Estimado (R$)": round(val_ref * qtd_dem, 2),
            "Status Conformidade": status
        })

    return pd.DataFrame(linhas_mapa)

# ==========================================================
# EXPORTAÇÃO EXCEL PROFISSIONAL (3 ABAS)
# ==========================================================
def gerar_excel_mapa(df_mapa, df_amostras, parametros_nota):
    buffer = io.BytesIO()

    # Monta a Nota Metodológica
    total_itens = len(df_mapa)
    conformes = len(df_mapa[df_mapa["Status Conformidade"].str.startswith("🟢")])
    atencao = len(df_mapa[df_mapa["Status Conformidade"].str.startswith("🟡")])
    sem_amostra = len(df_mapa[df_mapa["Status Conformidade"].str.startswith("🔴")])
    valor_global = df_mapa["Valor Total Estimado (R$)"].sum()

    df_nota = pd.DataFrame([
        {"Parâmetro / Indicador": "Data e Hora da Pesquisa", "Detalhamento": datetime.now().strftime("%d/%m/%Y %H:%M")},
        {"Parâmetro / Indicador": "Base Legal", "Detalhamento": "Lei nº 14.133/2021 (Art. 23) e IN SEGES/ME nº 65/2021 (Arts. 5º e 6º)"},
        {"Parâmetro / Indicador": "Fonte Primária", "Detalhamento": "Portal Nacional de Contratações Públicas (PNCP - API Oficial)"},
        {"Parâmetro / Indicador": "Janela Temporal Aplicada", "Detalhamento": f"Últimos {parametros_nota['meses']} meses"},
        {"Parâmetro / Indicador": "Filtro Geográfico (UF)", "Detalhamento": parametros_nota["ufs"]},
        {"Parâmetro / Indicador": "Tipo de Preço Admitido", "Detalhamento": "Apenas Homologados" if parametros_nota["homologados"] else "Homologados e Estimados"},
        {"Parâmetro / Indicador": "Critério de Preço de Referência", "Detalhamento": parametros_nota["criterio"]},
        {"Parâmetro / Indicador": "Saneamento de Inexequibilidade/Sobrepreço", "Detalhamento": "Automático (<50% da mediana e IQR de Tukey) + Curadoria Manual do Gestor"},
        {"Parâmetro / Indicador": "Total de Itens Pesquisados", "Detalhamento": total_itens},
        {"Parâmetro / Indicador": "Itens Conformes (🟢)", "Detalhamento": conformes},
        {"Parâmetro / Indicador": "Itens em Atenção (🟡 - <3 preços ou CV>25%)", "Detalhamento": atencao},
        {"Parâmetro / Indicador": "Itens Sem Amostras (🔴 - Exige pesquisa complementar)", "Detalhamento": sem_amostra},
        {"Parâmetro / Indicador": "Valor Global Estimado da Contratação (R$)", "Detalhamento": f"R$ {valor_global:,.2f}"}
    ])

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_mapa.to_excel(writer, sheet_name="Mapa_Comparativo", index=False)
        df_amostras.to_excel(writer, sheet_name="Memoria_Calculo_Auditoria", index=False)
        df_nota.to_excel(writer, sheet_name="Nota_Metodologica", index=False)

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for nome_aba in writer.sheets:
            ws = writer.sheets[nome_aba]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

            for col in ws.columns:
                col_letter = col[0].column_letter
                titulo = str(col[0].value or "")
                max_len = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 55)

                if "(R$)" in titulo:
                    for cell in col[1:]:
                        cell.number_format = 'R$ #,##0.00'
                elif "CV (%)" in titulo:
                    for cell in col[1:]:
                        cell.number_format = '0.0%'

    return buffer.getvalue()

# ==========================================================
# BARRA LATERAL (CONFIGURAÇÕES DO GESTOR)
# ==========================================================
with st.sidebar:
    st.header("1. Entrada dos Itens")
    modo_entrada = st.radio("Como informar os materiais?", ["Subir Planilha Excel (Ideal p/ 94 itens)", "Digitar manualmente"])

    df_entrada = pd.DataFrame()
    if modo_entrada == "Subir Planilha Excel (Ideal p/ 94 itens)":
        st.download_button(
            "📄 Baixar Planilha Modelo (.xlsx)",
            data=gerar_modelo_entrada(),
            file_name="modelo_lista_itens_pncp.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        arquivo_up = st.file_uploader("Envie sua planilha preenchida:", type=["xlsx", "csv"])
        if arquivo_up:
            if arquivo_up.name.endswith(".csv"):
                df_entrada = pd.read_csv(arquivo_up)
            else:
                df_entrada = pd.read_excel(arquivo_up)
            st.success(f"{len(df_entrada)} itens carregados!")
    else:
        texto_manual = st.text_area("Um termo por linha:", value="bebedouro industrial\npapel a4 75g\ncaneta esferografica azul", height=120)
        linhas = [t.strip() for t in texto_manual.splitlines() if t.strip()]
        df_entrada = pd.DataFrame([
            {"Item": i + 1, "Descricao_Interna": t, "Termo_Busca": t, "Palavras_Excluir": "", "Unidade_Esperada": "", "Qtd_Demanda": 1}
            for i, t in enumerate(linhas)
        ])

    st.divider()
    st.header("2. Parâmetros Legais (IN 65/2021)")
    meses_validade = st.selectbox("Validade máxima dos preços:", [6, 12, 18], index=1, format_func=lambda x: f"Últimos {x} meses")
    apenas_homologados = st.checkbox("Exigir apenas Preços Homologados", value=True)

    regiao_escolhida = st.selectbox("Atalho de Região:", list(REGIOES.keys()), index=0)
    ufs_selecionadas = st.multiselect("Ou selecione UFs específicas:", TODAS_UFS, default=REGIOES[regiao_escolhida])

    criterio_ref = st.selectbox(
        "Critério do Preço de Referência:",
        [
            "Automático (Média se CV ≤ 25%, senão Mediana)",
            "Sempre Mediana",
            "Sempre Média",
            "Menor Preço"
        ]
    )

    limite_lic = st.slider("Licitações analisadas por item:", 5, 25, 12)

    if not df_entrada.empty and len(df_entrada) > 1:
        st.divider()
        st.header("3. Controle de Lote")
        faixa = st.slider("Processar faixa de linhas da planilha:", 1, len(df_entrada), (1, min(len(df_entrada), 30)))
    else:
        faixa = (1, max(1, len(df_entrada)))

    btn_executar = st.button("🔍 Executar Pesquisa no PNCP", type="primary", use_container_width=True)

# ==========================================================
# EXECUÇÃO DA BUSCA
# ==========================================================
if btn_executar:
    if df_entrada.empty:
        st.warning("Carregue uma planilha ou digite ao menos um item na barra lateral.")
    else:
        df_lote = df_entrada.iloc[faixa[0] - 1 : faixa[1]].copy()
        sessao = criar_sessao()
        todas_amostras = []

        barra = st.progress(0)
        status_txt = st.empty()

        for idx, (_, row) in enumerate(df_lote.iterrows()):
            status_txt.info(f"Pesquisando Item {row['Item']}: '{row['Termo_Busca']}' ({idx + 1}/{len(df_lote)})...")
            try:
                achados = buscar_amostras_item(sessao, row, ufs_selecionadas, limite_lic, meses_validade, apenas_homologados)
                todas_amostras.extend(achados)
            except Exception as e:
                st.warning(f"Falha temporária no Item {row['Item']} ({row['Termo_Busca']}): {e}")
            barra.progress((idx + 1) / len(df_lote))

        status_txt.empty()
        df_amostras = pd.DataFrame(todas_amostras)
        df_amostras = aplicar_saneamento_automatico(df_amostras)

        st.session_state["df_lote"] = df_lote
        st.session_state["df_amostras"] = df_amostras
        st.session_state["params_nota"] = {
            "meses": meses_validade,
            "ufs": ", ".join(ufs_selecionadas) if ufs_selecionadas else "Brasil (Todas)",
            "homologados": apenas_homologados,
            "criterio": criterio_ref
        }

# ==========================================================
# PAINEL DE CURADORIA E MAPA COMPARATIVO
# ==========================================================
if "df_lote" in st.session_state:
    df_lote = st.session_state["df_lote"]
    df_amostras_base = st.session_state["df_amostras"]

    aba_mapa, aba_curadoria = st.tabs(["📊 Mapa Comparativo Consolidado", "🛠️ Curadoria e Saneamento Manual"])

    with aba_curadoria:
        st.markdown("Desmarque a caixa **Usar na Cesta** para excluir amostras com descrição ou unidade incompatíveis. O Mapa Comparativo recalcula automaticamente.")
        if df_amostras_base.empty:
            st.warning("Nenhuma amostra coletada para os filtros atuais.")
            df_editado = df_amostras_base
        else:
            item_filtro = st.selectbox("Filtrar por Item para revisar:", ["Todos"] + list(df_lote["Item"].unique()))
            if item_filtro == "Todos":
                df_exibir = df_amostras_base
            else:
                df_exibir = df_amostras_base[df_amostras_base["Item"] == item_filtro]

            df_editado_view = st.data_editor(
                df_exibir,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Usar na Cesta": st.column_config.CheckboxColumn("Usar na Cesta", default=True),
                    "Link PNCP": st.column_config.LinkColumn("Link PNCP", display_text="Abrir Edital"),
                    "Valor Unitário (R$)": st.column_config.NumberColumn("Valor Unit. (R$)", format="R$ %.2f")
                },
                disabled=[c for c in df_amostras_base.columns if c != "Usar na Cesta"]
            )

            # Atualiza escolhas no DataFrame completo
            df_amostras_base.loc[df_editado_view.index, "Usar na Cesta"] = df_editado_view["Usar na Cesta"]
            for idx_ed in df_editado_view.index:
                if not df_amostras_base.at[idx_ed, "Usar na Cesta"] and df_amostras_base.at[idx_ed, "Motivo Saneamento"] == "Aceito":
                    df_amostras_base.at[idx_ed, "Motivo Saneamento"] = "Descartado manualmente pelo Gestor"
                elif df_amostras_base.at[idx_ed, "Usar na Cesta"] and "Descartado" in str(df_amostras_base.at[idx_ed, "Motivo Saneamento"]):
                    df_amostras_base.at[idx_ed, "Motivo Saneamento"] = "Reintegrado manualmente pelo Gestor"

            df_editado = df_amostras_base

    df_mapa = calcular_mapa_comparativo(df_lote, df_editado, criterio_ref)

    with aba_mapa:
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Itens no Lote", len(df_mapa))
        col2.metric("🟢 Conformes", len(df_mapa[df_mapa["Status Conformidade"].str.startswith("🟢")]))
        col3.metric("🟡 Atenção / 🔴 Sem amostra", len(df_mapa[~df_mapa["Status Conformidade"].str.startswith("🟢")]))
        col4.metric("Valor Total Estimado", f"R$ {df_mapa['Valor Total Estimado (R$)'].sum():,.2f}")

        excel_bytes = gerar_excel_mapa(df_mapa, df_editado, st.session_state["params_nota"])
        st.download_button(
            label="📥 Baixar Mapa Comparativo Completo (.xlsx)",
            data=excel_bytes,
            file_name=f"mapa_comparativo_pncp_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

        st.dataframe(
            df_mapa,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Menor Preço (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Média (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Mediana (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Valor Unit. Referência (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Valor Total Estimado (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "CV (%)": st.column_config.NumberColumn(format="%.2f")
            }
        )
