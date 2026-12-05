import streamlit as st
import pandas as pd
from datetime import datetime
import os
import openpyxl

# Configuração da página
st.set_page_config(page_title="Bingo Divina Planta", page_icon="🌻", layout="wide")

EXCEL_FILE = "vendas_bingo_floricultura.xlsx"
ABA_CONFIG = "_Config_Precos"
MARCADOR_VAZIO = "__VAZIO__"

COLUNAS_PADRAO = [
    "Hora", "Nome do Cliente", "Telefone", "Tipo de Cartela", 
    "Qtd", "Valor Un. (R$)", "Valor Total (R$)", "Forma de Pagamento", 
    "Status", "Nº Cartela(s)", "Observações"
]

PRECOS_ANTERIORES_PADRAO = {
    "1 Cartela Simples": 20.00,
    "2 Cartelas Simples": 30.00,
    "3 Cartelas Simples": 40.00,
    "Coleção": 50.00
}

PRECOS_NOVOS_PADRAO = {
    "3 Cartelas Simples": 35.00,
    "Coleção": 50.00
}

# -----------------------------------------------------------------------------
# FUNÇÕES DE CONFIGURAÇÃO DE PREÇOS DINÂMICOS (SALVOS NO EXCEL)
# -----------------------------------------------------------------------------
def carregar_config_precos():
    """Carrega a tabela de preços personalizada salva na aba _Config_Precos."""
    if not os.path.exists(EXCEL_FILE):
        return pd.DataFrame(columns=["Edicao", "Tipo", "Valor"])
    try:
        df_cfg = pd.read_excel(EXCEL_FILE, sheet_name=ABA_CONFIG)
        if set(["Edicao", "Tipo", "Valor"]).issubset(df_cfg.columns):
            df_cfg["Edicao"] = df_cfg["Edicao"].astype(str).str.strip()
            df_cfg["Tipo"] = df_cfg["Tipo"].astype(str).str.strip()
            df_cfg["Valor"] = pd.to_numeric(df_cfg["Valor"], errors="coerce").fillna(0.0)
            return df_cfg
    except Exception:
        pass
    return pd.DataFrame(columns=["Edicao", "Tipo", "Valor"])

def salvar_precos_edicao(edicao, dict_precos):
    """Salva ou atualiza os tipos e preços de uma edição específica no Excel."""
    edicao_limpa = str(edicao).strip()
    df_cfg = carregar_config_precos()
    
    df_cfg = df_cfg[df_cfg["Edicao"] != edicao_limpa]
    
    if dict_precos:
        novas_linhas = pd.DataFrame([
            {"Edicao": edicao_limpa, "Tipo": k.strip(), "Valor": float(v)}
            for k, v in dict_precos.items()
        ])
    else:
        novas_linhas = pd.DataFrame([
            {"Edicao": edicao_limpa, "Tipo": MARCADOR_VAZIO, "Valor": 0.0}
        ])
        
    df_final = pd.concat([df_cfg, novas_linhas], ignore_index=True)
    
    if not os.path.exists(EXCEL_FILE):
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df_final.to_excel(writer, sheet_name=ABA_CONFIG, index=False)
    else:
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_final.to_excel(writer, sheet_name=ABA_CONFIG, index=False)

def obter_precos_edicao(edicao):
    """Retorna os preços salvos da edição ou preenche os padrões oficiais."""
    edicao_limpa = str(edicao).strip()
    df_cfg = carregar_config_precos()
    df_edicao = df_cfg[df_cfg["Edicao"] == edicao_limpa]
    
    if not df_edicao.empty:
        df_validos = df_edicao[df_edicao["Tipo"] != MARCADOR_VAZIO]
        if df_validos.empty:
            return {}
        return dict(zip(df_validos["Tipo"], df_validos["Valor"]))
    
    if edicao_limpa in ["1ª Edição", "2ª Edição", "1º Edição", "2º Edição"]:
        padrao = PRECOS_ANTERIORES_PADRAO.copy()
    else:
        padrao = PRECOS_NOVOS_PADRAO.copy()
        
    salvar_precos_edicao(edicao_limpa, padrao)
    return padrao

# -----------------------------------------------------------------------------
# FUNÇÕES DE GERENCIAMENTO DE EDIÇÕES (ABAS DO EXCEL)
# -----------------------------------------------------------------------------
def obter_edicoes_disponiveis():
    edicoes_base = ["2ª Edição", "1ª Edição"]
    if not os.path.exists(EXCEL_FILE):
        return edicoes_base
    
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, read_only=True)
        abas = wb.sheetnames
        wb.close()
        
        edicoes = [aba for aba in abas if aba not in ["Sheet1", ABA_CONFIG]]
        for padrao in edicoes_base:
            if padrao not in edicoes:
                edicoes.append(padrao)
        
        edicoes.sort(reverse=True)
        return edicoes
    except Exception:
        return edicoes_base

def criar_nova_edicao(nome_edicao):
    nome_limpo = nome_edicao.strip()
    if not nome_limpo:
        return False, "Por favor, digite um nome para a edição."
    if nome_limpo in [ABA_CONFIG, MARCADOR_VAZIO]:
        return False, "Nome reservado pelo sistema."
    
    edicoes_existentes = obter_edicoes_disponiveis()
    if nome_limpo in edicoes_existentes:
        return False, f"A edição '{nome_limpo}' já existe!"
    
    df_vazio = pd.DataFrame(columns=COLUNAS_PADRAO)
    if not os.path.exists(EXCEL_FILE):
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df_vazio.to_excel(writer, sheet_name=nome_limpo, index=False)
    else:
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_vazio.to_excel(writer, sheet_name=nome_limpo, index=False)
            
    obter_precos_edicao(nome_limpo)
    return True, f"Edição '{nome_limpo}' criada com sucesso!"

# -----------------------------------------------------------------------------
# SELEÇÃO E CRIAÇÃO DE EDIÇÃO (BARRA LATERAL)
# -----------------------------------------------------------------------------
st.sidebar.header("📌 Edição do Bingo")

lista_edicoes = obter_edicoes_disponiveis()
edicao_mais_recente = lista_edicoes[0]

if "edicao_input" not in st.session_state or st.session_state["edicao_input"] not in lista_edicoes:
    st.session_state["edicao_input"] = edicao_mais_recente

def ao_mudar_edicao():
    precos = obter_precos_edicao(st.session_state["edicao_input"])
    if precos:
        primeiro_tipo = list(precos.keys())[0]
        st.session_state["tipo_input"] = primeiro_tipo
        st.session_state["valor_un_input"] = precos[primeiro_tipo]
    else:
        st.session_state["tipo_input"] = "Nenhum tipo cadastrado"
        st.session_state["valor_un_input"] = 0.0
    st.session_state["ultima_edicao_ativa"] = st.session_state["edicao_input"]

def adicionar_edicao_callback():
    nome_digitado = st.session_state.get("nova_edicao_texto", "")
    sucesso, mensagem = criar_nova_edicao(nome_digitado)
    if sucesso:
        st.session_state["edicao_input"] = nome_digitado.strip()
        ao_mudar_edicao()
        st.session_state["nova_edicao_texto"] = ""
        st.session_state["sucesso_msg"] = f"🎉 {mensagem}"
    else:
        st.session_state["erro_edicao_msg"] = mensagem

edicao_selecionada = st.sidebar.selectbox(
    "Selecione a Edição:",
    lista_edicoes,
    key="edicao_input",
    on_change=ao_mudar_edicao
)

eh_edicao_atual = (edicao_selecionada == edicao_mais_recente)

if eh_edicao_atual:
    st.sidebar.success("🟢 Edição Ativa (Vendas Abertas)")
else:
    st.sidebar.info("🔒 Edição Encerrada (Apenas Consulta)")

PRECOS_ATUAIS = obter_precos_edicao(edicao_selecionada)

# Sincroniza o tipo e valor antes dos widgets serem instanciados
if "ultima_edicao_ativa" not in st.session_state or st.session_state["ultima_edicao_ativa"] != edicao_selecionada:
    st.session_state["ultima_edicao_ativa"] = edicao_selecionada
    if PRECOS_ATUAIS:
        primeiro_tipo = list(PRECOS_ATUAIS.keys())[0]
        st.session_state["tipo_input"] = primeiro_tipo
        st.session_state["valor_un_input"] = PRECOS_ATUAIS[primeiro_tipo]
    else:
        st.session_state["tipo_input"] = "Nenhum tipo cadastrado"
        st.session_state["valor_un_input"] = 0.0

st.sidebar.divider()

# Seção para adicionar nova edição
with st.sidebar.expander("➕ Nova Edição", expanded=False):
    sugestao_proxima = f"{len(lista_edicoes) + 1}ª Edição"
    st.text_input(
        "Nome da nova edição:", 
        placeholder=f"Ex: {sugestao_proxima}",
        key="nova_edicao_texto"
    )
    st.button("Adicionar Edição", use_container_width=True, on_click=adicionar_edicao_callback)
    
    if "erro_edicao_msg" in st.session_state and st.session_state["erro_edicao_msg"]:
        st.error(st.session_state["erro_edicao_msg"])
        st.session_state["erro_edicao_msg"] = ""

st.title(f"Bingo ({edicao_selecionada}) — Sistema & Dashboard 🪴")

# Inicialização e validação do estado da sessão ANTES dos widgets
primeiro_tipo_atual = list(PRECOS_ATUAIS.keys())[0] if PRECOS_ATUAIS else "Nenhum tipo cadastrado"

if "nome_input" not in st.session_state:
    st.session_state["nome_input"] = ""
if "telefone_input" not in st.session_state:
    st.session_state["telefone_input"] = ""
if "tipo_input" not in st.session_state or st.session_state["tipo_input"] not in (list(PRECOS_ATUAIS.keys()) if PRECOS_ATUAIS else ["Nenhum tipo cadastrado"]):
    st.session_state["tipo_input"] = primeiro_tipo_atual
    st.session_state["valor_un_input"] = PRECOS_ATUAIS.get(primeiro_tipo_atual, 0.0)
if "valor_un_input" not in st.session_state:
    st.session_state["valor_un_input"] = PRECOS_ATUAIS.get(st.session_state["tipo_input"], 0.0)
if "qtd_input" not in st.session_state:
    st.session_state["qtd_input"] = 1
if "pagamento_input" not in st.session_state:
    st.session_state["pagamento_input"] = "PIX"
if "status_input" not in st.session_state:
    st.session_state["status_input"] = "Pago"
if "num_cartela_input" not in st.session_state:
    st.session_state["num_cartela_input"] = ""
if "obs_input" not in st.session_state:
    st.session_state["obs_input"] = ""

def atualizar_preco():
    precos = obter_precos_edicao(st.session_state["edicao_input"])
    tipo_sel = st.session_state["tipo_input"]
    if tipo_sel in precos:
        st.session_state["valor_un_input"] = precos[tipo_sel]

def limpar_texto(val):
    if pd.isna(val) or str(val).strip() == "" or str(val).lower() == "nan":
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s

def carregar_dados():
    edicao = st.session_state.get("edicao_input", lista_edicoes[0])
    
    if not os.path.exists(EXCEL_FILE):
        df_inicial = pd.DataFrame(columns=COLUNAS_PADRAO)
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df_inicial.to_excel(writer, sheet_name=edicao, index=False)
        return df_inicial
    
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=edicao)
    except Exception:
        if edicao == "1ª Edição":
            try:
                df = pd.read_excel(EXCEL_FILE, sheet_name="Sheet1")
            except Exception:
                df = pd.DataFrame(columns=COLUNAS_PADRAO)
        else:
            df = pd.DataFrame(columns=COLUNAS_PADRAO)
    
    cols_texto = ["Hora", "Nome do Cliente", "Telefone", "Tipo de Cartela", 
                  "Forma de Pagamento", "Status", "Nº Cartela(s)", "Observações"]
    for col in cols_texto:
        if col in df.columns:
            df[col] = df[col].apply(limpar_texto)
            
    return df

def salvar_dados(df):
    edicao = st.session_state.get("edicao_input", lista_edicoes[0])
    
    if not os.path.exists(EXCEL_FILE):
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name=edicao, index=False)
    else:
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name=edicao, index=False)

def obter_cartelas_existentes(df, ignorar_idx=None):
    cartelas = set()
    if "Nº Cartela(s)" in df.columns:
        for idx, val in df["Nº Cartela(s)"].items():
            if ignorar_idx is not None and idx == ignorar_idx:
                continue
            if pd.notna(val) and str(val).strip() != "":
                partes = [p.strip() for p in str(val).replace(';', ',').split(',') if p.strip()]
                cartelas.update(partes)
    return cartelas

def cadastrar_venda_callback():
    nome_val = st.session_state["nome_input"]
    tel_val = st.session_state["telefone_input"]
    tipo_val = st.session_state["tipo_input"]
    valor_un_val = st.session_state["valor_un_input"]
    qtd_val = st.session_state["qtd_input"]
    pag_val = st.session_state["pagamento_input"]
    st_val = st.session_state["status_input"]
    cartela_val = st.session_state["num_cartela_input"]
    obs_val = st.session_state["obs_input"]

    df_atual = carregar_dados()
    cartelas_cadastradas = obter_cartelas_existentes(df_atual)
    
    novas_cartelas = [c.strip() for c in cartela_val.replace(';', ',').split(',') if c.strip()]
    cartelas_duplicadas = [c for c in novas_cartelas if c in cartelas_cadastradas]

    if not nome_val.strip():
        st.session_state["erro_msg"] = "Por favor, preencha o nome do cliente."
    elif not tipo_val or tipo_val == "Nenhum tipo cadastrado":
        st.session_state["erro_msg"] = "Cadastre pelo menos um tipo de cartela na aba '⚙️ Tipos de Cartela & Preços' antes de registrar vendas."
    elif cartelas_duplicadas:
        st.session_state["erro_msg"] = f"❌ A(s) cartela(s) **{', '.join(cartelas_duplicadas)}** já foi(ram) vendida(s) nesta edição!"
    else:
        valor_total = qtd_val * valor_un_val
        hora_atual = datetime.now().strftime("%H:%M:%S")
        
        novo_registro = pd.DataFrame([{
            "Hora": hora_atual,
            "Nome do Cliente": nome_val,
            "Telefone": tel_val,
            "Tipo de Cartela": tipo_val,
            "Qtd": qtd_val,
            "Valor Un. (R$)": valor_un_val,
            "Valor Total (R$)": valor_total,
            "Forma de Pagamento": pag_val,
            "Status": st_val,
            "Nº Cartela(s)": cartela_val,
            "Observações": obs_val
        }])
        
        df_final = pd.concat([df_atual, novo_registro], ignore_index=True)
        salvar_dados(df_final)
        
        info_cartela = f" (Cartela {cartela_val})" if cartela_val.strip() else ""
        edicao_atual = st.session_state.get("edicao_input", lista_edicoes[0])
        st.session_state["sucesso_msg"] = f"✅ Venda de **{nome_val}**{info_cartela} registrada na **{edicao_atual}**! Total: R$ {valor_total:.2f}"
        
        precos = obter_precos_edicao(edicao_atual)
        primeiro_tipo = list(precos.keys())[0] if precos else "Nenhum tipo cadastrado"
        
        st.session_state["nome_input"] = ""
        st.session_state["telefone_input"] = ""
        st.session_state["num_cartela_input"] = ""
        st.session_state["obs_input"] = ""
        st.session_state["qtd_input"] = 1
        st.session_state["tipo_input"] = primeiro_tipo
        st.session_state["valor_un_input"] = precos.get(primeiro_tipo, 0.0)

if "sucesso_msg" in st.session_state and st.session_state["sucesso_msg"]:
    st.success(st.session_state["sucesso_msg"])
    st.session_state["sucesso_msg"] = ""

if "erro_msg" in st.session_state and st.session_state["erro_msg"]:
    st.error(st.session_state["erro_msg"])
    st.session_state["erro_msg"] = ""

# -----------------------------------------------------------------------------
# FUNÇÃO DE EXIBIÇÃO DO DASHBOARD (COMPARTILHADA ENTRE EDIÇÃO ATUAL E PASSADAS)
# -----------------------------------------------------------------------------
def renderizar_dashboard():
    st.header(f"📈 Dashboard de Vendas — {edicao_selecionada}")
    df_vendas = carregar_dados()

    if df_vendas.empty:
        st.info("Nenhuma venda registrada ainda nesta edição para gerar gráficos.")
    else:
        df_vendas["Qtd_num"] = pd.to_numeric(df_vendas["Qtd"], errors="coerce").fillna(0)
        df_vendas["Total_num"] = pd.to_numeric(df_vendas["Valor Total (R$)"], errors="coerce").fillna(0)

        resumo_tipos = df_vendas.groupby("Tipo de Cartela").agg(
            Clientes=("Nome do Cliente", "count"),
            Quantidade_Vendida=("Qtd_num", "sum"),
            Faturamento_Total=("Total_num", "sum")
        ).reset_index()

        resumo_tipos = resumo_tipos.sort_values(by="Quantidade_Vendida", ascending=False)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Faturamento Total", f"R$ {df_vendas['Total_num'].sum():.2f}")
        m2.metric("Total de Clientes", len(df_vendas))
        m3.metric("Cartelas Vendidas", int(df_vendas["Qtd_num"].sum()))
        
        tipo_campeao = resumo_tipos.iloc[0]["Tipo de Cartela"] if not resumo_tipos.empty else "N/A"
        m4.metric("Tipo Mais Vendido", tipo_campeao)

        st.divider()

        st.subheader("📋 Resumo por Tipo de Cartela")
        
        tabela_exibicao = resumo_tipos.copy()
        tabela_exibicao.rename(columns={
            "Tipo de Cartela": "Tipo de Cartela",
            "Clientes": "Nº de Clientes",
            "Quantidade_Vendida": "Qtd. Total Vendida",
            "Faturamento_Total": "Faturamento (R$)"
        }, inplace=True)
        tabela_exibicao["Faturamento (R$)"] = tabela_exibicao["Faturamento (R$)"].apply(lambda x: f"R$ {x:.2f}")

        st.dataframe(tabela_exibicao, use_container_width=True, hide_index=True)

        st.divider()

        col_g1, col_g2 = st.columns(2)

        with col_g1:
            st.subheader("📦 Quantidade Vendida por Tipo")
            chart_qtd = resumo_tipos.set_index("Tipo de Cartela")[["Quantidade_Vendida"]]
            st.bar_chart(chart_qtd)

        with col_g2:
            st.subheader("💰 Faturamento (R$) por Tipo")
            chart_fat = resumo_tipos.set_index("Tipo de Cartela")[["Faturamento_Total"]]
            st.bar_chart(chart_fat)

        with st.expander("💳 Detalhamento por Forma de Pagamento"):
            resumo_pag = df_vendas.groupby("Forma de Pagamento").agg(
                Vendas=("Nome do Cliente", "count"),
                Total_Arrecadado=("Total_num", "sum")
            ).reset_index()
            resumo_pag["Total_Arrecadado"] = resumo_pag["Total_Arrecadado"].apply(lambda x: f"R$ {x:.2f}")
            st.dataframe(resumo_pag, use_container_width=True, hide_index=True)

# -----------------------------------------------------------------------------
# NAVEGAÇÃO CONDICIONAL: EDIÇÃO ATUAL VS. EDIÇÕES PASSADAS
# -----------------------------------------------------------------------------
if not eh_edicao_atual:
    aba_dash_hist, aba_lista_hist = st.tabs([
        "📊 Dashboard & Análise", 
        "📋 Histórico de Vendas"
    ])
    
    with aba_dash_hist:
        renderizar_dashboard()
        
    with aba_lista_hist:
        st.header(f"📋 Lista de Vendas — {edicao_selecionada}")
        st.caption("Esta edição já foi encerrada. Os registros estão disponíveis apenas para visualização.")
        df_vendas_hist = carregar_dados()
        if not df_vendas_hist.empty:
            st.dataframe(df_vendas_hist, use_container_width=True)
        else:
            st.info(f"Nenhuma venda registrada para a {edicao_selecionada}.")

else:
    aba_dashboard, aba_registro, aba_config = st.tabs([
        "📊 Dashboard & Análise", 
        "📝 Registro & Gerenciamento",
        "⚙️ Tipos de Cartela & Preços"
    ])

    with aba_dashboard:
        renderizar_dashboard()

    # -------------------------------------------------------------------------
    # ABA 2: REGISTRO E GERENCIAMENTO DE VENDAS
    # -------------------------------------------------------------------------
    with aba_registro:
        st.header(f"📝 Cadastrar Nova Venda — {edicao_selecionada}")

        if not PRECOS_ATUAIS:
            st.warning("⚠️ Nenhum tipo de cartela cadastrado nesta edição. Adicione pelo menos uma opção na aba **⚙️ Tipos de Cartela & Preços**.")

        st.text_input("Nome do Cliente*", key="nome_input")
        st.text_input("Telefone / WhatsApp", key="telefone_input")

        col1, col2 = st.columns(2)
        with col1:
            opcoes_tipos_reg = list(PRECOS_ATUAIS.keys()) if PRECOS_ATUAIS else ["Nenhum tipo cadastrado"]
            st.selectbox("Tipo de Cartela", opcoes_tipos_reg, key="tipo_input", on_change=atualizar_preco)
            st.number_input("Valor Unitário (R$)", min_value=0.0, step=5.0, format="%.2f", key="valor_un_input")
            st.number_input("Quantidade", min_value=1, step=1, key="qtd_input")

        with col2:
            st.selectbox("Forma de Pagamento", ["PIX", "Dinheiro", "Cartão Débito", "Cartão Crédito"], key="pagamento_input")
            st.selectbox("Status", ["Pago", "Pendente"], key="status_input")
            st.text_input("Nº da Cartela (opcional)", key="num_cartela_input")

        st.text_area("Observações", key="obs_input")

        st.button("Cadastrar Venda 🌻", type="primary", on_click=cadastrar_venda_callback)

        st.divider()

        st.subheader(f"📋 Lista Completa de Vendas — {edicao_selecionada}")
        df_vendas_reg = carregar_dados()

        if not df_vendas_reg.empty:
            st.dataframe(df_vendas_reg, use_container_width=True)
            
            st.markdown("### 🛠️ Gerenciar Venda (Editar ou Excluir)")
            
            opcoes_vendas = {
                f"Linha {idx+1}: {row['Hora']} - {row['Nome do Cliente']} "
                f"({'Cartela ' + str(row['Nº Cartela(s)']) if str(row['Nº Cartela(s)']).strip() else 'Sem cartela'})": idx
                for idx, row in df_vendas_reg.iterrows()
            }
            
            venda_selecionada_rotulo = st.selectbox("Selecione a venda para modificar ou apagar:", list(opcoes_vendas.keys()))
            idx_selecionado = opcoes_vendas[venda_selecionada_rotulo]
            row_sel = df_vendas_reg.loc[idx_selecionado]

            col_edit_act, col_del_act = st.columns([2, 1])
            
            with col_del_act:
                if st.button("🗑️ Excluir esta Venda", type="secondary"):
                    nome_removido = row_sel["Nome do Cliente"]
                    cartela_removida = str(row_sel["Nº Cartela(s)"])
                    info_c = f" (Cartela {cartela_removida})" if cartela_removida.strip() else ""
                    
                    df_atualizado = df_vendas_reg.drop(idx_selecionado).reset_index(drop=True)
                    salvar_dados(df_atualizado)
                    
                    st.session_state["sucesso_msg"] = f"🗑️ Venda de **{nome_removido}**{info_c} removida!"
                    st.rerun()

            with st.expander(f"✏️ Editar dados da Linha {idx_selecionado+1} ({row_sel['Nome do Cliente']})", expanded=True):
                with st.form("form_editar_venda"):
                    edit_nome = st.text_input("Nome do Cliente*", value=str(row_sel["Nome do Cliente"]))
                    edit_tel = st.text_input("Telefone / WhatsApp", value=str(row_sel["Telefone"]))
                    
                    e_col1, e_col2 = st.columns(2)
                    with e_col1:
                        lista_tipos = list(PRECOS_ATUAIS.keys())
                        if row_sel["Tipo de Cartela"] and row_sel["Tipo de Cartela"] not in lista_tipos:
                            lista_tipos.append(row_sel["Tipo de Cartela"])
                        if not lista_tipos:
                            lista_tipos = ["Sem tipo"]
                        pos_tipo = lista_tipos.index(row_sel["Tipo de Cartela"]) if row_sel["Tipo de Cartela"] in lista_tipos else 0
                        edit_tipo = st.selectbox("Tipo de Cartela", lista_tipos, index=pos_tipo)
                        edit_qtd = st.number_input("Quantidade", min_value=1, value=int(row_sel["Qtd"]), step=1)
                        edit_valor_un = st.number_input("Valor Unitário (R$)", min_value=0.0, value=float(row_sel["Valor Un. (R$)"]), step=5.0, format="%.2f")
                    
                    with e_col2:
                        lista_pag = ["PIX", "Dinheiro", "Cartão Débito", "Cartão Crédito"]
                        pos_pag = lista_pag.index(row_sel["Forma de Pagamento"]) if row_sel["Forma de Pagamento"] in lista_pag else 0
                        edit_pag = st.selectbox("Forma de Pagamento", lista_pag, index=pos_pag)
                        
                        lista_st = ["Pago", "Pendente"]
                        pos_st = lista_st.index(row_sel["Status"]) if row_sel["Status"] in lista_st else 0
                        edit_status = st.selectbox("Status", lista_st, index=pos_st)
                        
                        edit_cartela = st.text_input("Nº da Cartela (opcional)", value=str(row_sel["Nº Cartela(s)"]))

                    edit_obs = st.text_area("Observações", value=str(row_sel["Observações"]))
                    
                    btn_salvar_edicao = st.form_submit_button("💾 Salvar Alterações")
                    
                    if btn_salvar_edicao:
                        cartelas_outras_vendas = obter_cartelas_existentes(df_vendas_reg, ignorar_idx=idx_selecionado)
                        novas_cartelas_editadas = [c.strip() for c in edit_cartela.replace(';', ',').split(',') if c.strip()]
                        conflitos = [c for c in novas_cartelas_editadas if c in cartelas_outras_vendas]
                        
                        if not edit_nome.strip():
                            st.error("O nome do cliente não pode ficar em branco.")
                        elif conflitos:
                            st.error(f"❌ A(s) cartela(s) **{', '.join(conflitos)}** já pertence(m) a outro cliente nesta edição!")
                        else:
                            df_vendas_reg.loc[idx_selecionado, "Nome do Cliente"] = edit_nome
                            df_vendas_reg.loc[idx_selecionado, "Telefone"] = edit_tel
                            df_vendas_reg.loc[idx_selecionado, "Tipo de Cartela"] = edit_tipo
                            df_vendas_reg.loc[idx_selecionado, "Qtd"] = edit_qtd
                            df_vendas_reg.loc[idx_selecionado, "Valor Un. (R$)"] = edit_valor_un
                            df_vendas_reg.loc[idx_selecionado, "Valor Total (R$)"] = edit_qtd * edit_valor_un
                            df_vendas_reg.loc[idx_selecionado, "Forma de Pagamento"] = edit_pag
                            df_vendas_reg.loc[idx_selecionado, "Status"] = edit_status
                            df_vendas_reg.loc[idx_selecionado, "Nº Cartela(s)"] = edit_cartela
                            df_vendas_reg.loc[idx_selecionado, "Observações"] = edit_obs
                            
                            salvar_dados(df_vendas_reg)
                            st.session_state["sucesso_msg"] = f"✏️ Venda de **{edit_nome}** atualizada com sucesso!"
                            st.rerun()

        else:
            st.info(f"Nenhuma venda registrada ainda para a {edicao_selecionada}.")

    # -------------------------------------------------------------------------
    # ABA 3: GERENCIAMENTO DE TIPOS DE CARTELA E PREÇOS
    # -------------------------------------------------------------------------
    with aba_config:
        st.header(f"⚙️ Tipos de Cartela e Valores — {edicao_selecionada}")
        st.write("Adicione, edite ou exclua as opções de cartelas disponíveis para venda **nesta edição**.")

        col_add, col_gerenciar = st.columns([1, 1.3])

        with col_add:
            st.subheader("➕ Adicionar Nova Opção")
            with st.form("form_novo_tipo_cartela", clear_on_submit=True):
                novo_nome_tipo = st.text_input("Nome do Tipo de Cartela", placeholder="Ex: 1 Cartela Simples")
                novo_valor_tipo = st.number_input("Valor Unitário (R$)", min_value=0.0, step=5.0, format="%.2f")
                btn_add_tipo = st.form_submit_button("Adicionar à Edição", type="primary", use_container_width=True)
                
                if btn_add_tipo:
                    nome_limpo = novo_nome_tipo.strip()
                    if not nome_limpo or nome_limpo == MARCADOR_VAZIO:
                        st.error("Digite um nome válido para o tipo de cartela.")
                    elif nome_limpo in PRECOS_ATUAIS:
                        st.error(f"O tipo **'{nome_limpo}'** já existe nesta edição! Edite-o ao lado.")
                    else:
                        precos_atualizados = PRECOS_ATUAIS.copy()
                        precos_atualizados[nome_limpo] = novo_valor_tipo
                        salvar_precos_edicao(edicao_selecionada, precos_atualizados)
                        
                        st.session_state["sucesso_msg"] = f"✅ Tipo **'{nome_limpo}'** (R$ {novo_valor_tipo:.2f}) adicionado!"
                        st.rerun()

        with col_gerenciar:
            st.subheader("✏️ Editar ou Excluir Existentes")
            if not PRECOS_ATUAIS:
                st.info("Lista vazia. Adicione uma nova opção ao lado.")
            else:
                for idx_item, (tipo_nome, tipo_valor) in enumerate(PRECOS_ATUAIS.items()):
                    with st.container(border=True):
                        c1, c2, c3, c4 = st.columns([2.2, 1.5, 0.8, 0.8])
                        with c1:
                            edit_t_nome = st.text_input(
                                "Nome", 
                                value=tipo_nome, 
                                key=f"edit_nome_{edicao_selecionada}_{idx_item}",
                                label_visibility="collapsed"
                            )
                        with c2:
                            edit_t_valor = st.number_input(
                                "Valor (R$)", 
                                min_value=0.0, 
                                value=float(tipo_valor), 
                                step=5.0, 
                                format="%.2f",
                                key=f"edit_val_{edicao_selecionada}_{idx_item}",
                                label_visibility="collapsed"
                            )
                        with c3:
                            if st.button("💾", help="Salvar alterações", key=f"btn_save_{edicao_selecionada}_{idx_item}", use_container_width=True):
                                nome_novo_limpo = edit_t_nome.strip()
                                if not nome_novo_limpo or nome_novo_limpo == MARCADOR_VAZIO:
                                    st.error("O nome não pode ficar vazio.")
                                elif nome_novo_limpo != tipo_nome and nome_novo_limpo in PRECOS_ATUAIS:
                                    st.error("Já existe um item com esse nome.")
                                else:
                                    novo_dict = {}
                                    for k, v in PRECOS_ATUAIS.items():
                                        if k == tipo_nome:
                                            novo_dict[nome_novo_limpo] = edit_t_valor
                                        else:
                                            novo_dict[k] = v
                                    salvar_precos_edicao(edicao_selecionada, novo_dict)
                                    
                                    st.session_state["sucesso_msg"] = f"💾 Atualizado: **{nome_novo_limpo}** — R$ {edit_t_valor:.2f}"
                                    st.rerun()
                        with c4:
                            if st.button("🗑️", help="Excluir opção", key=f"btn_del_{edicao_selecionada}_{idx_item}", use_container_width=True):
                                novo_dict = {k: v for k, v in PRECOS_ATUAIS.items() if k != tipo_nome}
                                salvar_precos_edicao(edicao_selecionada, novo_dict)
                                
                                st.session_state["sucesso_msg"] = f"🗑️ Opção **'{tipo_nome}'** removida!"
                                st.rerun()