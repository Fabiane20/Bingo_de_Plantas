import streamlit as st
import pandas as pd
from datetime import datetime
import os
import openpyxl

# Configuração da página
st.set_page_config(page_title="Bingo Divina Planta", page_icon="🌻", layout="wide")

EXCEL_FILE = "vendas_bingo_floricultura.xlsx"
COLUNAS_PADRAO = [
    "Hora", "Nome do Cliente", "Telefone", "Tipo de Cartela", 
    "Qtd", "Valor Un. (R$)", "Valor Total (R$)", "Forma de Pagamento", 
    "Status", "Nº Cartela(s)", "Observações"
]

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
        
        # Filtra abas válidas (ignora Sheet1 se já houver edições nomeadas)
        edicoes = [aba for aba in abas if aba != "Sheet1"]
        for padrao in edicoes_base:
            if padrao not in edicoes:
                edicoes.append(padrao)
        
        # Ordena de forma decrescente para a edição mais recente ficar no topo
        edicoes.sort(reverse=True)
        return edicoes
    except Exception:
        return edicoes_base

def criar_nova_edicao(nome_edicao):
    nome_limpo = nome_edicao.strip()
    if not nome_limpo:
        return False, "Por favor, digite um nome para a edição."
    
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
            
    return True, f"Edição '{nome_limpo}' criada com sucesso!"

# -----------------------------------------------------------------------------
# SELEÇÃO E CRIAÇÃO DE EDIÇÃO (BARRA LATERAL)
# -----------------------------------------------------------------------------
st.sidebar.header("📌 Edição do Bingo")

lista_edicoes = obter_edicoes_disponiveis()

if "edicao_input" not in st.session_state or st.session_state["edicao_input"] not in lista_edicoes:
    st.session_state["edicao_input"] = lista_edicoes[0]

def adicionar_edicao_callback():
    nome_digitado = st.session_state.get("nova_edicao_texto", "")
    sucesso, mensagem = criar_nova_edicao(nome_digitado)
    if sucesso:
        st.session_state["edicao_input"] = nome_digitado.strip()
        st.session_state["nova_edicao_texto"] = ""  # Limpa o campo de texto
        st.session_state["sucesso_msg"] = f"🎉 {mensagem}"
    else:
        st.session_state["erro_edicao_msg"] = mensagem

edicao_selecionada = st.sidebar.selectbox(
    "Selecione a Edição:",
    lista_edicoes,
    key="edicao_input"
)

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

# Preços atualizados
PRECOS_PADRAO = {
    "1 Cartela Simples": 20.00,
    "2 Cartelas Simples": 30.00,
    "3 Cartelas Simples": 40.00,
    "Coleção": 50.00
}

# Inicialização do estado da sessão para o formulário
if "nome_input" not in st.session_state:
    st.session_state["nome_input"] = ""
if "telefone_input" not in st.session_state:
    st.session_state["telefone_input"] = ""
if "tipo_input" not in st.session_state:
    st.session_state["tipo_input"] = "1 Cartela Simples"
if "valor_un_input" not in st.session_state:
    st.session_state["valor_un_input"] = PRECOS_PADRAO["1 Cartela Simples"]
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
    st.session_state["valor_un_input"] = PRECOS_PADRAO[st.session_state["tipo_input"]]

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
        
        st.session_state["nome_input"] = ""
        st.session_state["telefone_input"] = ""
        st.session_state["num_cartela_input"] = ""
        st.session_state["obs_input"] = ""
        st.session_state["qtd_input"] = 1
        st.session_state["tipo_input"] = "1 Cartela Simples"
        st.session_state["valor_un_input"] = PRECOS_PADRAO["1 Cartela Simples"]

if "sucesso_msg" in st.session_state and st.session_state["sucesso_msg"]:
    st.success(st.session_state["sucesso_msg"])
    st.session_state["sucesso_msg"] = ""

if "erro_msg" in st.session_state and st.session_state["erro_msg"]:
    st.error(st.session_state["erro_msg"])
    st.session_state["erro_msg"] = ""

# -----------------------------------------------------------------------------
# ABA DE NAVEGAÇÃO
# -----------------------------------------------------------------------------
aba_dashboard, aba_registro = st.tabs(["📊 Dashboard & Análise", "📝 Registro & Gerenciamento"])

# -----------------------------------------------------------------------------
# ABA 1: DASHBOARD E ESTATÍSTICAS
# -----------------------------------------------------------------------------
with aba_dashboard:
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
# ABA 2: REGISTRO E GERENCIAMENTO DE VENDAS
# -----------------------------------------------------------------------------
with aba_registro:
    st.header(f"📝 Cadastrar Nova Venda — {edicao_selecionada}")

    st.text_input("Nome do Cliente*", key="nome_input")
    st.text_input("Telefone / WhatsApp", key="telefone_input")

    col1, col2 = st.columns(2)
    with col1:
        st.selectbox("Tipo de Cartela", list(PRECOS_PADRAO.keys()), key="tipo_input", on_change=atualizar_preco)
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
                    lista_tipos = list(PRECOS_PADRAO.keys())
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