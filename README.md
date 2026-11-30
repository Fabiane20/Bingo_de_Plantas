# 🌻 Bingo Divina Planta — Sistema de Gestão & Dashboard

Sistema web desenvolvido em Python com **Streamlit** para gerenciar vendas de cartelas, controlar pagamentos e acompanhar métricas em tempo real das edições do Bingo da floricultura **Divina Planta**.

---

## ✨ Funcionalidades

- **Gestão Multi-Edições:** Selecione edições anteriores ou crie novas edições diretamente pela barra lateral. Cada edição é salva automaticamente em uma aba separada no arquivo Excel.
- **Cadastro Rápido de Vendas:**
  - Preenchimento automático do valor unitário de acordo com o tipo de cartela selecionado.
  - Validação contra duplicidade de numeração de cartelas dentro da mesma edição.
  - Registro de forma de pagamento (PIX, Dinheiro, Débito, Crédito), status (Pago/Pendente) e observações.
- **Edição e Exclusão:** Interface intuitiva para corrigir dados de vendas já cadastradas ou remover registros.
- **Dashboard Analítico:**
  - Indicadores gerais: Faturamento total, total de clientes, total de cartelas vendidas e pacote mais vendido.
  - Resumo detalhado e gráficos comparativos de quantidade e faturamento por tipo de cartela.
  - Detalhamento de arrecadação por forma de pagamento.

---

## 🛠️ Tecnologias Utilizadas

- [Python 3.10+](https://www.python.org/)
- [Streamlit](https://streamlit.io/) — Interface web e dashboard interativo
- [Pandas](https://pandas.pydata.org/) — Manipulação e agregação de dados
- [OpenPyXL](https://openpyxl.readthedocs.io/) — Leitura e gravação em planilhas `.xlsx`

---

## 🚀 Como Executar o Projeto

### 1. Clone o repositório
```bash
git clone [https://github.com/seu-usuario/bingo-divina-planta.git](https://github.com/seu-usuario/bingo-divina-planta.git)
cd bingo-divina-planta
