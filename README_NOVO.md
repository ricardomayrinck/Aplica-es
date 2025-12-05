# 💳 Aplicartão - Credit Card Manager

Sistema completo de gerenciamento de cartões de crédito com análise de gastos, controle de faturamentos e análise bancária.

## 🎯 Funcionalidades

✅ **Gerenciamento de Cartões**
- Múltiplos cartões de diferentes bancos
- Rastreamento de limites e utilizações
- Análise de taxas e juros

✅ **Controle de Faturamentos**
- Importação de PDF de faturas
- Visualização de transações
- Resumo mensal e anual
- Análise de categorias de gasto

✅ **Análise Inteligente**
- Dicas financeiras personalizadas
- Relatórios detalhados
- Comparativo entre bancos
- Previsão de gastos

✅ **Suporte a Bancos**
- Bradesco
- Itaú
- Santander
- Caixa
- Nubank
- E mais...

## 🚀 Instalação

### Requisitos
- Python 3.10+
- Tkinter (geralmente incluído com Python)

### Setup Rápido

```bash
# Clone o repositório
git clone https://github.com/ricardomayrinck/Aplicartao.git
cd Aplicartao

# Crie um virtual environment
python -m venv venv

# Ative
# Windows:
venv\Scripts\activate
# Linux/Mac:
source venv/bin/activate

# Instale dependências
pip install -r requirements.txt

# Execute
python Cartao_GUI.py
```

## 📁 Estrutura

```
Aplicartão/
├── Cartao_GUI.py              # Aplicação principal
├── pdf_viewer.py              # Visualizador de PDFs
├── pdf_import.py              # Importador de faturas PDF
├── dicas_financeiras.py       # Sistema de dicas IA
├── cartao_dados.json          # Base de dados (JSON)
├── bancos_brasil.json         # Configurações de bancos
├── friendly_names.json        # Nomes amigáveis
├── cartao_metrics.json        # Métricas calculadas
├── README.md                  # Este arquivo
├── requirements.txt           # Dependências
└── LICENSE                    # MIT License
```

## 🔧 Uso

### Adicionar um Cartão
1. Clique em "Novo Cartão"
2. Selecione o banco
3. Preencha os dados
4. Salve

### Importar Fatura PDF
1. Clique em "Importar PDF"
2. Selecione a fatura
3. Confirme os dados extraídos
4. Processe

### Ver Análises
- Dashboard principal mostra resumo
- Gráficos de gastos por categoria
- Comparativo com meses anteriores
- Recomendações de economia

## 📊 Exemplo de Dados

```json
{
  "cartoes": [
    {
      "nome": "Bradesco Gold",
      "banco": "Bradesco",
      "limite": 10000,
      "utilizado": 3500,
      "melhor_dia": 10,
      "vencimento": 25,
      "status": "ativo"
    }
  ]
}
```

## 🎨 Recursos Visuais

- Interface Tkinter profissional
- Gráficos interativos (pizza, barras)
- Temas claro/escuro
- Responsivo em diferentes resoluções

## ⚙️ Configuração

Editar `bancos_brasil.json` para adicionar novos bancos:

```json
{
  "novo_banco": {
    "nome": "Novo Banco",
    "sigla": "NB",
    "color": "#FF0000",
    "logos": ["logo.png"]
  }
}
```

## 📈 Métricas Suportadas

- Total gasto por período
- Gasto médio mensal
- Maior transação
- Categoria mais cara
- Tendência de gastos
- Comparativo com meses anteriores

## 🤖 Dicas Financeiras

Análise inteligente baseada em:
- Padrão de gastos
- Percentual de utilização de limite
- Períodos de maior gasto
- Categorias problemáticas

## 📱 Suporte a PDF

Extração automática de:
- Data da transação
- Descrição do gasto
- Valor
- Categoria

Bancos suportados para import automático:
- Bradesco
- Itaú
- Santander

## 🔒 Privacidade

⚠️ **Importante:**
- Dados são armazenados localmente em JSON
- Nenhuma transmissão de dados na nuvem
- Recomenda-se backup regular dos arquivos
- Arquivo cartao_dados.json contém informações sensíveis

## 🐛 Problemas Conhecidos

- [ ] Importação PDF não funciona com certos formatos
- [ ] Alguns bancos ainda não têm template automático
- [ ] Interface pode ficar lenta com > 10.000 transações

## 📞 Suporte & Contribuição

Veja `CONTRIBUTING.md` para contribuir ao projeto.

---

**Versão:** 1.0  
**Data:** Dezembro 2025  
**Licença:** MIT
