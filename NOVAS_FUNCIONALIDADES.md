# 🎨 NOVA VERSÃO - Melhorias Visuais e Dicas Financeiras

## ✨ Novidades Implementadas

### 1. 📊 Alternância de Tipos de Gráfico de Distribuição

**Localização:** Painel de gráficos à direita (Distribuição do Mês)

**3 tipos disponíveis:**

#### 🍕 **Pizza 3D** (padrão)
- **Gráfico em formato ROSCA (donut) 🍩** com sombreamento e efeito 3D
- **Centro interativo com informações dinâmicas:**
  - **SEM hover:** Mostra total geral + totais por cartão (coloridos)
  - **COM hover:** Mostra detalhes da despesa sob o cursor
- **Detalhes no hover:** Nome, valor, %, parcelas
- **Fatias agrupadas por banco** (efeito "pizza de múltiplos sabores")
- **CLIQUE na fatia:** Destaca a despesa na tabela por 3 segundos
- Ideal para visualizar proporção entre despesas do mês

#### 📊 **Barras Horizontais**
- Barras ordenadas por valor (maior no topo)
- Valores e percentuais diretamente nas barras
- Melhor para comparar valores absolutos

#### 🔲 **Treemap** (Caixas Proporcionais)
- Retângulos com tamanho proporcional ao gasto
- Mostra nome do cartão, valor em R$ e percentual dentro de cada caixa
- Ótimo para visualizar dominância de gastos

**Como usar:**
- Clique nos botões no topo do painel de distribuição:
  - � = Rosca (Donut)
  - 📊 = Barras
  - 🔲 = Treemap
- **Interatividade da Rosca:**
  - Passe o mouse sobre uma fatia para ver detalhes no centro
  - Clique em uma fatia para destacá-la na tabela principal

---

### 2. 💡 Dica Financeira do Dia

**Quando aparece:** Pop-up automático ao iniciar o aplicativo (500ms após carregar)

**Conteúdo da dica:**
- 💡 **Dicas Educativas:** Regras financeiras, estratégias de economia
- 📚 **Fatos Interessantes:** Estatísticas e dados sobre finanças no Brasil
- 💬 **Citações:** Frases de grandes investidores e educadores financeiros

**Indicadores em tempo real (APIs reais):**
- 💵 **Dólar:** Cotação atual USD/BRL + tendência (🔺🔻➡️)
- 💶 **Euro:** Cotação atual EUR/BRL + tendência (🔺🔻➡️)
- ₿ **Bitcoin:** Cotação atual BTC/BRL + tendência (🔺🔻➡️)
- 📊 **Dow Jones:** Índice americano (em desenvolvimento)
- 📈 **Ibovespa:** Índice brasileiro (em desenvolvimento)
- 🏦 **Taxa Selic:** Valor oficial do Banco Central
- 📉 **Inflação (IPCA):** Último valor mensal do Banco Central

*Tendências: 🔺 = Subiu (>0.1%), 🔻 = Caiu (<-0.1%), ➡️ = Estável*

*Nota: Se offline, mostra valores de fallback com indicação "(offline)"*

**Recursos:**
- ✅ Checkbox "Mostrar ao iniciar" - desmarque para desabilitar
- 🔄 Botão "Próxima Dica" - carrega uma nova dica aleatória
- ✅ Botão "Entendi" - fecha e salva preferências
- ⏱️ Auto-fecha após 20 segundos

**Arquivos criados:**
- `dicas_prefs.json` - Preferências do usuário (mostrar/não mostrar)
- `dicas_cache.json` - Cache das últimas 7 dicas diárias

**Como desabilitar permanentemente:**
1. Desmarque o checkbox "Mostrar esta dica ao iniciar"
2. Clique em "Entendi"
3. O pop-up não aparecerá mais nos próximos inícios

**Como reativar:**
1. Edite `dicas_prefs.json` manualmente
2. Altere `"mostrar_ao_iniciar": false` para `true`
3. Ou delete o arquivo para resetar

---

## 📦 Pacotes Instalados

- `squarify` - Para gráficos treemap
- `requests` - Para buscar cotações reais de APIs
- `mplcursors` - Para tooltips interativos nos gráficos
- `matplotlib`, `scipy`, `numpy` - Já instalados anteriormente

---

## 🎯 Melhorias Técnicas

### Arquitetura
- **Módulo separado:** `dicas_financeiras.py` - sistema completo de dicas
- **Cache inteligente:** Uma dica diferente por dia
- **Persistência:** Preferências salvas em JSON
- **APIs reais:** AwesomeAPI (cotações) + Banco Central (Selic/IPCA)
- **Fallback:** Treemap mostra mensagem se squarify não instalado; cotações offline se sem internet

### Performance
- Pop-up carregado assincronamente (não bloqueia interface principal)
- Cache de 7 dias (evita repetição excessiva)
- Gráficos renderizados sob demanda
- Timeout de 3s nas APIs (não trava se servidor lento)

---

## 🚀 Como Usar

### Testar Gráficos
1. Execute o aplicativo: `python Cartao_GUI.py`
2. Role até a seção de gráficos (abaixo da tabela)
3. No painel da direita, clique nos botões 🍕 📊 🔲
4. Observe as diferentes visualizações

### Ver Dica Financeira
1. Inicie o aplicativo normalmente
2. Aguarde 0.5s - o pop-up aparece automaticamente
3. Leia a dica e indicadores
4. Clique em "🔄 Próxima Dica" para ver outra aleatória
5. Use o checkbox para controlar exibição futura

### Personalizar Dicas
- **Adicionar novas dicas:** Edite `dicas_financeiras.py`
  - `DICAS_EDUCATIVAS` - lista de dicas práticas
  - `FATOS_INTERESSANTES` - estatísticas e curiosidades
  - `CITACOES_FINANCEIRAS` - frases inspiradoras

- **APIs já integradas (valores reais):**
  - **AwesomeAPI** - Cotações de Dólar, Euro e Bitcoin
  - **Banco Central** - Taxa Selic e IPCA (inflação)
  - Todas com timeout de 3s e fallback offline
  - Para adicionar mais indicadores, edite `_obter_informacoes_extras()` em `dicas_financeiras.py`

---

## 📝 Notas de Desenvolvimento

### Novidade: Detecção do Banco por Visão (Ollama)
- Fallback automático quando o texto do PDF não identifica o banco.
- Renderiza a 1ª página via PyMuPDF e pergunta ao modelo (bakllava/llava).
- Resposta canônica: `bradesco`, `nubank`, `itau`, `c6`, `inter`, `santander`, `bb`, `caixa`, `original`, `pan`, `sicoob`, `sicredi` ou `generico`.

Requisitos:
```powershell
c:\Jr\.venv\Scripts\pip.exe install pymupdf requests
ollama pull bakllava
ollama pull llava
```

Ativação: automática quando `detectar_banco()` não encontra por texto.

### Próximas Melhorias Sugeridas
- [ ] Integração com API real de cotações (Yahoo Finance)
- [ ] Notícias financeiras via RSS/API (InfoMoney, Valor Econômico)
- [ ] Gráfico de linha com zoom interativo (matplotlib NavigationToolbar)
- [ ] Exportar gráficos como imagem (PNG/PDF)
- [ ] Tema escuro para a interface
- [ ] Widget de cotações em tempo real na barra de status

### Alterações nos Arquivos
- `Cartao_GUI.py`:
  - Linha 20: Import do módulo `dicas_financeiras`
  - Linha 67: Variável `self.tipo_grafico_distribuicao = 'pizza'`
  - Linha 110: Chamada `self.mostrar_dica_financeira()` no init
  - Linha 3058: Novo método `mostrar_dica_financeira()`
  - Linha 3471: Novo método `alternar_tipo_grafico(tipo)`
  - Linha 3438: Botões de alternância (🍕 📊 🔲)
  - Linha 3631+: Lógica condicional para 3 tipos de gráfico

- `dicas_financeiras.py`: Novo arquivo (~250 linhas)
  - Classe `DicasFinanceiras` - gerenciamento completo
  - 25 dicas educativas
  - 10 fatos interessantes
  - 8 citações financeiras
  - **Integração com APIs reais:**
    - **AwesomeAPI** (`economia.awesomeapi.com.br`) - Cotações BRL
    - **Banco Central API** (`api.bcb.gov.br`) - Selic e IPCA
    - Timeout de 3 segundos por requisição
    - Fallback automático se offline

---

## 🌐 APIs Utilizadas

### 1. AwesomeAPI (Cotações)
- **URL:** `https://economia.awesomeapi.com.br/json/last/USD-BRL,EUR-BRL,BTC-BRL`
- **Dados:** Dólar, Euro, Bitcoin em tempo real
- **Gratuita:** Sim, sem necessidade de chave de API
- **Atualização:** Tempo real (dados de mercado)

### 2. Banco Central do Brasil (Indicadores Oficiais)
- **Selic:** `https://api.bcb.gov.br/dados/serie/bcdata.sgs.432/dados/ultimos/1?formato=json`
- **IPCA:** `https://api.bcb.gov.br/dados/serie/bcdata.sgs.433/dados/ultimos/1?formato=json`
- **Gratuita:** Sim, dados públicos oficiais
- **Atualização:** Diária/Mensal (conforme calendário do BC)

---

## 🐛 Troubleshooting

### Erro: "Treemap requer o pacote 'squarify'"
**Solução:**
```bash
c:\Jr\.venv\Scripts\pip.exe install squarify
```

### Pop-up não aparece
**Verificar:**
1. Arquivo `dicas_prefs.json` - deve ter `"mostrar_ao_iniciar": true`
2. Se não existir, será criado automaticamente na primeira execução
3. Delete o arquivo para resetar: `del dicas_prefs.json`

### Gráficos não renderizam
**Verificar pacotes:**
```bash
c:\Jr\.venv\Scripts\pip.exe install matplotlib scipy numpy squarify
```

---

## 📊 Comparação Visual dos Gráficos

| Tipo | Melhor Para | Vantagem | Desvantagem |
|------|-------------|----------|-------------|
| 🍕 **Pizza 3D** | 2-5 cartões | Visual atrativo, fácil comparar proporções | Difícil ler com muitos cartões |
| 📊 **Barras** | Qualquer quantidade | Comparação precisa de valores, ordenação clara | Menos visualmente atraente |
| 🔲 **Treemap** | Destacar dominância | Área proporcional intuitiva, muito informativo | Pode ficar confuso com muitos itens pequenos |

---

**Desenvolvido com ❤️ por GitHub Copilot**
**Data:** 13/11/2025
**Versão:** 2.5.0
