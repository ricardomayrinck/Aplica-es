# 💳 Aplicartão - Gerenciador de Cartão de Crédito

Sistema completo para gerenciar compras parceladas de múltiplos cartões de crédito, com importação automática de PDFs, gráficos interativos, dicas financeiras e indicadores de mercado.

## 📁 Estrutura do Projeto

```
Aplicartão/
├── Cartao_GUI.py              # Interface principal (Tkinter)
├── pdf_import.py              # Parser de faturas PDF + detecção de banco por visão
├── pdf_viewer.py              # Visualizador integrado com zoom/pan
├── dicas_financeiras.py       # Sistema de dicas + APIs financeiras
├── bancos_brasil.json         # Base de 50 bancos brasileiros
├── cartao_dados.json          # Dados principal (despesas e meses)
├── cartao_metrics.json        # Métricas e tendências
├── friendly_names.json        # Mapeamentos de nomes amigáveis
├── dicas_cache.json           # Cache de dicas diárias
├── dicas_prefs.json           # Preferências do usuário
├── cartao.xlsx                # Backup Excel (compatibilidade)
├── NOVAS_FUNCIONALIDADES.md   # Documentação completa
└── VISAO_BANCO_TESTE.md       # Guia de detecção por visão
```

## 🚀 Iniciar Aplicação

### Modo Normal (sem console)
```bat
Iniciar_Cartao.bat
```

### Modo Debug (com console para ver erros)
```bat
Iniciar_Cartao_DEBUG.bat
```

### Manual
```powershell
cd C:\Jr
.\.venv\Scripts\python.exe .\Aplicartão\Cartao_GUI.py
```

## ✨ Funcionalidades Principais

### 📊 Gráficos Interativos
- **Linha**: Evolução temporal com spline suavizado
- **Donut**: Centro com totais + hover para detalhes + clique destaca na tabela
- **Barras**: Ordenadas por valor
- **Treemap**: Caixas proporcionais

### 📄 Importação de PDF
- **Detecção automática** de banco (texto + visão com Ollama)
- **Parser inteligente** para Bradesco, Nubank, Itaú, C6, Inter, etc.
- **Visualizador integrado** com zoom, pan e scroll
- **Mapeamento automático** de despesas existentes
- **Suporte a senhas** em PDFs protegidos

### 💡 Dicas Financeiras
- **Popup diário** com dicas educativas, fatos e citações
- **Indicadores em tempo real**: USD, EUR, BTC, Selic, IPCA, Dow Jones, Ibovespa
- **Setas de tendência**: 🔺 subiu, 🔻 caiu, ➡️ estável
- **Cache inteligente** (7 dias)

### 💾 Armazenamento
- **JSON primário** (rápido, versionável)
- **Excel backup** (compatibilidade)
- **Sincronização automática**

## 🛠️ Requisitos

### Python 3.11+
```powershell
pip install tkinter openpyxl pandas python-dateutil matplotlib scipy numpy squarify mplcursors pdfplumber pymupdf pillow requests
```

### Ollama (opcional, para visão)
```powershell
ollama pull moondream
ollama pull llava
ollama pull bakllava
```

## 📖 Documentação Completa

Consulte os arquivos:
- `NOVAS_FUNCIONALIDADES.md` - Features, APIs, troubleshooting
- `VISAO_BANCO_TESTE.md` - Detecção por visão com Ollama

## 🎯 Próximos Passos

- [ ] Crop de imagem (só cabeçalho) para visão mais rápida
- [ ] Cache de detecção por hash de imagem
- [ ] Exportação de gráficos (PNG/PDF)
- [ ] Tema escuro
- [ ] Widget de cotações na status bar

## 📝 Notas

- **Dados**: Todos os arquivos `.json` estão em `Aplicartão/`
- **Paths**: Código usa caminhos relativos ao script
- **Backup**: Mantenha `cartao.xlsx` para compatibilidade

---

**Desenvolvido com ❤️ e GitHub Copilot**  
**Versão**: 3.0.0 (Aplicartão)  
**Data**: 16/11/2025
