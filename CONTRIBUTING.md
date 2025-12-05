# Contributing to Aplicartão

Obrigado por se interessar em contribuir para o Aplicartão! Este documento fornece diretrizes e instruções.

## Como Reportar Bugs

Se encontrar um bug, abra uma issue descrevendo:
- **Versão do Python** que você está usando
- **Sistema operacional**
- **Passos para reproduzir**
- **Comportamento esperado** vs **comportamento atual**
- **Logs ou capturas de tela**

## Sugerir Melhorias

Sugestões de novas features são bem-vindas! Descreva:
- **O problema que a feature resolve**
- **Sua solução proposta**
- **Exemplos de como seria usada**
- **Possíveis alternativas**

## Enviar um Pull Request

1. **Fork o repositório**
2. **Crie uma branch** para sua feature (`git checkout -b feature/NovaBanco`)
3. **Commit suas mudanças** (`git commit -m 'Add support for new bank'`)
4. **Push para a branch** (`git push origin feature/NovaBanco`)
5. **Abra um Pull Request**

## Padrões de Código

### Python Style Guide - PEP 8

```python
# Bom
def calcular_gasto_total(transacoes):
    """Calcula o total de gastos nas transações."""
    return sum(t['valor'] for t in transacoes if t['valor'] > 0)

# Evitar
def calc(trans):
    return sum([t['v'] for t in trans])
```

### Docstrings

```python
def importar_pdf_bradesco(arquivo_pdf):
    """
    Importa faturas PDF do Bradesco.
    
    Args:
        arquivo_pdf (str): Caminho do arquivo PDF
    
    Returns:
        list: Lista de transações extraídas
        
    Raises:
        FileNotFoundError: Se arquivo não existir
        ValueError: Se PDF não for válido
    """
    pass
```

### Commits

- Use mensagens descritivas em português
- Exemplo: `Add support for Nubank import`, `Fix PDF extraction bug`

## Estrutura do Projeto

```
Aplicartão/
├── Cartao_GUI.py           # Interface principal
├── pdf_import.py           # Importação de PDFs
├── pdf_viewer.py           # Visualização de PDFs
├── dicas_financeiras.py    # Análise e sugestões
├── cartao_dados.json       # Base de dados
├── bancos_brasil.json      # Config de bancos
└── friendly_names.json     # Mapeamento de nomes
```

## Módulos Principais

### `Cartao_GUI.py`
- Classe principal de interface
- Métodos: `_criar_menu()`, `_criar_graficos()`, `_atualizar_dashboard()`

### `pdf_import.py`
- Extração de transações de PDFs
- Suporte para diferentes templates de banco

### `dicas_financeiras.py`
- Análise de padrão de gastos
- Geração de dicas personalizadas

### `pdf_viewer.py`
- Visualização integrada de PDFs
- Preview de importação

## Adicionando Suporte a Novo Banco

1. Editar `bancos_brasil.json`:
```json
{
  "meu_banco": {
    "nome": "Meu Banco",
    "sigla": "MB",
    "color": "#0000FF"
  }
}
```

2. Criar função em `pdf_import.py`:
```python
def extrair_meu_banco(pdf_path):
    """Extrai dados do Meu Banco"""
    # Implementação
    pass
```

3. Testar com faturas reais

4. Documentar formato esperado

## Testes

```bash
# Executar testes
python -m unittest discover -s tests -p 'test_*.py'

# Verificar sintaxe
python -m py_compile Cartao_GUI.py
```

## Questões?

Abra uma issue ou consulte a documentação no GitHub.

---

**Obrigado por contribuir!** 🚀
