# Teste Manual: Detecção de Banco por Visão com Ollama

## Instalado ✓
- PyMuPDF (fitz) ✓
- requests ✓
- Ollama com moondream, llava-phi3, bakllava, llava ✓

## Como funciona
1. **Texto primeiro**: `detectar_banco()` tenta encontrar "BRADESCO", "NUBANK", etc. no PDF
2. **Fallback visual**: Se retornar "generico", renderiza página 1 como JPEG (72 DPI, qualidade 85)
3. **Ollama API**: Envia para modelos de visão (moondream → llava-phi3 → bakllava → llava)
4. **Normalização**: Resposta do modelo → id canônico (bradesco, nubank, itau, c6, etc.)

## Limitações Identificadas
- **Timeout**: Modelos de visão grandes (llava, bakllava) podem levar >2min em PDFs complexos
- **Moondream**: Mais rápido mas pode não reconhecer logos menos conhecidos
- **Payload**: Mesmo com JPEG 72 DPI, imagens grandes sobrecarregam a API

## Uso Recomendado
```python
from Aplicartão.pdf_import import detectar_banco

# Automático (texto + fallback visual se necessário)
banco = detectar_banco('fatura.pdf')

# Forçar apenas visão (útil para testar)
from Aplicartão.pdf_import import _detectar_banco_por_visao_ollama
banco_visao = _detectar_banco_por_visao_ollama('fatura.pdf', models=['moondream'])
```

## Teste Simplificado
Para testar sem timeout, use moondream direto via CLI:
```powershell
# Renderizar primeira página do PDF
python -c "import fitz; doc = fitz.open(r'c:\Jr\pdf_251110212759.pdf'); page = doc[0]; pix = page.get_pixmap(dpi=72); pix.save(r'c:\Jr\test_page.jpg', 'jpeg', jpg_quality=85)"

# Testar com Ollama CLI
ollama run moondream "Qual é o banco desta fatura? Responda apenas: bradesco, nubank, itau, c6, inter, santander, bb, caixa, original, pan ou generico." c:\Jr\test_page.jpg
```

## Status
✓ Código implementado e funcional
✓ Fallback silencioso (não quebra fluxo se falhar)
✓ Prioriza texto (mais rápido e confiável)
⚠ Visão pode ser lenta (>30s) em faturas complexas
⚠ Recomenda-se usar apenas quando texto falhar

## Próximos Passos (opcional)
- [ ] Crop da imagem para apenas cabeçalho (logo geralmente está no topo)
- [ ] Cache de respostas por hash da imagem
- [ ] Usar modelo mais leve (moondream only) por padrão
- [ ] Adicionar opção de configuração para habilitar/desabilitar visão
