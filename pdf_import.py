from __future__ import annotations
import re
import base64
import datetime as dt
from dataclasses import dataclass
from typing import List, Optional, Tuple, Tuple as _Tuple

import pdfplumber
import requests

@dataclass
class Transacao:
    data: Optional[dt.date]
    descricao: str
    valor: float
    parcelas: Optional[Tuple[int, int]] = None  # (atual, total)


DATE_PAT = re.compile(r"\b(\d{2})/(\d{2})\b")  # dd/mm without year
PARC_PAT = re.compile(r"\b(\d{1,2})\s*/\s*(\d{1,2})\b")  # ex: 3/10
# e.g. "Parcela 3 de 10" (com ou sem maiúsculas)
PARC2_PAT = re.compile(r"(?i)\bParcela\s+(\d{1,2})\s+de\s+(\d{1,2})\b")
VAL_PAT = re.compile(r"([+-]?)\s*(\d{1,3}(?:[\.\s]\d{3})*|\d+),(\d{2})\b")  # BRL format


def parse_fatura_bradesco(pdf_path: str, ano_referencia: Optional[int] = None, password: Optional[str] = None) -> List[Transacao]:
    """
    Parser específico para faturas do Bradesco.
    Formato: Data Histórico [Parcela] Cidade Valor
    Ex: 09/05 OTICA VISUS 06/06 PETROPOLIS 166,67
    """
    if ano_referencia is None:
        ano_referencia = dt.datetime.now().year
    
    transacoes = []
    
    try:
        with pdfplumber.open(pdf_path, password=password) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if not text:
                    continue
                
                lines = text.split('\n')
                for line in lines:
                    # Linha deve começar com data (dd/mm)
                    if not DATE_PAT.match(line.strip()):
                        continue
                    
                    # Ignorar linhas de totais, pagamentos, limites, IOF, juros
                    upper_line = line.upper()
                    skip_keywords = [
                        'TOTAL', 'PAG ', 'SALDO', 'CREDITO', 'DEBITO', 
                        'LIMITE', 'DISPONIVEL', 'UTILIZADO', 'RESUMO',
                        'IOF', 'JUROS', 'MULTA', 'MORA', 'TARIFA',
                        'ANUIDADE', 'SEGURO', 'TAXA', 'ENCARGO',
                        'ANTERIOR', 'ATUAL', 'PROXIMO', 'VENCIMENTO',
                        'PAGAMENTO MINIMO', 'FECHAMENTO'
                    ]
                    if any(x in upper_line for x in skip_keywords):
                        continue
                    
                    # Tentar extrair valor (primeiro valor válido da linha, não o último)
                    # Usar regex findall para pegar todos os valores
                    all_valores = list(VAL_PAT.finditer(line))
                    if not all_valores:
                        continue
                    
                    # Filtrar valores absurdos (limites de crédito) e pegar o primeiro razoável
                    valor = None
                    for vm in all_valores:
                        sign = -1.0 if vm.group(1) == '-' else 1.0
                        inteiro = vm.group(2).replace('.', '').replace(' ', '')
                        cent = vm.group(3)
                        try:
                            v = sign * float(f"{inteiro}.{cent}")
                            # Ignorar valores muito altos (limites) ou muito baixos
                            if 0.50 <= abs(v) < 50000:
                                valor = v
                                break  # Pegar o primeiro valor razoável
                        except:
                            continue
                    
                    if valor is None or valor == 0:
                        continue
                    
                    # Extrair data (primeira ocorrência)
                    data = _parse_date(line, ano_referencia)
                    
                    # Extrair parcelas (segunda ocorrência de dd/dd se houver)
                    parcelas = None
                    all_dates = list(DATE_PAT.finditer(line))
                    if len(all_dates) >= 2:
                        # Segunda "data" é na verdade parcelas
                        parc_match = all_dates[1]
                        try:
                            atual = int(parc_match.group(1))
                            total = int(parc_match.group(2))
                            if atual <= total and total <= 99:  # validação básica
                                parcelas = (atual, total)
                        except:
                            pass
                    
                    # Extrair descrição: texto entre primeira data e cidade/valor
                    # Remove a primeira data
                    desc_line = DATE_PAT.sub('', line, count=1).strip()
                    # Remove a parcela se houver
                    if parcelas:
                        desc_line = DATE_PAT.sub('', desc_line, count=1).strip()
                    
                    # Remove valor (primeiro valor encontrado)
                    desc_line = VAL_PAT.sub('', desc_line, count=1).strip()
                    
                    # A descrição geralmente é a primeira parte significativa
                    # Procurar pela cidade (geralmente é a última palavra em maiúsculas antes de números)
                    parts = desc_line.split()
                    descricao = []
                    
                    # Pegar todas as palavras até encontrar uma que pareça ser cidade
                    # (palavra longa em maiúsculas após algum texto)
                    for i, part in enumerate(parts):
                        # Se encontrar palavra toda maiúscula e longa após algum conteúdo, pode ser cidade
                        if i > 1 and part.isupper() and len(part) >= 4 and not part.startswith('*'):
                            # Verificar se não é parte da descrição (ex: VISA, MASTER)
                            if part not in ['VISA', 'MASTER', 'ELO']:
                                break
                        descricao.append(part)
                    
                    descricao_final = ' '.join(descricao).strip()
                    if not descricao_final:
                        descricao_final = "Compra"
                    
                    # Limitar tamanho da descrição
                    if len(descricao_final) > 50:
                        descricao_final = descricao_final[:47] + "..."
                    
                    transacoes.append(Transacao(
                        data=data,
                        descricao=descricao_final,
                        valor=valor,
                        parcelas=parcelas
                    ))
    
    except Exception as e:
        print(f"Erro ao parsear PDF Bradesco: {e}")
        return []
    
    # Remover duplicatas (mesma data, descrição e valor)
    seen = set()
    unique = []
    for t in transacoes:
        key = (t.data, t.descricao, t.valor, t.parcelas)
        if key not in seen:
            seen.add(key)
            unique.append(t)
    
    return unique


def _parse_valor(text: str) -> Optional[float]:
    """
    Extrai valor monetário da linha. Prefere valores mais próximos da descrição,
    evitando valores que parecem ser limites ou saldos (geralmente maiores que R$ 10.000).
    """
    matches = list(VAL_PAT.finditer(text))
    if not matches:
        return None
    
    # Se houver apenas 1 valor, usar ele
    if len(matches) == 1:
        m = matches[0]
        sign = -1.0 if m.group(1) == '-' else 1.0
        inteiro = m.group(2).replace('.', '').replace(' ', '')
        cent = m.group(3)
        try:
            return sign * float(f"{inteiro}.{cent}")
        except Exception:
            return None
    
    # Se houver múltiplos valores, preferir:
    # 1. O primeiro valor (geralmente é o da compra)
    # 2. Ignorar valores muito altos (> 10.000 geralmente são limites/saldos)
    valores = []
    for m in matches:
        sign = -1.0 if m.group(1) == '-' else 1.0
        inteiro = m.group(2).replace('.', '').replace(' ', '')
        cent = m.group(3)
        try:
            val = sign * float(f"{inteiro}.{cent}")
            # Filtrar valores absurdos (limites de crédito)
            if abs(val) < 50000:  # limites geralmente são > 10k, mas ser conservador
                valores.append((m.start(), val))
        except Exception:
            continue
    
    if not valores:
        return None
    
    # Estratégia: pegar o primeiro valor "razoável" (não o último)
    # Valores de compra costumam vir primeiro, limites/saldos vêm no fim
    return valores[0][1]


def _parse_date(text: str, fallback_year: int) -> Optional[dt.date]:
    md = DATE_PAT.search(text)
    if not md:
        return None
    d, m = int(md.group(1)), int(md.group(2))
    y = fallback_year
    try:
        return dt.date(y, m, d)
    except Exception:
        return None


def _parse_parcelas(text: str) -> Optional[Tuple[int, int]]:
    # dd/dd
    mp = PARC_PAT.search(text)
    if mp:
        try:
            a, t = int(mp.group(1)), int(mp.group(2))
            if 1 <= a <= t <= 99:
                return a, t
        except Exception:
            pass
    # "Parcela a de t"
    mp2 = PARC2_PAT.search(text)
    if mp2:
        try:
            a, t = int(mp2.group(1)), int(mp2.group(2))
            if 1 <= a <= t <= 99:
                return a, t
        except Exception:
            pass
    return None


def detectar_banco(pdf_path: str, password: Optional[str] = None) -> str:
    """
    Detecta o banco emissor da fatura analisando o conteúdo.
    Retorna: 'bradesco', 'nubank', 'itau', etc. ou 'generico'
    """
    try:
        with pdfplumber.open(pdf_path, password=password) as pdf:
            # Verificar primeiras páginas
            text = ""
            for i, page in enumerate(pdf.pages[:2]):  # Só primeiras 2 páginas
                text += page.extract_text() or ""
            
            text_upper = text.upper()
            
            # Bradesco
            if 'BRADESCO' in text_upper or 'BANCO BRADESCO' in text_upper:
                return 'bradesco'
            
            # Nubank
            if 'NUBANK' in text_upper or 'NU PAGAMENTOS' in text_upper:
                return 'nubank'
            
            # Itaú
            if 'ITAU' in text_upper or 'ITAÚ' in text_upper:
                return 'itau'
            
            # C6
            if 'C6 BANK' in text_upper or 'BANCO C6' in text_upper:
                return 'c6'
            
            # Inter
            if 'BANCO INTER' in text_upper or 'INTER BANK' in text_upper:
                return 'inter'
    
    except Exception as e:
        print(f"Erro ao detectar banco: {e}")
    
    # Fallback por visão com Ollama (LLaVA / BakLLaVA)
    try:
        banco_visao = _detectar_banco_por_visao_ollama(pdf_path, password=password)
        return banco_visao
    except Exception as e:
        # Falha silenciosa do fallback visual para não quebrar fluxo
        print(f"Fallback visão indisponível: {e}")
        return 'generico'


def detectar_banco_e_cartao(pdf_path: str, password: Optional[str] = None) -> _Tuple[str, Optional[str]]:
    """
    Detecta o banco emissor e tenta extrair um identificador do cartão (ex: últimos 4 dígitos).
    Retorna (banco, last4) onde last4 é uma string com 4 dígitos se encontrado.
    """
    banco = detectar_banco(pdf_path, password=password)
    last4: Optional[str] = None
    try:
        with pdfplumber.open(pdf_path, password=password) as pdf:
            text = ""
            for page in pdf.pages[:3]:  # analisar primeiras páginas
                try:
                    t = page.extract_text() or ""
                except Exception:
                    t = ""
                if not t:
                    continue
                text += "\n" + t
            # Procurar linhas com palavras-chave de cartão
            candidates = []
            for line in text.splitlines():
                up = line.upper()
                if any(k in up for k in [
                    'CARTAO', 'CARTÃO', 'NUMERO DO CARTAO', 'NÚMERO DO CARTÃO',
                    'CARTAO FINAL', 'CARTÃO FINAL', 'Nº DO CARTÃO', 'NUMERO CARTAO'
                ]):
                    candidates.append(line)
            # Tentar extrair últimos 4 dígitos nas linhas candidatas
            for cand in candidates:
                # padrões comuns: XXXX XXXX 1234, **** **** 1234, xxxxxx1234, final 1234
                m = re.search(r"(?:\*|X|x){2,}[\sXx\*]*([0-9]{4})\b", cand)
                if not m:
                    # buscar explicitamente por "final 1234"
                    m = re.search(r"FINAL\s*([0-9]{4})\b", cand, flags=re.IGNORECASE)
                if not m:
                    # último bloco de 4 dígitos na linha (evitar anos 2025 filtrando por palavra-chave previamente)
                    m = re.search(r"([0-9]{4})\b", cand)
                if m:
                    last4 = m.group(1)
                    break
    except Exception:
        pass
    return banco, last4


def parse_fatura_generica(pdf_path: str, ano_referencia: Optional[int] = None, password: Optional[str] = None) -> List[Transacao]:
    """
    Parser principal que detecta o banco e usa o parser apropriado.
    """
    if ano_referencia is None:
        ano_referencia = dt.datetime.now().year
    
    # Detectar banco
    banco = detectar_banco(pdf_path, password=password)
    print(f"Banco detectado: {banco}")
    
    # Usar parser específico se disponível
    if banco == 'bradesco':
        return parse_fatura_bradesco(pdf_path, ano_referencia, password=password)
    else:
        # Usar parser genérico
        return _parse_fatura_generica_fallback(pdf_path, ano_referencia, password=password)


def _parse_fatura_generica_fallback(pdf_path: str, ano_referencia: int, password: Optional[str] = None) -> List[Transacao]:
    """
    Extrai transações de uma fatura PDF genérica usando heurísticas de texto.
    Retorna lista de Transacao(data, descricao, valor, parcelas).
    Limitações: cada banco tem layout específico, mas isso cobre casos comuns.
    """
    transacoes: List[Transacao] = []
    ano = ano_referencia or dt.date.today().year

    with pdfplumber.open(pdf_path, password=password) as pdf:
        for page in pdf.pages:
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""
            if not text:
                # fallback: try tables
                try:
                    tables = page.extract_tables() or []
                    for tb in tables:
                        for row in tb:
                            line = " ".join([c for c in row if c])
                            _parse_line(line, transacoes, ano)
                except Exception:
                    pass
            else:
                # Iterate per line
                for line in text.splitlines():
                    line = line.strip()
                    if not line:
                        continue
                    _parse_line(line, transacoes, ano)

    # Dedup naive by (data, descricao, valor)
    seen = set()
    uniq: List[Transacao] = []
    for t in transacoes:
        key = (t.data, t.descricao.lower(), round(t.valor, 2))
        if key in seen:
            continue
        seen.add(key)
        uniq.append(t)
    return uniq


def _parse_line(line: str, acc: List[Transacao], ano: int) -> None:
    """
    Analisa uma linha de fatura e extrai transação se for válida.
    Usa heurísticas para filtrar linhas que não são compras reais.
    """
    # Ignorar linhas muito curtas
    if len(line.strip()) < 10:
        return
    
    # Ignorar linhas de cabeçalho/rodapé/totalizadores
    low = line.lower()
    # Palavras que desqualificam a linha como transação
    disqualifiers = [
        "total", "pagamento", "vencimento", "fatura", 
        "limite", "saldo", "resumo", "encargos", "juros",
        "multa", "taxa", "anuidade", "credito disponivel",
        "utilizado", "disponivel", "melhor data", "compra",
        "pag.", "pag ", "anterior", "atual", "proximo"
    ]
    
    # Se contém desqualificadores E não tem data/parcela clara, ignorar
    has_disqual = any(w in low for w in disqualifiers)
    has_date = DATE_PAT.search(line) is not None
    has_parc = ("parcela" in low) or PARC_PAT.search(line) is not None
    
    # Linhas com disqualificadores só são aceitas se tiverem data OU parcela
    if has_disqual and not (has_date or has_parc):
        return
    
    # Tentar extrair valor
    valor = _parse_valor(line)
    if valor is None:
        return
    
    # Valores muito pequenos ou zero provavelmente não são compras
    if abs(valor) < 0.50:
        return
    
    # Extrair data e parcelas
    data = _parse_date(line, ano)
    parcelas = _parse_parcelas(line)
    
    # Construir descrição: remover data, parcelas e valores
    desc = line
    desc = DATE_PAT.sub("", desc).strip()
    desc = PARC2_PAT.sub("", desc).strip()
    desc = PARC_PAT.sub("", desc).strip()
    desc = VAL_PAT.sub("", desc).strip()
    
    # Limpar espaços extras
    desc = re.sub(r"\s{2,}", " ", desc).strip()
    
    # Se a descrição ficou vazia ou muito curta, usar identificador genérico
    if len(desc) < 3:
        if parcelas:
            desc = f"Compra {parcelas[0]}/{parcelas[1]}"
        else:
            desc = "Compra"
    
    # Limitar tamanho
    if len(desc) > 60:
        desc = desc[:57] + "..."
    
    acc.append(Transacao(data=data, descricao=desc, valor=valor, parcelas=parcelas))


# ====== Suporte de Visão: detecção de banco via Ollama (LLaVA / BakLLaVA) ======

def _load_bancos_json() -> dict:
    """Carrega lista de bancos do arquivo JSON."""
    try:
        import os
        json_path = os.path.join(os.path.dirname(__file__), 'bancos_brasil.json')
        with open(json_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {'bancos': []}

_BANCOS_DATA = _load_bancos_json()

_BANK_NORMALIZE = {
    # ids canônicos -> si mesmos
    'bradesco': 'bradesco',
    'nubank': 'nubank',
    'itau': 'itau',
    'c6': 'c6',
    'inter': 'inter',
    'santander': 'santander',
    'bb': 'bb',  # Banco do Brasil
    'caixa': 'caixa',
    'original': 'original',
    'pan': 'pan',
    'sicoob': 'sicoob',
    'sicredi': 'sicredi',
    'generico': 'generico',
}

_BANK_ALIASES = {
    # Bradesco
    'banco bradesco': 'bradesco', 'bradesco': 'bradesco',
    # Nubank
    'nubank': 'nubank', 'nu pagamentos': 'nubank', 'nu bank': 'nubank', 'nu': 'nubank',
    # Itaú
    'itau': 'itau', 'itaú': 'itau', 'banco itau': 'itau', 'banco itaú': 'itau',
    # C6
    'c6 bank': 'c6', 'banco c6': 'c6', 'c6': 'c6',
    # Inter
    'banco inter': 'inter', 'inter': 'inter',
    # Santander
    'santander': 'santander', 'banco santander': 'santander',
    # Banco do Brasil
    'banco do brasil': 'bb', 'bb': 'bb',
    # Caixa Econômica
    'caixa': 'caixa', 'caixa economica': 'caixa', 'caixa econômica': 'caixa',
    # Original
    'original': 'original', 'banco original': 'original',
    # Pan
    'pan': 'pan', 'banco pan': 'pan',
    # Cooperativas
    'sicoob': 'sicoob', 'sicredi': 'sicredi',
}


def _normalize_bank_id(text: str) -> str:
    if not text:
        return 'generico'
    s = (text or '').strip().lower()
    # manter apenas letras / dígitos básicos
    s = re.sub(r"[^0-9a-zà-ú\s]", "", s)
    s = ' '.join(s.split())
    if s in _BANK_NORMALIZE:
        return _BANK_NORMALIZE[s]
    if s in _BANK_ALIASES:
        return _BANK_ALIASES[s]
    # heurísticas simples
    if 'bradesco' in s:
        return 'bradesco'
    if 'nubank' in s or s.startswith('nu'):
        return 'nubank'
    if 'ita' in s:  # itau / itaú
        return 'itau'
    if 'c6' in s:
        return 'c6'
    if 'inter' in s:
        return 'inter'
    if 'santander' in s:
        return 'santander'
    if 'banco do brasil' in s or s == 'bb':
        return 'bb'
    if 'caixa' in s:
        return 'caixa'
    if 'original' in s:
        return 'original'
    if 'sicredi' in s:
        return 'sicredi'
    if 'sicoob' in s:
        return 'sicoob'
    if 'pan' in s:
        return 'pan'
    return 'generico'


def _render_pdf_first_page_image_bytes(pdf_path: str, password: Optional[str] = None, 
                                        format: str = 'jpeg', quality: int = 85) -> Optional[bytes]:
    """Renderiza a primeira página do PDF como imagem em bytes usando PyMuPDF.
    Retorna None se PyMuPDF não estiver instalado ou se falhar.
    format: 'png' ou 'jpeg' (jpeg é mais compacto)
    quality: 1-100 para JPEG (85 = boa qualidade, tamanho razoável)
    """
    try:
        import fitz  # PyMuPDF
    except Exception:
        return None

    try:
        doc = fitz.open(pdf_path)
        if doc.needs_pass and password:
            if not doc.authenticate(password):
                return None
        if doc.page_count == 0:
            return None
        page = doc.load_page(0)
        # DPI ~ 72 para logos (suficiente, menor payload)
        pix = page.get_pixmap(dpi=72)
        if format.lower() == 'jpeg':
            img_bytes = pix.tobytes("jpeg", jpg_quality=quality)
        else:
            img_bytes = pix.tobytes("png")
        return img_bytes
    except Exception:
        return None


def _ollama_generate_vision_b64(model: str, img_b64: str, prompt: str, endpoint: str = "http://localhost:11434") -> Optional[str]:
    url = endpoint.rstrip('/') + "/api/generate"
    payload = {
        "model": model,
        "prompt": prompt,
        "images": [img_b64],
        "stream": False,
    }
    try:
        r = requests.post(url, json=payload, timeout=120)  # Vision models são mais lentos
        r.raise_for_status()
        data = r.json()
        return (data.get("response") or "").strip()
    except Exception as e:
        print(f"Erro Ollama {model}: {e}")
        return None


def _detectar_banco_por_visao_ollama(pdf_path: str, password: Optional[str] = None,
                                     models: Optional[List[str]] = None,
                                     endpoint: str = "http://localhost:11434") -> str:
    """Tenta identificar o banco via visão usando modelos do Ollama.
    Testa sequencialmente em models (ex.: ["moondream", "bakllava", "llava"]).
    Retorna id canônico do banco ou 'generico'.
    """
    # Usar JPEG para menor payload (logos ainda ficam claros)
    img_bytes = _render_pdf_first_page_image_bytes(pdf_path, password=password, 
                                                    format='jpeg', quality=85)
    if not img_bytes:
        return 'generico'

    img_b64 = base64.b64encode(img_bytes).decode('ascii')
    if not models:
        # moondream é menor e mais rápido, tentar primeiro
        models = ["moondream", "llava-phi3", "bakllava", "llava"]

    # Construir lista de IDs canônicos de bancos do JSON
    bancos_ids = [b['id'] for b in _BANCOS_DATA.get('bancos', [])]
    if not bancos_ids:
        # Fallback se JSON não carregar
        bancos_ids = ['bradesco', 'nubank', 'itau', 'c6', 'inter', 'santander', 'bb', 'caixa', 'original', 'pan', 'sicoob', 'sicredi']
    
    bancos_lista = ', '.join(bancos_ids[:30])  # Limitar a 30 para não sobrecarregar prompt

    prompt = (
        "Você verá a imagem da primeira página de uma fatura de cartão de crédito. "
        "Identifique com precisão qual é o BANCO EMISSOR a partir do logotipo, marca ou nome. "
        f"Responda SOMENTE com um destes IDs de banco (sem acentos, minúsculas): {bancos_lista}. "
        "Se não conseguir identificar com certeza, responda 'generico'. "
        "Não explique, apenas retorne o ID."
    )

    for m in models:
        raw = _ollama_generate_vision_b64(m, img_b64, prompt, endpoint=endpoint)
        if not raw:
            continue
        bank = _normalize_bank_id(raw)
        if bank != 'generico':
            return bank
    return 'generico'
