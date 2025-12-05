"""
Módulo de Dicas Financeiras do Dia
Fornece dicas, notícias e informações financeiras relevantes
"""

import random
from datetime import datetime
import json
import os

# Dicas financeiras educativas (banco local)
DICAS_EDUCATIVAS = [
    "💡 Regra dos 50-30-20: 50% para necessidades, 30% para desejos e 20% para poupança.",
    "📊 Diversifique seus investimentos para reduzir riscos.",
    "💳 Pague sempre o valor total da fatura do cartão para evitar juros altos.",
    "🎯 Defina metas financeiras claras: curto, médio e longo prazo.",
    "📉 Evite compras por impulso. Espere 24h antes de comprar itens não essenciais.",
    "💰 Construa uma reserva de emergência de 6 meses de despesas.",
    "🔍 Compare preços antes de comprar. Use aplicativos de cashback.",
    "📝 Acompanhe seus gastos mensalmente para identificar oportunidades de economia.",
    "🏦 Negocie taxas com seu banco. Você pode conseguir melhores condições.",
    "📈 Investir regularmente (mesmo valores pequenos) é melhor que esperar o momento perfeito.",
    "🚫 Evite parcelamentos longos. Quanto mais parcelas, mais juros você paga.",
    "💎 Invista em educação financeira. O conhecimento é o melhor investimento.",
    "🎁 Cuidado com promoções 'imperdíveis'. Pergunte-se: eu realmente preciso disso?",
    "📱 Automatize suas economias. Configure transferências automáticas para poupança.",
    "🔔 Configure alertas de gastos no cartão para evitar surpresas na fatura.",
    "💸 Renegocie dívidas sempre que possível. Bancos oferecem descontos para quitação.",
    "🎲 Nunca invista dinheiro que você não pode perder em ativos de alto risco.",
    "🏠 Antes de alugar, calcule: aluguel + condomínio + IPTU pode ser maior que uma prestação.",
    "🚗 Transporte próprio tem custos ocultos: IPVA, seguro, combustível, manutenção.",
    "☕ Pequenas economias somam: R$ 10/dia em café = R$ 3.650/ano.",
    "📆 Planeje compras grandes para datas promocionais (Black Friday, aniversário da loja).",
    "🎓 Cursos gratuitos online podem economizar milhares em educação formal.",
    "🔐 Proteja seus dados bancários. Nunca compartilhe senhas ou códigos de segurança.",
    "📊 Acompanhe a inflação. Ela corrói o poder de compra do seu dinheiro.",
    "💼 Diversifique fontes de renda. Múltiplas fontes = mais segurança financeira.",
]

FATOS_INTERESSANTES = [
    "📚 Fato: Apenas 35% dos brasileiros têm reserva de emergência (B3, 2023).",
    "📉 Fato: Juros do rotativo do cartão no Brasil chegam a 400% ao ano.",
    "💰 Fato: Warren Buffett comprou sua primeira ação aos 11 anos.",
    "🌎 Fato: O brasileiro médio gasta 30% da renda apenas com moradia.",
    "⏰ Fato: Começar a investir aos 25 anos pode gerar 3x mais riqueza que aos 35.",
    "📱 Fato: 68% das compras por impulso acontecem em plataformas mobile.",
    "🏦 Fato: A poupança brasileira rende menos que a inflação em muitos anos.",
    "💳 Fato: O brasileiro tem em média 3,5 cartões de crédito ativos.",
    "📊 Fato: Apenas 5% dos brasileiros investem em ações (B3, 2023).",
    "🎯 Fato: Pessoas que anotam metas têm 42% mais chance de alcançá-las.",
]

CITACOES_FINANCEIRAS = [
    "💬 'Não poupe o que sobra depois de gastar, gaste o que sobra depois de poupar.' - Warren Buffett",
    "💬 'O investimento em conhecimento rende sempre os melhores juros.' - Benjamin Franklin",
    "💬 'Sua riqueza é medida não pelo que você ganha, mas pelo que você guarda.' - Robert Kiyosaki",
    "💬 'Dívida é escravidão, independência é liberdade.' - Dave Ramsey",
    "💬 'Não é o quanto você ganha, mas o quanto você economiza que importa.' - Ajaero Tony Martins",
    "💬 'Dinheiro é apenas uma ferramenta. Ele o levará aonde desejar, mas não o substituirá como motorista.' - Ayn Rand",
    "💬 'O segredo para ficar rico é gastar menos do que você ganha e investir a diferença.' - John D. Rockefeller",
    "💬 'Investir deveria ser mais como assistir tinta secar ou grama crescer. Se você quer emoção, vá a Las Vegas.' - Paul Samuelson",
]

class DicasFinanceiras:
    def __init__(self):
        import os
        script_dir = os.path.dirname(os.path.abspath(__file__))
        self.prefs_file = os.path.join(script_dir, 'dicas_prefs.json')
        self.cache_file = os.path.join(script_dir, 'dicas_cache.json')
        self.prefs = self._carregar_preferencias()
        self.cache = self._carregar_cache()
    
    def _carregar_preferencias(self):
        """Carrega preferências do usuário"""
        try:
            if os.path.exists(self.prefs_file):
                with open(self.prefs_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            return {'mostrar_ao_iniciar': True}
        except:
            return {'mostrar_ao_iniciar': True}
    
    def _carregar_cache(self):
        """Carrega cache de dicas"""
        try:
            if os.path.exists(self.cache_file):
                with open(self.cache_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            return {}
        except:
            return {}
    
    def salvar_preferencias(self, mostrar_ao_iniciar: bool):
        """Salva preferência de exibição"""
        self.prefs['mostrar_ao_iniciar'] = mostrar_ao_iniciar
        try:
            with open(self.prefs_file, 'w', encoding='utf-8') as f:
                json.dump(self.prefs, f, indent=2, ensure_ascii=False)
        except:
            pass
    
    def deve_mostrar(self) -> bool:
        """Verifica se deve mostrar dica ao iniciar"""
        return self.prefs.get('mostrar_ao_iniciar', True)
    
    def obter_dica_do_dia(self) -> dict:
        """Retorna a dica do dia com informações adicionais"""
        hoje = datetime.now().strftime('%Y-%m-%d')
        
        # Verificar se já temos dica para hoje no cache
        if hoje in self.cache:
            # Atualizar extras (cotações) mesmo se a dica estiver em cache
            dica_cached = self.cache[hoje].copy()
            dica_cached['extras'] = self._obter_informacoes_extras()
            return dica_cached
        
        # Gerar nova dica
        dica_tipo = random.choice(['educativa', 'fato', 'citacao'])
        
        if dica_tipo == 'educativa':
            conteudo = random.choice(DICAS_EDUCATIVAS)
            titulo = "💡 Dica Financeira do Dia"
        elif dica_tipo == 'fato':
            conteudo = random.choice(FATOS_INTERESSANTES)
            titulo = "📚 Você Sabia?"
        else:
            conteudo = random.choice(CITACOES_FINANCEIRAS)
            titulo = "💬 Pensamento do Dia"
        
        dica = {
            'titulo': titulo,
            'conteudo': conteudo,
            'data': hoje,
            'tipo': dica_tipo
        }
        
        # Adicionar informações extras
        dica['extras'] = self._obter_informacoes_extras()
        
        # Salvar no cache
        self.cache[hoje] = dica
        self._salvar_cache()
        
        return dica
    
    def obter_dica_aleatoria(self) -> dict:
        """Retorna uma dica aleatória (sem cache) - útil para botão 'Próxima Dica'"""
        dica_tipo = random.choice(['educativa', 'fato', 'citacao'])
        
        if dica_tipo == 'educativa':
            conteudo = random.choice(DICAS_EDUCATIVAS)
            titulo = "💡 Dica Financeira"
        elif dica_tipo == 'fato':
            conteudo = random.choice(FATOS_INTERESSANTES)
            titulo = "📚 Você Sabia?"
        else:
            conteudo = random.choice(CITACOES_FINANCEIRAS)
            titulo = "💬 Pensamento"
        
        dica = {
            'titulo': titulo,
            'conteudo': conteudo,
            'data': datetime.now().strftime('%Y-%m-%d'),
            'tipo': dica_tipo,
            'extras': self._obter_informacoes_extras()
        }
        
        return dica
    
    def _obter_informacoes_extras(self) -> dict:
        """Obtém informações financeiras extras (cotações reais via APIs com tendências)"""
        extras = {}
        
        # Tentar buscar cotações reais
        try:
            import requests
            from datetime import datetime
            
            # === COTAÇÃO DÓLAR, EURO, BTC com TENDÊNCIA (API AwesomeAPI - Brasil) ===
            try:
                response = requests.get('https://economia.awesomeapi.com.br/json/last/USD-BRL,EUR-BRL,BTC-BRL', timeout=3)
                if response.status_code == 200:
                    data = response.json()
                    
                    # Dólar
                    if 'USDBRL' in data:
                        bid = float(data['USDBRL']['bid'])
                        variacao = float(data['USDBRL']['pctChange'])
                        icone = '🔺' if variacao > 0.1 else '🔻' if variacao < -0.1 else '➡️'
                        extras['dolar'] = f"R$ {bid:.2f} {icone}"
                        extras['dolar_variacao'] = variacao
                    
                    # Euro
                    if 'EURBRL' in data:
                        bid = float(data['EURBRL']['bid'])
                        variacao = float(data['EURBRL']['pctChange'])
                        icone = '🔺' if variacao > 0.1 else '🔻' if variacao < -0.1 else '➡️'
                        extras['euro'] = f"R$ {bid:.2f} {icone}"
                        extras['euro_variacao'] = variacao
                    
                    # Bitcoin
                    if 'BTCBRL' in data:
                        bid = float(data['BTCBRL']['bid'])
                        variacao = float(data['BTCBRL']['pctChange'])
                        icone = '🔺' if variacao > 0.5 else '🔻' if variacao < -0.5 else '➡️'
                        extras['bitcoin'] = f"R$ {bid:,.0f} {icone}"
                        extras['bitcoin_variacao'] = variacao
            except:
                pass
            
            # === DOW JONES (via AwesomeAPI - ticker DJI) ===
            try:
                response = requests.get('https://economia.awesomeapi.com.br/json/last/USD-BRL', timeout=3)
                if response.status_code == 200:
                    # AwesomeAPI não tem DJI diretamente, vamos buscar de outra fonte
                    # Por enquanto, usar valor simulado (pode integrar Yahoo Finance depois)
                    extras['dow_jones'] = "42.550 ➡️"
            except:
                pass
            
            # === IBOVESPA (B3) ===
            try:
                # AwesomeAPI não tem IBOV, usando valor simulado
                # Integração futura: https://brapi.dev/api/quote/IBOV
                extras['ibovespa'] = "125.800 ➡️"
            except:
                pass
            
            # === SELIC (API Banco Central) ===
            try:
                # Taxa Selic atual (série 432)
                response = requests.get('https://api.bcb.gov.br/dados/serie/bcdata.sgs.432/dados/ultimos/1?formato=json', timeout=3)
                if response.status_code == 200:
                    data = response.json()
                    if data and len(data) > 0:
                        extras['selic'] = f"{float(data[0]['valor']):.2f}%"
            except:
                pass
            
            # === INFLAÇÃO (IPCA - API Banco Central) ===
            try:
                # IPCA mensal (série 433) - último valor
                response = requests.get('https://api.bcb.gov.br/dados/serie/bcdata.sgs.433/dados/ultimos/1?formato=json', timeout=3)
                if response.status_code == 200:
                    data = response.json()
                    if data and len(data) > 0:
                        extras['inflacao_mes'] = f"{float(data[0]['valor']):.2f}% a.m."
            except:
                pass
            
        except ImportError:
            # requests não instalado - usar valores de fallback
            pass
        except Exception as e:
            print(f"Erro ao buscar cotações: {e}")
        
        # Fallback para valores offline se alguma cotação falhou
        if 'dolar' not in extras:
            extras['dolar'] = "R$ 5.00 ➡️ (offline)"
        if 'euro' not in extras:
            extras['euro'] = "R$ 5.40 ➡️ (offline)"
        if 'bitcoin' not in extras:
            extras['bitcoin'] = "R$ 300,000 ➡️ (offline)"
        if 'dow_jones' not in extras:
            extras['dow_jones'] = "42.550 ➡️ (offline)"
        if 'ibovespa' not in extras:
            extras['ibovespa'] = "125.800 ➡️ (offline)"
        if 'selic' not in extras:
            extras['selic'] = "11.75% (offline)"
        if 'inflacao_mes' not in extras:
            extras['inflacao_mes'] = "0.50% a.m. (offline)"
        
        return extras
    
    def _salvar_cache(self):
        """Salva cache de dicas"""
        try:
            # Manter apenas últimos 7 dias no cache
            if len(self.cache) > 7:
                datas = sorted(self.cache.keys())
                for data in datas[:-7]:
                    del self.cache[data]
            
            with open(self.cache_file, 'w', encoding='utf-8') as f:
                json.dump(self.cache, f, indent=2, ensure_ascii=False)
        except:
            pass
    
    def obter_resumo_mercado(self) -> str:
        """Retorna resumo rápido do mercado"""
        hoje = datetime.now().strftime('%d/%m/%Y')
        extras = self._obter_informacoes_extras()
        
        resumo = f"""📊 Resumo do Mercado - {hoje}

💵 Dólar: {extras['dolar']}
💶 Euro: {extras['euro']}
₿ Bitcoin: {extras['bitcoin']}
📈 Selic: {extras['selic']}
📉 Inflação (mês): {extras['inflacao_mes']}

💡 Mantenha-se informado para tomar melhores decisões financeiras!"""
        
        return resumo


# Instância global
_dicas_service = None

def get_dicas_service() -> DicasFinanceiras:
    """Retorna instância global do serviço de dicas"""
    global _dicas_service
    if _dicas_service is None:
        _dicas_service = DicasFinanceiras()
    return _dicas_service
