"""
Sistema de Gerenciamento de Cartão de Crédito - Interface Gráfica
Autor: GitHub Copilot
Data: 2025-11-09

Interface gráfica tipo Excel para gerenciar compras parceladas
"""

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from datetime import datetime
from dateutil.relativedelta import relativedelta
import pandas as pd
import os
import json
import math
from typing import List, Dict, Any
from pdf_import import parse_fatura_generica, Transacao, detectar_banco_e_cartao
from dicas_financeiras import get_dicas_service
from pdf_viewer import mostrar_pdf

# Imports para gráficos melhorados (carregados sob demanda)
try:
    import matplotlib
    matplotlib.use('TkAgg')
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    import matplotlib.pyplot as plt
    from scipy.interpolate import make_interp_spline
    import numpy as np
    GRAFICOS_AVANCADOS = True
except ImportError:
    GRAFICOS_AVANCADOS = False


def format_brl(value):
    """Formata valor numérico para formato BRL (R$ X.XXX,XX)"""
    if value is None:
        return "R$ 0,00"
    return f"R$ {value:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


class CartaoGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("💳 Gerenciador de Cartão de Crédito - Compras Parceladas")
        
        # Ampliar janela e centralizar
        window_width = 1400
        window_height = 850
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        
        # Configurações - Novo sistema de arquivos JSON
        script_dir = os.path.dirname(os.path.abspath(__file__))
        self.arquivo_dados = os.path.join(script_dir, 'cartao_dados.json')  # Arquivo principal de dados
        self.arquivo_backup = os.path.join(script_dir, 'cartao.xlsx')  # Mantido para compatibilidade/backup
        self.metrics_file = os.path.join(script_dir, 'cartao_metrics.json')
        self.wb: openpyxl.Workbook | None = None
        self.ws = None  # Mantido para compatibilidade (sheet ativo principal)
        self.mes_atual = datetime.now().month
        self.ano_atual = datetime.now().year
        self.selected_month_label: str | None = None  # Label de cabeçalho (ex: 'NOVEMBRO')
        self.selected_cards: List[str] = []  # Nomes das abas selecionadas (cartões)
        self.metrics: Dict[str, Any] = {"faturas": {}}  # Estrutura persistida
        self.tendencia_manual = None  # 'queda', 'estavel', 'alta', ou None (automático)
        self.tipo_grafico_distribuicao = 'pizza'  # 'pizza', 'barra', 'treemap'
        
        # Dados em memória (substitui Excel)
        self.dados_cartoes: Dict[str, Any] = {}  # Estrutura: {cartao: {despesas: [], meses: []}}


        # Paleta de cores para cartões (cores distintas e agradáveis)
        self.cores_disponiveis = [
            '#27ae60',  # Verde
            '#3498db',  # Azul
            '#e67e22',  # Laranja
            '#9b59b6',  # Roxo
            '#e74c3c',  # Vermelho
            '#f39c12',  # Amarelo dourado
            '#1abc9c',  # Turquesa
            '#34495e',  # Cinza escuro
            '#16a085',  # Verde água
            '#c0392b',  # Vermelho escuro
        ]
        self.card_colors: Dict[str, str] = {}  # Mapeamento cartão -> cor
        
        self.meses = {
            1: 'JANEIRO', 2: 'FEVEREIRO', 3: 'MARÇO', 4: 'ABRIL',
            5: 'MAIO', 6: 'JUNHO', 7: 'JULHO', 8: 'AGOSTO',
            9: 'SETEMBRO', 10: 'OUTUBRO', 11: 'NOVEMBRO', 12: 'DEZEMBRO'
        }
        # Dicionário inverso: nome do mês -> número
        self.meses_inv = {v: k for k, v in self.meses.items()}
        
        # Criar status bar primeiro para evitar erros
        self.status_bar = tk.Label(self.root, text="Carregando...", 
                                   bd=1, relief=tk.SUNKEN, anchor=tk.W,
                                   bg='#ecf0f1', font=('Segoe UI', 9))
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        
        # Criar interface (adiado até carregar workbook para montar combos)
        self.carregar_planilha()
        self.load_metrics()
        self.init_state_after_load()
        self.criar_interface()
        self.atualizar_visualizacao()
        # PDF password store
        self.pdf_passwords: Dict[str,str] = {}
        # Friendly names cache
        self.friendly_names_global: Dict[str,str] = {}
        self.friendly_names_by_card: Dict[str, Dict[str,str]] = {}
        
        # Mostrar dica financeira do dia (após interface criada)
        self.root.after(500, self.mostrar_dica_financeira)

    def _pdf_passwords_file(self) -> str:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(script_dir, 'pdf_passwords.json')

    def _load_pdf_passwords(self):
        if hasattr(self, 'pdf_passwords') and self.pdf_passwords:
            return
        try:
            if os.path.exists(self._pdf_passwords_file()):
                with open(self._pdf_passwords_file(), 'r', encoding='utf-8') as f:
                    self.pdf_passwords = json.load(f)
            else:
                self.pdf_passwords = {}
        except Exception:
            self.pdf_passwords = {}

    def _save_pdf_passwords(self):
        try:
            with open(self._pdf_passwords_file(), 'w', encoding='utf-8') as f:
                json.dump(self.pdf_passwords, f, indent=2, ensure_ascii=False)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar senha de PDF: {e}")

    # ==== Friendly names persistence ====
    def _friendly_names_file(self) -> str:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(script_dir, 'friendly_names.json')

    def _load_friendly_names(self):
        try:
            if os.path.exists(self._friendly_names_file()):
                with open(self._friendly_names_file(), 'r', encoding='utf-8') as f:
                    data = json.load(f) or {}
                self.friendly_names_global = data.get('global', {}) or {}
                self.friendly_names_by_card = data.get('by_card', {}) or {}
            else:
                self.friendly_names_global = {}
                self.friendly_names_by_card = {}
        except Exception:
            self.friendly_names_global = {}
            self.friendly_names_by_card = {}

    def _save_friendly_names(self):
        try:
            data = {
                'global': self.friendly_names_global,
                'by_card': self.friendly_names_by_card,
            }
            with open(self._friendly_names_file(), 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar mapeamentos de nomes: {e}")

    def _normalize_desc(self, s: str) -> str:
        try:
            import unicodedata
            s2 = ''.join(
                c for c in unicodedata.normalize('NFKD', s or '')
                if not unicodedata.combining(c)
            )
        except Exception:
            s2 = s or ''
        s2 = s2.lower().strip()
        # compactar espaços
        s2 = ' '.join(s2.split())
        return s2
    
    def carregar_planilha(self):
        """Carrega dados do arquivo JSON ou migra do Excel se necessário"""
        # Tentar carregar do JSON primeiro
        if os.path.exists(self.arquivo_dados):
            self.carregar_dados_json()
            # Criar workbook em memória para compatibilidade
            self.sincronizar_json_para_excel()
            self.status_bar.config(text=f"✓ Dados carregados: {self.arquivo_dados}")
        # Se não existe JSON mas existe Excel, migrar
        elif os.path.exists(self.arquivo_backup):
            self.wb = openpyxl.load_workbook(self.arquivo_backup)
            self.migrar_excel_para_json()
            self.status_bar.config(text=f"✓ Migrado de Excel para JSON: {self.arquivo_dados}")
        else:
            # Criar dados vazios
            self.dados_cartoes = {}
            self.criar_cartao_padrao()
            self.sincronizar_json_para_excel()
            self.salvar_dados_json()
            self.status_bar.config(text=f"✓ Novo arquivo criado: {self.arquivo_dados}")
        
        # Define sheet ativo (primeira aba disponível)
        if self.wb and self.wb.sheetnames:
            self.ws = self.wb[self.wb.sheetnames[0]]
    
    def carregar_dados_json(self):
        """Carrega dados do arquivo JSON"""
        try:
            with open(self.arquivo_dados, 'r', encoding='utf-8') as f:
                data = json.load(f)
                self.dados_cartoes = data.get('cartoes', {})
                self.card_colors = data.get('cores', {})
                # Restaurar cores faltantes
                for cartao in self.dados_cartoes.keys():
                    if cartao not in self.card_colors:
                        idx = len(self.card_colors) % len(self.cores_disponiveis)
                        self.card_colors[cartao] = self.cores_disponiveis[idx]
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao carregar dados: {e}")
            self.dados_cartoes = {}
    
    def salvar_dados_json(self):
        """Salva dados no arquivo JSON"""
        try:
            data = {
                'versao': '3.0',
                'data_modificacao': datetime.now().isoformat(),
                'cartoes': self.dados_cartoes,
                'cores': self.card_colors
            }
            with open(self.arquivo_dados, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar dados: {e}")
    
    def migrar_excel_para_json(self):
        """Migra dados do Excel para JSON"""
        self.dados_cartoes = {}
        for sheet_name in self.wb.sheetnames:
            sheet = self.wb[sheet_name]
            despesas = []
            meses = []
            
            # Ler cabeçalhos (meses)
            for col in range(4, sheet.max_column + 1):
                mes = sheet.cell(1, col).value
                if mes:
                    meses.append(mes)
            
            # Ler despesas
            for row in range(2, sheet.max_row + 1):
                item = sheet.cell(row, 1).value
                parcelas = sheet.cell(row, 2).value
                valor = sheet.cell(row, 3).value
                
                if item:  # Se há um item
                    despesa = {
                        'item': str(item),
                        'parcelas': str(parcelas) if parcelas else '1/1',
                        'valor': float(valor) if isinstance(valor, (int, float)) else 0.0,
                        'valores_mensais': {}
                    }
                    
                    # Ler valores mensais
                    for col_idx, mes in enumerate(meses, start=4):
                        val = sheet.cell(row, col_idx).value
                        if isinstance(val, (int, float)) and val > 0:
                            despesa['valores_mensais'][mes] = float(val)
                    
                    despesas.append(despesa)
            
            self.dados_cartoes[sheet_name] = {
                'despesas': despesas,
                'meses': meses
            }
        
        # Salvar JSON
        self.salvar_dados_json()
    
    def sincronizar_json_para_excel(self):
        """Cria workbook Excel em memória a partir dos dados JSON (para compatibilidade)"""
        self.wb = openpyxl.Workbook()
        self.wb.remove(self.wb.active)  # Remove sheet padrão
        
        for cartao, dados in self.dados_cartoes.items():
            sheet = self.wb.create_sheet(cartao)
            
            # Cabeçalhos
            sheet.cell(1, 1).value = "Item"
            sheet.cell(1, 2).value = "Parcelas"
            sheet.cell(1, 3).value = "Valor"
            
            # Meses
            meses = dados.get('meses', [])
            for col_idx, mes in enumerate(meses, start=4):
                sheet.cell(1, col_idx).value = mes
            
            # Despesas
            for row_idx, despesa in enumerate(dados.get('despesas', []), start=2):
                sheet.cell(row_idx, 1).value = despesa.get('item', '')
                sheet.cell(row_idx, 2).value = despesa.get('parcelas', '1/1')
                sheet.cell(row_idx, 3).value = despesa.get('valor', 0.0)
                
                # Valores mensais
                for mes, valor in despesa.get('valores_mensais', {}).items():
                    try:
                        col_idx = meses.index(mes) + 4
                        sheet.cell(row_idx, col_idx).value = valor
                    except ValueError:
                        pass
    
    def criar_cartao_padrao(self):
        """Cria cartão padrão se não existir nenhum"""
        mes_inicial = self.mes_atual
        ano_inicial = self.ano_atual
        meses = []
        for i in range(12):
            mes = (mes_inicial + i - 1) % 12 + 1
            ano = ano_inicial + (mes_inicial + i - 1) // 12
            meses.append(self.meses[mes])
        
        self.dados_cartoes["Cartão Principal"] = {
            'despesas': [],
            'meses': meses
        }
        self.card_colors["Cartão Principal"] = self.cores_disponiveis[0]
    
    def load_metrics(self):
        """Carrega métricas salvas do arquivo JSON"""
        if os.path.exists(self.metrics_file):
            try:
                with open(self.metrics_file, 'r', encoding='utf-8') as f:
                    self.metrics = json.load(f)
            except:
                self.metrics = {"faturas": {}}
        else:
            self.metrics = {"faturas": {}}
    
    def save_metrics(self):
        """Salva métricas no arquivo JSON"""
        try:
            with open(self.metrics_file, 'w', encoding='utf-8') as f:
                json.dump(self.metrics, f, indent=2, ensure_ascii=False)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar métricas: {e}")
    
    def init_state_after_load(self):
        """Inicializa estado após carregar planilha"""
        # Define cartões selecionados (todos por padrão)
        self.selected_cards = self.wb.sheetnames[:] if self.wb else []
        
        # Atribuir cores aos cartões
        for i, card in enumerate(self.selected_cards):
            if card not in self.card_colors:
                self.card_colors[card] = self.cores_disponiveis[i % len(self.cores_disponiveis)]
        
        # Define mês selecionado no formato correto (MÊS/ANO)
        self.selected_month_label = f"{self.meses[self.mes_atual]}/{self.ano_atual}"

    # ==== Helpers Automáticos de Cartão/Meses ====
    def _criar_sheet_cartao_automatico(self, nome_cartao: str):
        """Cria sheet de cartão automaticamente com meses (MES/ANO) do ano atual se não existir."""
        if not self.wb:
            raise RuntimeError("Workbook não carregado")
        if nome_cartao in self.wb.sheetnames:
            return
        sheet = self.wb.create_sheet(nome_cartao)
        sheet.cell(1,1).value = "Item"
        sheet.cell(1,2).value = "Parcelas"
        sheet.cell(1,3).value = "Valor Parcela"
        ano = self.ano_atual
        for i in range(12):
            mes_num = i+1
            sheet.cell(1, 4+i).value = f"{self.meses[mes_num]}/{ano}"
        self.wb.save(self.arquivo)

    def _parse_mes_label(self, label: str) -> tuple[int,int]:
        if not label:
            return self.mes_atual, self.ano_atual
        parts = label.split('/')
        nome = parts[0].strip().upper()
        ano = self.ano_atual
        if len(parts) > 1:
            try:
                ano = int(parts[1])
            except Exception:
                ano = self.ano_atual
        mes_num = self.meses_inv.get(nome, self.mes_atual)
        return mes_num, ano

    def _format_mes_label(self, mes_num: int, ano: int) -> str:
        return f"{self.meses[mes_num]}/{ano}"

    def _garantir_intervalo_meses(self, sheet, mes_ref: str, parcela_atual: int, total_parcelas: int) -> list[str]:
        """Assegura colunas para todas as parcelas (retroativo e futuro) criando novas se necessário. Retorna lista de meses."""
        # Coletar meses existentes
        existentes = []
        for col in range(4, sheet.max_column+1):
            v = sheet.cell(1,col).value
            if v:
                existentes.append(str(v))
        mes_ref_num, ano_ref = self._parse_mes_label(mes_ref)
        # Calcular mês inicial da 1ª parcela
        mes_inicio = mes_ref_num - (parcela_atual - 1)
        ano_inicio = ano_ref
        while mes_inicio < 1:
            mes_inicio += 12
            ano_inicio -= 1
        # Construir lista desejada
        desejados = []
        cur_mes = mes_inicio
        cur_ano = ano_inicio
        for _ in range(total_parcelas):
            desejados.append(self._format_mes_label(cur_mes, cur_ano))
            cur_mes += 1
            if cur_mes > 12:
                cur_mes = 1
                cur_ano += 1
        faltantes = [m for m in desejados if m not in existentes]
        if faltantes:
            # Adicionar faltantes ao final preservando ordem
            for m in faltantes:
                nova_col = sheet.max_column + 1
                sheet.cell(1, nova_col).value = m
            self.wb.save(self.arquivo)
            # Recoletar
            existentes = []
            for col in range(4, sheet.max_column+1):
                v = sheet.cell(1,col).value
                if v:
                    existentes.append(str(v))
        return existentes
    
    def atualizar_visualizacao(self):
        """Atualiza a visualização principal com dados da planilha"""
        if not hasattr(self, 'tree_despesas'):
            return  # Interface ainda não criada
        
        # Limpar tree
        for item in self.tree_despesas.get_children():
            self.tree_despesas.delete(item)
        
        if not self.wb or not self.selected_cards:
            return
        
        # Processar cada cartão selecionado
        row_num = 0
        total_mes_calculado = 0.0
        
        for card_name in self.selected_cards:
            if card_name not in self.wb.sheetnames:
                continue
            
            sheet = self.wb[card_name]
            
            # Encontrar coluna do mês selecionado
            col_mes = None
            for col in range(4, sheet.max_column + 1):
                if sheet.cell(1, col).value == self.selected_month_label:
                    col_mes = col
                    break
            
            if not col_mes:
                continue
            
            # Processar cada linha (despesa)
            for row in range(2, sheet.max_row + 1):
                item_nome = sheet.cell(row, 1).value
                if not item_nome:
                    continue
                
                parcelas_str = sheet.cell(row, 2).value or "1/1"
                valor_parcela = sheet.cell(row, 3).value or 0.0
                valor_mes = sheet.cell(row, col_mes).value or 0.0
                
                # Se não tem valor no mês, pular
                if not valor_mes or valor_mes == 0:
                    continue
                
                # Calcular qual parcela é neste mês baseado na posição
                # Conta quantos meses COM VALOR existem antes deste
                parcela_atual = 0
                totais = 1
                
                try:
                    if '/' in str(parcelas_str):
                        _, totais = map(int, str(parcelas_str).split('/'))
                    else:
                        totais = int(parcelas_str)
                except:
                    totais = 1
                
                # Contar meses com valor até este mês
                for c in range(4, col_mes + 1):
                    v = sheet.cell(row, c).value
                    if isinstance(v, (int, float)) and v > 0:
                        parcela_atual += 1
                
                # Se já passou do total, não mostrar (100% paga)
                if parcela_atual > totais:
                    continue
                
                pagas = parcela_atual
                restantes = totais - pagas
                percentual = (pagas / totais * 100) if totais > 0 else 0
                total_pago = pagas * valor_parcela
                
                # Adicionar à tree
                tag = 'evenrow' if row_num % 2 == 0 else 'oddrow'
                if pagas >= totais:
                    tag = 'completo'
                
                self.tree_despesas.insert('', 'end', values=(
                    card_name,
                    item_nome,
                    format_brl(valor_parcela),
                    f"{pagas}/{totais}",
                    totais,
                    restantes,
                    f"{percentual:.0f}%",
                    format_brl(total_pago)
                ), tags=(tag,))
                
                row_num += 1
                total_mes_calculado += valor_mes
        
        # Atualizar Total Parcelado (soma de todas as parcelas do mês)
        if hasattr(self, 'label_total_parcelado'):
            self.label_total_parcelado.config(text=format_brl(total_mes_calculado))
        
        # Atualizar À Vista (Total Fatura - Total Parcelado)
        self.atualizar_metrica_a_vista()
        
        # Reaplicar bind do mousewheel a todos os widgets (caso novos tenham sido criados)
        if hasattr(self, 'bind_tree_main') and hasattr(self, 'main_scrollable_frame'):
            self.bind_tree_main(self.main_scrollable_frame)
        
        # Atualizar Total do Mês (indicador ao lado do seletor)
        self.atualizar_total_mes_indicador()
        
        self.status_bar.config(text=f"✓ {row_num} despesas carregadas | Total Parcelado: {format_brl(total_mes_calculado)}")

    def atualizar_metrica_a_vista(self):
        """Atualiza o valor À Vista (Total Fatura - Total Parcelado)"""
        try:
            # Pegar total da fatura
            valor_fatura = self.total_fatura_mes_var.get().strip()
            
            # Se for ?, mostrar ? no À Vista também
            if valor_fatura == '?':
                if hasattr(self, 'label_a_vista'):
                    self.label_a_vista.config(text="?", fg='#95a5a6')
                return
            
            total_fatura = float(valor_fatura.replace(',', '.'))
            
            # Pegar total parcelado do label
            total_parcelado_str = self.label_total_parcelado.cget('text')
            total_parcelado_str = total_parcelado_str.replace('R$', '').replace('.', '').replace(',', '.').strip()
            total_parcelado = float(total_parcelado_str)
            
            # Calcular à vista
            a_vista = total_fatura - total_parcelado
            
            # Atualizar label
            if hasattr(self, 'label_a_vista'):
                self.label_a_vista.config(text=format_brl(a_vista))
                
                # Colorir baseado no valor
                if a_vista < 0:
                    self.label_a_vista.config(fg='#e74c3c')  # Vermelho se negativo
                else:
                    self.label_a_vista.config(fg='#27ae60')  # Verde se positivo
        except:
            # Se der erro, deixar em 0
            if hasattr(self, 'label_a_vista'):
                self.label_a_vista.config(text="R$ 0,00", fg='#95a5a6')
    
    def atualizar_total_mes(self):
        """Atualiza o total da fatura do mês nas métricas"""
        if not self.selected_month_label:
            return
        
        try:
            valor = self.total_fatura_mes_var.get().strip()
            
            # Aceitar ? como valor válido (fatura ainda não fechada)
            if valor == '?':
                total = '?'
            else:
                total = float(valor.replace(',', '.'))
        except:
            messagebox.showerror("Erro", "Valor inválido. Use um número ou '?' para fatura não fechada.")
            return
        
        # Salvar nas métricas (por cartão, com compatibilidade retroativa)
        key = f"{self.selected_month_label}_{self.ano_atual}"
        current_card = self.selected_cards[0] if self.selected_cards else None
        # Estrutura por cartão
        if "faturas_por_cartao" not in self.metrics or self.metrics.get("faturas_por_cartao") is None:
            self.metrics["faturas_por_cartao"] = {}
        if current_card:
            if current_card not in self.metrics["faturas_por_cartao"] or self.metrics["faturas_por_cartao"].get(current_card) is None:
                self.metrics["faturas_por_cartao"][current_card] = {}
            self.metrics["faturas_por_cartao"][current_card][key] = total
        # Manter chave antiga para compatibilidade (opcional)
        if "faturas" not in self.metrics or self.metrics.get("faturas") is None:
            self.metrics["faturas"] = {}
        self.metrics["faturas"][key] = total
        self.save_metrics()
        
        # Atualizar métrica À Vista
        self.atualizar_metrica_a_vista()
        
        # Atualizar Total do Mês (indicador ao lado do seletor)
        self.atualizar_total_mes_indicador()

    def atualizar_total_mes_indicador(self):
        """Atualiza o indicador 'Total do Mês' com análise de tendência"""
        try:
            valor_fatura_str = self.total_fatura_mes_var.get().strip()
            total_parcelado_raw = self.label_total_parcelado.cget('text')
            total_parcelado_raw = total_parcelado_raw.replace('R$', '').replace('.', '').replace(',', '.').strip()
            total_parcelado = float(total_parcelado_raw)

            if valor_fatura_str != '?':
                total_fatura = float(valor_fatura_str.replace(',', '.'))
                a_vista = total_fatura - total_parcelado
                texto = f"R$ {total_fatura:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
                texto += f" (R$ {total_parcelado:,.2f} + R$ {a_vista:,.2f})".replace(',', 'X').replace('.', ',').replace('X', '.')
                cor = '#27ae60'
            else:
                meses = self.compute_month_filter_options()
                idx = meses.index(self.selected_month_label) if self.selected_month_label in meses else -1
                
                # Coletar histórico de faturas fechadas (últimas até 6)
                historico = []
                for i in range(idx - 1, max(-1, idx - 7), -1):  # Até 6 meses anteriores
                    mes = meses[i]
                    key = f"{mes}_{self.ano_atual}"
                    # Preferir valor por cartão
                    current_card = self.selected_cards[0] if self.selected_cards else None
                    val = None
                    if current_card and self.metrics.get('faturas_por_cartao', {}).get(current_card, {}).get(key) is not None:
                        val = self.metrics['faturas_por_cartao'][current_card][key]
                    elif 'faturas' in self.metrics and key in self.metrics['faturas']:
                        val = self.metrics['faturas'][key]
                    if val is not None:
                        if val != '?':
                            historico.append(float(val))
                
                if len(historico) >= 1:
                    if self.tendencia_manual:
                        tendencia = self.tendencia_manual
                    elif len(historico) >= 3:
                        # Com 3+ faturas, analisar tendência mais robusta
                        # Comparar média dos 2 mais recentes com média dos 2 anteriores
                        recentes = sum(historico[:2]) / len(historico[:2])
                        anteriores = sum(historico[2:4]) / min(2, len(historico[2:4]))
                        diff_percent = ((recentes - anteriores) / anteriores * 100) if anteriores > 0 else 0
                        
                        if diff_percent < -5:  # Queda > 5%
                            tendencia = 'queda'
                        elif diff_percent > 5:  # Alta > 5%
                            tendencia = 'alta'
                        else:
                            tendencia = 'estavel'
                    elif len(historico) >= 2:
                        # Com 2 faturas, comparação simples
                        diff = historico[0] - historico[1]
                        if diff < -50:
                            tendencia = 'queda'
                        elif diff > 50:
                            tendencia = 'alta'
                        else:
                            tendencia = 'estavel'
                    else:
                        # Com apenas 1 fatura, assumir estável
                        tendencia = 'estavel'

                    # Calcular sugestão baseada na tendência e média
                    media_historico = sum(historico) / len(historico)
                    ultimo_total = historico[0]
                    
                    if tendencia == 'queda':
                        # Continuar reduzindo
                        if len(historico) >= 2:
                            diff = ultimo_total - historico[1]
                            sugestao_a_vista = ultimo_total - total_parcelado + diff
                        else:
                            sugestao_a_vista = ultimo_total - total_parcelado - 100
                        cor = '#27ae60'
                        status = '↓ Queda'
                    elif tendencia == 'alta':
                        # Tentar reverter tendência de alta
                        sugestao_a_vista = media_historico - total_parcelado
                        cor = '#e74c3c'
                        status = '↑ Alta'
                    else:
                        # Manter estável
                        sugestao_a_vista = media_historico - total_parcelado
                        cor = '#f39c12'
                        status = '→ Estável'

                    # Removido texto de dica de clique para simplificar a exibição
                    total_sugerido = total_parcelado + sugestao_a_vista
                    texto = f"R$ {total_parcelado:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
                    texto += f" + até R$ {max(0,sugestao_a_vista):,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
                    texto += f" = R$ {max(total_parcelado,total_sugerido):,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
                    texto += f" ({status})"
                else:
                    texto = f"R$ {total_parcelado:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.') + " (Sem histórico)"
                    cor = '#95a5a6'

            if hasattr(self,'total_mes_var'):
                self.total_mes_var.set(texto)
            if hasattr(self,'total_mes_label'):
                self.total_mes_label.config(fg=cor)
        except Exception:
            if hasattr(self,'total_mes_var'):
                self.total_mes_var.set('R$ 0,00')
            if hasattr(self,'total_mes_label'):
                self.total_mes_label.config(fg='#95a5a6')

    def alternar_tendencia(self, event=None):
        valor_fatura_str = self.total_fatura_mes_var.get().strip()
        if valor_fatura_str != '?':
            return
        if self.tendencia_manual is None:
            self.tendencia_manual = 'queda'
        elif self.tendencia_manual == 'queda':
            self.tendencia_manual = 'estavel'
        elif self.tendencia_manual == 'estavel':
            self.tendencia_manual = 'alta'
        else:
            self.tendencia_manual = None
        self.atualizar_total_mes_indicador()

    # ======================== TOOLTIP TOTAL DO MÊS ==========================
    def gerar_texto_tooltip_total_mes(self) -> str:
        """Gera texto explicativo com cenários de gasto para o mês atual.
        Inclui: tendência, alvos de redução (50%,25%), manter média, aumento 15%."""
        try:
            valor_fatura_str = self.total_fatura_mes_var.get().strip()
            # Parcelado atual
            total_parcelado_raw = self.label_total_parcelado.cget('text')
            total_parcelado_raw = total_parcelado_raw.replace('R$', '').replace('.', '').replace(',', '.').strip()
            total_parcelado = float(total_parcelado_raw)

            # Histórico de faturas fechadas (desc) até 6 meses
            meses = self.compute_month_filter_options()
            if not meses:
                return "Sem histórico disponível."
            idx = meses.index(self.selected_month_label) if self.selected_month_label in meses else -1
            fechadas = []
            for i in range(idx - 1, -1, -1):
                mes = meses[i]
                key = f"{mes}_{self.ano_atual}"
                # Preferir por cartão
                current_card = self.selected_cards[0] if self.selected_cards else None
                v = None
                if current_card and self.metrics.get('faturas_por_cartao', {}).get(current_card, {}).get(key) is not None:
                    v = self.metrics['faturas_por_cartao'][current_card][key]
                elif 'faturas' in self.metrics and key in self.metrics['faturas']:
                    v = self.metrics['faturas'][key]
                if v is not None and v != '?':
                    fechadas.append(float(v))
                if len(fechadas) >= 6:
                    break

            if not fechadas:
                return "Sem histórico de faturas fechadas."

            last_total = fechadas[0]
            penultimo_total = fechadas[1] if len(fechadas) > 1 else None
            media_total = sum(fechadas) / len(fechadas)

            def brl(x: float) -> str:
                return (f"R$ {x:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))

            # Classificação automática da tendência (ignorando manual para tooltip)
            if penultimo_total is not None:
                diff = last_total - penultimo_total
                if diff < 0:
                    tendencia_auto = "Queda"
                elif diff > 0:
                    tendencia_auto = "Alta"
                else:
                    tendencia_auto = "Estável"
            else:
                tendencia_auto = "Estável"

            linhas = []
            linhas.append("TENDÊNCIA DE GASTO")
            linhas.append(f"Último mês fechado: {brl(last_total)}")
            if penultimo_total is not None:
                linhas.append(f"Penúltimo: {brl(penultimo_total)}  Diferença: {brl(last_total - penultimo_total)}")
            linhas.append(f"Classificação automática: {tendencia_auto}")
            linhas.append("")
            linhas.append("CENÁRIOS PARA ESTE MÊS")
            # Se fatura já fechou, mostrar comparação; senão, mostrar quanto pode gastar à vista.
            mes_fechado = (valor_fatura_str != '?')
            fatura_atual = float(valor_fatura_str.replace(',', '.')) if mes_fechado else None

            cenarios = [
                ("Redução 50%", last_total * 0.50),
                ("Redução 25%", last_total * 0.75),
                ("Manter média", media_total),
                ("Aumentar 15%", last_total * 1.15),
            ]
            for nome, alvo in cenarios:
                if mes_fechado:
                    diff = fatura_atual - alvo
                    status = "OK" if diff <= 0 else "Acima"
                    linhas.append(f"{nome}: alvo {brl(alvo)} | atual {brl(fatura_atual)} | diferença {brl(diff)} ({status})")
                else:
                    restante = alvo - total_parcelado
                    if restante < 0:
                        linhas.append(f"{nome}: alvo {brl(alvo)} | parcelado {brl(total_parcelado)} | ultrapassou {brl(-restante)}")
                    else:
                        linhas.append(f"{nome}: alvo {brl(alvo)} | pode gastar à vista até {brl(restante)}")

            # Tendência manual atual se houver
            if self.tendencia_manual:
                linhas.append("")
                linhas.append(f"Tendência manual selecionada: {self.tendencia_manual}")
                linhas.append("Clique no indicador para alternar a tendência manual.")

            return "\n".join(linhas)
        except Exception as e:
            return f"Erro ao gerar tooltip: {e}"

    def show_tooltip_total_mes(self, event):
        texto = self.gerar_texto_tooltip_total_mes()
        # Destruir anterior
        self.hide_tooltip_total_mes(None)
        tip = tk.Toplevel(self.root)
        tip.wm_overrideredirect(True)
        tip.config(bg='#2c3e50')
        x = event.x_root + 10
        y = event.y_root + 20
        tip.wm_geometry(f"+{x}+{y}")
        lbl = tk.Label(tip, text=texto, justify='left', anchor='w', bg='#2c3e50', fg='white', 
                       font=('Segoe UI', 9), padx=10, pady=8)
        lbl.pack()
        self._tooltip_total_mes = tip

    def hide_tooltip_total_mes(self, event):
        if hasattr(self, '_tooltip_total_mes') and self._tooltip_total_mes:
            try:
                self._tooltip_total_mes.destroy()
            except:
                pass
            self._tooltip_total_mes = None
    
    def ordenar_por_coluna(self, col):
        """Ordena a tree por uma coluna específica"""
        # Alternar direção de ordenação
        if self.sort_column == col:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_column = col
            self.sort_reverse = False
        
        # Atualizar cabeçalhos
        for c in ["cartao", "nome", "valor", "pagas", "totais", "restantes", "percentual", "total_pago"]:
            text = {
                "cartao": "Cartão", "nome": "Item", "valor": "Valor/Parcela",
                "pagas": "Pagas", "totais": "Total Parcelas", "restantes": "Restantes",
                "percentual": "% Pago", "total_pago": "Total Pago"
            }[c]
            if c == col:
                text += " ▼" if not self.sort_reverse else " ▲"
            self.tree_despesas.heading(c, text=text)
        
        # Reordenar com lógica especial para percentual e valores monetários
        def get_sort_key(item_id):
            val = self.tree_despesas.set(item_id, col)
            
            # Percentual: extrair número
            if col == "percentual":
                try:
                    return float(val.replace('%', ''))
                except:
                    return 0
            
            # Valores monetários (R$)
            if col in ["valor", "total_pago"]:
                try:
                    return float(val.replace('R$ ', '').replace('.', '').replace(',', '.'))
                except:
                    return 0
            
            # Números simples
            if col in ["pagas", "totais", "restantes"]:
                try:
                    # Pode ser "X/Y" no caso de pagas
                    if '/' in str(val):
                        return float(val.split('/')[0])
                    return float(val)
                except:
                    return 0
            
            # String padrão
            return val
        
        items = [(get_sort_key(k), k) for k in self.tree_despesas.get_children('')]
        items.sort(reverse=self.sort_reverse)
        for index, (val, k) in enumerate(items):
            self.tree_despesas.move(k, '', index)
    
    def mesclar_despesas_identicas(self, sheet, linha_principal, linhas_duplicadas, 
                                   nome, valor, parcela_atual, total_parcelas, mes_ref, meses_disponiveis):
        """Mescla despesas idênticas em uma única despesa com valores corretos"""
        # Coletar todos os valores de todas as despesas idênticas
        valores_por_mes = {}  # {col: [valores]}
        
        # Adicionar valores da linha principal
        for col in range(4, sheet.max_column + 1):
            val = sheet.cell(linha_principal, col).value
            if val and float(val) > 0:
                valores_por_mes[col] = [float(val)]
        
        # Adicionar valores das duplicadas
        for row in linhas_duplicadas:
            for col in range(4, sheet.max_column + 1):
                val = sheet.cell(row, col).value
                if val and float(val) > 0:
                    if col not in valores_por_mes:
                        valores_por_mes[col] = []
                    valores_por_mes[col].append(float(val))
        
        # Limpar linha principal e recalcular
        for col in range(4, sheet.max_column + 1):
            sheet.cell(linha_principal, col).value = None
        
        # Atualizar campos básicos na linha principal
        sheet.cell(linha_principal, 1).value = nome
        sheet.cell(linha_principal, 2).value = f"{parcela_atual}/{total_parcelas}"
        sheet.cell(linha_principal, 3).value = valor
        
        # Encontrar índice do mês de referência
        idx_mes_ref = meses_disponiveis.index(mes_ref)
        
        # Calcular índice da primeira parcela (1/N)
        idx_primeira_parcela = idx_mes_ref - (parcela_atual - 1)
        
        # Preencher todas as parcelas
        for i in range(total_parcelas):
            idx_mes_parcela = idx_primeira_parcela + i
            if 0 <= idx_mes_parcela < len(meses_disponiveis):
                col = 4 + idx_mes_parcela
                sheet.cell(linha_principal, col).value = valor
        
        # Remover linhas duplicadas (de trás para frente para não afetar índices)
        for row in sorted(linhas_duplicadas, reverse=True):
            sheet.delete_rows(row)
    
    def deletar_despesas_selecionadas(self, event=None):
        """Remove despesas selecionadas do Excel e atualiza a visualização"""
        selection = self.tree_despesas.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione uma ou mais despesas para deletar")
            return
        
        # Coletar informações das despesas selecionadas
        despesas_info = []
        for item in selection:
            values = self.tree_despesas.item(item)['values']
            cartao = values[0]
            nome = values[1]
            despesas_info.append({'cartao': cartao, 'nome': nome, 'item': item})
        
        # Confirmar deleção
        msg = f"⚠️ ATENÇÃO: Você está prestes a deletar {len(despesas_info)} despesa(s):\n\n"
        for info in despesas_info[:10]:  # Mostrar até 10
            msg += f"  • {info['nome']} ({info['cartao']})\n"
        if len(despesas_info) > 10:
            msg += f"\n  ... e mais {len(despesas_info) - 10} despesa(s)\n"
        msg += "\n⚠️ Esta ação NÃO pode ser desfeita!\n\nDeseja continuar?"
        
        resposta = messagebox.askyesno("Confirmar Deleção", msg, icon='warning')
        if not resposta:
            return
        
        # Deletar cada despesa do Excel
        deletadas = 0
        erros = 0
        
        for info in despesas_info:
            try:
                cartao = info['cartao']
                nome = info['nome']
                sheet = self.wb[cartao]
                
                # Encontrar linha no Excel
                linha_excel = None
                for row in range(2, sheet.max_row + 1):
                    if sheet.cell(row, 1).value == nome:
                        linha_excel = row
                        break
                
                if linha_excel:
                    # Deletar linha
                    sheet.delete_rows(linha_excel)
                    deletadas += 1
                else:
                    erros += 1
            except Exception as e:
                erros += 1
                print(f"Erro ao deletar {info['nome']}: {e}")
        
        # Salvar planilha
        try:
            self.wb.save(self.arquivo)
            
            # Recarregar workbook para garantir consistência
            self.wb = openpyxl.load_workbook(self.arquivo)
            
            # Atualizar visualização
            self.atualizar_visualizacao()
            
            # Mensagem de sucesso
            msg_resultado = f"✓ {deletadas} despesa(s) deletada(s) com sucesso!"
            if erros > 0:
                msg_resultado += f"\n⚠️ {erros} erro(s) encontrado(s)"
            messagebox.showinfo("Deleção Concluída", msg_resultado)
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar planilha: {e}")
    
    def editar_despesa_selecionada(self):
        """Abre diálogo para editar despesa selecionada globalmente"""
        selection = self.tree_despesas.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione uma despesa para editar")
            return
        
        item = selection[0]
        values = self.tree_despesas.item(item)['values']
        
        # values = [cartao, nome, valor, pagas, totais, restantes, percentual, total_pago]
        cartao_atual = values[0]
        nome_atual = values[1]
        valor_atual = float(str(values[2]).replace('R$ ', '').replace('.', '').replace(',', '.'))
        
        # Buscar a linha no Excel para obter parcela atual e mês
        sheet = self.wb[cartao_atual]
        linha_excel = None
        for row in range(2, sheet.max_row + 1):
            item_nome = sheet.cell(row, 1).value
            if item_nome == nome_atual:
                linha_excel = row
                break
        
        if not linha_excel:
            messagebox.showerror("Erro", "Despesa não encontrada no Excel")
            return
        
        # Obter parcelas atuais e mês onde está a parcela atual
        parcela_str = sheet.cell(linha_excel, 2).value  # "X/Y"
        try:
            parcela_atual, total_parcelas = map(int, parcela_str.split('/'))
        except:
            messagebox.showerror("Erro", "Formato de parcela inválido")
            return
        
        # Encontrar em qual mês a parcela atual está
        mes_parcela_atual = None
        meses_disponiveis = []
        for col in range(4, sheet.max_column + 1):
            mes = sheet.cell(1, col).value
            if mes:
                meses_disponiveis.append(mes)
                valor_celula = sheet.cell(linha_excel, col).value
                if valor_celula and float(valor_celula) > 0:
                    # Este é um mês com valor, verificar se é o mês da parcela atual
                    # Contar quantos meses com valor existem até aqui
                    meses_com_valor = 0
                    for c in range(4, col + 1):
                        if sheet.cell(linha_excel, c).value and float(sheet.cell(linha_excel, c).value) > 0:
                            meses_com_valor += 1
                    if meses_com_valor == parcela_atual:
                        mes_parcela_atual = mes
                        break
        
        if not mes_parcela_atual:
            mes_parcela_atual = meses_disponiveis[0] if meses_disponiveis else ""
        
        # Criar diálogo de edição
        dialog = tk.Toplevel(self.root)
        dialog.title(f"✏️ Editar Despesa: {nome_atual}")
        dialog.geometry("550x600")
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Frame principal com scroll
        canvas = tk.Canvas(dialog, bg='white', highlightthickness=0)
        scrollbar = ttk.Scrollbar(dialog, orient="vertical", command=canvas.yview)
        main_frame = tk.Frame(canvas, bg='white')
        
        main_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=main_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Suporte à roda do mouse
        def on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        
        canvas.bind_all("<MouseWheel>", on_mousewheel)
        dialog.bind("<Destroy>", lambda e: canvas.unbind_all("<MouseWheel>"))
        
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=20, pady=20)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Título
        tk.Label(main_frame, text=f"Editar Despesa", 
                font=('Segoe UI', 14, 'bold'), bg='white', fg='#2c3e50').pack(anchor='w', pady=(0,20))
        
        # Nome do item
        tk.Label(main_frame, text="Nome do Item:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w', pady=(5,0))
        nome_var = tk.StringVar(value=nome_atual)
        tk.Entry(main_frame, textvariable=nome_var, font=('Segoe UI', 11)).pack(fill=tk.X, pady=(5,15))
        
        # Valor da parcela
        tk.Label(main_frame, text="Valor da Parcela (R$):", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w', pady=(5,0))
        valor_var = tk.StringVar(value=f"{valor_atual:.2f}")
        tk.Entry(main_frame, textvariable=valor_var, font=('Segoe UI', 11)).pack(fill=tk.X, pady=(5,15))
        
        # Parcela atual
        tk.Label(main_frame, text="Parcela Atual:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w', pady=(5,0))
        tk.Label(main_frame, text="(Qual parcela está sendo paga no mês de referência abaixo)", 
                font=('Segoe UI', 9, 'italic'), bg='white', fg='#7f8c8d').pack(anchor='w')
        parcela_atual_var = tk.StringVar(value=str(parcela_atual))
        tk.Entry(main_frame, textvariable=parcela_atual_var, font=('Segoe UI', 11)).pack(fill=tk.X, pady=(5,15))
        
        # Total de parcelas
        tk.Label(main_frame, text="Total de Parcelas:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w', pady=(5,0))
        totais_var = tk.StringVar(value=str(total_parcelas))
        tk.Entry(main_frame, textvariable=totais_var, font=('Segoe UI', 11)).pack(fill=tk.X, pady=(5,15))
        
        # Mês de referência da parcela atual
        tk.Label(main_frame, text="Mês da Parcela Atual:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w', pady=(5,0))
        tk.Label(main_frame, text="(O mês onde a 'parcela atual' acima está sendo paga)", 
                font=('Segoe UI', 9, 'italic'), bg='white', fg='#7f8c8d').pack(anchor='w')
        mes_var = tk.StringVar(value=mes_parcela_atual)
        mes_combo = ttk.Combobox(main_frame, textvariable=mes_var, values=meses_disponiveis, state='readonly')
        mes_combo.pack(fill=tk.X, pady=(5,15))
        
        # Label de exemplo
        exemplo_label = tk.Label(main_frame, text="", font=('Segoe UI', 9), bg='#e8f5e9', 
                                fg='#2e7d32', wraplength=480, pady=10, padx=10)
        exemplo_label.pack(fill=tk.X, pady=(0,15))
        
        def atualizar_exemplo(*args):
            try:
                atual = int(parcela_atual_var.get())
                total = int(totais_var.get())
                mes = mes_var.get()
                
                if atual > 0 and total > 0 and atual <= total and mes:
                    idx_mes = meses_disponiveis.index(mes)
                    exemplos = []
                    if atual > 1 and idx_mes > 0:
                        mes_anterior = meses_disponiveis[idx_mes - 1]
                        exemplos.append(f"{mes_anterior}: {atual-1}/{total}")
                    exemplos.append(f"{mes}: {atual}/{total} ✓")
                    if atual < total and idx_mes < len(meses_disponiveis) - 1:
                        mes_proximo = meses_disponiveis[idx_mes + 1]
                        exemplos.append(f"{mes_proximo}: {atual+1}/{total}")
                    exemplo_label.config(text=f"📋 Exemplo: {' → '.join(exemplos)}")
                else:
                    exemplo_label.config(text="")
            except:
                exemplo_label.config(text="")
        
        parcela_atual_var.trace_add('write', atualizar_exemplo)
        totais_var.trace_add('write', atualizar_exemplo)
        mes_var.trace_add('write', atualizar_exemplo)
        atualizar_exemplo()
        
        # Aviso
        tk.Label(main_frame, text="⚠️ Esta edição recalculará TODAS as parcelas automaticamente", 
                font=('Segoe UI', 9, 'bold'), bg='#fff3cd', fg='#856404', 
                pady=10, padx=10, wraplength=480).pack(fill=tk.X, pady=(0,20))
        
        # Botões
        frame_botoes = tk.Frame(main_frame, bg='white')
        frame_botoes.pack(fill=tk.X, pady=(10,0))
        
        def salvar_edicao():
            try:
                # Validar campos
                novo_nome = nome_var.get().strip()
                novo_valor = float(valor_var.get().replace(',', '.'))
                nova_parcela_atual = int(parcela_atual_var.get())
                novo_total = int(totais_var.get())
                novo_mes = mes_var.get()
                
                if not novo_nome or novo_valor <= 0 or nova_parcela_atual <= 0 or novo_total <= 0:
                    messagebox.showerror("Erro", "Preencha todos os campos corretamente")
                    return
                
                if nova_parcela_atual > novo_total:
                    messagebox.showerror("Erro", "Parcela atual não pode ser maior que o total")
                    return
                
                # 🔍 VERIFICAR SE EXISTE DESPESA IDÊNTICA (mesmo nome, valor e total de parcelas)
                despesas_identicas = []
                for row in range(2, sheet.max_row + 1):
                    if row == linha_excel:  # Pular a linha atual
                        continue
                    item_nome = sheet.cell(row, 1).value
                    item_parcelas = sheet.cell(row, 2).value
                    item_valor = sheet.cell(row, 3).value
                    
                    if item_nome and item_valor and item_parcelas:
                        # Extrair total de parcelas do formato "X/Y"
                        try:
                            _, item_total_parcelas = map(int, item_parcelas.split('/'))
                        except:
                            continue
                        
                        # Comparar nome, valor (tolerância 0.01) e total de parcelas
                        if (item_nome.strip().lower() == novo_nome.lower() and 
                            abs(float(item_valor) - novo_valor) < 0.01 and
                            item_total_parcelas == novo_total):
                            despesas_identicas.append(row)
                
                # Se encontrou duplicatas, perguntar ao usuário
                if despesas_identicas:
                    # Criar diálogo de confirmação
                    msg = f"⚠️ ATENÇÃO: Encontrada(s) {len(despesas_identicas)} despesa(s) idêntica(s):\n\n"
                    msg += f"Nome: {novo_nome}\n"
                    msg += f"Valor: R$ {novo_valor:.2f}\n"
                    msg += f"Parcelas: {novo_total}x\n\n"
                    msg += "O que deseja fazer?\n\n"
                    msg += "• SIM: Mesclar todas em uma única despesa\n"
                    msg += "• NÃO: Manter despesas separadas\n"
                    msg += "• CANCELAR: Voltar à edição"
                    
                    resposta = messagebox.askyesnocancel("Despesas Idênticas Detectadas", msg)
                    
                    if resposta is None:  # CANCELAR
                        return
                    elif resposta:  # SIM - Mesclar
                        # Obter meses disponíveis atualizados para mesclagem
                        meses_para_mesclar = []
                        for col in range(4, sheet.max_column + 1):
                            mes = sheet.cell(1, col).value
                            if mes:
                                meses_para_mesclar.append(mes)
                        
                        # Mesclar: somar todas as parcelas em uma única despesa
                        self.mesclar_despesas_identicas(sheet, linha_excel, despesas_identicas, 
                                                       novo_nome, novo_valor, nova_parcela_atual, 
                                                       novo_total, novo_mes, meses_para_mesclar)
                        self.wb.save(self.arquivo)
                        
                        # Recarregar workbook
                        self.wb = openpyxl.load_workbook(self.arquivo)
                        
                        messagebox.showinfo("Sucesso", f"✓ {len(despesas_identicas) + 1} despesa(s) mesclada(s) com sucesso!")
                        dialog.destroy()
                        self.atualizar_visualizacao()
                        
                        # Atualizar gráficos também
                        if hasattr(self, 'atualizar_graficos'):
                            self.atualizar_graficos()
                        
                        return
                    # Se NÃO, continua com salvamento normal
                
                # Limpar todos os valores da linha atual
                for col in range(4, sheet.max_column + 1):
                    sheet.cell(linha_excel, col).value = None
                
                # Atualizar campos básicos
                sheet.cell(linha_excel, 1).value = novo_nome
                sheet.cell(linha_excel, 2).value = f"{nova_parcela_atual}/{novo_total}"
                sheet.cell(linha_excel, 3).value = novo_valor
                
                # Obter meses disponíveis atualizados
                meses_disponiveis_atual = []
                for col in range(4, sheet.max_column + 1):
                    mes = sheet.cell(1, col).value
                    if mes:
                        meses_disponiveis_atual.append(mes)
                
                # Encontrar índice do mês de referência
                idx_mes_ref = meses_disponiveis_atual.index(novo_mes)
                
                # Calcular índice da primeira parcela (1/N)
                idx_primeira_parcela = idx_mes_ref - (nova_parcela_atual - 1)
                
                # Verificar se precisa criar meses retroativamente
                if idx_primeira_parcela < 0:
                    meses_faltando = abs(idx_primeira_parcela)
                    
                    # Gerar nomes dos meses retroativos
                    from datetime import datetime
                    from dateutil.relativedelta import relativedelta
                    
                    # Pegar primeiro mês disponível e calcular meses anteriores
                    primeiro_mes_str = meses_disponiveis_atual[0]  # Ex: "AGOSTO/2025"
                    try:
                        mes_nome, ano = primeiro_mes_str.split('/')
                        meses_dict = {
                            'JANEIRO': 1, 'FEVEREIRO': 2, 'MARÇO': 3, 'ABRIL': 4,
                            'MAIO': 5, 'JUNHO': 6, 'JULHO': 7, 'AGOSTO': 8,
                            'SETEMBRO': 9, 'OUTUBRO': 10, 'NOVEMBRO': 11, 'DEZEMBRO': 12
                        }
                        mes_num = meses_dict[mes_nome.upper()]
                        data_primeiro_mes = datetime(int(ano), mes_num, 1)
                        
                        # Criar meses retroativos
                        novos_meses = []
                        for i in range(meses_faltando, 0, -1):
                            data_novo_mes = data_primeiro_mes - relativedelta(months=i)
                            mes_nome_novo = list(meses_dict.keys())[data_novo_mes.month - 1]
                            novo_mes_label = f"{mes_nome_novo}/{data_novo_mes.year}"
                            novos_meses.append(novo_mes_label)
                        
                        # Copiar todas as colunas existentes para a direita
                        max_col = sheet.max_column
                        for row_idx in range(1, sheet.max_row + 1):
                            # Copiar de trás para frente para não sobrescrever
                            for col_idx in range(max_col, 3, -1):
                                old_cell = sheet.cell(row_idx, col_idx)
                                new_cell = sheet.cell(row_idx, col_idx + meses_faltando)
                                new_cell.value = old_cell.value
                                if old_cell.has_style:
                                    new_cell.font = old_cell.font.copy()
                                    new_cell.border = old_cell.border.copy()
                                    new_cell.fill = old_cell.fill.copy()
                                    new_cell.number_format = old_cell.number_format
                                    new_cell.protection = old_cell.protection.copy()
                                    new_cell.alignment = old_cell.alignment.copy()
                        
                        # Adicionar headers dos novos meses
                        for i, novo_mes_label in enumerate(novos_meses):
                            sheet.cell(1, 4 + i).value = novo_mes_label
                            # Limpar valores das linhas de dados
                            for row_idx in range(2, sheet.max_row + 1):
                                sheet.cell(row_idx, 4 + i).value = None
                        
                        # Atualizar lista de meses disponíveis
                        meses_disponiveis_atual = novos_meses + meses_disponiveis_atual
                        idx_mes_ref = meses_disponiveis_atual.index(novo_mes)
                        idx_primeira_parcela = idx_mes_ref - (nova_parcela_atual - 1)
                        
                        messagebox.showinfo("Meses Criados", 
                            f"✓ {meses_faltando} mês(es) retroativo(s) criado(s):\n" + 
                            '\n'.join([f"  • {m}" for m in novos_meses]))
                    
                    except Exception as e:
                        import traceback
                        erro_detalhado = traceback.format_exc()
                        messagebox.showerror("Erro", f"Não foi possível criar meses retroativos:\n{e}\n\nDetalhes:\n{erro_detalhado}")
                        return
                
                # Verificar se precisa criar meses no futuro
                ultimo_mes_necessario = idx_primeira_parcela + novo_total - 1
                if ultimo_mes_necessario >= len(meses_disponiveis_atual):
                    meses_faltando_futuro = ultimo_mes_necessario - len(meses_disponiveis_atual) + 1
                    
                    # Gerar meses futuros
                    from datetime import datetime
                    from dateutil.relativedelta import relativedelta
                    
                    ultimo_mes_str = meses_disponiveis_atual[-1]
                    try:
                        mes_nome, ano = ultimo_mes_str.split('/')
                        meses_dict = {
                            'JANEIRO': 1, 'FEVEREIRO': 2, 'MARÇO': 3, 'ABRIL': 4,
                            'MAIO': 5, 'JUNHO': 6, 'JULHO': 7, 'AGOSTO': 8,
                            'SETEMBRO': 9, 'OUTUBRO': 10, 'NOVEMBRO': 11, 'DEZEMBRO': 12
                        }
                        mes_num = meses_dict[mes_nome.upper()]
                        data_ultimo_mes = datetime(int(ano), mes_num, 1)
                        
                        # Criar meses futuros
                        novos_meses_futuro = []
                        for i in range(1, meses_faltando_futuro + 1):
                            data_novo_mes = data_ultimo_mes + relativedelta(months=i)
                            mes_nome_novo = list(meses_dict.keys())[data_novo_mes.month - 1]
                            novo_mes_label = f"{mes_nome_novo}/{data_novo_mes.year}"
                            novos_meses_futuro.append(novo_mes_label)
                            
                            # Adicionar coluna
                            nova_col = sheet.max_column + 1
                            sheet.cell(1, nova_col).value = novo_mes_label
                        
                        # Atualizar lista de meses disponíveis
                        meses_disponiveis_atual.extend(novos_meses_futuro)
                        
                        messagebox.showinfo("Meses Criados",
                            f"✓ {meses_faltando_futuro} mês(es) futuro(s) criado(s):\n" +
                            '\n'.join([f"  • {m}" for m in novos_meses_futuro]))
                    
                    except Exception as e:
                        messagebox.showerror("Erro", f"Não foi possível criar meses futuros: {e}")
                        return
                
                # Preencher todas as parcelas
                parcelas_preenchidas = 0
                for i in range(novo_total):
                    idx_mes_parcela = idx_primeira_parcela + i
                    if 0 <= idx_mes_parcela < len(meses_disponiveis_atual):
                        col = 4 + idx_mes_parcela
                        sheet.cell(linha_excel, col).value = novo_valor
                        parcelas_preenchidas += 1
                
                # Salvar
                self.wb.save(self.arquivo)
                
                # Recarregar workbook para garantir que os dados estão atualizados
                self.wb = openpyxl.load_workbook(self.arquivo)
                
                messagebox.showinfo("Sucesso", f"Despesa '{novo_nome}' atualizada com sucesso!")
                dialog.destroy()
                self.atualizar_visualizacao()
                
                # Atualizar gráficos também
                if hasattr(self, 'atualizar_graficos'):
                    self.atualizar_graficos()
                
            except ValueError as e:
                import traceback
                erro_detalhado = traceback.format_exc()
                messagebox.showerror("Erro", f"Valores inválidos:\n{e}\n\nDetalhes:\n{erro_detalhado}")
            except Exception as e:
                import traceback
                erro_detalhado = traceback.format_exc()
                messagebox.showerror("Erro", f"Erro ao salvar:\n{e}\n\nDetalhes:\n{erro_detalhado}")
        
        tk.Button(frame_botoes, text="💾 Salvar", command=salvar_edicao,
                 bg='#27ae60', fg='white', font=('Segoe UI', 10, 'bold'),
                 padx=30, pady=10, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
        
        tk.Button(frame_botoes, text="❌ Cancelar", command=dialog.destroy,
                 bg='#e74c3c', fg='white', font=('Segoe UI', 10, 'bold'),
                 padx=30, pady=10, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
    
    def refresh_metrics_view(self):
        """Atualiza a visualização de métricas e gráficos"""
        self.atualizar_visualizacao()
        if hasattr(self, 'atualizar_graficos'):
            self.atualizar_graficos()
        messagebox.showinfo("Sucesso", "Métricas atualizadas!")
    
    def dialogo_editar_fatura(self):
        """Abre diálogo para editar valor da fatura"""
        valor_atual = self.total_fatura_mes_var.get()
        valor = simpledialog.askstring("Editar Fatura", 
                                      f"Digite o total da fatura de {self.selected_month_label}\n(Use '?' para fatura não fechada):",
                                      initialvalue=valor_atual)
        if valor is not None:
            valor = valor.strip()
            # Validar se é ? ou número válido
            if valor == '?':
                self.total_fatura_mes_var.set("?")
                self.atualizar_total_mes()
                messagebox.showinfo("Sucesso", "Total da fatura atualizado!")
            else:
                try:
                    valor_float = float(valor.replace(',', '.'))
                    self.total_fatura_mes_var.set(f"{valor_float:.2f}")
                    self.atualizar_total_mes()
                    messagebox.showinfo("Sucesso", "Total da fatura atualizado!")
                except:
                    messagebox.showerror("Erro", "Valor inválido. Use um número ou '?'")
    
    def build_card_tabs(self):
        """Constrói as abas de cartões (cards) disponíveis"""
        if not self.wb:
            return
        
        # Adicionar abas para cada sheet (cartão)
        for sheet_name in self.wb.sheetnames:
            # Frame para cada aba (não usado visualmente, mas mantém estrutura)
            frame = tk.Frame(self.cards_notebook, bg='white')
            self.cards_notebook.add(frame, text=sheet_name)
    
    def compute_month_filter_options(self, card_name: str | None = None):
        """Retorna lista de meses disponíveis nas colunas (colunas 4+) para um cartão opcional."""
        if not self.wb or not self.wb.sheetnames:
            return []
        
        # Pegar meses do cartão especificado ou do primeiro cartão
        sheet_name = card_name if card_name in self.wb.sheetnames else self.wb.sheetnames[0]
        first_sheet = self.wb[sheet_name]
        meses_disponiveis = []
        for col in range(4, first_sheet.max_column + 1):
            mes_nome = first_sheet.cell(1, col).value
            if mes_nome and isinstance(mes_nome, str):
                meses_disponiveis.append(mes_nome)
        
        return meses_disponiveis
    
    def on_month_change(self):
        """Callback quando o mês é alterado no combo"""
        self.selected_month_label = self.month_var.get()
        self.tendencia_manual = None  # Resetar tendência ao trocar de mês
        self.atualizar_visualizacao()
        self.carregar_total_fatura_mes()

    def on_card_tab_change(self, event=None):
        try:
            tab_id = self.cards_notebook.select()
            card_text = self.cards_notebook.tab(tab_id, 'text')
            if card_text and card_text in self.wb.sheetnames:
                # Filtrar visão principal para o cartão ativo
                self.selected_cards = [card_text]
                # Atualizar meses disponíveis para este cartão
                months_options = self.compute_month_filter_options(card_text)
                self.month_combo['values'] = months_options
                # Manter mês atual se existir; senão selecionar último disponível
                if self.selected_month_label not in months_options and months_options:
                    self.selected_month_label = months_options[-1]
                    self.month_var.set(self.selected_month_label)
                # Refresh
                self.atualizar_visualizacao()
                self.carregar_total_fatura_mes()
        except Exception:
            pass

    def on_card_tab_double_click(self, event=None):
        try:
            tab_id = self.cards_notebook.select()
            old_name = self.cards_notebook.tab(tab_id, 'text')
            if not old_name:
                return
            novo = simpledialog.askstring("Renomear Cartão", f"Novo nome para '{old_name}':", parent=self.root)
            if not novo or novo.strip() == old_name:
                return
            novo = novo.strip()
            if novo in self.wb.sheetnames:
                messagebox.showerror("Erro", f"Já existe um cartão com o nome '{novo}'.")
                return
            # Renomear sheet no workbook
            self.wb[old_name].title = novo
            self.wb.save(self.arquivo)
            # Atualizar UI: aba, lista selecionada e cores
            self.cards_notebook.tab(tab_id, text=novo)
            # Atualizar selected_cards
            self.selected_cards = [novo if c == old_name else c for c in self.selected_cards]
            # Manter cor
            if old_name in self.card_colors:
                self.card_colors[novo] = self.card_colors.pop(old_name)
            # Atualizar meses para novo cartão
            months_options = self.compute_month_filter_options(novo)
            self.month_combo['values'] = months_options
            if months_options and self.selected_month_label not in months_options:
                self.selected_month_label = months_options[-1]
                self.month_var.set(self.selected_month_label)
            # Refresh
            self.atualizar_visualizacao()
            self.carregar_total_fatura_mes()
            messagebox.showinfo("Sucesso", f"Cartão renomeado para '{novo}'.")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível renomear: {e}")
    
    def carregar_total_fatura_mes(self):
        """Carrega o total da fatura do mês selecionado das métricas"""
        if not self.selected_month_label:
            return
        
        key = f"{self.selected_month_label}_{self.ano_atual}"
        # Preferir valor por cartão, se existir
        total = None
        current_card = self.selected_cards[0] if self.selected_cards else None
        if current_card and self.metrics.get("faturas_por_cartao", {}).get(current_card, {}).get(key) is not None:
            total = self.metrics["faturas_por_cartao"][current_card][key]
        elif "faturas" in self.metrics and key in self.metrics["faturas"]:
            total = self.metrics["faturas"][key]
        if total is not None:
            if hasattr(self, 'total_fatura_mes_var'):
                # Se for ?, mostrar como string, senão formatar como float
                if total == '?':
                    self.total_fatura_mes_var.set("?")
                else:
                    self.total_fatura_mes_var.set(f"{total:.2f}")
                
                # Atualizar métrica À Vista automaticamente
                self.atualizar_metrica_a_vista()
                
                # Atualizar Total do Mês (indicador ao lado do seletor)
                self.atualizar_total_mes_indicador()
    
    def adicionar_cartao_rapido(self):
        """Adiciona um novo cartão e atualiza a interface de gráficos"""
        # Chamar o diálogo existente
        self.adicionar_cartao_dialog()
        
        # Após adicionar, recriar os botões no painel de gráficos
        if hasattr(self, 'card_buttons'):
            # Encontrar o frame de cartões
            for btn in self.card_buttons.values():
                parent = btn.master
                break
            else:
                return
            
            # Limpar botões antigos (exceto o botão +)
            for widget in list(parent.winfo_children()):
                if widget.cget('text') != '➕':
                    widget.destroy()
            
            self.card_buttons.clear()
            self.card_vars_graficos.clear()
            
            # Recriar botões para todos os cartões
            def criar_botao_cartao(card, cor):
                """Cria um botão toggle para o cartão com sua cor"""
                var = tk.BooleanVar(value=True)
                self.card_vars_graficos[card] = var
                
                def toggle_card():
                    current = var.get()
                    var.set(not current)
                    # Atualizar aparência do botão
                    if var.get():
                        btn.config(relief=tk.RAISED, bg=cor, fg='white')
                    else:
                        btn.config(relief=tk.SUNKEN, bg='#ecf0f1', fg='#7f8c8d')
                    self.atualizar_graficos()
                
                btn = tk.Button(parent, text=card, command=toggle_card,
                              bg=cor, fg='white', font=('Segoe UI', 10, 'bold'),
                              padx=12, pady=6, relief=tk.RAISED, cursor='hand2',
                              activebackground=cor, activeforeground='white')
                btn.pack(side=tk.LEFT, padx=3)
                self.card_buttons[card] = btn
                return btn
            
            # Criar botões para cada cartão
            for card in self.selected_cards:
                cor = self.card_colors.get(card, '#95a5a6')
                criar_botao_cartao(card, cor)
            
            # Atualizar gráficos
            self.atualizar_graficos()
    def adicionar_cartao_dialog(self):
        """Abre diálogo para adicionar novo cartão"""
        if not self.wb:
            messagebox.showwarning("Aviso", "Nenhuma planilha carregada")
            return
        
        nome = simpledialog.askstring("Adicionar Cartão", 
                                      "Digite o nome do novo cartão:",
                                      parent=self.root)
        
        if not nome:
            return
        
        # Verificar se já existe
        if nome in self.wb.sheetnames:
            messagebox.showerror("Erro", f"Cartão '{nome}' já existe!")
            return
        
        try:
            # Criar nova sheet
            new_sheet = self.wb.create_sheet(nome)
            
            # Copiar estrutura de cabeçalhos de uma sheet existente
            if self.wb.sheetnames:
                ref_sheet = self.wb[self.wb.sheetnames[0]]
                for col in range(1, ref_sheet.max_column + 1):
                    header_value = ref_sheet.cell(1, col).value
                    new_sheet.cell(1, col).value = header_value
                    # Copiar estilo
                    new_sheet.cell(1, col).font = Font(bold=True)
                    new_sheet.cell(1, col).fill = PatternFill(start_color='D3D3D3', 
                                                               end_color='D3D3D3', 
                                                               fill_type='solid')
            else:
                # Estrutura básica se não houver sheets
                new_sheet.cell(1, 1).value = "ITEM"
                new_sheet.cell(1, 2).value = "N° PARCELAS"
                new_sheet.cell(1, 3).value = "VALOR PARCELA"
                # Adicionar meses
                meses = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
                        "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]
                for i, mes in enumerate(meses):
                    new_sheet.cell(1, 4 + i).value = mes
            
            self.wb.save(self.arquivo)
            
            # Adicionar à lista de cartões selecionados
            self.selected_cards.append(nome)
            
            # Atribuir cor ao novo cartão
            idx = len(self.card_colors)
            self.card_colors[nome] = self.cores_disponiveis[idx % len(self.cores_disponiveis)]
            
            messagebox.showinfo("Sucesso", f"Cartão '{nome}' criado com sucesso!")
            
            # Recarregar interface
            self.init_state_after_load()
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao criar cartão: {e}")
    
    def excluir_cartao_dialog(self):
        """Abre diálogo para excluir um cartão existente"""
        if not self.wb or not self.wb.sheetnames:
            messagebox.showwarning("Aviso", "Nenhum cartão disponível para excluir")
            return
        
        # Se houver apenas 1 cartão, confirmar se realmente quer excluir
        if len(self.wb.sheetnames) == 1:
            if not messagebox.askyesno("Confirmar", 
                                       "Este é o único cartão. Tem certeza que deseja excluí-lo?\n"
                                       "A planilha ficará vazia."):
                return
        
        # Criar dialog de seleção
        dialog = tk.Toplevel(self.root)
        dialog.title("Excluir Cartão")
        dialog.geometry("350x250")
        dialog.transient(self.root)
        dialog.grab_set()
        
        tk.Label(dialog, text="⚠️ Selecione o cartão para excluir:", 
                font=('Segoe UI', 11, 'bold'), fg='#e74c3c').pack(pady=10)
        
        tk.Label(dialog, text="Esta ação é IRREVERSÍVEL!", 
                font=('Segoe UI', 9), fg='#95a5a6').pack()
        
        # Listbox com cartões
        list_frame = tk.Frame(dialog)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, 
                            font=('Segoe UI', 10))
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=listbox.yview)
        
        for sheet_name in self.wb.sheetnames:
            listbox.insert(tk.END, sheet_name)
        
        def confirmar_exclusao():
            sel = listbox.curselection()
            if not sel:
                messagebox.showwarning("Aviso", "Selecione um cartão para excluir")
                return
            
            cartao_nome = listbox.get(sel[0])
            
            # Confirmação final
            resposta = messagebox.askyesno(
                "⚠️ Confirmar Exclusão",
                f"Tem certeza que deseja EXCLUIR o cartão:\n\n'{cartao_nome}'\n\n"
                f"Todas as despesas deste cartão serão PERDIDAS!\n"
                f"Esta ação NÃO PODE ser desfeita!",
                icon='warning'
            )
            
            if not resposta:
                return
            
            try:
                # Remover sheet do workbook
                if cartao_nome in self.wb.sheetnames:
                    del self.wb[cartao_nome]
                    self.wb.save(self.arquivo)
                
                # Remover das listas internas
                if cartao_nome in self.selected_cards:
                    self.selected_cards.remove(cartao_nome)
                
                if cartao_nome in self.card_colors:
                    del self.card_colors[cartao_nome]
                
                # Limpar métricas do cartão
                if hasattr(self, 'metrics') and 'faturas_por_cartao' in self.metrics:
                    if cartao_nome in self.metrics['faturas_por_cartao']:
                        del self.metrics['faturas_por_cartao'][cartao_nome]
                        self.save_metrics()
                
                # Limpar nomes amigáveis do cartão
                if cartao_nome in self.friendly_names_by_card:
                    del self.friendly_names_by_card[cartao_nome]
                    self._save_friendly_names()
                
                # Reconstruir abas
                if hasattr(self, 'cards_notebook'):
                    for child in self.cards_notebook.winfo_children():
                        child.destroy()
                    self.build_card_tabs()
                
                # Se não houver mais cartões, limpar selected_cards
                if not self.wb.sheetnames:
                    self.selected_cards = []
                elif not self.selected_cards and self.wb.sheetnames:
                    # Selecionar o primeiro disponível
                    self.selected_cards = [self.wb.sheetnames[0]]
                
                self.atualizar_visualizacao()
                
                messagebox.showinfo("Sucesso", f"Cartão '{cartao_nome}' excluído com sucesso!")
                dialog.destroy()
                
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao excluir cartão: {e}")
        
        # Botões
        btn_frame = tk.Frame(dialog)
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text="🗑️ Excluir", command=confirmar_exclusao,
                 bg='#e74c3c', fg='white', font=('Segoe UI', 10, 'bold'),
                 padx=20, pady=5).pack(side=tk.LEFT, padx=5)
        
        tk.Button(btn_frame, text="Cancelar", command=dialog.destroy,
                 bg='#95a5a6', fg='white', font=('Segoe UI', 10, 'bold'),
                 padx=20, pady=5).pack(side=tk.LEFT, padx=5)

    def adicionar_despesa_dialog(self):
        """Abre diálogo para adicionar nova despesa com cálculo inteligente de parcelas"""
        if not self.wb:
            messagebox.showwarning("Aviso", "Nenhuma planilha carregada")
            return
        
        dialog = tk.Toplevel(self.root)
        dialog.title("➕ Adicionar Nova Despesa")
        dialog.geometry("550x550")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Frame principal
        main_frame = tk.Frame(dialog, bg='white', padx=20, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        tk.Label(main_frame, text="Nova Despesa (Criação Única Inteligente)", 
                font=('Segoe UI', 14, 'bold'), bg='white').pack(pady=(0,15))
        
        tk.Label(main_frame, text="💡 Informe em qual parcela está e o sistema calculará automaticamente meses anteriores e futuros", 
                font=('Segoe UI', 9, 'italic'), bg='white', fg='#7f8c8d', wraplength=500).pack(pady=(0,15))
        
        # Cartão
        tk.Label(main_frame, text="Cartão:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w')
        cartao_var = tk.StringVar(value=self.wb.sheetnames[0] if self.wb.sheetnames else "")
        cartao_combo = ttk.Combobox(main_frame, textvariable=cartao_var, values=self.wb.sheetnames, state='readonly')
        cartao_combo.pack(fill=tk.X, pady=(0,10))
        
        # Nome da despesa
        tk.Label(main_frame, text="Nome da despesa:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w')
        nome_var = tk.StringVar()
        tk.Entry(main_frame, textvariable=nome_var, font=('Segoe UI', 10)).pack(fill=tk.X, pady=(0,10))
        
        # Valor (pode ser total ou por parcela)
        tk.Label(main_frame, text="Valor:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w')
        valor_var = tk.StringVar()
        tk.Entry(main_frame, textvariable=valor_var, font=('Segoe UI', 10)).pack(fill=tk.X, pady=(0,6))
        
        valor_tipo_var = tk.StringVar(value='parcela')
        tipo_frame = tk.Frame(main_frame, bg='white')
        tipo_frame.pack(fill=tk.X, pady=(0,6))
        tk.Label(tipo_frame, text="Tipo do valor:", font=('Segoe UI', 9, 'bold'), bg='white').pack(side=tk.LEFT)
        ttk.Radiobutton(tipo_frame, text='Valor da parcela', value='parcela', variable=valor_tipo_var).pack(side=tk.LEFT, padx=8)
        ttk.Radiobutton(tipo_frame, text='Valor total da compra', value='total', variable=valor_tipo_var).pack(side=tk.LEFT, padx=8)
        
        valor_calc_label = tk.Label(main_frame, text="", font=('Segoe UI', 9), bg='#eef9ff', fg='#2c3e50', wraplength=500, pady=6, padx=8)
        valor_calc_label.pack(fill=tk.X, pady=(0,10))
        
        # Frame para parcelas (lado a lado)
        frame_parcelas = tk.Frame(main_frame, bg='white')
        frame_parcelas.pack(fill=tk.X, pady=(0,10))
        
        # Parcela atual
        frame_atual = tk.Frame(frame_parcelas, bg='white')
        frame_atual.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0,5))
        tk.Label(frame_atual, text="Parcela atual (neste mês):", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w')
        parcela_atual_var = tk.StringVar(value="1")
        tk.Entry(frame_atual, textvariable=parcela_atual_var, font=('Segoe UI', 10), width=10).pack(anchor='w')
        
        # Total de parcelas
        frame_total = tk.Frame(frame_parcelas, bg='white')
        frame_total.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5,0))
        tk.Label(frame_total, text="Total de parcelas:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w')
        totais_var = tk.StringVar(value="1")
        tk.Entry(frame_total, textvariable=totais_var, font=('Segoe UI', 10), width=10).pack(anchor='w')
        
        # Mês da informação
        tk.Label(main_frame, text="Mês desta informação:", font=('Segoe UI', 10, 'bold'), bg='white').pack(anchor='w', pady=(10,0))
        tk.Label(main_frame, text="(O mês onde a 'parcela atual' está sendo paga)", 
                font=('Segoe UI', 9, 'italic'), bg='white', fg='#7f8c8d').pack(anchor='w')
        meses_disponiveis = []
        if self.wb.sheetnames:
            sheet = self.wb[self.wb.sheetnames[0]]
            for col in range(4, sheet.max_column + 1):
                mes = sheet.cell(1, col).value
                if mes:
                    meses_disponiveis.append(mes)
        mes_var = tk.StringVar(value=self.selected_month_label if self.selected_month_label in meses_disponiveis else meses_disponiveis[0] if meses_disponiveis else "")
        mes_combo = ttk.Combobox(main_frame, textvariable=mes_var, values=meses_disponiveis, state='readonly')
        mes_combo.pack(fill=tk.X, pady=(5,15))
        
        # Label de exemplo
        exemplo_label = tk.Label(main_frame, text="", font=('Segoe UI', 9), bg='#e8f5e9', 
                                fg='#2e7d32', wraplength=500, pady=10, padx=10)
        exemplo_label.pack(fill=tk.X, pady=(0,15))
        
        def atualizar_exemplo(*args):
            try:
                atual = int(parcela_atual_var.get())
                total = int(totais_var.get())
                mes = mes_var.get()
                
                if atual > 0 and total > 0 and atual <= total and mes:
                    # Encontrar índice do mês
                    idx_mes = meses_disponiveis.index(mes)
                    
                    # Calcular exemplos
                    exemplos = []
                    if atual > 1 and idx_mes > 0:
                        mes_anterior = meses_disponiveis[idx_mes - 1]
                        exemplos.append(f"{mes_anterior}: {atual-1}/{total}")
                    
                    exemplos.append(f"{mes}: {atual}/{total} ✓")
                    
                    if atual < total and idx_mes < len(meses_disponiveis) - 1:
                        mes_proximo = meses_disponiveis[idx_mes + 1]
                        exemplos.append(f"{mes_proximo}: {atual+1}/{total}")
                    
                    exemplo_label.config(text=f"📋 Exemplo: {' → '.join(exemplos)}")
                else:
                    exemplo_label.config(text="")
            except:
                exemplo_label.config(text="")
        
        parcela_atual_var.trace_add('write', atualizar_exemplo)
        totais_var.trace_add('write', atualizar_exemplo)
        mes_combo.bind('<<ComboboxSelected>>', atualizar_exemplo)
        atualizar_exemplo()
        # Atualizar cálculo de valores
        def atualizar_valor_calc(*args):
            try:
                total = int(totais_var.get())
                val = float((valor_var.get() or '0').replace(',', '.'))
                if total <= 0 or val <= 0:
                    valor_calc_label.config(text="")
                    return
                if valor_tipo_var.get() == 'total':
                    parcela = val / total
                    valor_calc_label.config(text=f"📐 Valor da parcela calculado: {format_brl(parcela)}")
                else:
                    total_calc = val * total
                    valor_calc_label.config(text=f"📐 Valor total estimado: {format_brl(total_calc)}")
            except Exception:
                valor_calc_label.config(text="")

        valor_var.trace_add('write', atualizar_valor_calc)
        totais_var.trace_add('write', atualizar_valor_calc)
        valor_tipo_var.trace_add('write', lambda *a: atualizar_valor_calc())
        atualizar_valor_calc()
        
        def salvar():
            try:
                cartao = cartao_var.get()
                nome = nome_var.get()
                valor_input = float(valor_var.get().replace(',', '.'))
                parcela_atual = int(parcela_atual_var.get())
                totais = int(totais_var.get())
                mes_info = mes_var.get()
                
                if not nome or valor_input <= 0 or totais <= 0 or parcela_atual <= 0:
                    messagebox.showerror("Erro", "Preencha todos os campos corretamente")
                    return
                
                if parcela_atual > totais:
                    messagebox.showerror("Erro", "Parcela atual não pode ser maior que o total")
                    return
                
                # Encontrar índice do mês da informação
                idx_mes_info = meses_disponiveis.index(mes_info)
                
                # Calcular mês inicial (onde começa a parcela 1/N)
                idx_mes_inicial = idx_mes_info - (parcela_atual - 1)
                
                if idx_mes_inicial < 0:
                    messagebox.showwarning("Aviso", 
                                          f"A parcela 1/{totais} seria em um mês anterior a {meses_disponiveis[0]}. "
                                          f"As parcelas começarão a partir de {meses_disponiveis[0]}.")
                    idx_mes_inicial = 0
                
                # Adicionar despesa na planilha
                sheet = self.wb[cartao]
                nova_linha = sheet.max_row + 1
                sheet.cell(nova_linha, 1).value = nome
                sheet.cell(nova_linha, 2).value = f"{parcela_atual}/{totais}"  # Guarda a parcela atual
                # Calcular valor de cada parcela conforme tipo
                if valor_tipo_var.get() == 'total':
                    valor_parcela_final = round(valor_input / totais, 2)
                else:
                    valor_parcela_final = round(valor_input, 2)
                sheet.cell(nova_linha, 3).value = valor_parcela_final
                
                # Preencher os valores nos meses correspondentes
                for i in range(totais):
                    idx_mes = idx_mes_inicial + i
                    if 0 <= idx_mes < len(meses_disponiveis):
                        col = 4 + idx_mes
                        if col <= sheet.max_column:
                            sheet.cell(nova_linha, col).value = valor_parcela_final
                
                self.wb.save(self.arquivo)
                self.atualizar_visualizacao()
                
                # Mensagem de sucesso com detalhes
                mes_inicial_nome = meses_disponiveis[max(0, idx_mes_inicial)]
                mes_final_idx = min(idx_mes_inicial + totais - 1, len(meses_disponiveis) - 1)
                mes_final_nome = meses_disponiveis[mes_final_idx]
                
                messagebox.showinfo("Sucesso", 
                                   f"✓ Despesa '{nome}' adicionada!\n\n"
                                   f"Parcelas: {totais}x de {format_brl(valor_parcela_final)}\n"
                                   f"Período: {mes_inicial_nome} a {mes_final_nome}\n"
                                   f"Parcela atual ({mes_info}): {parcela_atual}/{totais}")
                dialog.destroy()
                
            except ValueError as e:
                messagebox.showerror("Erro", f"Valor inválido: {e}")
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao adicionar: {e}")
        
        tk.Button(main_frame, text="✓ Adicionar", command=salvar,
                 bg='#27ae60', fg='white', font=('Segoe UI', 11, 'bold'),
                 padx=30, pady=10, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
        
        tk.Button(main_frame, text="✕ Cancelar", command=dialog.destroy,
                 bg='#95a5a6', fg='white', font=('Segoe UI', 11, 'bold'),
                 padx=30, pady=10, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
    
    def dialogo_editar_faturas_vencidas(self):
        """Abre diálogo para editar faturas vencidas"""
        messagebox.showinfo("Editar Faturas Vencidas", "Funcionalidade em desenvolvimento")
    
    def salvar_planilha(self):
        """Salva dados no formato JSON (e cria backup Excel)"""
        try:
            # Salvar JSON (formato principal)
            self.salvar_dados_json()
            self.save_metrics()
            
            # Criar backup Excel (opcional, para compatibilidade)
            if self.wb:
                self.sincronizar_json_para_excel()
                self.wb.save(self.arquivo_backup)
            
            messagebox.showinfo("Sucesso", f"✓ Dados salvos com sucesso!\n\nArquivo: {self.arquivo_dados}\nBackup: {self.arquivo_backup}")
            self.status_bar.config(text=f"✓ Salvo: {datetime.now().strftime('%H:%M:%S')}")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar: {e}")
    
    def exportar_csv(self):
        """Exporta dados para CSV"""
        messagebox.showinfo("Exportar CSV", "Funcionalidade em desenvolvimento")

    def importar_fatura_pdf(self):
        """Fluxo principal para importar uma fatura em PDF e sugerir inclusão/atualização de despesas."""
        if not self.wb:
            messagebox.showwarning("Aviso", "Nenhuma planilha carregada")
            return
        caminho = filedialog.askopenfilename(title="Selecione a fatura PDF", filetypes=(("PDF","*.pdf"),))
        if not caminho:
            return
        try:
            # Carregar senhas salvas
            self._load_pdf_passwords()
            # Primeiro tentativa sem senha (ou com salva se existir)
            banco = None
            last4 = None
            senha_usada = None
            tentativa_senha = None
            # Detectar banco preliminar (sem senha) para chave
            banco_tmp, _ = detectar_banco_e_cartao(caminho)
            if banco_tmp and banco_tmp != 'generico' and banco_tmp in self.pdf_passwords:
                tentativa_senha = self.pdf_passwords[banco_tmp]
            try:
                banco, last4 = detectar_banco_e_cartao(caminho, password=tentativa_senha)
            except Exception:
                banco, last4 = detectar_banco_e_cartao(caminho, password=None)
            # Se falhar parse inicial e PDF exigir senha, solicitar
            if banco == 'generico':
                # Tentar abrir com pdfplumber para ver se pede senha
                import pdfplumber
                try:
                    with pdfplumber.open(caminho):
                        pass
                except Exception as e_open:
                    # Possível PDF protegido
                    if 'password' in str(e_open).lower() or 'encrypted' in str(e_open).lower():
                        senha = simpledialog.askstring("Senha do PDF", "Informe a senha da fatura (será salva para este banco)", show='*')
                        if senha:
                            # Redetectar banco com senha
                            banco, last4 = detectar_banco_e_cartao(caminho, password=senha)
                            senha_usada = senha
                            if banco and banco != 'generico':
                                self.pdf_passwords[banco] = senha
                                self._save_pdf_passwords()
            # Preparar nome do cartão
            nome_cartao_sugerido = banco.upper() if banco else "CARTAO"
            if last4:
                nome_cartao_sugerido = f"{nome_cartao_sugerido}-{last4}"
            transacoes = parse_fatura_generica(caminho, password=senha_usada or tentativa_senha)
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao ler PDF: {e}")
            return
        if not transacoes:
            messagebox.showinfo("Importar PDF", "Nenhuma transação detectada.")
            return
        # Abrir preview permitindo editar o nome do cartão a ser criado
        self._dialogo_preview_pdf(transacoes, caminho, preselect_cartao=nome_cartao_sugerido, suggested_cartao_name=nome_cartao_sugerido)

    def _dialogo_preview_pdf(self, transacoes, caminho_pdf, preselect_cartao: str | None = None, suggested_cartao_name: str | None = None):
        dialog = tk.Toplevel(self.root)
        dialog.title("Pré-visualização da Fatura PDF")
        # Tornar o diálogo grande e redimensionável, centralizado
        try:
            sw = self.root.winfo_screenwidth()
            sh = self.root.winfo_screenheight()
            ww = min(1100, int(sw * 0.9))
            wh = min(800, int(sh * 0.85))
            x = (sw - ww) // 2
            y = (sh - wh) // 2
            dialog.geometry(f"{ww}x{wh}+{x}+{y}")
            dialog.minsize(800, 600)
        except Exception:
            dialog.geometry("1000x700")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text=f"Arquivo: {os.path.basename(caminho_pdf)}", font=('Segoe UI',10,'bold')).pack(anchor='w', padx=10, pady=5)

        top_frame = tk.Frame(dialog)
        top_frame.pack(fill=tk.X, padx=10)
        # Opções de destino: usar existente ou criar novo
        criar_novo_var = tk.BooleanVar(value=(preselect_cartao not in self.wb.sheetnames if preselect_cartao else True))
        tk.Checkbutton(top_frame, text="Criar novo cartão", variable=criar_novo_var).pack(side=tk.LEFT)
        # Nome do novo cartão
        tk.Label(top_frame, text="Nome:", font=('Segoe UI',9,'bold')).pack(side=tk.LEFT, padx=(8,0))
        nome_novo_var = tk.StringVar(value=suggested_cartao_name or (preselect_cartao or 'NOVO CARTAO'))
        entry_novo = ttk.Entry(top_frame, textvariable=nome_novo_var, width=24)
        entry_novo.pack(side=tk.LEFT, padx=(4,10))
        # Ou selecionar existente
        tk.Label(top_frame, text="ou existente:", font=('Segoe UI',9)).pack(side=tk.LEFT)
        cartao_var = tk.StringVar()
        combo_cartao = ttk.Combobox(top_frame, textvariable=cartao_var, values=self.wb.sheetnames, state='readonly', width=25)
        combo_cartao.pack(side=tk.LEFT, padx=5)
        if self.wb.sheetnames:
            if preselect_cartao and preselect_cartao in self.wb.sheetnames:
                cartao_var.set(preselect_cartao)
            else:
                cartao_var.set(self.wb.sheetnames[0])
        # Habilitar/desabilitar campos conforme opção
        def toggle_destino(*args):
            if criar_novo_var.get():
                entry_novo.config(state='normal')
                combo_cartao.config(state='disabled')
            else:
                entry_novo.config(state='disabled')
                combo_cartao.config(state='readonly')
        criar_novo_var.trace_add('write', lambda *a: toggle_destino())
        toggle_destino()

        tk.Label(top_frame, text="Mês referência:", font=('Segoe UI',9,'bold')).pack(side=tk.LEFT, padx=(15,0))
        meses_disp = self.compute_month_filter_options()
        mes_var = tk.StringVar(value=self.selected_month_label or (meses_disp[-1] if meses_disp else ''))
        combo_mes = ttk.Combobox(top_frame, textvariable=mes_var, values=meses_disp, state='readonly', width=18)
        combo_mes.pack(side=tk.LEFT, padx=5)

        overwrite_var = tk.BooleanVar(value=False)
        tk.Checkbutton(top_frame, text="Sobrescrever se existir", variable=overwrite_var).pack(side=tk.LEFT, padx=(15,0))
        
        # Botão para visualizar PDF
        btn_view_pdf = tk.Button(top_frame, text="📄 Ver PDF", command=lambda: self._abrir_visualizador_pdf(caminho_pdf),
                                bg='#3498db', fg='white', font=('Segoe UI',9), padx=10, pady=3)
        btn_view_pdf.pack(side=tk.LEFT, padx=(10,0))
        
        # Botão Importar no topo (atalho visual)
        top_actions = tk.Frame(top_frame)
        top_actions.pack(side=tk.RIGHT)
        import_top_btn = tk.Button(top_actions, text="Importar", bg='#27ae60', fg='white',
                                   font=('Segoe UI',9,'bold'), padx=16, pady=4)
        import_top_btn.pack(side=tk.RIGHT, padx=(6,0))
        
        # Nova linha para filtros de exclusão (transações importadas)
        filtros_trans_frame = tk.Frame(dialog)
        filtros_trans_frame.pack(fill=tk.X, padx=10, pady=(5,0))
        
        # Filtro: apenas parceladas
        parcelas_only_var = tk.BooleanVar(value=False)
        # Filtro: excluir à vista (1/1)
        excluir_a_vista_var = tk.BooleanVar(value=False)
        
        # Mapeamentos manuais: indice_transacao -> row existente
        mapping_idx_to_row = {}
        
        def _is_avista(parcelas_val):
            """Retorna True se a transação for à vista (1/1 ou sem info). Aceita tuple/list/string."""
            if not parcelas_val:
                return True
            try:
                # tuple/list
                if isinstance(parcelas_val, (tuple, list)) and len(parcelas_val) >= 2:
                    p_atual = int(str(parcelas_val[0]).strip())
                    p_total = int(str(parcelas_val[1]).strip())
                    return p_atual == 1 and p_total == 1
                # string "X/Y"
                if isinstance(parcelas_val, str) and '/' in parcelas_val:
                    a, b = [s.strip() for s in parcelas_val.split('/', 1)]
                    return int(a) == 1 and int(b) == 1
            except Exception:
                return False
            return False

        def _has_parcelas_maiores_que_um(parcelas_val):
            """True se houver informação de parcelas e total > 1."""
            try:
                if isinstance(parcelas_val, (tuple, list)) and len(parcelas_val) >= 2:
                    return int(str(parcelas_val[1]).strip()) > 1
                if isinstance(parcelas_val, str) and '/' in parcelas_val:
                    a, b = [s.strip() for s in parcelas_val.split('/', 1)]
                    return int(b) > 1
            except Exception:
                return False
            return False

        def atualizar_filtro():
            # Limpar tree
            for item in tree.get_children():
                tree.delete(item)
            
            # Filtrar transações
            trans_filtradas_idx = []
            for i, t in enumerate(transacoes):
                # Filtro: excluir à vista
                if excluir_a_vista_var.get() and _is_avista(getattr(t, 'parcelas', None)):
                    continue
                # Filtro: apenas parceladas
                if parcelas_only_var.get() and not _has_parcelas_maiores_que_um(getattr(t, 'parcelas', None)):
                    continue
                if busca_trans_var.get():
                    termo = busca_trans_var.get().strip().lower()
                    if termo and termo not in (t.descricao or '').lower():
                        continue
                trans_filtradas_idx.append(i)
            
            # Repopular
            for i in trans_filtradas_idx:
                t = transacoes[i]
                data_str = t.data.strftime('%d/%m') if t.data else ''
                parc_str = f"{t.parcelas[0]}/{t.parcelas[1]}" if t.parcelas else ''
                vinculo = ''
                if i in mapping_idx_to_row:
                    try:
                        r = mapping_idx_to_row[i]
                        nome_vinc = str(self.wb[cartao_var.get()].cell(r,1).value or '')
                        vinculo = nome_vinc
                    except Exception:
                        vinculo = ''
                tree.insert('', 'end', iid=f"t{i}", values=(data_str, t.descricao, f"{t.valor:,.2f}".replace(',', 'X').replace('.', ',').replace('X','.'), parc_str, vinculo))
            
            status_lbl.config(text=f"{len(trans_filtradas_idx)} transações exibidas de {len(transacoes)} detectadas.")
        
        # Checkboxes de filtro na nova linha
        tk.Checkbutton(filtros_trans_frame, text="🔍 Apenas parceladas", variable=parcelas_only_var, 
                      command=atualizar_filtro, font=('Segoe UI',9,'bold'), fg='#3498db').pack(side=tk.LEFT, padx=(0,15))
        
        tk.Checkbutton(filtros_trans_frame, text="🚫 Excluir à vista (1/1)", variable=excluir_a_vista_var, 
                      command=atualizar_filtro, font=('Segoe UI',9,'bold'), fg='#e74c3c').pack(side=tk.LEFT, padx=(0,15))
        
        # Busca por descrição nas transações importadas
        tk.Label(filtros_trans_frame, text="Buscar:", font=('Segoe UI',9)).pack(side=tk.LEFT, padx=(12,3))
        busca_trans_var = tk.StringVar(value='')
        ent_busca_trans = ttk.Entry(filtros_trans_frame, textvariable=busca_trans_var, width=24)
        ent_busca_trans.pack(side=tk.LEFT)
        ent_busca_trans.bind('<KeyRelease>', lambda e: atualizar_filtro())
        
        # Botão para editar valor da transação selecionada
        def editar_valor_transacao():
            sel = tree.selection()
            if not sel:
                messagebox.showwarning('Aviso', 'Selecione uma transação para editar o valor.')
                return
            iid = sel[0]
            try:
                idx = int(iid[1:]) if iid.startswith('t') else tree.index(iid)
                t = transacoes[idx]
                
                # Dialog para editar valor
                novo_valor_str = simpledialog.askstring(
                    "Editar Valor",
                    f"Transação: {t.descricao}\n\nValor atual: R$ {t.valor:.2f}\n\nNovo valor (use vírgula para centavos):",
                    parent=dialog
                )
                if not novo_valor_str:
                    return
                
                try:
                    novo_valor = float(novo_valor_str.replace(',', '.').strip())
                    if novo_valor <= 0:
                        messagebox.showerror('Erro', 'Valor deve ser maior que zero.')
                        return
                    
                    # Atualizar valor na transação
                    transacoes[idx].valor = novo_valor
                    
                    # Atualizar display
                    atualizar_filtro()
                    messagebox.showinfo('Sucesso', f'Valor atualizado para R$ {novo_valor:.2f}')
                except ValueError:
                    messagebox.showerror('Erro', 'Valor inválido. Use formato numérico (ex: 123.45 ou 123,45)')
            except Exception as e:
                messagebox.showerror('Erro', f'Falha ao editar: {e}')
        
        tk.Button(filtros_trans_frame, text="✏️ Editar Valor", command=editar_valor_transacao, 
                 bg='#f39c12', fg='white', font=('Segoe UI',9,'bold'), padx=10, pady=2).pack(side=tk.LEFT, padx=(15,0))

        # Frame para a lista principal com scrollbar
        list_frame = tk.Frame(dialog)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10,4))

        cols = ("data","descricao","valor","parcelas","vinculo")
        tree = ttk.Treeview(list_frame, columns=cols, show='headings', height=14, selectmode='extended')
        for c in cols:
            tree.heading(c, text=c.capitalize())
            if c == 'descricao':
                tree.column(c, width=320)
            elif c == 'vinculo':
                tree.column(c, width=240)
            else:
                tree.column(c, width=120)
        scroll_y_main = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scroll_y_main.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y_main.pack(side=tk.RIGHT, fill=tk.Y)

        # Status label (criado antes para ser atualizado pelo filtro)
        status_lbl = tk.Label(dialog, text=f"{len(transacoes)} transações detectadas.", fg='#2c3e50', font=('Segoe UI',9))
        status_lbl.pack(anchor='w', padx=12)
        # Popular tree inicial
        atualizar_filtro()

        # ===== Painel de seleção de despesa parcelada existente =====
        selec_frame = tk.Frame(dialog)
        selec_frame.pack(fill=tk.BOTH, expand=False, padx=10, pady=(4,8))
        tk.Label(selec_frame, text="Despesas parceladas existentes (para o cartão e mês selecionados)", font=('Segoe UI',9,'bold')).pack(anchor='w')
        filtros_frame = tk.Frame(selec_frame)
        filtros_frame.pack(fill=tk.X)
        somente_vazias_var = tk.BooleanVar(value=True)
        tk.Checkbutton(filtros_frame, text="Somente com coluna do mês vazia", variable=somente_vazias_var).pack(side=tk.LEFT)
        # Busca nas despesas existentes
        tk.Label(filtros_frame, text="Buscar:", font=('Segoe UI',9)).pack(side=tk.LEFT, padx=(12,3))
        busca_exist_var = tk.StringVar(value='')
        ent_busca_exist = ttk.Entry(filtros_frame, textvariable=busca_exist_var, width=24)
        ent_busca_exist.pack(side=tk.LEFT)
        
        cols_exist = ("nome","parcelas","valor_parc","status","row")
        tree_exist_frame = tk.Frame(selec_frame)
        tree_exist_frame.pack(fill=tk.BOTH, expand=True)
        tree_exist = ttk.Treeview(tree_exist_frame, columns=cols_exist, show='headings', height=8)
        for c in cols_exist:
            if c == 'row':
                tree_exist.column(c, width=1, stretch=False)
                tree_exist.heading(c, text='row')
                continue
            tree_exist.heading(c, text=c.capitalize())
            w = 260 if c=='nome' else 90
            tree_exist.column(c, width=w)
        scroll_y_exist = ttk.Scrollbar(tree_exist_frame, orient=tk.VERTICAL, command=tree_exist.yview)
        tree_exist.configure(yscrollcommand=scroll_y_exist.set)
        tree_exist.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, pady=(4,4))
        scroll_y_exist.pack(side=tk.RIGHT, fill=tk.Y, pady=(4,4))

        def carregar_existentes():
            # Limpa
            for it in tree_exist.get_children():
                tree_exist.delete(it)
            try:
                sheet_e = self.wb[cartao_var.get()]
            except Exception:
                return
            # Descobrir coluna do mês
            col_mes_e = None
            for col in range(4, sheet_e.max_column+1):
                if sheet_e.cell(1,col).value == mes_var.get():
                    col_mes_e = col
                    break
            if not col_mes_e:
                return
            for row in range(2, sheet_e.max_row+1):
                nome = sheet_e.cell(row,1).value
                if not nome:
                    continue
                parcelas = sheet_e.cell(row,2).value
                if not parcelas or not isinstance(parcelas,str) or '/' not in parcelas:
                    continue
                val_parc = sheet_e.cell(row,3).value
                val_mes = sheet_e.cell(row,col_mes_e).value
                vazio = (val_mes in (None, '', 0))
                if somente_vazias_var.get() and not vazio:
                    continue
                if 'busca_exist_var' in locals() and busca_exist_var.get():
                    termo_e = busca_exist_var.get().strip().lower()
                    if termo_e and termo_e not in str(nome).lower():
                        continue
                status = 'Vazio' if vazio else 'Preenchido'
                tree_exist.insert('', 'end', values=(str(nome), str(parcelas), f"{(val_parc or 0):,.2f}".replace(',', 'X').replace('.', ',').replace('X','.'), status, row))

        # Atualizar quando mudar cartão/mês/filtro
        combo_cartao.bind('<<ComboboxSelected>>', lambda e: carregar_existentes())
        combo_mes.bind('<<ComboboxSelected>>', lambda e: carregar_existentes())
        somente_vazias_var.trace_add('write', lambda *args: carregar_existentes())
        if 'busca_exist_var' in locals():
            busca_exist_var.trace_add('write', lambda *args: carregar_existentes())
        carregar_existentes()

        # (toggle desabilitar seção será definido após criarmos os botões)

        def vincular_selecionados():
            sel_t = tree.selection()
            sel_e = tree_exist.selection()
            if not sel_t or not sel_e:
                messagebox.showwarning('Aviso', 'Selecione uma transação e uma despesa existente para vincular.')
                return
            try:
                iid_t = sel_t[0]
                idx = int(iid_t[1:]) if iid_t.startswith('t') else tree.index(iid_t)
                vals_e = tree_exist.item(sel_e[0], 'values')
                row_e = int(vals_e[4])
                mapping_idx_to_row[idx] = row_e
                # Atualizar coluna "vinculo" no tree principal
                vals_t = list(tree.item(iid_t, 'values'))
                if len(vals_t) < 5:
                    vals_t.append(vals_e[0])
                else:
                    vals_t[4] = vals_e[0]
                tree.item(iid_t, values=tuple(vals_t))
            except Exception as ex:
                messagebox.showerror('Erro', f'Falha ao vincular: {ex}')

        btns_frame = tk.Frame(selec_frame)
        btns_frame.pack(fill=tk.X, pady=(2,0))
        tk.Button(btns_frame, text='Vincular com selecionada →', command=vincular_selecionados, bg='#9b59b6', fg='white').pack(side=tk.RIGHT)

        # Desabilitar seção de existentes quando criar_novo (definido após btns_frame existir)
        def toggle_existentes_ui(*args):
            state_widgets = ('normal' if not criar_novo_var.get() else 'disabled')
            # iterar pelos widgets do frame de filtros e botões, e pela tree
            for w in (filtros_frame, tree_exist, btns_frame):
                try:
                    if hasattr(w, 'winfo_children'):
                        for child in w.winfo_children():
                            try:
                                child.configure(state=state_widgets)
                            except Exception:
                                pass
                except Exception:
                    pass
        criar_novo_var.trace_add('write', lambda *a: toggle_existentes_ui())
        toggle_existentes_ui()

        def desvincular_selecionados():
            sel_t = tree.selection()
            if not sel_t:
                messagebox.showwarning('Aviso', 'Selecione uma ou mais transações para desvincular.')
                return
            for iid in sel_t:
                try:
                    idx = int(iid[1:]) if iid.startswith('t') else tree.index(iid)
                    if idx in mapping_idx_to_row:
                        del mapping_idx_to_row[idx]
                    vals_t = list(tree.item(iid, 'values'))
                    if len(vals_t) >= 5:
                        vals_t[4] = ''
                        tree.item(iid, values=tuple(vals_t))
                except Exception:
                    continue

        def limpar_vinculos():
            mapping_idx_to_row.clear()
            atualizar_filtro()

        tk.Button(btns_frame, text='Desvincular', command=desvincular_selecionados).pack(side=tk.LEFT)
        tk.Button(btns_frame, text='Limpar todos os vínculos', command=limpar_vinculos).pack(side=tk.LEFT, padx=(6,0))

        bottom_bar = tk.Frame(dialog)
        bottom_bar.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=8)

        def importar():
            # Decidir destino
            if criar_novo_var.get():
                cartao = nome_novo_var.get().strip()
                if not cartao:
                    messagebox.showerror("Erro", "Informe o nome do novo cartão")
                    return
                if cartao in self.wb.sheetnames:
                    # Já existe: usar existente
                    pass
                else:
                    try:
                        self._criar_sheet_cartao_automatico(cartao)
                        # Preparar cor e seleção
                        if cartao not in self.card_colors:
                            idx = len(self.card_colors)
                            self.card_colors[cartao] = self.cores_disponiveis[idx % len(self.cores_disponiveis)]
                        if cartao not in self.selected_cards:
                            self.selected_cards.append(cartao)
                        # Reconstroi abas
                        if hasattr(self, 'cards_notebook'):
                            for child in self.cards_notebook.winfo_children():
                                child.destroy()
                            self.build_card_tabs()
                    except Exception as e:
                        messagebox.showerror("Erro", f"Falha ao criar cartão: {e}")
                        return
            else:
                cartao = cartao_var.get()
            mes_ref = mes_var.get()
            if not cartao or cartao not in self.wb.sheetnames:
                messagebox.showerror("Erro", "Selecione um cartão válido")
                return
            if not mes_ref:
                messagebox.showerror("Erro", "Selecione um mês referência")
                return
            # Determinar subconjunto selecionado
            sel_iids = tree.selection()
            if sel_iids:
                selected_indices = []
                for iid in sel_iids:
                    try:
                        idx = int(iid[1:]) if iid.startswith('t') else tree.index(iid)
                        selected_indices.append(idx)
                    except Exception:
                        continue
            else:
                selected_indices = None  # importa todas

            try:
                stats = self._aplicar_transacoes_pdf(transacoes, cartao, mes_ref, overwrite_var.get(), mapping_idx_to_row, selected_indices)
                msg = f"✅ Importação concluída para o cartão '{cartao}' (mês: {mes_ref})\n\n"
                msg += f"➕ {stats['novas']} novas despesas criadas\n"
                msg += f"✏️ {stats['atualizadas']} despesas atualizadas (nomes mantidos)\n"
                if stats['ignoradas'] > 0:
                    msg += f"⏭️ {stats['ignoradas']} ignoradas (já existentes, 'Sobrescrever' desmarcado)"
                messagebox.showinfo("Importar PDF", msg)
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("Erro", f"Falha ao importar: {e}")
        # Botões grandes na barra inferior
        import_bottom_btn = tk.Button(bottom_bar, text="Importar", command=importar, bg='#27ae60', fg='white', font=('Segoe UI',11,'bold'), padx=30, pady=8)
        import_bottom_btn.pack(side=tk.RIGHT, padx=8)
        tk.Button(bottom_bar, text="Cancelar", command=dialog.destroy, bg='#e74c3c', fg='white', font=('Segoe UI',11,'bold'), padx=24, pady=8).pack(side=tk.RIGHT)

        # Conectar botão superior ao importar
        import_top_btn.configure(command=importar)

        # Atualizar rótulo do botão com contagem selecionada
        def update_import_labels(*args):
            try:
                sel_count = len(tree.selection())
                suffix = f" ({sel_count} selecionada(s))" if sel_count > 0 else ""
                import_top_btn.config(text=f"Importar{suffix}")
                import_bottom_btn.config(text=f"Importar{suffix}")
            except Exception:
                pass
        tree.bind('<<TreeviewSelect>>', update_import_labels)
        update_import_labels()

        # Atalhos de teclado
        dialog.bind('<Control-i>', lambda e: importar())
        dialog.bind('<Control-Return>', lambda e: importar())

    def _aplicar_transacoes_pdf(self, transacoes, cartao, mes_ref, overwrite: bool, mapping_idx_to_row: dict | None = None, selected_indices: list[int] | None = None):
        # Carregar cache de nomes amigáveis
        self._load_friendly_names()
        sheet = self.wb[cartao]
        col_mes = None
        for col in range(4, sheet.max_column+1):
            if sheet.cell(1,col).value == mes_ref:
                col_mes = col
                break
        if col_mes is None:
            raise ValueError(f"Mês {mes_ref} não encontrado nas colunas")

        # Estatísticas
        stats = {'atualizadas': 0, 'novas': 0, 'ignoradas': 0}
        
        # Mapear despesas existentes (row -> nome_amigavel)
        despesas_existentes = []
        for row in range(2, sheet.max_row+1):
            nome = sheet.cell(row,1).value
            if nome:
                despesas_existentes.append({
                    'row': row,
                    'nome': str(nome).strip(),
                    'nome_lower': str(nome).strip().lower(),
                    'parcelas': sheet.cell(row, 2).value,
                    'valor_parcela': sheet.cell(row, 3).value
                })
        nomes_existentes_por_nome = {d['nome']: d for d in despesas_existentes}
        nomes_existentes_por_nome_lower = {d['nome_lower']: d for d in despesas_existentes}

        # Preparar mapas de friendly names
        map_card = self.friendly_names_by_card.get(cartao, {})

        novos_map_global = {}
        novos_map_card = {}

        next_row = sheet.max_row + 1
        indices_iter = selected_indices if selected_indices is not None else range(len(transacoes))
        for i in indices_iter:
            t = transacoes[i]
            nome_pdf = (t.descricao or 'ITEM')[:60].strip()
            nome_pdf_lower = nome_pdf.lower()
            
            # Tentar encontrar match com despesa existente
            match_encontrado = None
            norm = self._normalize_desc(nome_pdf)
            # 0. Priorizar mapeamento manual
            if mapping_idx_to_row and i in mapping_idx_to_row:
                r_forcada = mapping_idx_to_row[i]
                match_encontrado = next((d for d in despesas_existentes if d['row'] == r_forcada), None)
                # Aprender mapeamento: descricao normalizada -> nome amigável
                if match_encontrado:
                    amig = match_encontrado['nome']
                    if norm and amig:
                        if cartao:
                            if map_card.get(norm) != amig:
                                novos_map_card[norm] = amig
                        elif self.friendly_names_global.get(norm) != amig:
                            novos_map_global[norm] = amig
            else:
                # 1. Usar cache amigável se existir
                amigavel_cache = map_card.get(norm) or self.friendly_names_global.get(norm)
                if amigavel_cache:
                    # Se existir linha com esse nome, usar
                    d = nomes_existentes_por_nome.get(amigavel_cache) or nomes_existentes_por_nome_lower.get((amigavel_cache or '').lower())
                    if d:
                        match_encontrado = d
            
            # 1. Match exato (nome igual)
            if not match_encontrado:
                for desp in despesas_existentes:
                    if desp['nome_lower'] == nome_pdf_lower:
                        match_encontrado = desp
                        break
            
            # 2. Match por similaridade (contém ou é contido)
            if not match_encontrado:
                for desp in despesas_existentes:
                    nome_existente = desp['nome_lower']
                    # Extrair palavras significativas (>3 chars)
                    palavras_pdf = [p for p in nome_pdf_lower.split() if len(p) > 3]
                    palavras_exist = [p for p in nome_existente.split() if len(p) > 3]
                    
                    # Se houver pelo menos 1 palavra em comum significativa
                    if palavras_pdf and palavras_exist:
                        palavras_comuns = set(palavras_pdf) & set(palavras_exist)
                        if palavras_comuns:
                            # Verificar se valor/parcelas são compatíveis
                            if t.parcelas and desp['parcelas']:
                                # Se tem parcelas, verificar se o total bate
                                parc_exist = desp['parcelas']
                                if isinstance(parc_exist, str) and '/' in parc_exist:
                                    total_parc = int(parc_exist.split('/')[1])
                                    if total_parc == t.parcelas[1]:
                                        # Valores compatíveis
                                        if desp['valor_parcela']:
                                            # Valor da parcela vindo do PDF é tipicamente o valor da parcela já
                                            valor_esperado = round(t.valor, 2)
                                            valor_exist = float(desp['valor_parcela'])
                                            # Tolerância de R$ 5,00
                                            if abs(valor_exist - valor_esperado) <= 5.0:
                                                match_encontrado = desp
                                                break
                            else:
                                # Sem parcelas, match por nome é suficiente
                                match_encontrado = desp
                                break
            
                # 3. Match por valor + parcelas exatos (mesmo sem palavras comuns)
                # Útil para despesas com nomes muito diferentes mas valores/parcelas iguais
                if not match_encontrado:
                    for desp in despesas_existentes:
                        if t.parcelas and desp['parcelas']:
                            # Match por parcelas + valor
                            parc_exist = desp['parcelas']
                            if isinstance(parc_exist, str) and '/' in parc_exist:
                                try:
                                    atual_exist, total_exist = map(int, parc_exist.split('/'))
                                    # Se o número total de parcelas é igual
                                    if total_exist == t.parcelas[1]:
                                        if desp['valor_parcela']:
                                            valor_esperado = round(t.valor, 2)
                                            valor_exist = float(desp['valor_parcela'])
                                            # Tolerância de R$ 1,00 para match sem palavras comuns
                                            if abs(valor_exist - valor_esperado) <= 1.0:
                                                match_encontrado = desp
                                                break
                                except:
                                    pass
                        elif not t.parcelas and desp['parcelas'] and desp['parcelas'] in ['1/1', '1 / 1']:
                            # Ambos são à vista, match por valor
                            if desp['valor_parcela']:
                                valor_exist = float(desp['valor_parcela'])
                                # Tolerância de R$ 0,50 para à vista
                                if abs(valor_exist - t.valor) <= 0.5:
                                    match_encontrado = desp
                                    break
            
            # 4. Aplicar transação (decisão: atualizar existente ou criar nova)
            if match_encontrado:
                # Despesa já existe - MANTER NOME AMIGÁVEL
                r = match_encontrado['row']
                # Aprender mapeamento se não vier de cache
                amig = match_encontrado['nome']
                if norm and amig and not (map_card.get(norm) == amig or self.friendly_names_global.get(norm) == amig):
                    novos_map_card[norm] = amig
                if overwrite:
                    # Atualizar apenas valores, manter nome amigável
                    # Garantir intervalo completo de meses para parcelas se houver
                    if t.parcelas:
                        parcela_atual, total = t.parcelas
                        valor_parcela = t.valor if total == 1 else round(t.valor/total,2)
                        meses_list = self._garantir_intervalo_meses(sheet, mes_ref, parcela_atual, total)
                        # Recalcular col_mes caso novas colunas tenham sido adicionadas
                        col_mes = None
                        for col in range(4, sheet.max_column+1):
                            if sheet.cell(1,col).value == mes_ref:
                                col_mes = col
                                break
                        sheet.cell(r,2).value = f"{parcela_atual}/{total}"
                        sheet.cell(r,3).value = valor_parcela
                        # Preencher todas as parcelas (apenas onde vazio ou mês referência)
                        if mes_ref in meses_list:
                            idx_ref = meses_list.index(mes_ref)
                            idx_inicio = idx_ref - (parcela_atual - 1)
                            for i_parc in range(total):
                                idx_mes = idx_inicio + i_parc
                                if 0 <= idx_mes < len(meses_list):
                                    label_mes = meses_list[idx_mes]
                                    # Encontrar coluna
                                    col_target = None
                                    for c in range(4, sheet.max_column+1):
                                        if sheet.cell(1,c).value == label_mes:
                                            col_target = c
                                            break
                                    if col_target:
                                        val_exist = sheet.cell(r, col_target).value
                                        # Sobrescrever somente se vazio ou se for o mês de referência
                                        if val_exist in (None, 0, '') or label_mes == mes_ref:
                                            sheet.cell(r, col_target).value = valor_parcela
                    else:
                        # À vista: só atualizar valor no mês referência
                        sheet.cell(r, col_mes).value = t.valor
                        sheet.cell(r,2).value = "1/1"
                        sheet.cell(r,3).value = t.valor
                    # NÃO sobrescrever o nome (linha 1) - mantém o amigável!
                    stats['atualizadas'] += 1
                else:
                    stats['ignoradas'] += 1
                    continue
            else:
                # Nova despesa - criar com nome do PDF
                r = next_row
                next_row += 1
                nome_para_criar = nome_pdf
                amigavel_cache = map_card.get(norm) or self.friendly_names_global.get(norm)
                if amigavel_cache:
                    nome_para_criar = amigavel_cache
                sheet.cell(r,1).value = nome_para_criar
                if t.parcelas:
                    parcela_atual, total = t.parcelas
                    parcela_valor = t.valor if total==1 else round(t.valor/total,2)
                    sheet.cell(r,2).value = f"{parcela_atual}/{total}"
                    sheet.cell(r,3).value = parcela_valor
                    # Garantir intervalo de meses completo
                    meses_list = self._garantir_intervalo_meses(sheet, mes_ref, parcela_atual, total)
                    # Recalcular col_mes se mudou
                    col_mes = None
                    for col in range(4, sheet.max_column+1):
                        if sheet.cell(1,col).value == mes_ref:
                            col_mes = col
                            break
                    # Preencher todas as parcelas
                    if mes_ref in meses_list:
                        idx_ref = meses_list.index(mes_ref)
                        idx_inicio = idx_ref - (parcela_atual - 1)
                        for i_parc in range(total):
                            idx_mes = idx_inicio + i_parc
                            if 0 <= idx_mes < len(meses_list):
                                label_mes = meses_list[idx_mes]
                                # Encontrar coluna
                                col_target = None
                                for c in range(4, sheet.max_column+1):
                                    if sheet.cell(1,c).value == label_mes:
                                        col_target = c
                                        break
                                if col_target:
                                    sheet.cell(r, col_target).value = parcela_valor
                else:
                    sheet.cell(r,2).value = "1/1"
                    sheet.cell(r,3).value = t.valor
                    sheet.cell(r,col_mes).value = t.valor
                stats['novas'] += 1

        self.wb.save(self.arquivo)
        # Persistir novos mapeamentos aprendidos
        if novos_map_card or novos_map_global:
            # Mesclar com existentes
            if novos_map_card:
                base = self.friendly_names_by_card.get(cartao, {})
                base.update(novos_map_card)
                self.friendly_names_by_card[cartao] = base
            if novos_map_global:
                self.friendly_names_global.update(novos_map_global)
            self._save_friendly_names()
        
        # Calcular e preencher total da fatura automaticamente (somente selecionadas se houver)
        if selected_indices is not None:
            total_fatura = sum(transacoes[i].valor for i in selected_indices)
        else:
            total_fatura = sum(t.valor for t in transacoes)
        self._atualizar_total_fatura_importacao(mes_ref, total_fatura, cartao)
        
        self.atualizar_visualizacao()
        self.carregar_total_fatura_mes()
        
        return stats
        
        self.atualizar_visualizacao()
        self.carregar_total_fatura_mes()
    
    def _atualizar_total_fatura_importacao(self, mes_ref, total_fatura, cartao: str | None = None):
        """Atualiza o total da fatura e persiste nas métricas após importação de PDF."""
        # Garantir estrutura básica de métricas
        if not hasattr(self, 'metrics') or self.metrics is None:
            self.metrics = {"faturas": {}, "faturas_por_cartao": {}}
        if "faturas" not in self.metrics or self.metrics["faturas"] is None:
            self.metrics["faturas"] = {}
        if "faturas_por_cartao" not in self.metrics or self.metrics["faturas_por_cartao"] is None:
            self.metrics["faturas_por_cartao"] = {}

        # Chave no formato MES/ANO_AnoAtual (ex.: "NOVEMBRO/2025_2025") – segue padrão existente
        key = f"{mes_ref}_{self.ano_atual}"
        try:
            valor = float(total_fatura) if total_fatura is not None else 0.0
        except Exception:
            # Se não puder converter, mantém como 0.0 para não quebrar
            valor = 0.0

        # Gravar por cartão (preferencial)
        destino_cartao = cartao or (self.selected_cards[0] if self.selected_cards else None)
        if destino_cartao:
            if destino_cartao not in self.metrics["faturas_por_cartao"] or self.metrics["faturas_por_cartao"].get(destino_cartao) is None:
                self.metrics["faturas_por_cartao"][destino_cartao] = {}
            self.metrics["faturas_por_cartao"][destino_cartao][key] = valor

        # Também manter no legado (compatibilidade)
        self.metrics["faturas"][key] = valor
        self.save_metrics()

        # Sincronizar indicadores derivados
        self.atualizar_metrica_a_vista()
        self.atualizar_total_mes_indicador()
    
    def dialogo_selecao_cartoes(self):
        """Abre diálogo central para gerenciar cartões com todas as opções"""
        if not self.wb:
            messagebox.showwarning("Aviso", "Nenhuma planilha carregada")
            return
        
        # Criar janela de gerenciamento
        dialog = tk.Toplevel(self.root)
        dialog.title("🗂️ Gerenciar Cartões")
        dialog.geometry("600x500")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Título
        title_frame = tk.Frame(dialog, bg='#2c3e50', height=60)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)
        
        tk.Label(title_frame, text="🗂️ Gerenciamento de Cartões", 
                font=('Segoe UI', 14, 'bold'), bg='#2c3e50', fg='white').pack(pady=15)
        
        # Frame principal com lista e ações
        main_frame = tk.Frame(dialog)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=15)
        
        # Lista de cartões
        tk.Label(main_frame, text="Cartões disponíveis:", 
                font=('Segoe UI', 10, 'bold')).pack(anchor='w', pady=(0,5))
        
        list_frame = tk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Listbox com informações dos cartões
        listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, 
                            font=('Segoe UI', 10), height=10)
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=listbox.yview)
        
        # Preencher lista com cartões e status
        cartoes_info = {}
        for sheet_name in self.wb.sheetnames:
            sheet = self.wb[sheet_name]
            # Contar despesas
            num_despesas = 0
            for row in range(2, sheet.max_row + 1):
                if sheet.cell(row, 1).value:
                    num_despesas += 1
            
            # Verificar se está visível
            visivel = "✓" if sheet_name in self.selected_cards else "✗"
            
            # Cor associada
            cor = self.card_colors.get(sheet_name, "N/A")
            
            display = f"{visivel} {sheet_name} ({num_despesas} despesas)"
            listbox.insert(tk.END, display)
            cartoes_info[display] = sheet_name
        
        # Frame de ações
        actions_frame = tk.Frame(main_frame)
        actions_frame.pack(fill=tk.X, pady=(15,0))
        
        tk.Label(actions_frame, text="Ações do cartão selecionado:", 
                font=('Segoe UI', 9, 'bold'), fg='#34495e').pack(anchor='w', pady=(0,8))
        
        # Frame para botões em grid
        buttons_grid = tk.Frame(actions_frame)
        buttons_grid.pack(fill=tk.X)
        
        btn_style = {'font': ('Segoe UI', 9, 'bold'), 'fg': 'white', 
                     'relief': tk.FLAT, 'cursor': 'hand2', 'padx': 12, 'pady': 6}
        
        def get_selected_card():
            sel = listbox.curselection()
            if not sel:
                messagebox.showwarning("Aviso", "Selecione um cartão primeiro")
                return None
            display = listbox.get(sel[0])
            return cartoes_info[display]
        
        def toggle_visibilidade():
            cartao = get_selected_card()
            if not cartao:
                return
            
            if cartao in self.selected_cards:
                self.selected_cards.remove(cartao)
                messagebox.showinfo("Ocultar", f"Cartão '{cartao}' ocultado da visualização")
            else:
                self.selected_cards.append(cartao)
                messagebox.showinfo("Mostrar", f"Cartão '{cartao}' adicionado à visualização")
            
            self.atualizar_visualizacao()
            dialog.destroy()
        
        def renomear():
            cartao = get_selected_card()
            if not cartao:
                return
            
            novo = simpledialog.askstring("Renomear Cartão", 
                                         f"Novo nome para '{cartao}':", 
                                         parent=dialog)
            if not novo or novo.strip() == cartao:
                return
            
            novo = novo.strip()
            if novo in self.wb.sheetnames:
                messagebox.showerror("Erro", f"Já existe um cartão com o nome '{novo}'.")
                return
            
            try:
                # Renomear sheet
                self.wb[cartao].title = novo
                self.wb.save(self.arquivo)
                
                # Atualizar selected_cards
                self.selected_cards = [novo if c == cartao else c for c in self.selected_cards]
                
                # Manter cor
                if cartao in self.card_colors:
                    self.card_colors[novo] = self.card_colors.pop(cartao)
                
                # Atualizar métricas
                if hasattr(self, 'metrics') and 'faturas_por_cartao' in self.metrics:
                    if cartao in self.metrics['faturas_por_cartao']:
                        self.metrics['faturas_por_cartao'][novo] = self.metrics['faturas_por_cartao'].pop(cartao)
                        self.save_metrics()
                
                # Atualizar nomes amigáveis
                if cartao in self.friendly_names_by_card:
                    self.friendly_names_by_card[novo] = self.friendly_names_by_card.pop(cartao)
                    self._save_friendly_names()
                
                # Reconstruir interface
                if hasattr(self, 'cards_notebook'):
                    for child in self.cards_notebook.winfo_children():
                        child.destroy()
                    self.build_card_tabs()
                
                self.atualizar_visualizacao()
                messagebox.showinfo("Sucesso", f"Cartão renomeado para '{novo}'")
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao renomear: {e}")
        
        def mudar_cor():
            cartao = get_selected_card()
            if not cartao:
                return
            
            # Dialog de seleção de cor
            from tkinter import colorchooser
            cor = colorchooser.askcolor(
                color=self.card_colors.get(cartao, '#3498db'),
                title=f"Escolher cor para '{cartao}'"
            )
            
            if cor[1]:  # cor[1] é o hex code
                self.card_colors[cartao] = cor[1]
                # Reconstruir abas
                if hasattr(self, 'cards_notebook'):
                    for child in self.cards_notebook.winfo_children():
                        child.destroy()
                    self.build_card_tabs()
                messagebox.showinfo("Sucesso", f"Cor do cartão '{cartao}' atualizada")
                dialog.destroy()
        
        def excluir():
            cartao = get_selected_card()
            if not cartao:
                return
            
            # Confirmação
            if len(self.wb.sheetnames) == 1:
                if not messagebox.askyesno("Confirmar", 
                                           "Este é o único cartão. Tem certeza que deseja excluí-lo?\n"
                                           "A planilha ficará vazia."):
                    return
            
            resposta = messagebox.askyesno(
                "⚠️ Confirmar Exclusão",
                f"Tem certeza que deseja EXCLUIR o cartão:\n\n'{cartao}'\n\n"
                f"Todas as despesas deste cartão serão PERDIDAS!\n"
                f"Esta ação NÃO PODE ser desfeita!",
                icon='warning'
            )
            
            if not resposta:
                return
            
            try:
                # Remover sheet
                del self.wb[cartao]
                self.wb.save(self.arquivo)
                
                # Limpar referências
                if cartao in self.selected_cards:
                    self.selected_cards.remove(cartao)
                if cartao in self.card_colors:
                    del self.card_colors[cartao]
                
                # Limpar métricas
                if hasattr(self, 'metrics') and 'faturas_por_cartao' in self.metrics:
                    if cartao in self.metrics['faturas_por_cartao']:
                        del self.metrics['faturas_por_cartao'][cartao]
                        self.save_metrics()
                
                # Limpar nomes amigáveis
                if cartao in self.friendly_names_by_card:
                    del self.friendly_names_by_card[cartao]
                    self._save_friendly_names()
                
                # Reconstruir interface
                if hasattr(self, 'cards_notebook'):
                    for child in self.cards_notebook.winfo_children():
                        child.destroy()
                    self.build_card_tabs()
                
                if not self.wb.sheetnames:
                    self.selected_cards = []
                elif not self.selected_cards and self.wb.sheetnames:
                    self.selected_cards = [self.wb.sheetnames[0]]
                
                self.atualizar_visualizacao()
                messagebox.showinfo("Sucesso", f"Cartão '{cartao}' excluído")
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao excluir: {e}")
        
        def ver_detalhes():
            cartao = get_selected_card()
            if not cartao:
                return
            
            sheet = self.wb[cartao]
            
            # Calcular estatísticas
            total_despesas = 0
            despesas_ativas = 0
            valor_total_mes = 0.0
            
            # Encontrar coluna do mês atual
            col_mes = None
            for col in range(4, sheet.max_column + 1):
                if sheet.cell(1, col).value == self.selected_month_label:
                    col_mes = col
                    break
            
            for row in range(2, sheet.max_row + 1):
                if sheet.cell(row, 1).value:
                    total_despesas += 1
                    if col_mes:
                        val = sheet.cell(row, col_mes).value
                        if val and isinstance(val, (int, float)) and val > 0:
                            despesas_ativas += 1
                            valor_total_mes += val
            
            # Total de fatura do mês
            total_fatura = "Não definido"
            if hasattr(self, 'metrics') and 'faturas_por_cartao' in self.metrics:
                key = f"{self.selected_month_label}_{self.ano_atual}"
                if cartao in self.metrics['faturas_por_cartao']:
                    if key in self.metrics['faturas_por_cartao'][cartao]:
                        tf = self.metrics['faturas_por_cartao'][cartao][key]
                        if tf == '?':
                            total_fatura = "? (não fechada)"
                        else:
                            total_fatura = f"R$ {tf:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
            
            info = f"""
📊 Detalhes do Cartão: {cartao}

📝 Total de despesas cadastradas: {total_despesas}
✓ Despesas ativas no mês ({self.selected_month_label}): {despesas_ativas}
💳 Valor parcelado no mês: R$ {valor_total_mes:,.2f}
💰 Total da fatura: {total_fatura}
🎨 Cor: {self.card_colors.get(cartao, 'Padrão')}
👁️ Visível: {'Sim' if cartao in self.selected_cards else 'Não'}
            """.strip()
            
            messagebox.showinfo(f"Detalhes - {cartao}", info)
        
        # Linha 1 de botões
        row1 = tk.Frame(buttons_grid)
        row1.pack(fill=tk.X, pady=2)
        
        tk.Button(row1, text="👁️ Mostrar/Ocultar", command=toggle_visibilidade,
                 bg='#3498db', **btn_style).pack(side=tk.LEFT, padx=3)
        
        tk.Button(row1, text="✏️ Renomear", command=renomear,
                 bg='#f39c12', **btn_style).pack(side=tk.LEFT, padx=3)
        
        tk.Button(row1, text="🎨 Mudar Cor", command=mudar_cor,
                 bg='#9b59b6', **btn_style).pack(side=tk.LEFT, padx=3)
        
        # Linha 2 de botões
        row2 = tk.Frame(buttons_grid)
        row2.pack(fill=tk.X, pady=2)
        
        tk.Button(row2, text="📊 Ver Detalhes", command=ver_detalhes,
                 bg='#16a085', **btn_style).pack(side=tk.LEFT, padx=3)
        
        tk.Button(row2, text="🗑️ Excluir", command=excluir,
                 bg='#e74c3c', **btn_style).pack(side=tk.LEFT, padx=3)
        
        # Botão fechar
        tk.Button(dialog, text="Fechar", command=dialog.destroy,
                 bg='#95a5a6', fg='white', font=('Segoe UI', 10, 'bold'),
                 padx=30, pady=8).pack(pady=15)
    
    def _abrir_visualizador_pdf(self, pdf_path: str):
        """Abre o visualizador integrado de PDF com zoom/pan."""
        try:
            # Carregar senhas salvas
            self._load_pdf_passwords()
            
            # Tentar descobrir senha se houver
            from pdf_import import detectar_banco
            banco = detectar_banco(pdf_path)
            senha = self.pdf_passwords.get(banco) if banco and banco != 'generico' else None
            
            # Abrir visualizador
            mostrar_pdf(self.root, pdf_path, password=senha, title=f"PDF - {os.path.basename(pdf_path)}")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao abrir visualizador:\n{e}")
    
    def mostrar_dica_financeira(self):
        """Mostra pop-up com dica financeira do dia"""
        dicas_service = get_dicas_service()
        
        # Verificar se deve mostrar
        if not dicas_service.deve_mostrar():
            return
        
        # Obter dica do dia
        dica = dicas_service.obter_dica_do_dia()
        
        # Criar janela pop-up
        popup = tk.Toplevel(self.root)
        popup.title("💡 Dica Financeira do Dia")
        popup.geometry("500x450")
        popup.resizable(False, False)
        popup.transient(self.root)
        
        # Centralizar
        popup.update_idletasks()
        x = (popup.winfo_screenwidth() // 2) - (500 // 2)
        y = (popup.winfo_screenheight() // 2) - (450 // 2)
        popup.geometry(f"500x450+{x}+{y}")
        
        # Header com gradiente simulado
        header = tk.Frame(popup, bg='#27ae60', height=80)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        
        tk.Label(header, text="💰 Dica Financeira do Dia", 
                font=('Segoe UI', 16, 'bold'), bg='#27ae60', fg='white').pack(pady=10)
        
        data_label = tk.Label(header, text=f"📅 {datetime.now().strftime('%d de %B de %Y')}", 
                             font=('Segoe UI', 9), bg='#27ae60', fg='#ecf0f1')
        data_label.pack()
        
        # Conteúdo principal
        content_frame = tk.Frame(popup, bg='white')
        content_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Título da dica
        tk.Label(content_frame, text=dica['titulo'], 
                font=('Segoe UI', 12, 'bold'), bg='white', fg='#2c3e50').pack(pady=(0,10))
        
        # Conteúdo da dica (com wrap)
        dica_text = tk.Text(content_frame, wrap=tk.WORD, height=4, 
                           font=('Segoe UI', 11), bg='#f8f9fa', fg='#2c3e50',
                           relief=tk.FLAT, padx=15, pady=15)
        dica_text.insert('1.0', dica['conteudo'])
        dica_text.config(state=tk.DISABLED)
        dica_text.pack(fill=tk.X, pady=(0,15))
        
        # Separador
        tk.Frame(content_frame, bg='#bdc3c7', height=2).pack(fill=tk.X, pady=10)
        
        # Resumo do mercado
        tk.Label(content_frame, text="📊 Indicadores Rápidos", 
                font=('Segoe UI', 11, 'bold'), bg='white', fg='#2c3e50').pack(pady=(0,5))
        
        extras = dica.get('extras', {})
        indicadores_frame = tk.Frame(content_frame, bg='white')
        indicadores_frame.pack(fill=tk.X, pady=5)
        
        # Grid 2x3 com indicadores
        row1 = tk.Frame(indicadores_frame, bg='white')
        row1.pack(fill=tk.X, pady=2)
        row2 = tk.Frame(indicadores_frame, bg='white')
        row2.pack(fill=tk.X, pady=2)
        
        def criar_indicador(parent, icone, label, valor):
            frame = tk.Frame(parent, bg='#ecf0f1', relief=tk.FLAT)
            frame.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=3)
            tk.Label(frame, text=f"{icone} {label}", font=('Segoe UI', 8), 
                    bg='#ecf0f1', fg='#7f8c8d').pack(pady=(5,0))
            tk.Label(frame, text=valor, font=('Segoe UI', 10, 'bold'), 
                    bg='#ecf0f1', fg='#2c3e50').pack(pady=(0,5))
        
        criar_indicador(row1, '💵', 'Dólar', extras.get('dolar', 'N/A'))
        criar_indicador(row1, '💶', 'Euro', extras.get('euro', 'N/A'))
        criar_indicador(row1, '₿', 'Bitcoin', extras.get('bitcoin', 'N/A'))
        
        criar_indicador(row2, '📈', 'Selic', extras.get('selic', 'N/A'))
        criar_indicador(row2, '📉', 'Inflação', extras.get('inflacao_mes', 'N/A'))
        criar_indicador(row2, '📊', 'Status', '✅ Ativo')
        
        # Footer com checkbox e botões
        footer = tk.Frame(popup, bg='#ecf0f1', height=70)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        footer.pack_propagate(False)
        
        # Checkbox "Mostrar ao iniciar"
        mostrar_var = tk.BooleanVar(value=True)
        check_frame = tk.Frame(footer, bg='#ecf0f1')
        check_frame.pack(pady=10)
        
        tk.Checkbutton(check_frame, text="✅ Mostrar esta dica ao iniciar o aplicativo", 
                      variable=mostrar_var, bg='#ecf0f1', 
                      font=('Segoe UI', 9), activebackground='#ecf0f1').pack()
        
        # Botões
        btns_frame = tk.Frame(footer, bg='#ecf0f1')
        btns_frame.pack()
        
        def fechar_e_salvar():
            dicas_service.salvar_preferencias(mostrar_var.get())
            popup.destroy()
        
        tk.Button(btns_frame, text="🔄 Próxima Dica", 
                 command=lambda: [popup.destroy(), self.mostrar_dica_financeira()],
                 bg='#3498db', fg='white', font=('Segoe UI', 9, 'bold'),
                 padx=15, pady=6, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
        
        tk.Button(btns_frame, text="✅ Entendi", 
                 command=fechar_e_salvar,
                 bg='#27ae60', fg='white', font=('Segoe UI', 9, 'bold'),
                 padx=20, pady=6, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
        
        # Auto-fechar após 20 segundos (opcional)
        popup.after(20000, lambda: popup.destroy() if popup.winfo_exists() else None)
        
        # Focar na janela
        popup.focus_force()
    
    def criar_interface(self):
        """Cria a interface gráfica"""
        # Estilo
        style = ttk.Style()
        style.theme_use('clam')
        
        # Frame superior - Título e botões
        frame_top = tk.Frame(self.root, bg='#2c3e50', height=80)
        frame_top.pack(fill=tk.X, side=tk.TOP)
        
        # Título
        titulo = tk.Label(frame_top, text="💳 Gerenciador de Cartão de Crédito", 
                         font=('Segoe UI', 18, 'bold'), bg='#2c3e50', fg='white')
        titulo.pack(pady=10)
        
        subtitulo = tk.Label(frame_top, text="Controle suas compras parceladas", 
                            font=('Segoe UI', 10), bg='#2c3e50', fg='#bdc3c7')
        subtitulo.pack()
        
        # Frame de botões - Interface limpa e minimalista
        frame_botoes = tk.Frame(self.root, bg='#ecf0f1', height=50)
        frame_botoes.pack(fill=tk.X, side=tk.TOP)
        
        # Estilo de botão compacto
        btn_style = {'font': ('Segoe UI', 9), 'bg': '#ecf0f1', 'fg': '#34495e', 
                     'activebackground': '#bdc3c7', 'relief': tk.FLAT, 
                     'cursor': 'hand2', 'padx': 12, 'pady': 6, 'bd': 1}
        
        # Container à direita para botões
        btn_container = tk.Frame(frame_botoes, bg='#ecf0f1')
        btn_container.pack(side=tk.RIGHT, padx=10, pady=8)
        
        # Botões essenciais (compactos e discretos)
        tk.Button(btn_container, text="� PDF", 
                 command=self.importar_fatura_pdf, 
                 bg='#3498db', fg='white', activebackground='#2980b9',
                 **{k: v for k, v in btn_style.items() if k not in ['bg', 'fg', 'activebackground']}).pack(side=tk.LEFT, padx=3)
        
        tk.Button(btn_container, text="�️ Cartões", 
                 command=self.dialogo_selecao_cartoes,
                 bg='#9b59b6', fg='white', activebackground='#7d3c98',
                 **{k: v for k, v in btn_style.items() if k not in ['bg', 'fg', 'activebackground']}).pack(side=tk.LEFT, padx=3)
        
        tk.Button(btn_container, text="� Salvar", 
                 command=self.salvar_planilha,
                 bg='#27ae60', fg='white', activebackground='#229954',
                 **{k: v for k, v in btn_style.items() if k not in ['bg', 'fg', 'activebackground']}).pack(side=tk.LEFT, padx=3)

        # Cards tabs (top) - will be filled after loading workbook
        self.frame_cards = tk.Frame(self.root, bg='#f0f0f0')
        self.frame_cards.pack(fill=tk.X, side=tk.TOP)
        
        # Container para notebook + botão
        tabs_container = tk.Frame(self.frame_cards, bg='#f0f0f0')
        tabs_container.pack(fill=tk.X, padx=10, pady=6)
        
        self.cards_notebook = ttk.Notebook(tabs_container)
        self.cards_notebook.pack(side=tk.LEFT, fill=tk.X, expand=True)
        # Alterar cartão ativo atualiza a visão
        self.cards_notebook.bind('<<NotebookTabChanged>>', self.on_card_tab_change)
        # Duplo clique para renomear cartão
        self.cards_notebook.bind('<Double-1>', self.on_card_tab_double_click)
        
        # Botão + para adicionar cartão
        tk.Button(tabs_container, text="➕", command=self.adicionar_cartao_dialog,
                 bg='#2ecc71', fg='white', font=('Segoe UI', 12, 'bold'),
                 padx=12, pady=2, relief=tk.RAISED, cursor='hand2',
                 activebackground='#27ae60', activeforeground='white').pack(side=tk.LEFT, padx=(5,0))
        
        # Bind será feito em build_card_tabs()

        # Month filter (below buttons)
        self.frame_month_filter = tk.Frame(self.root, bg='#ecf0f1')
        self.frame_month_filter.pack(fill=tk.X, side=tk.TOP)
        tk.Label(self.frame_month_filter, text="Filtrar mês:", bg='#ecf0f1', font=('Segoe UI', 10, 'bold')).pack(side=tk.LEFT, padx=(20,4))
        self.month_var = tk.StringVar(value=self.selected_month_label or '')
        self.month_combo = ttk.Combobox(self.frame_month_filter, state='readonly', width=30, textvariable=self.month_var)
        self.month_combo.bind('<<ComboboxSelected>>', lambda e: self.on_month_change())
        self.month_combo.pack(side=tk.LEFT, padx=4, pady=6)
        
        # Label para mostrar total do mês
        tk.Label(self.frame_month_filter, text="│", bg='#ecf0f1', font=('Segoe UI', 10), fg='#95a5a6').pack(side=tk.LEFT, padx=10)
        tk.Label(self.frame_month_filter, text="Total do mês:", bg='#ecf0f1', font=('Segoe UI', 10, 'bold')).pack(side=tk.LEFT, padx=(0,4))
        self.total_mes_var = tk.StringVar(value="R$ 0,00")
        self.total_mes_label = tk.Label(self.frame_month_filter, textvariable=self.total_mes_var, 
                                        bg='#ecf0f1', font=('Segoe UI', 12, 'bold'), fg='#27ae60', cursor='hand2')
        self.total_mes_label.pack(side=tk.LEFT, padx=4)
        self.total_mes_label.bind("<Button-1>", self.alternar_tendencia)
        self.total_mes_label.bind("<Enter>", self.show_tooltip_total_mes)
        self.total_mes_label.bind("<Leave>", self.hide_tooltip_total_mes)
        
        # Preencher abas de cartões e opções de mês
        self.build_card_tabs()
        months_options = self.compute_month_filter_options()
        self.month_combo['values'] = months_options
        if months_options:
            # padrão é o último mês com despesa (último elemento retornado)
            sel = self.selected_month_label or months_options[-1]
            self.selected_month_label = sel
            self.month_var.set(sel)
        
        # Frame principal - visão única
        self.main_frame = tk.Frame(self.root, bg='white')
        self.main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Criar visualização única com despesas e métricas integradas
        self.criar_view_principal()
        
        # Carregar total da fatura DEPOIS de criar a view (que cria a variável)
        self.carregar_total_fatura_mes()
        
        # Atualizar status bar
        self.status_bar.config(text="Pronto")
    
    def criar_view_principal(self):
        """Cria a visualização principal única com despesas e métricas integradas"""
        # Container com scroll
        canvas = tk.Canvas(self.main_frame, bg='white', highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg='white')
        
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # Suporte ao scroll do mouse (Windows / delta=120)
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        
        # Salvar referências para uso posterior
        self.main_canvas = canvas
        self.main_scrollable_frame = scrollable_frame
        self._on_mousewheel_main = _on_mousewheel
        
        # Função recursiva para aplicar bind em todos os widgets
        def bind_tree(widget):
            widget.bind("<MouseWheel>", _on_mousewheel)
            for child in widget.winfo_children():
                bind_tree(child)
        
        self.bind_tree_main = bind_tree
        
        # Bind no canvas e recursivamente no frame e todos os filhos
        canvas.bind("<MouseWheel>", _on_mousewheel)
        bind_tree(scrollable_frame)
        
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # === SEÇÃO 1: DESPESAS (AUMENTADA E CENTRALIZADA) ===
        frame_despesas = tk.Frame(scrollable_frame, bg='white')
        frame_despesas.pack(fill=tk.BOTH, expand=True, padx=20, pady=15)  # expand=True para ocupar mais espaço
        
        tk.Label(frame_despesas, text='📋 Despesas Ativas', 
                font=('Segoe UI', 14, 'bold'), bg='white', fg='#2c3e50').pack(anchor='w', pady=(0,10))
        
        # Frame de controles - agora só com info e campo de total da fatura
        frame_ctrl = tk.Frame(frame_despesas, bg='white')
        frame_ctrl.pack(fill=tk.X, pady=5)
        
        tk.Label(frame_ctrl, text="💡 Dica: Clique nos títulos das colunas para ordenar", 
                bg='white', font=('Segoe UI', 9, 'italic'), fg='#7f8c8d').pack(side=tk.LEFT, padx=5)
        
        # Métricas do mês (Total Parcelado, Total Fatura, À Vista)
        tk.Label(frame_ctrl, text="│", bg='white', font=('Segoe UI', 10), fg='#ddd').pack(side=tk.LEFT, padx=10)
        
        # Total Parcelado (calculado automaticamente)
        tk.Label(frame_ctrl, text="💳 Total Parcelado:", bg='white', 
                font=('Segoe UI', 10, 'bold'), fg='#e67e22').pack(side=tk.LEFT, padx=(0,5))
        self.label_total_parcelado = tk.Label(frame_ctrl, text="R$ 0,00", bg='white',
                                              font=('Segoe UI', 11, 'bold'), fg='#e67e22')
        self.label_total_parcelado.pack(side=tk.LEFT, padx=5)
        
        tk.Label(frame_ctrl, text="│", bg='white', font=('Segoe UI', 10), fg='#ddd').pack(side=tk.LEFT, padx=10)
        
        # Total Fatura (editável)
        tk.Label(frame_ctrl, text="💰 Total Fatura:", bg='white', 
                font=('Segoe UI', 10, 'bold'), fg='#3498db').pack(side=tk.LEFT, padx=(0,5))
        
        self.total_fatura_mes_var = tk.StringVar(value="0.00")
        entry_fatura = tk.Entry(frame_ctrl, textvariable=self.total_fatura_mes_var, 
                               width=12, font=('Segoe UI', 10), justify='center',
                               relief=tk.SOLID, bd=1)
        entry_fatura.pack(side=tk.LEFT, padx=5)
        entry_fatura.bind('<Return>', lambda e: self.atualizar_total_mes())
        entry_fatura.bind('<FocusOut>', lambda e: self.atualizar_total_mes())
        
        tk.Button(frame_ctrl, text="✓", command=self.atualizar_total_mes,
                 bg='#27ae60', fg='white', font=('Segoe UI', 9, 'bold'),
                 padx=8, pady=2, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=2)
        
        tk.Label(frame_ctrl, text="│", bg='white', font=('Segoe UI', 10), fg='#ddd').pack(side=tk.LEFT, padx=10)
        
        # À Vista (calculado: Total Fatura - Total Parcelado)
        tk.Label(frame_ctrl, text="💵 À Vista:", bg='white', 
                font=('Segoe UI', 10, 'bold'), fg='#27ae60').pack(side=tk.LEFT, padx=(0,5))
        self.label_a_vista = tk.Label(frame_ctrl, text="R$ 0,00", bg='white',
                                     font=('Segoe UI', 11, 'bold'), fg='#27ae60')
        self.label_a_vista.pack(side=tk.LEFT, padx=5)
        
        # Treeview para despesas
        frame_tree = tk.Frame(frame_despesas, bg='white')
        frame_tree.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # Scrollbars
        scroll_y = ttk.Scrollbar(frame_tree, orient=tk.VERTICAL)
        scroll_x = ttk.Scrollbar(frame_tree, orient=tk.HORIZONTAL)

        # Estilo da Treeview com altura de linha aumentada
        style = ttk.Style()
        style.configure("Despesas.Treeview", 
                       rowheight=30,  # Altura de linha aumentada
                       font=('Segoe UI', 10))
        style.configure("Despesas.Treeview.Heading",
                       font=('Segoe UI', 10, 'bold'))

        self.tree_despesas = ttk.Treeview(frame_tree,
                                         columns=("cartao", "nome", "valor", "pagas", "totais",
                                                  "restantes", "percentual", "total_pago"),
                                         show="headings",
                                         height=18,  # Altura aumentada (mais linhas visíveis)
                                         style="Despesas.Treeview",
                                         yscrollcommand=scroll_y.set,
                                         xscrollcommand=scroll_x.set)
        
        scroll_y.config(command=self.tree_despesas.yview)
        scroll_x.config(command=self.tree_despesas.xview)
        
        # Variável para controlar ordenação
        self.sort_column = "nome"
        self.sort_reverse = False
        
        # Configurar colunas com comando de ordenação
        for col, text in [("cartao", "Cartão"), ("nome", "Item"), ("valor", "Valor/Parcela"),
                         ("pagas", "Pagas"), ("totais", "Total Parcelas"), ("restantes", "Restantes"),
                         ("percentual", "% Pago"), ("total_pago", "Total Pago")]:
            self.tree_despesas.heading(col, text=text, 
                                      command=lambda c=col: self.ordenar_por_coluna(c))
        
        self.tree_despesas.heading("cartao", text="Cartão ▼" if self.sort_column == "cartao" else "Cartão")
        self.tree_despesas.heading("nome", text="Item ▼" if self.sort_column == "nome" else "Item")
        self.tree_despesas.heading("valor", text="Valor/Parcela")
        self.tree_despesas.heading("pagas", text="Pagas")
        self.tree_despesas.heading("totais", text="Total Parcelas")
        self.tree_despesas.heading("restantes", text="Restantes")
        self.tree_despesas.heading("percentual", text="% Pago")
        self.tree_despesas.heading("total_pago", text="Total Pago")
        
        self.tree_despesas.column("cartao", width=120, anchor=tk.W)
        self.tree_despesas.column("nome", width=150, anchor=tk.W)
        self.tree_despesas.column("valor", width=120, anchor=tk.E)
        self.tree_despesas.column("pagas", width=80, anchor=tk.CENTER)
        self.tree_despesas.column("totais", width=120, anchor=tk.CENTER)
        self.tree_despesas.column("restantes", width=100, anchor=tk.CENTER)
        self.tree_despesas.column("percentual", width=100, anchor=tk.CENTER)
        self.tree_despesas.column("total_pago", width=120, anchor=tk.E)
        
        # Tags para cores alternadas
        self.tree_despesas.tag_configure('oddrow', background='#f8f9fa')
        self.tree_despesas.tag_configure('evenrow', background='white')
        self.tree_despesas.tag_configure('completo', background='#d4edda', foreground='#155724')
        self.tree_despesas.tag_configure('info', background='#e3f2fd', font=('Segoe UI', 10, 'bold'))
        
        # Bind duplo-clique para edição direta
        self.tree_despesas.bind('<Double-Button-1>', self.iniciar_edicao_celula)
        
        # Bind tecla Delete para remover despesas
        self.tree_despesas.bind('<Delete>', self.deletar_despesas_selecionadas)
        
        # Layout
        self.tree_despesas.grid(row=0, column=0, sticky='nsew')
        scroll_y.grid(row=0, column=1, sticky='ns')
        scroll_x.grid(row=1, column=0, sticky='ew')
        
        frame_tree.grid_rowconfigure(0, weight=1)
        frame_tree.grid_columnconfigure(0, weight=1)
        
        # Botão de ações embaixo da tabela
        frame_acoes = tk.Frame(frame_despesas, bg='white')
        frame_acoes.pack(fill=tk.X, pady=(5,0))
        
        tk.Label(frame_acoes, text="💡 Duplo-clique para editar | Tecla Delete para remover", 
                bg='white', font=('Segoe UI', 9, 'italic'), fg='#95a5a6').pack(side=tk.LEFT, padx=5)
        
        tk.Button(frame_acoes, text="✏️ Editar Selecionada", command=self.editar_despesa_selecionada,
                 bg='#3498db', fg='white', font=('Segoe UI', 9, 'bold'),
                 padx=15, pady=6, relief=tk.FLAT, cursor='hand2').pack(side=tk.RIGHT, padx=5)
        
        tk.Button(frame_acoes, text="🗑️ Deletar Selecionadas", command=self.deletar_despesas_selecionadas,
                 bg='#e74c3c', fg='white', font=('Segoe UI', 9, 'bold'),
                 padx=15, pady=6, relief=tk.FLAT, cursor='hand2').pack(side=tk.RIGHT, padx=5)
        
        # Separador
        ttk.Separator(scrollable_frame, orient='horizontal').pack(fill=tk.X, padx=10, pady=20)
        
        # === SEÇÃO 2: GRÁFICOS ===
        self.criar_painel_graficos(scrollable_frame)
    
    def criar_painel_graficos(self, parent):
        """Cria painel com gráficos de linhas horizontais e pizza"""
        frame_graficos = tk.Frame(parent, bg='#f8f9fa')
        frame_graficos.pack(fill=tk.BOTH, expand=False, padx=10, pady=10)
        
        header = tk.Frame(frame_graficos, bg='#f8f9fa')
        header.pack(fill=tk.X, pady=(0,10))
        
        tk.Label(header, text='📊 Análise de Gastos', 
                font=('Segoe UI', 16, 'bold'), bg='#f8f9fa', fg='#2c3e50').pack(side=tk.LEFT)
        
        tk.Label(header, text='Período:', font=('Segoe UI', 10, 'bold'), bg='#f8f9fa').pack(side=tk.LEFT, padx=(20,4))
        self.periodo_var = tk.StringVar(value='6m')
        periodo_combo = ttk.Combobox(header, textvariable=self.periodo_var, state='readonly', width=8)
        periodo_combo['values'] = ['Todos', '3m', '6m', '9m', '12m', '15m']
        periodo_combo.pack(side=tk.LEFT, padx=4)
        periodo_combo.bind('<<ComboboxSelected>>', lambda e: self.atualizar_graficos())
        
        # Separador visual
        tk.Label(header, text='│', font=('Segoe UI', 14), bg='#f8f9fa', fg='#bdc3c7').pack(side=tk.LEFT, padx=10)
        
        # Label "Filtrar cartões:"
        tk.Label(header, text='Filtrar cartões:', font=('Segoe UI', 10, 'bold'), bg='#f8f9fa').pack(side=tk.LEFT, padx=(0,8))
        
        # Frame para os checkboxes de cartões
        cartoes_frame = tk.Frame(header, bg='#f8f9fa')
        cartoes_frame.pack(side=tk.LEFT)
        
        self.card_vars_graficos = {}
        
        # Criar checkboxes para cada cartão com sua cor
        for card in self.selected_cards:
            cor = self.card_colors.get(card, '#95a5a6')
            var = tk.BooleanVar(value=True)
            
            # Criar frame para checkbox + indicador de cor
            card_frame = tk.Frame(cartoes_frame, bg='#f8f9fa')
            card_frame.pack(side=tk.LEFT, padx=2)
            
            # Indicador de cor (pequeno quadrado)
            color_indicator = tk.Label(card_frame, text='■', font=('Segoe UI', 14), 
                                      fg=cor, bg='#f8f9fa')
            color_indicator.pack(side=tk.LEFT, padx=(0,2))
            
            # Checkbox
            cb = tk.Checkbutton(card_frame, text=card, variable=var, 
                              bg='#f8f9fa', font=('Segoe UI', 10), 
                              command=self.atualizar_graficos)
            cb.pack(side=tk.LEFT)
            
            self.card_vars_graficos[card] = var
        
        graficos_container = tk.Frame(frame_graficos, bg='#f8f9fa')
        graficos_container.pack(fill=tk.BOTH, expand=True)
        
        frame_linhas = tk.Frame(graficos_container, bg='white', relief=tk.SOLID, borderwidth=1)
        frame_linhas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0,10))
        
        tk.Label(frame_linhas, text='📈 Evolução Mensal', font=('Segoe UI', 12, 'bold'), bg='white', fg='#2c3e50').pack(pady=10)
        
        # Frame interno para o gráfico (permite substituição)
        self.frame_grafico_linhas = tk.Frame(frame_linhas, bg='white')
        self.frame_grafico_linhas.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0,10))
        
        # Canvas backup (para fallback)
        self.canvas_linhas = tk.Canvas(self.frame_grafico_linhas, width=700, height=350, bg='white', highlightthickness=0)
        self.canvas_linhas.pack(fill=tk.BOTH, expand=True)
        
        frame_pizza = tk.Frame(graficos_container, bg='white', relief=tk.SOLID, borderwidth=1)
        frame_pizza.pack(side=tk.RIGHT, fill=tk.BOTH, expand=False)
        
        # Header com título e botões de alternância
        header_pizza = tk.Frame(frame_pizza, bg='white')
        header_pizza.pack(pady=10, padx=10, fill=tk.X)
        
        tk.Label(header_pizza, text='📊 Distribuição do Mês', font=('Segoe UI', 12, 'bold'), 
                bg='white', fg='#2c3e50').pack(side=tk.LEFT)
        
        # Botões de alternância de tipo de gráfico
        btns_tipo_frame = tk.Frame(header_pizza, bg='white')
        btns_tipo_frame.pack(side=tk.RIGHT)
        
        tk.Button(btns_tipo_frame, text='�', font=('Segoe UI', 10), 
                 command=lambda: self.alternar_tipo_grafico('pizza'),
                 width=3, relief=tk.FLAT, bg='#ecf0f1').pack(side=tk.LEFT, padx=2)
        tk.Button(btns_tipo_frame, text='📊', font=('Segoe UI', 10),
                 command=lambda: self.alternar_tipo_grafico('barra'),
                 width=3, relief=tk.FLAT, bg='#ecf0f1').pack(side=tk.LEFT, padx=2)
        tk.Button(btns_tipo_frame, text='🔲', font=('Segoe UI', 10),
                 command=lambda: self.alternar_tipo_grafico('treemap'),
                 width=3, relief=tk.FLAT, bg='#ecf0f1').pack(side=tk.LEFT, padx=2)
        
        # Frame interno para o gráfico (permite substituição)
        self.frame_grafico_pizza = tk.Frame(frame_pizza, bg='white')
        self.frame_grafico_pizza.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0,10))
        
        # Canvas backup (para fallback)
        self.canvas_pizza = tk.Canvas(self.frame_grafico_pizza, width=400, height=350, bg='white', highlightthickness=0)
        self.canvas_pizza.pack(fill=tk.BOTH, expand=True)
        
        self.atualizar_graficos()
    
    def alternar_tipo_grafico(self, tipo: str):
        """Alterna entre pizza, barra e treemap"""
        self.tipo_grafico_distribuicao = tipo
        self.atualizar_graficos()
    
    def destacar_despesa_na_tabela(self, item_nome: str, cartao_nome: str):
        """Destaca uma despesa específica na tabela ao clicar na rosca"""
        try:
            # Selecionar o cartão correto
            for i, nome_aba in enumerate(self.notebook.tabs()):
                if self.notebook.tab(i, "text") == cartao_nome:
                    self.notebook.select(i)
                    break
            
            # Encontrar a linha da despesa na tabela
            sheet = self.wb[cartao_nome]
            for row_idx in range(2, sheet.max_row + 1):
                item_cell = sheet.cell(row_idx, 1).value
                if item_cell and str(item_cell).strip() == item_nome.strip():
                    # Destacar linha temporariamente
                    # Rolar até a linha e selecionar
                    self.tree.selection_set()  # Limpar seleção
                    
                    # Encontrar o item na tree
                    for tree_item in self.tree.get_children():
                        values = self.tree.item(tree_item)['values']
                        if values and len(values) > 0 and str(values[0]) == item_nome:
                            self.tree.selection_set(tree_item)
                            self.tree.see(tree_item)
                            self.tree.focus(tree_item)
                            
                            # Scroll para a seção de tabela
                            self.canvas.yview_moveto(0.3)  # Scroll para 30% da página
                            
                            # Destaque temporário com cor
                            def remover_destaque():
                                try:
                                    self.tree.selection_remove(tree_item)
                                except:
                                    pass
                            
                            # Remover destaque após 3 segundos
                            self.root.after(3000, remover_destaque)
                            break
                    break
        except Exception as e:
            print(f"Erro ao destacar despesa: {e}")
    
    def atualizar_graficos(self):
        """Atualiza gráficos com dados reais - versão melhorada com matplotlib"""
        if not hasattr(self, 'canvas_linhas'):
            return
        
        # Importar matplotlib se necessário
        try:
            import matplotlib
            matplotlib.use('TkAgg')
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
            import matplotlib.pyplot as plt
            from scipy.interpolate import make_interp_spline
            import numpy as np
        except ImportError:
            # Fallback para gráficos básicos se matplotlib não estiver disponível
            messagebox.showwarning("Aviso", "Matplotlib não instalado. Usando gráficos básicos.")
            return self._atualizar_graficos_basicos()
        
        periodo = self.periodo_var.get() if hasattr(self, 'periodo_var') else '6m'
        cards_sel = [c for c,v in self.card_vars_graficos.items() if v.get()] if hasattr(self,'card_vars_graficos') else self.selected_cards
        
        # Usar cores atribuídas aos cartões
        cor_cartao = self.card_colors
        
        # Obter todos os meses disponíveis
        meses_disponiveis = []
        if self.wb.sheetnames and cards_sel:
            sheet = self.wb[cards_sel[0]]
            for col in range(4, sheet.max_column+1):
                mes = sheet.cell(1,col).value
                if mes: meses_disponiveis.append(mes)
        
        # Calcular período
        if periodo == 'Todos':
            meses_periodo = meses_disponiveis
        else:
            meses_qtd = {'3m': 3, '6m': 6, '9m': 9, '12m': 12, '15m': 15}[periodo]
            mes_atual = self.selected_month_label
            try:
                idx_atual = meses_disponiveis.index(mes_atual)
            except ValueError:
                idx_atual = len(meses_disponiveis) - 1
            
            if meses_qtd == 3:
                antes = 1
            elif meses_qtd == 6:
                antes = 2
            elif meses_qtd == 9:
                antes = 2
            elif meses_qtd == 12:
                antes = 2
            elif meses_qtd == 15:
                antes = 2
            else:
                antes = max(1, meses_qtd // 6)
            
            depois = meses_qtd - antes - 1
            idx_inicio = max(0, idx_atual - antes)
            idx_fim = min(len(meses_disponiveis), idx_atual + depois + 1)
            meses_faltantes_futuro = (idx_atual + depois + 1) - len(meses_disponiveis)
            if meses_faltantes_futuro > 0:
                idx_inicio = max(0, idx_inicio - meses_faltantes_futuro)
            
            meses_periodo = meses_disponiveis[idx_inicio:idx_fim]
        
        # Coletar dados
        valores_por_mes_cartao = {c:[] for c in cards_sel}
        valores_por_mes_total = []
        
        for mes in meses_periodo:
            total_mes = 0
            for card in cards_sel:
                sheet = self.wb[card]
                col_mes = None
                for col in range(4,sheet.max_column+1):
                    if sheet.cell(1,col).value == mes:
                        col_mes = col
                        break
                valor_cartao = 0
                if col_mes:
                    for row in range(2,sheet.max_row+1):
                        v = sheet.cell(row,col_mes).value
                        if isinstance(v,(int,float)) and v>0:
                            valor_cartao += v
                valores_por_mes_cartao[card].append(valor_cartao)
                total_mes += valor_cartao
            valores_por_mes_total.append(total_mes)
        
        # === GRÁFICO DE LINHAS COM SUAVIZAÇÃO ===
        # Limpar frame e criar novo
        for widget in self.frame_grafico_linhas.winfo_children():
            widget.destroy()
        
        fig_linhas, ax_linhas = plt.subplots(figsize=(7, 3.5), facecolor='#f8f9fa')
        ax_linhas.set_facecolor('#ffffff')
        
        # Labels dos meses (abreviados)
        meses_labels = [m.split('/')[0][:3] for m in meses_periodo]
        x_original = np.arange(len(meses_periodo))
        
        # Desenhar linhas suavizadas para cada cartão
        for card in cards_sel:
            valores = valores_por_mes_cartao[card]
            cor = cor_cartao.get(card, '#999999')
            
            if len(valores) >= 3:
                # Suavização com spline cúbica
                try:
                    x_smooth = np.linspace(x_original.min(), x_original.max(), 300)
                    spl = make_interp_spline(x_original, valores, k=min(3, len(valores)-1))
                    y_smooth = spl(x_smooth)
                    ax_linhas.plot(x_smooth, y_smooth, color=cor, linewidth=2.5, 
                                  label=card, alpha=0.8)
                except:
                    # Fallback sem suavização
                    ax_linhas.plot(x_original, valores, color=cor, linewidth=2.5, 
                                  label=card, alpha=0.8, marker='o')
            else:
                # Poucos pontos - sem suavização
                ax_linhas.plot(x_original, valores, color=cor, linewidth=2.5, 
                              label=card, alpha=0.8, marker='o')
        
        # Linha TOTAL em destaque
        if len(valores_por_mes_total) >= 3:
            try:
                x_smooth = np.linspace(x_original.min(), x_original.max(), 300)
                spl = make_interp_spline(x_original, valores_por_mes_total, k=min(3, len(valores_por_mes_total)-1))
                y_smooth = spl(x_smooth)
                ax_linhas.plot(x_smooth, y_smooth, color='#2c3e50', linewidth=4, 
                              label='TOTAL', alpha=0.9, zorder=10)
            except:
                ax_linhas.plot(x_original, valores_por_mes_total, color='#2c3e50', linewidth=4, 
                              label='TOTAL', alpha=0.9, marker='o', zorder=10)
        else:
            ax_linhas.plot(x_original, valores_por_mes_total, color='#2c3e50', linewidth=4, 
                          label='TOTAL', alpha=0.9, marker='o', zorder=10)
        
        # Configurações do eixo
        ax_linhas.set_xticks(x_original)
        ax_linhas.set_xticklabels(meses_labels, rotation=45, ha='right')
        ax_linhas.set_ylabel('Valor (R$)', fontsize=10, fontweight='bold')
        ax_linhas.grid(True, alpha=0.3, linestyle='--')
        
        # Legenda NO TOPO (onde seria o título) para não sobrepor os meses
        ax_linhas.legend(loc='upper center', bbox_to_anchor=(0.5, 1.08), 
                        ncol=min(4, len(cards_sel)+1), framealpha=0.95, fontsize=8,
                        borderaxespad=0., edgecolor='#2c3e50', fancybox=True,
                        title='Cartões', title_fontsize=9)
        
        # Formato dos valores no eixo Y
        ax_linhas.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'R$ {x:,.0f}'))
        
        fig_linhas.tight_layout()
        
        # Adicionar ao Tkinter
        canvas_linhas_mpl = FigureCanvasTkAgg(fig_linhas, master=self.frame_grafico_linhas)
        canvas_linhas_mpl.draw()
        canvas_linhas_mpl.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        
        # Adicionar tooltips ao gráfico de linhas
        try:
            import mplcursors
            lines = ax_linhas.get_lines()
            cursor = mplcursors.cursor(lines, hover=True)
            
            @cursor.connect("add")
            def on_add(sel):
                # Identificar qual linha foi selecionada
                line = sel.artist
                label = line.get_label()
                x_data = line.get_xdata()
                y_data = line.get_ydata()
                
                # Encontrar o ponto mais próximo
                x_click = sel.target[0]
                idx = (np.abs(x_data - x_click)).argmin()
                
                # Obter mês correspondente
                mes = meses_labels[idx] if idx < len(meses_labels) else "?"
                valor = y_data[idx]
                
                sel.annotation.set_text(
                    f"{label}\n"
                    f"Mês: {mes}\n"
                    f"Valor: R$ {valor:,.2f}"
                )
                sel.annotation.get_bbox_patch().set(fc="white", alpha=0.95, edgecolor='#2c3e50', linewidth=2)
                sel.annotation.set_fontsize(9)
        except ImportError:
            pass  # mplcursors não instalado
        
        # === GRÁFICO DE DISTRIBUIÇÃO (PIZZA/BARRA/TREEMAP) ===
        # Limpar frame e criar novo
        for widget in self.frame_grafico_pizza.winfo_children():
            widget.destroy()
        
        mes_pizza = self.selected_month_label
        despesas_pizza = []
        total_pizza = 0
        
        # NOVO: Coletar CADA DESPESA individualmente (não agregar por cartão)
        for card in cards_sel:
            sheet = self.wb[card]
            col_mes = None
            for col in range(4,sheet.max_column+1):
                if sheet.cell(1,col).value == mes_pizza:
                    col_mes = col
                    break
            if col_mes:
                for row in range(2,sheet.max_row+1):
                    valor = sheet.cell(row,col_mes).value
                    if isinstance(valor,(int,float)) and valor>0:
                        item = sheet.cell(row,1).value or "Sem descrição"
                        parcelas = sheet.cell(row,2).value or ""
                        despesas_pizza.append({
                            'item': str(item),
                            'cartao': card,
                            'parcelas': str(parcelas),
                            'valor': valor
                        })
                        total_pizza += valor
        
        if total_pizza > 0 and despesas_pizza:
            # ORDENAR: 1º por CARTÃO (agrupa por banco), 2º por VALOR (maior primeiro dentro de cada banco)
            # Isso cria o efeito visual de "pizza de múltiplos sabores" com fatias do mesmo banco juntas
            despesas_pizza_ordenadas = sorted(despesas_pizza, 
                                             key=lambda x: (x['cartao'], -x['valor']))
            
            # Se muitas despesas, agrupar as menores em "Outros"
            MAX_FATIAS = 15
            if len(despesas_pizza_ordenadas) > MAX_FATIAS:
                principais = despesas_pizza_ordenadas[:MAX_FATIAS-1]
                outros_valor = sum(d['valor'] for d in despesas_pizza_ordenadas[MAX_FATIAS-1:])
                principais.append({
                    'item': 'Outros',
                    'cartao': 'Vários',
                    'parcelas': '',
                    'valor': outros_valor
                })
                despesas_pizza_ordenadas = principais
            
            # Dados comuns
            valores = [d['valor'] for d in despesas_pizza_ordenadas]
            labels = [f"{d['item'][:25]}..." if len(d['item']) > 25 else d['item'] 
                     for d in despesas_pizza_ordenadas]
            cores = [cor_cartao.get(d['cartao'], '#999999') for d in despesas_pizza_ordenadas]
            
            # === TIPO: PIZZA 3D ===
            if self.tipo_grafico_distribuicao == 'pizza':
                fig_pizza = plt.figure(figsize=(5, 5), facecolor='#f8f9fa')
                ax_pizza = fig_pizza.add_subplot(111)
                
                # Criar ROSCA (donut) com efeito 3D (shadow)
                explode = [0.05 if i == 0 else 0.02 for i in range(len(valores))]
                
                wedges, texts, autotexts = ax_pizza.pie(
                    valores, 
                    labels=None,  # SEM labels - nomes só no tooltip e centro
                    autopct='',   # SEM texto nas fatias - info no centro
                    colors=cores,
                    explode=explode,
                    shadow=True,
                    startangle=90,
                    wedgeprops={'width': 0.4, 'edgecolor': 'white', 'linewidth': 2}  # width < 1 = rosca
                )
                
                # Título compacto
                ax_pizza.set_title(f'{mes_pizza}', fontsize=12, fontweight='bold', pad=10)
                
                # TEXTO NO CENTRO DA ROSCA - Total por cartão
                # Calcular totais por cartão
                totais_cartao = {}
                for d in despesas_pizza_ordenadas:
                    cartao = d['cartao']
                    if cartao not in totais_cartao:
                        totais_cartao[cartao] = 0
                    totais_cartao[cartao] += d['valor']
                
                # Criar texto colorido com totais por banco
                centro_y = 0.15  # Posição Y inicial
                linha_altura = 0.12
                
                # Título no centro
                ax_pizza.text(0, 0.25, 'Total', ha='center', va='center',
                             fontsize=11, fontweight='bold', color='#2c3e50')
                
                # Total geral
                ax_pizza.text(0, 0.1, f'R$ {total_pizza:,.2f}', ha='center', va='center',
                             fontsize=14, fontweight='bold', color='#000000')
                
                # Totais por cartão (coloridos)
                for i, (cartao, valor) in enumerate(sorted(totais_cartao.items())):
                    cor = cor_cartao.get(cartao, '#999999')
                    y_pos = -0.05 - (i * linha_altura)
                    ax_pizza.text(0, y_pos, f'{cartao}: R$ {valor:,.2f}', 
                                 ha='center', va='center',
                                 fontsize=9, fontweight='bold', color=cor)
                
                # Texto dinâmico (será atualizado pelo hover)
                texto_hover = ax_pizza.text(0, 0, '', ha='center', va='center',
                                           fontsize=10, fontweight='bold', 
                                           color='#2c3e50', visible=False,
                                           bbox=dict(boxstyle='round,pad=0.5', 
                                                    facecolor='white', 
                                                    edgecolor='#2c3e50', 
                                                    linewidth=2, alpha=0.95))
                
                fig_pizza.tight_layout()
                
                # Adicionar ao Tkinter
                canvas_pizza_mpl = FigureCanvasTkAgg(fig_pizza, master=self.frame_grafico_pizza)
                canvas_pizza_mpl.draw()
                canvas_pizza_mpl.get_tk_widget().pack(fill=tk.BOTH, expand=True)
                
                # Sistema de hover CUSTOMIZADO para atualizar centro da rosca
                hover_ativo = [False]  # Lista para permitir modificação dentro da função
                
                def on_hover(event):
                    if event.inaxes == ax_pizza:
                        for i, wedge in enumerate(wedges):
                            if wedge.contains_point([event.x, event.y]):
                                # Mouse SOBRE uma fatia - mostrar info da despesa
                                d = despesas_pizza_ordenadas[i]
                                percentual = (d['valor'] / total_pizza * 100)
                                parcelas_txt = f"\n{d['parcelas']}" if d['parcelas'] else ""
                                
                                texto_hover.set_text(
                                    f"{d['item'][:25]}\n"
                                    f"R$ {d['valor']:,.2f}\n"
                                    f"{percentual:.1f}%"
                                    f"{parcelas_txt}"
                                )
                                texto_hover.set_visible(True)
                                hover_ativo[0] = True
                                canvas_pizza_mpl.draw_idle()
                                return
                        
                        # Mouse NÃO está sobre nenhuma fatia - esconder texto hover
                        if hover_ativo[0]:
                            texto_hover.set_visible(False)
                            hover_ativo[0] = False
                            canvas_pizza_mpl.draw_idle()
                
                # Conectar evento de movimento do mouse (hover)
                canvas_pizza_mpl.mpl_connect('motion_notify_event', on_hover)
                
                # Conectar evento de CLIQUE para destacar na tabela
                def on_click(event):
                    if event.inaxes == ax_pizza:
                        for i, wedge in enumerate(wedges):
                            if wedge.contains_point([event.x, event.y]):
                                # Fatia clicada - destacar despesa na tabela
                                d = despesas_pizza_ordenadas[i]
                                self.destacar_despesa_na_tabela(d['item'], d['cartao'])
                                return
                
                canvas_pizza_mpl.mpl_connect('button_press_event', on_click)
            
            # === TIPO: BARRAS HORIZONTAIS ===
            elif self.tipo_grafico_distribuicao == 'barra':
                fig_barra = plt.figure(figsize=(4, 3.5), facecolor='#f8f9fa')
                ax_barra = fig_barra.add_subplot(111)
                
                # Já estão ordenados (despesas_pizza_ordenadas)
                y_pos = np.arange(len(labels))
                
                # Criar barras horizontais
                bars = ax_barra.barh(y_pos, valores, color=cores, alpha=0.8, 
                                    edgecolor='#2c3e50', linewidth=1.5)
                
                # Adicionar valores nas barras
                for i, (bar, valor) in enumerate(zip(bars, valores)):
                    percentual = (valor / total_pizza * 100)
                    ax_barra.text(valor + max(valores)*0.02, bar.get_y() + bar.get_height()/2, 
                                 f'R$ {valor:,.0f}\n({percentual:.1f}%)',
                                 va='center', fontsize=7, fontweight='bold')
                
                ax_barra.set_yticks(y_pos)
                ax_barra.set_yticklabels(labels, fontsize=8)
                ax_barra.set_xlabel('Valor (R$)', fontsize=9, fontweight='bold')
                ax_barra.set_title(f'Despesas por Item - {mes_pizza}', fontsize=11, fontweight='bold', pad=10)
                ax_barra.grid(axis='x', alpha=0.3, linestyle='--')
                ax_barra.xaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x:,.0f}'))
                
                fig_barra.tight_layout()
                
                canvas_barra_mpl = FigureCanvasTkAgg(fig_barra, master=self.frame_grafico_pizza)
                canvas_barra_mpl.draw()
                canvas_barra_mpl.get_tk_widget().pack(fill=tk.BOTH, expand=True)
                
                # Adicionar tooltips
                try:
                    import mplcursors
                    cursor = mplcursors.cursor(bars, hover=True)
                    
                    @cursor.connect("add")
                    def on_add(sel):
                        i = sel.index
                        d = despesas_pizza_ordenadas[i]
                        percentual = (d['valor'] / total_pizza * 100)
                        parcelas_info = f"\nParcelas: {d['parcelas']}" if d['parcelas'] else ""
                        sel.annotation.set_text(
                            f"{d['item']}\n"
                            f"Cartão: {d['cartao']}\n"
                            f"Valor: R$ {d['valor']:,.2f} ({percentual:.1f}%)"
                            f"{parcelas_info}"
                        )
                        sel.annotation.get_bbox_patch().set(fc="white", alpha=0.95, edgecolor='#2c3e50', linewidth=2)
                        sel.annotation.set_fontsize(9)
                except ImportError:
                    pass
            
            # === TIPO: TREEMAP (caixas proporcionais) ===
            elif self.tipo_grafico_distribuicao == 'treemap':
                try:
                    import squarify
                    
                    fig_tree = plt.figure(figsize=(4, 3.5), facecolor='#f8f9fa')
                    ax_tree = fig_tree.add_subplot(111)
                    
                    # Criar treemap
                    rects = squarify.squarify(squarify.normalize_sizes(valores, 100, 100), 0, 0, 100, 100)
                    
                    # Desenhar retângulos manualmente para ter controle sobre cores e tooltips
                    patches = []
                    for rect, label, valor, cor in zip(rects, labels, valores, cores):
                        x, y, dx, dy = rect['x'], rect['y'], rect['dx'], rect['dy']
                        
                        # Desenhar retângulo
                        from matplotlib.patches import Rectangle
                        patch = Rectangle((x, y), dx, dy, facecolor=cor, 
                                        edgecolor='white', linewidth=2, alpha=0.8)
                        ax_tree.add_patch(patch)
                        patches.append(patch)
                        
                        # Adicionar texto se o retângulo for grande o suficiente
                        if dx > 15 and dy > 10:
                            cx = x + dx/2
                            cy = y + dy/2
                            percentual = (valor / total_pizza * 100)
                            
                            # Nome do item (truncado se necessário)
                            label_text = label if len(label) <= 15 else label[:12] + "..."
                            ax_tree.text(cx, cy + dy*0.15, label_text, 
                                        ha='center', va='center', fontsize=8, 
                                        fontweight='bold', color='white')
                            
                            # Valor
                            ax_tree.text(cx, cy - dy*0.05, f'R$ {valor:,.0f}', 
                                        ha='center', va='center', fontsize=7, color='white')
                            
                            # Percentual
                            ax_tree.text(cx, cy - dy*0.25, f'{percentual:.1f}%', 
                                        ha='center', va='center', fontsize=7, 
                                        color='white', style='italic')
                    
                    ax_tree.set_xlim(0, 100)
                    ax_tree.set_ylim(0, 100)
                    ax_tree.set_title(f'Treemap de Despesas - {mes_pizza}', fontsize=11, fontweight='bold', pad=10)
                    ax_tree.axis('off')
                    
                    fig_tree.tight_layout()
                    
                    canvas_tree_mpl = FigureCanvasTkAgg(fig_tree, master=self.frame_grafico_pizza)
                    canvas_tree_mpl.draw()
                    canvas_tree_mpl.get_tk_widget().pack(fill=tk.BOTH, expand=True)
                    
                    # Adicionar tooltips
                    try:
                        import mplcursors
                        cursor = mplcursors.cursor(patches, hover=True)
                        
                        @cursor.connect("add")
                        def on_add(sel):
                            i = sel.index
                            d = despesas_pizza_ordenadas[i]
                            percentual = (d['valor'] / total_pizza * 100)
                            parcelas_info = f"\nParcelas: {d['parcelas']}" if d['parcelas'] else ""
                            sel.annotation.set_text(
                                f"{d['item']}\n"
                                f"Cartão: {d['cartao']}\n"
                                f"Valor: R$ {d['valor']:,.2f} ({percentual:.1f}%)"
                                f"{parcelas_info}"
                            )
                            sel.annotation.get_bbox_patch().set(fc="white", alpha=0.95, edgecolor='#2c3e50', linewidth=2)
                            sel.annotation.set_fontsize(9)
                    except ImportError:
                        pass
                
                except ImportError:
                    # Fallback se squarify não estiver instalado
                    tk.Label(self.frame_grafico_pizza, 
                            text="⚠️ Treemap requer o pacote 'squarify'\nInstale com: pip install squarify", 
                            font=('Segoe UI', 9), fg='#e67e22', justify=tk.CENTER).pack(pady=50)
        else:
            # Sem dados
            tk.Label(self.frame_grafico_pizza, text="Sem dados para o mês selecionado", 
                    font=('Segoe UI', 10), fg='#95a5a6').pack(pady=50)
    
    def mostrar_dica_financeira(self):
        """Mostra pop-up com dica financeira do dia"""
        try:
            dicas_service = get_dicas_service()
            
            # Verificar se deve mostrar
            if not dicas_service.deve_mostrar():
                return
            
            # Obter dica do dia
            dica = dicas_service.obter_dica_do_dia()
            
            # Criar janela
            dialog = tk.Toplevel(self.root)
            dialog.title("💡 Dica Financeira do Dia")
            dialog.geometry("500x400")
            dialog.resizable(False, False)
            dialog.transient(self.root)
            
            # Centralizar
            dialog.update_idletasks()
            x = (dialog.winfo_screenwidth() // 2) - (500 // 2)
            y = (dialog.winfo_screenheight() // 2) - (400 // 2)
            dialog.geometry(f"500x400+{x}+{y}")
            
            # Frame principal
            main_frame = tk.Frame(dialog, bg='#f8f9fa', padx=20, pady=20)
            main_frame.pack(fill=tk.BOTH, expand=True)
            
            # Título (salvar referência para atualização)
            titulo_label = tk.Label(main_frame, text=dica['titulo'], 
                    font=('Segoe UI', 14, 'bold'), bg='#f8f9fa', 
                    fg='#2c3e50')
            titulo_label.pack(pady=(0,15))
            
            # Conteúdo da dica
            dica_frame = tk.Frame(main_frame, bg='white', relief=tk.SOLID, borderwidth=1)
            dica_frame.pack(fill=tk.BOTH, expand=True, pady=(0,15))
            
            tk.Label(dica_frame, text=dica['conteudo'], 
                    font=('Segoe UI', 11), bg='white', fg='#34495e',
                    wraplength=440, justify=tk.LEFT, padx=15, pady=15).pack()
            
            # Indicadores de mercado
            if 'extras' in dica and dica['extras']:
                extras_frame = tk.Frame(main_frame, bg='#ecf0f1', relief=tk.SOLID, borderwidth=1)
                extras_frame.pack(fill=tk.X, pady=(0,15))
                
                tk.Label(extras_frame, text="📊 Indicadores do Mercado", 
                        font=('Segoe UI', 10, 'bold'), bg='#ecf0f1', 
                        fg='#2c3e50').pack(pady=(10,5))
                
                extras = dica['extras']
                info_grid = tk.Frame(extras_frame, bg='#ecf0f1')
                info_grid.pack(pady=(0,10))
                
                indicadores = [
                    ("💵 Dólar:", extras.get('dolar', 'N/A')),
                    ("💶 Euro:", extras.get('euro', 'N/A')),
                    ("₿ Bitcoin:", extras.get('bitcoin', 'N/A')),
                    ("� Dow Jones:", extras.get('dow_jones', 'N/A')),
                    ("�📈 Ibovespa:", extras.get('ibovespa', 'N/A')),
                    ("🏦 Selic:", extras.get('selic', 'N/A')),
                    ("📉 IPCA:", extras.get('inflacao_mes', 'N/A'))
                ]
                
                for i, (label, valor) in enumerate(indicadores):
                    row = i // 2
                    col = i % 2
                    container = tk.Frame(info_grid, bg='#ecf0f1')
                    container.grid(row=row, column=col, padx=10, pady=2, sticky='w')
                    tk.Label(container, text=label, font=('Segoe UI', 9, 'bold'),
                            bg='#ecf0f1', fg='#34495e').pack(side=tk.LEFT)
                    tk.Label(container, text=valor, font=('Segoe UI', 9),
                            bg='#ecf0f1', fg='#27ae60').pack(side=tk.LEFT, padx=5)
            
            # Checkbox "Mostrar ao iniciar"
            mostrar_var = tk.BooleanVar(value=dicas_service.deve_mostrar())
            tk.Checkbutton(main_frame, text="Mostrar esta dica ao iniciar", 
                          variable=mostrar_var, bg='#f8f9fa',
                          font=('Segoe UI', 9)).pack(pady=(0,10))
            
            # Botões
            btn_frame = tk.Frame(main_frame, bg='#f8f9fa')
            btn_frame.pack()
            
            def proxima_dica():
                # Obter nova dica aleatória usando o serviço
                nova_dica = dicas_service.obter_dica_aleatoria()
                
                # Atualizar título
                titulo_label.config(text=nova_dica['titulo'])
                
                # Atualizar conteúdo
                for widget in dica_frame.winfo_children():
                    widget.destroy()
                tk.Label(dica_frame, text=nova_dica['conteudo'], 
                        font=('Segoe UI', 11), bg='white', fg='#34495e',
                        wraplength=440, justify=tk.LEFT, padx=15, pady=15).pack()
                
                # Atualizar indicadores de mercado
                if 'extras' in nova_dica and nova_dica['extras']:
                    for widget in extras_frame.winfo_children():
                        widget.destroy()
                    
                    extras_text = (
                        f"💵 Dólar: {nova_dica['extras'].get('dolar', 'N/A')}    "
                        f"💶 Euro: {nova_dica['extras'].get('euro', 'N/A')}\n"
                        f"₿ Bitcoin: {nova_dica['extras'].get('bitcoin', 'N/A')}\n"
                        f"📈 Selic: {nova_dica['extras'].get('selic', 'N/A')}    "
                        f"📉 IPCA: {nova_dica['extras'].get('inflacao_mes', 'N/A')}"
                    )
                    
                    tk.Label(extras_frame, text=extras_text, 
                            font=('Segoe UI', 9), bg='#ecf0f1', fg='#2c3e50',
                            justify=tk.LEFT, padx=10, pady=8).pack()
            
            def fechar():
                dicas_service.salvar_preferencias(mostrar_var.get())
                dialog.destroy()
            
            tk.Button(btn_frame, text="🔄 Próxima Dica", command=proxima_dica,
                     bg='#3498db', fg='white', font=('Segoe UI', 10, 'bold'),
                     padx=20, pady=8, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
            
            tk.Button(btn_frame, text="✅ Entendi", command=fechar,
                     bg='#27ae60', fg='white', font=('Segoe UI', 10, 'bold'),
                     padx=20, pady=8, relief=tk.FLAT, cursor='hand2').pack(side=tk.LEFT, padx=5)
            
            # Auto-fechar após 20 segundos
            dialog.after(20000, lambda: dialog.destroy() if dialog.winfo_exists() else None)
            
        except Exception as e:
            # Silenciosamente falhar se houver erro
            print(f"Erro ao mostrar dica: {e}")
    
    def iniciar_edicao_celula(self, event):
        """Duplo-clique na tabela abre diálogo de edição global"""
        self.editar_despesa_selecionada()


def main():
    root = tk.Tk()
    app = CartaoGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
