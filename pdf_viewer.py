"""
Visualizador de PDF integrado com zoom, pan e scroll.
Para ser usado no Cartao_GUI ao importar ou conferir faturas.
"""
import tkinter as tk
from tkinter import ttk
from PIL import Image, ImageTk
import fitz  # PyMuPDF
from typing import Optional, Callable


class PDFViewer(tk.Toplevel):
    """Janela flutuante com visualizador de PDF."""
    
    def __init__(self, parent, pdf_path: str, password: Optional[str] = None,
                 title: str = "Visualizador de PDF", on_close: Optional[Callable] = None):
        super().__init__(parent)
        self.title(title)
        self.geometry("800x900")
        
        self.pdf_path = pdf_path
        self.password = password
        self.on_close_callback = on_close
        self.doc: Optional[fitz.Document] = None
        self.current_page = 0
        self.zoom_level = 1.0
        self.photo_refs = []  # Manter referências de imagens
        
        # Tornar janela sempre no topo (opcional)
        # self.attributes('-topmost', True)
        
        # Configurar fechamento
        self.protocol("WM_DELETE_WINDOW", self._on_closing)
        
        self._criar_interface()
        self._carregar_pdf()
    
    def _criar_interface(self):
        """Cria toolbar e canvas com scrollbars."""
        # Toolbar
        toolbar = tk.Frame(self, bg='#ecf0f1', height=40)
        toolbar.pack(side=tk.TOP, fill=tk.X)
        
        # Botões de navegação
        self.btn_first = tk.Button(toolbar, text="⏮", command=self._primeira_pagina, width=3)
        self.btn_first.pack(side=tk.LEFT, padx=2, pady=5)
        
        self.btn_prev = tk.Button(toolbar, text="◀", command=self._pagina_anterior, width=3)
        self.btn_prev.pack(side=tk.LEFT, padx=2, pady=5)
        
        self.lbl_pagina = tk.Label(toolbar, text="0 / 0", bg='#ecf0f1', font=('Segoe UI', 10))
        self.lbl_pagina.pack(side=tk.LEFT, padx=10)
        
        self.btn_next = tk.Button(toolbar, text="▶", command=self._proxima_pagina, width=3)
        self.btn_next.pack(side=tk.LEFT, padx=2, pady=5)
        
        self.btn_last = tk.Button(toolbar, text="⏭", command=self._ultima_pagina, width=3)
        self.btn_last.pack(side=tk.LEFT, padx=2, pady=5)
        
        # Separador
        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        # Controles de zoom
        tk.Label(toolbar, text="Zoom:", bg='#ecf0f1').pack(side=tk.LEFT, padx=5)
        
        self.btn_zoom_out = tk.Button(toolbar, text="−", command=self._zoom_out, width=3)
        self.btn_zoom_out.pack(side=tk.LEFT, padx=2)
        
        self.lbl_zoom = tk.Label(toolbar, text="100%", bg='#ecf0f1', font=('Segoe UI', 10), width=6)
        self.lbl_zoom.pack(side=tk.LEFT, padx=5)
        
        self.btn_zoom_in = tk.Button(toolbar, text="+", command=self._zoom_in, width=3)
        self.btn_zoom_in.pack(side=tk.LEFT, padx=2)
        
        self.btn_fit = tk.Button(toolbar, text="Ajustar", command=self._fit_to_width, width=8)
        self.btn_fit.pack(side=tk.LEFT, padx=5)
        
        # Botão para abrir no visualizador externo
        self.btn_external = tk.Button(toolbar, text="🔗 Abrir Externo", command=self._abrir_externo, width=14)
        self.btn_external.pack(side=tk.RIGHT, padx=5, pady=5)
        
        # Frame com scrollbars
        frame_canvas = tk.Frame(self)
        frame_canvas.pack(fill=tk.BOTH, expand=True)
        
        self.vsb = tk.Scrollbar(frame_canvas, orient=tk.VERTICAL)
        self.vsb.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.hsb = tk.Scrollbar(frame_canvas, orient=tk.HORIZONTAL)
        self.hsb.pack(side=tk.BOTTOM, fill=tk.X)
        
        self.canvas = tk.Canvas(frame_canvas, bg='#34495e',
                               yscrollcommand=self.vsb.set,
                               xscrollcommand=self.hsb.set)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        self.vsb.config(command=self.canvas.yview)
        self.hsb.config(command=self.canvas.xview)
        
        # Bind mouse wheel para scroll
        self.canvas.bind("<MouseWheel>", self._on_mousewheel)
        self.canvas.bind("<Button-4>", lambda e: self.canvas.yview_scroll(-1, "units"))  # Linux
        self.canvas.bind("<Button-5>", lambda e: self.canvas.yview_scroll(1, "units"))
        
        # Bind para pan com botão do meio ou Shift+Drag
        self.canvas.bind("<ButtonPress-2>", self._start_pan)
        self.canvas.bind("<B2-Motion>", self._do_pan)
        self.canvas.bind("<Shift-ButtonPress-1>", self._start_pan)
        self.canvas.bind("<Shift-B1-Motion>", self._do_pan)
        
        self._pan_start_x = 0
        self._pan_start_y = 0
    
    def _carregar_pdf(self):
        """Abre o documento PDF."""
        try:
            self.doc = fitz.open(self.pdf_path)
            if self.doc.needs_pass and self.password:
                if not self.doc.authenticate(self.password):
                    tk.messagebox.showerror("Erro", "Senha incorreta para o PDF.", parent=self)
                    self.destroy()
                    return
            
            self.total_pages = self.doc.page_count
            self.current_page = 0
            self._renderizar_pagina()
            
        except Exception as e:
            tk.messagebox.showerror("Erro", f"Erro ao abrir PDF:\n{e}", parent=self)
            self.destroy()
    
    def _renderizar_pagina(self):
        """Renderiza a página atual no canvas."""
        if not self.doc or self.current_page >= self.doc.page_count:
            return
        
        page = self.doc.load_page(self.current_page)
        
        # Calcular DPI baseado no zoom
        base_dpi = 150
        dpi = int(base_dpi * self.zoom_level)
        
        # Renderizar página
        pix = page.get_pixmap(dpi=dpi)
        
        # Converter para PIL Image
        img_data = pix.tobytes("ppm")
        img = Image.frombytes("RGB", (pix.width, pix.height), img_data)
        
        # Converter para PhotoImage
        photo = ImageTk.PhotoImage(img)
        self.photo_refs.append(photo)  # Manter referência
        
        # Limpar canvas
        self.canvas.delete("all")
        
        # Adicionar imagem ao canvas
        self.canvas.create_image(0, 0, anchor=tk.NW, image=photo)
        
        # Atualizar scrollregion
        self.canvas.config(scrollregion=(0, 0, pix.width, pix.height))
        
        # Atualizar labels
        self.lbl_pagina.config(text=f"{self.current_page + 1} / {self.total_pages}")
        self.lbl_zoom.config(text=f"{int(self.zoom_level * 100)}%")
        
        # Atualizar estado dos botões
        self.btn_first.config(state=tk.NORMAL if self.current_page > 0 else tk.DISABLED)
        self.btn_prev.config(state=tk.NORMAL if self.current_page > 0 else tk.DISABLED)
        self.btn_next.config(state=tk.NORMAL if self.current_page < self.total_pages - 1 else tk.DISABLED)
        self.btn_last.config(state=tk.NORMAL if self.current_page < self.total_pages - 1 else tk.DISABLED)
    
    def _primeira_pagina(self):
        self.current_page = 0
        self._renderizar_pagina()
    
    def _pagina_anterior(self):
        if self.current_page > 0:
            self.current_page -= 1
            self._renderizar_pagina()
    
    def _proxima_pagina(self):
        if self.current_page < self.total_pages - 1:
            self.current_page += 1
            self._renderizar_pagina()
    
    def _ultima_pagina(self):
        self.current_page = self.total_pages - 1
        self._renderizar_pagina()
    
    def _zoom_in(self):
        self.zoom_level = min(self.zoom_level * 1.25, 5.0)
        self._renderizar_pagina()
    
    def _zoom_out(self):
        self.zoom_level = max(self.zoom_level / 1.25, 0.25)
        self._renderizar_pagina()
    
    def _fit_to_width(self):
        """Ajusta zoom para caber a largura da página no canvas."""
        if not self.doc:
            return
        
        page = self.doc.load_page(self.current_page)
        page_width = page.rect.width
        canvas_width = self.canvas.winfo_width()
        
        if canvas_width > 0 and page_width > 0:
            self.zoom_level = (canvas_width - 20) / page_width  # -20 para margem
            self._renderizar_pagina()
    
    def _on_mousewheel(self, event):
        """Scroll com mouse wheel."""
        # Windows: event.delta é 120 ou -120
        # Linux usa Button-4 e Button-5 (já bindados)
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
    
    def _start_pan(self, event):
        """Inicia pan (arrastar) do canvas."""
        self.canvas.scan_mark(event.x, event.y)
        self._pan_start_x = event.x
        self._pan_start_y = event.y
    
    def _do_pan(self, event):
        """Executa pan do canvas."""
        self.canvas.scan_dragto(event.x, event.y, gain=1)
    
    def _abrir_externo(self):
        """Abre PDF no visualizador padrão do sistema."""
        import os
        import subprocess
        import platform
        
        try:
            if platform.system() == 'Windows':
                os.startfile(self.pdf_path)
            elif platform.system() == 'Darwin':  # macOS
                subprocess.call(['open', self.pdf_path])
            else:  # Linux
                subprocess.call(['xdg-open', self.pdf_path])
        except Exception as e:
            tk.messagebox.showerror("Erro", f"Não foi possível abrir o PDF:\n{e}", parent=self)
    
    def _on_closing(self):
        """Callback ao fechar a janela."""
        if self.doc:
            self.doc.close()
        if self.on_close_callback:
            self.on_close_callback()
        self.destroy()


# Função helper para uso direto
def mostrar_pdf(parent, pdf_path: str, password: Optional[str] = None, title: str = "PDF") -> PDFViewer:
    """
    Abre o visualizador de PDF em janela flutuante.
    
    Args:
        parent: Widget pai (geralmente root)
        pdf_path: Caminho do arquivo PDF
        password: Senha do PDF (opcional)
        title: Título da janela
    
    Returns:
        Instância do PDFViewer
    """
    return PDFViewer(parent, pdf_path, password=password, title=title)
