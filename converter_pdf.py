import os
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk

try:
    from pdf2docx import Converter as PdfToDocxConverter
except ImportError:
    PdfToDocxConverter = None

try:
    from PyPDF2 import PdfReader
except ImportError:
    PdfReader = None

try:
    from PIL import Image
except ImportError:
    Image = None

try:
    from docx2pdf import convert as docx2pdf_convert
except ImportError:
    docx2pdf_convert = None

APP_TITLE = "Conversor de Arquivos (formato)"


THEMES = {
    "Claro": {
        "bg": "#f0f0f0",
        "fg": "#000000",
        "accent": "#0078d7",
        "button_bg": "#e1e1e1",
        "button_fg": "#000000",
        "entry_bg": "#ffffff",
        "entry_fg": "#000000",
        "log_bg": "#ffffff",
        "log_fg": "#000000",
        "tab_bg": "#e1e1e1",
        "tab_fg": "#000000",
    },
    "Escuro": {
        "bg": "#202225",
        "fg": "#ffffff",
        "accent": "#3ba55d",
        "button_bg": "#2f3136",
        "button_fg": "#ffffff",
        "entry_bg": "#2f3136",
        "entry_fg": "#ffffff",
        "log_bg": "#2f3136",
        "log_fg": "#ffffff",
        "tab_bg": "#2f3136",
        "tab_fg": "#ffffff",
    },
    "Azul": {
        "bg": "#e6f0ff",
        "fg": "#003366",
        "accent": "#0052cc",
        "button_bg": "#cddfff",
        "button_fg": "#003366",
        "entry_bg": "#ffffff",
        "entry_fg": "#003366",
        "log_bg": "#ffffff",
        "log_fg": "#003366",
        "tab_bg": "#cddfff",
        "tab_fg": "#003366",
    },
}


class ConversorApp(tk.Tk):

    def __init__(self) -> None:
        super().__init__()

        self.title(APP_TITLE)
        self.resizable(False, False)

        # Tema atual
        self.tema_atual_var = tk.StringVar(value="Claro")
        self.style = ttk.Style(self)

        # Caminho selecionado (arquivo ou pasta) - PDF/arquivos
        self.path_var = tk.StringVar()

        # Formatos
        self.formato_entrada_var = tk.StringVar(value="PDF")
        # Saídas suportadas para PDF
        self.formato_saida_var = tk.StringVar(value="Word")

        # Processar pasta inteira
        self.processar_pasta_var = tk.BooleanVar(value=False)

        # Variáveis para conversão de imagens
        self.img_path_var = tk.StringVar()
        self.img_formato_saida_var = tk.StringVar(value="PNG")
        self.img_processar_pasta_var = tk.BooleanVar(value=False)

        # Contadores de conversão
        self.contador_sucesso = 0
        self.contador_falha = 0
        self.contador_pendente = 0
        self.total_arquivos = 0

        # Controle de conversão
        self.conversao_rodando = False
        self.conversao_pausada = False
        self.evento_parar = threading.Event()
        self.evento_pausar = threading.Event()
        self.thread_conversao = None

        self._build_ui()


    def _build_ui(self) -> None:
        # Padding menor para deixar a janela mais compacta
        padding = {"padx": 6, "pady": 2}

        main_frame = ttk.Frame(self)
        main_frame.grid(row=0, column=0, sticky="nsew", **padding)

        # Menu superior (arquivo/imagem)
        self._build_menu()

        # Notebook com abas para cada tipo de conversão
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.grid(row=0, column=0, columnspan=5, sticky="nsew", pady=(0, 2))

        self.frame_arquivos = ttk.Frame(self.notebook)
        self.frame_imagens = ttk.Frame(self.notebook)

        self.notebook.add(self.frame_arquivos, text="Conversão de Arquivos")
        self.notebook.add(self.frame_imagens, text="Conversão de Imagens")

        # UI de cada aba
        self._build_ui_arquivos(self.frame_arquivos)
        self._build_ui_imagens(self.frame_imagens)

        # Frame para contadores
        frame_contadores = ttk.Frame(main_frame)
        frame_contadores.grid(row=1, column=0, columnspan=5, sticky="ew", pady=(0, 2))

        # Labels dos contadores
        self.lbl_contador_sucesso = tk.Label(
            frame_contadores, text="Sucesso: 0", foreground="green"
        )
        self.lbl_contador_sucesso.grid(row=0, column=0, padx=(0, 10))

        self.lbl_contador_falha = tk.Label(
            frame_contadores, text="Falha: 0", foreground="red"
        )
        self.lbl_contador_falha.grid(row=0, column=1, padx=(0, 10))

        self.lbl_contador_pendente = tk.Label(
            frame_contadores, text="Pendente: 0", foreground="orange"
        )
        self.lbl_contador_pendente.grid(row=0, column=2, padx=(0, 10))

        self.lbl_total_arquivos = tk.Label(
            frame_contadores, text="Total: 0"
        )
        self.lbl_total_arquivos.grid(row=0, column=3)

        # Área de log (compartilhada)
        self.log_text = tk.Text(
            main_frame,
            height=6,  # altura menor para compactar
            width=80,
            state="disabled",
            relief="sunken",
        )
        self.log_text.grid(
            row=2, column=0, columnspan=5, sticky="nsew", pady=(0, 0)
        )

        # Botão para limpar o log
        btn_limpar_log = ttk.Button(
            main_frame,
            text="Limpar log",
            command=self._limpar_log,
        )
        btn_limpar_log.grid(row=3, column=0, sticky="w", pady=(2, 0))

        # Seletor de tema
        lbl_tema = ttk.Label(main_frame, text="Tema:")
        lbl_tema.grid(row=3, column=2, sticky="e", pady=(2, 0), padx=(0, 4))

        combo_tema = ttk.Combobox(
            main_frame,
            textvariable=self.tema_atual_var,
            values=list(THEMES.keys()),
            state="readonly",
            width=12,
        )
        combo_tema.grid(row=3, column=3, sticky="w", pady=(2, 0))
        combo_tema.bind("<<ComboboxSelected>>", self._on_tema_selecionado)

        # Expansão das colunas
        self.columnconfigure(0, weight=1)
        for col in range(5):
            main_frame.columnconfigure(col, weight=0)

        # Aplica o tema inicial
        self._aplicar_tema(self.tema_atual_var.get())

    def _build_ui_arquivos(self, frame: ttk.Frame) -> None:
        # Linha: Arquivo ou pasta
        lbl_caminho = ttk.Label(
            frame, text="Arquivo ou pasta (PDF):")
        lbl_caminho.grid(row=0, column=0, sticky="w")

        entry_caminho = ttk.Entry(frame, textvariable=self.path_var, width=45)
        entry_caminho.grid(row=0, column=1, sticky="we", columnspan=2, padx=(2, 2))

        btn_sel_arquivo = ttk.Button(
            frame, text="Selecionar arquivo", command=self._selecionar_arquivo
        )
        btn_sel_arquivo.grid(row=0, column=3, sticky="we", padx=(2, 0))

        btn_sel_pasta = ttk.Button(
            frame, text="Selecionar pasta", command=self._selecionar_pasta
        )
        btn_sel_pasta.grid(row=0, column=4, sticky="we", padx=(2, 0))

        # Linha: Formatos
        lbl_formato_entrada = ttk.Label(
            frame, text="Formato de entrada:")
        lbl_formato_entrada.grid(row=1, column=0, sticky="w", pady=(4, 0))

        self.combo_entrada_arquivos = ttk.Combobox(
            frame,
            textvariable=self.formato_entrada_var,
            values=["PDF", "Word"],
            state="readonly",
            width=10,
        )
        self.combo_entrada_arquivos.grid(row=1, column=1, sticky="w", pady=(4, 0))
        self.combo_entrada_arquivos.bind(
            "<<ComboboxSelected>>", self._on_formato_entrada_changed
        )

        lbl_formato_saida = ttk.Label(
            frame, text="Formato de saída:")
        
        lbl_formato_saida.grid(row=1, column=2, sticky="e", pady=(4, 0))

        self.combo_saida_arquivos = ttk.Combobox(
            frame,
            textvariable=self.formato_saida_var,
            values=["Word", "Texto"],
            state="readonly",
            width=10,
        )
        self.combo_saida_arquivos.grid(row=1, column=3, sticky="w", pady=(4, 0))

        # Checkbox processar pasta
        chk_pasta = ttk.Checkbutton(
            frame,
            text="Processar toda a pasta (se uma pasta selecionada)",
            variable=self.processar_pasta_var,
        )
        chk_pasta.grid(row=2, column=0, columnspan=4, sticky="w", pady=(4, 0))

        # Frame para botões de controle
        frame_botoes = ttk.Frame(frame)
        frame_botoes.grid(row=3, column=0, columnspan=5, pady=(6, 2))
        
        # Configurar colunas do frame_botoes para centralizar
        frame_botoes.columnconfigure(0, weight=1)
        frame_botoes.columnconfigure(3, weight=1)

        # Botão converter/parar
        self.btn_converter_arquivos = ttk.Button(
            frame_botoes,
            text="Converter PDF",
            command=self._on_converter_clicked,
        )
        self.btn_converter_arquivos.grid(row=0, column=1, padx=(0, 5))

        # Botão pausar/continuar
        self.btn_pausar_arquivos = ttk.Button(
            frame_botoes,
            text="Pausar",
            command=self._on_pausar_arquivos_clicked,
            state="disabled",
        )
        self.btn_pausar_arquivos.grid(row=0, column=2, padx=(5, 0))

        for col in range(5):
            frame.columnconfigure(col, weight=0)
        # adiciona espaço elástico nas colunas externas para centralizar
        frame.columnconfigure(0, weight=1)
        frame.columnconfigure(4, weight=1)

    def _build_ui_imagens(self, frame: ttk.Frame) -> None:
        # Linha: Arquivo ou pasta
        lbl_caminho = ttk.Label(
            frame, text="Arquivo ou pasta (imagem):"
        )
        lbl_caminho.grid(row=0, column=0, sticky="w")

        entry_caminho = ttk.Entry(frame, textvariable=self.img_path_var, width=45)
        entry_caminho.grid(row=0, column=1, sticky="we", columnspan=2, padx=(2, 2))

        btn_sel_arquivo = ttk.Button(
            frame, text="Selecionar arquivo", command=self._selecionar_arquivo_imagem
        )
        btn_sel_arquivo.grid(row=0, column=3, sticky="we", padx=(2, 0))

        btn_sel_pasta = ttk.Button(
            frame, text="Selecionar pasta", command=self._selecionar_pasta_imagem
        )
        btn_sel_pasta.grid(row=0, column=4, sticky="we", padx=(2, 0))

        # Linha: Formato saída
        lbl_formato_saida = ttk.Label(
            frame, text="Formato de saída:"
        )
        lbl_formato_saida.grid(row=1, column=0, sticky="w", pady=(4, 0))

        combo_saida = ttk.Combobox(
            frame,
            textvariable=self.img_formato_saida_var,
            values=["PNG", "JPEG", "WEBP", "PDF"],
            state="readonly",
            width=10,
        )
        combo_saida.grid(row=1, column=1, sticky="w", pady=(4, 0))

        # Checkbox processar pasta
        chk_pasta = ttk.Checkbutton(
            frame,
            text="Processar toda a pasta (se uma pasta selecionada)",
            variable=self.img_processar_pasta_var,
        )
        chk_pasta.grid(row=2, column=0, columnspan=4, sticky="w", pady=(4, 0))

        # Frame para botões de controle
        frame_botoes = ttk.Frame(frame)
        frame_botoes.grid(row=3, column=0, columnspan=5, pady=(6, 2))
        
        # Configurar colunas do frame_botoes para centralizar
        frame_botoes.columnconfigure(0, weight=1)
        frame_botoes.columnconfigure(3, weight=1)

        # Botão converter/parar
        self.btn_converter_imagens = ttk.Button(
            frame_botoes,
            text="Converter Imagens",
            command=self._on_converter_imagens_clicked,
        )
        self.btn_converter_imagens.grid(row=0, column=1, padx=(0, 5))

        # Botão pausar/continuar
        self.btn_pausar_imagens = ttk.Button(
            frame_botoes,
            text="Pausar",
            command=self._on_pausar_imagens_clicked,
            state="disabled",
        )
        self.btn_pausar_imagens.grid(row=0, column=2, padx=(5, 0))

        for col in range(5):
            frame.columnconfigure(col, weight=0)
        # adiciona espaço elástico nas colunas externas para centralizar
        frame.columnconfigure(0, weight=1)
        frame.columnconfigure(4, weight=1)

    def _selecionar_arquivo(self) -> None:
        entrada = self.formato_entrada_var.get()
        if entrada == "Word":
            tipos = [
                ("Documentos Word", "*.docx;*.doc"),
                ("Todos os arquivos", "*.*"),
            ]
        else:
            tipos = [
                ("Arquivos PDF", "*.pdf"),
                ("Todos os arquivos", "*.*"),
            ]

        caminho = filedialog.askopenfilename(
            title="Selecionar arquivo",
            filetypes=tipos,
        )
        if caminho:
            self.path_var.set(caminho)

    def _selecionar_pasta(self) -> None:
        caminho = filedialog.askdirectory(title="Selecionar pasta")
        if caminho:
            self.path_var.set(caminho)

    def _selecionar_arquivo_imagem(self) -> None:
        caminho = filedialog.askopenfilename(
            title="Selecionar imagem",
            filetypes=[
                ("Imagens", "*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.webp"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if caminho:
            self.img_path_var.set(caminho)

    def _selecionar_pasta_imagem(self) -> None:
        caminho = filedialog.askdirectory(title="Selecionar pasta")
        if caminho:
            self.img_path_var.set(caminho)

    def _on_tema_selecionado(self, event: tk.Event | None = None) -> None:  # type: ignore[name-defined]
        nome_tema = self.tema_atual_var.get()
        self._aplicar_tema(nome_tema)

    def _on_formato_entrada_changed(self, event: tk.Event | None = None) -> None:  # type: ignore[name-defined]
        entrada = self.formato_entrada_var.get()
        if entrada == "Word":
            valores_saida = ["PDF"]
            self.formato_saida_var.set("PDF")
        else:
            valores_saida = ["Word", "Texto"]
            if self.formato_saida_var.get() not in valores_saida:
                self.formato_saida_var.set("Word")

        self.combo_saida_arquivos["values"] = valores_saida

    def _on_converter_clicked(self) -> None:
        if self.conversao_rodando:
            # Parar conversão
            self._parar_conversao()
            return

        caminho = self.path_var.get().strip()
        if not caminho:
            messagebox.showwarning("Atenção", "Informe um arquivo ou pasta.")
            return

        entrada = self.formato_entrada_var.get()
        saida = self.formato_saida_var.get()

        if entrada == "PDF":
            formatos_validos = ("Word", "Texto")
        elif entrada == "Word":
            formatos_validos = ("PDF",)
        else:
            messagebox.showerror(
                "Erro", "Formato de entrada não suportado."
            )
            return

        if saida not in formatos_validos:
            messagebox.showerror(
                "Erro", "Combinação de entrada e saída não suportada."
            )
            return

        # Inicia conversão em thread separada para não travar a interface
        self.conversao_rodando = True
        self.conversao_pausada = False
        self.evento_parar.clear()
        self.evento_pausar.clear()
        self._atualizar_ui_botoes_arquivos(True)
        
        self.thread_conversao = threading.Thread(
            target=self._executar_conversao, args=(caminho, entrada, saida), daemon=True
        )
        self.thread_conversao.start()

    def _on_converter_imagens_clicked(self) -> None:
        if self.conversao_rodando:
            # Parar conversão
            self._parar_conversao()
            return

        caminho = self.img_path_var.get().strip()
        if not caminho:
            messagebox.showwarning("Atenção", "Informe um arquivo ou pasta de imagem.")
            return

        if Image is None:
            messagebox.showerror(
                "Erro",
                "Biblioteca 'Pillow' não encontrada.\nInstale com: pip install pillow",
            )
            return

        formato_saida = self.img_formato_saida_var.get().upper()

        # Inicia conversão em thread separada para não travar a interface
        self.conversao_rodando = True
        self.conversao_pausada = False
        self.evento_parar.clear()
        self.evento_pausar.clear()
        self._atualizar_ui_botoes_imagens(True)

        self.thread_conversao = threading.Thread(
            target=self._executar_conversao_imagens,
            args=(caminho, formato_saida),
            daemon=True,
        )
        self.thread_conversao.start()

    def _on_pausar_arquivos_clicked(self) -> None:
        self._alternar_pausa()

    def _on_pausar_imagens_clicked(self) -> None:
        self._alternar_pausa()

    def _alternar_pausa(self) -> None:
        """Alterna entre pausar e continuar a conversão."""
        if self.conversao_pausada:
            # Continuar conversão
            self.conversao_pausada = False
            self.evento_pausar.clear()
            self._log("Conversão retomada.")
        else:
            # Pausar conversão
            self.conversao_pausada = True
            self.evento_pausar.set()
            self._log("Conversão pausada.")
        
        self._atualizar_ui_botoes()

    def _parar_conversao(self) -> None:
        """Para a conversão em andamento."""
        if self.conversao_rodando:
            self.evento_parar.set()
            self.conversao_rodando = False
            self.conversao_pausada = False
            self.evento_pausar.clear()
            self._log("Parando conversão...")
            self._atualizar_ui_botoes()

    def _atualizar_ui_botoes(self) -> None:
        """Atualiza a UI dos botões de acordo com o estado da conversão."""
        self._atualizar_ui_botoes_arquivos(self.conversao_rodando)
        self._atualizar_ui_botoes_imagens(self.conversao_rodando)

    def _atualizar_ui_botoes_arquivos(self, rodando: bool) -> None:
        """Atualiza os botões da aba de arquivos."""
        if rodando:
            self.btn_converter_arquivos.config(text="Parar Conversão")
            self.btn_pausar_arquivos.config(state="normal")
            if self.conversao_pausada:
                self.btn_pausar_arquivos.config(text="Continuar")
            else:
                self.btn_pausar_arquivos.config(text="Pausar")
        else:
            self.btn_converter_arquivos.config(text="Converter PDF")
            self.btn_pausar_arquivos.config(state="disabled", text="Pausar")

    def _atualizar_ui_botoes_imagens(self, rodando: bool) -> None:
        """Atualiza os botões da aba de imagens."""
        if rodando:
            self.btn_converter_imagens.config(text="Parar Conversão")
            self.btn_pausar_imagens.config(state="normal")
            if self.conversao_pausada:
                self.btn_pausar_imagens.config(text="Continuar")
            else:
                self.btn_pausar_imagens.config(text="Pausar")
        else:
            self.btn_converter_imagens.config(text="Converter Imagens")
            self.btn_pausar_imagens.config(state="disabled", text="Pausar")

    def _executar_conversao(self, caminho: str, entrada: str, saida: str) -> None:
        self._resetar_contadores()
        self._log(f"Iniciado: {os.path.basename(caminho)} ({entrada} -> {saida})")

        try:
            if os.path.isdir(caminho) and self.processar_pasta_var.get():
                self._converter_pasta(caminho, entrada, saida)
            elif os.path.isfile(caminho):
                self.total_arquivos = 1
                self.contador_pendente = 1
                self._atualizar_contadores()
                self._converter_arquivo(caminho, entrada, saida)
            else:
                self._log("Caminho inválido. Selecione um arquivo ou pasta.")
                return

            if self.evento_parar.is_set():
                self._log("Conversão interrompida pelo usuário.")
            else:
                self._log("Conversão finalizada.")
        except Exception as exc:  # noqa: BLE001
            self._log(f"Erro na conversão: {exc}")
            self.contador_falha += 1
            self._atualizar_contadores()
        finally:
            self.conversao_rodando = False
            self.conversao_pausada = False
            self._atualizar_ui_botoes()

    def _converter_pasta(self, pasta: str, entrada: str, saida: str) -> None:
        if entrada == "PDF":
            extensoes = (".pdf",)
        elif entrada == "Word":
            extensoes = (".docx", ".doc")
        else:
            self._log("Formato de entrada para pasta não suportado.")
            return

        arquivos = [
            os.path.join(pasta, f)
            for f in os.listdir(pasta)
            if f.lower().endswith(extensoes)
        ]

        if not arquivos:
            self._log("Nenhum arquivo PDF encontrado na pasta.")
            return

        self.total_arquivos = len(arquivos)
        self.contador_pendente = len(arquivos)
        self._atualizar_contadores()

        for arquivo in arquivos:
            # Verifica se deve parar
            if self.evento_parar.is_set():
                break
            
            # Aguarda enquanto estiver pausado
            while self.evento_pausar.is_set() and not self.evento_parar.is_set():
                time.sleep(0.1)
            
            # Verifica novamente após sair da pausa
            if self.evento_parar.is_set():
                break
            
            self._converter_arquivo(arquivo, entrada, saida)

    def _converter_arquivo(self, arquivo: str, entrada: str, saida: str) -> None:
        base, _ = os.path.splitext(arquivo)
        sucesso = False

        try:
            if entrada == "PDF" and saida == "Word":
                if PdfToDocxConverter is None:
                    self._log(
                        "Biblioteca 'pdf2docx' não encontrada. "
                        "Instale com: pip install pdf2docx"
                    )
                    raise Exception("Biblioteca 'pdf2docx' não encontrada")

                destino = f"{base}_convertido.docx"
                self._log(f"Convertendo PDF -> Word: {arquivo}")
                self._pdf_para_docx(arquivo, destino)
                sucesso = True

            elif entrada == "PDF" and saida == "Texto":
                if PdfReader is None:
                    self._log(
                        "Biblioteca 'PyPDF2' não encontrada. "
                        "Instale com: pip install PyPDF2"
                    )
                    raise Exception("Biblioteca 'PyPDF2' não encontrada")

                destino = f"{base}_convertido.txt"
                self._log(f"Convertendo PDF -> Texto: {arquivo}")
                self._pdf_para_txt(arquivo, destino)
                sucesso = True

            elif entrada == "Word" and saida == "PDF":
                if docx2pdf_convert is None:
                    self._log(
                        "Biblioteca 'docx2pdf' não encontrada. "
                        "Instale com: pip install docx2pdf"
                    )
                    raise Exception("Biblioteca 'docx2pdf' não encontrada")

                destino = f"{base}_convertido.pdf"
                self._log(f"Convertendo Word -> PDF: {arquivo}")
                self._word_para_pdf(arquivo, destino)
                sucesso = True

            else:
                self._log(f"Conversão {entrada} -> {saida} ainda não implementada.")
                raise Exception(f"Conversão {entrada} -> {saida} não implementada")

            if sucesso:
                self._log(f"Sucesso: {destino}")
                self.contador_sucesso += 1
        except Exception as exc:  # noqa: BLE001
            self._log(f"Falha ao converter {arquivo}: {exc}")
            self.contador_falha += 1
        finally:
            if self.contador_pendente > 0:
                self.contador_pendente -= 1
            self._atualizar_contadores()

    # Conversão de imagens
    def _executar_conversao_imagens(self, caminho: str, formato_saida: str) -> None:
        self._resetar_contadores()
        self._log(f"Iniciado (imagens): {os.path.basename(caminho)} -> {formato_saida}")

        try:
            if os.path.isdir(caminho) and self.img_processar_pasta_var.get():
                self._converter_pasta_imagens(caminho, formato_saida)
            elif os.path.isfile(caminho):
                self.total_arquivos = 1
                self.contador_pendente = 1
                self._atualizar_contadores()
                self._converter_imagem(arquivo=caminho, formato_saida=formato_saida)
            else:
                self._log("Caminho inválido para imagens.")
                return

            if self.evento_parar.is_set():
                self._log("Conversão de imagens interrompida pelo usuário.")
            else:
                self._log("Conversão de imagens finalizada.")
        except Exception as exc:  # noqa: BLE001
            self._log(f"Erro na conversão de imagens: {exc}")
            self.contador_falha += 1
            self._atualizar_contadores()
        finally:
            self.conversao_rodando = False
            self.conversao_pausada = False
            self._atualizar_ui_botoes()

    def _converter_pasta_imagens(self, pasta: str, formato_saida: str) -> None:
        extensoes = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp")
        arquivos = [
            os.path.join(pasta, f)
            for f in os.listdir(pasta)
            if f.lower().endswith(extensoes)
        ]

        if not arquivos:
            self._log("Nenhuma imagem suportada encontrada na pasta.")
            return

        self.total_arquivos = len(arquivos)
        self.contador_pendente = len(arquivos)
        self._atualizar_contadores()

        for arquivo in arquivos:
            # Verifica se deve parar
            if self.evento_parar.is_set():
                break
            
            # Aguarda enquanto estiver pausado
            while self.evento_pausar.is_set() and not self.evento_parar.is_set():
                time.sleep(0.1)
            
            # Verifica novamente após sair da pausa
            if self.evento_parar.is_set():
                break
            
            self._converter_imagem(arquivo, formato_saida)

    def _converter_imagem(self, arquivo: str, formato_saida: str) -> None:
        base, _ = os.path.splitext(arquivo)
        destino_ext = "pdf" if formato_saida.upper() == "PDF" else formato_saida.lower()
        destino = f"{base}_convertido.{destino_ext}"
        self._log(f"Convertendo imagem: {arquivo} -> {destino}")

        try:
            with Image.open(arquivo) as img:
                modo_original = img.mode

                if formato_saida.upper() in ("JPEG", "PDF") and img.mode in ("RGBA", "LA"):
                    # Remove canal alfa para formatos que não suportam transparência
                    bg = Image.new("RGB", img.size, (255, 255, 255))
                    bg.paste(img, mask=img.split()[-1])
                    img = bg

                if formato_saida.upper() == "PDF":
                    # Pillow exige RGB para PDF
                    if img.mode != "RGB":
                        img = img.convert("RGB")
                    img.save(destino, "PDF")
                else:
                    img.save(destino, formato_saida.upper())

            self._log(f"Imagem convertida ({formato_saida.upper()}): {destino}")
            self.contador_sucesso += 1
        except Exception as exc:  # noqa: BLE001
            self._log(f"Falha ao converter imagem {arquivo}: {exc}")
            self.contador_falha += 1
        finally:
            if self.contador_pendente > 0:
                self.contador_pendente -= 1
            self._atualizar_contadores()

    def _pdf_para_docx(self, origem: str, destino: str) -> None:
        conv = PdfToDocxConverter(origem)
        try:
            conv.convert(destino)
        finally:
            conv.close()

    def _word_para_pdf(self, origem: str, destino: str) -> None:
        # usa docx2pdf para converter um único arquivo
        docx2pdf_convert(origem, destino)

    def _pdf_para_txt(self, origem: str, destino: str) -> None:
        reader = PdfReader(origem)
        with open(destino, "w", encoding="utf-8") as f_out:
            for page in reader.pages:
                texto = page.extract_text() or ""
                f_out.write(texto)
                f_out.write("\n")

    def _log(self, mensagem: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", mensagem + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _atualizar_contadores(self) -> None:
        """Atualiza os labels dos contadores na interface."""
        self.lbl_contador_sucesso.config(text=f"Sucesso: {self.contador_sucesso}")
        self.lbl_contador_falha.config(text=f"Falha: {self.contador_falha}")
        self.lbl_contador_pendente.config(text=f"Pendente: {self.contador_pendente}")
        self.lbl_total_arquivos.config(text=f"Total: {self.total_arquivos}")

    def _resetar_contadores(self) -> None:
        """Reseta todos os contadores para zero."""
        self.contador_sucesso = 0
        self.contador_falha = 0
        self.contador_pendente = 0
        self.total_arquivos = 0
        self._atualizar_contadores()

    def _aplicar_tema(self, nome_tema: str) -> None:
        tema = THEMES.get(nome_tema)
        if not tema:
            return

        bg = tema["bg"]
        fg = tema["fg"]

        # Fundo da janela principal
        self.configure(bg=bg)

        # Estilos básicos ttk
        self.style.configure("TFrame", background=bg)
        self.style.configure("TLabel", background=bg, foreground=fg)
        self.style.configure(
            "TButton",
            background=tema["button_bg"],
            foreground=tema["button_fg"],
        )
        self.style.map(
            "TButton",
            background=[("active", tema["accent"])],
        )

        self.style.configure(
            "TCheckbutton",
            background=bg,
            foreground=fg,
        )

        self.style.configure(
            "TEntry",
            fieldbackground=tema["entry_bg"],
            foreground=tema["entry_fg"],
        )

        self.style.configure(
            "TCombobox",
            fieldbackground=tema["entry_bg"],
            foreground=tema["entry_fg"],
        )

        # Notebook / abas
        self.style.configure(
            "TNotebook",
            background=bg,
        )
        self.style.configure(
            "TNotebook.Tab",
            background=tema["tab_bg"],
            foreground=tema["tab_fg"],
        )

        # Área de log (widget Tk "puro")
        self.log_text.configure(
            bg=tema["log_bg"],
            fg=tema["log_fg"],
            insertbackground=tema["log_fg"],
        )

        # Labels dos contadores
        self.lbl_contador_sucesso.configure(bg=bg, fg="green")
        self.lbl_contador_falha.configure(bg=bg, fg="red")
        self.lbl_contador_pendente.configure(bg=bg, fg="orange")
        self.lbl_total_arquivos.configure(bg=bg, fg=fg)

    def _limpar_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _build_menu(self) -> None:
        menubar = tk.Menu(self)

        menu_modo = tk.Menu(menubar, tearoff=0)
        menu_modo.add_command(
            label="Conversão de arquivos", command=lambda: self.notebook.select(0)
        )
        menu_modo.add_command(
            label="Conversão de imagens", command=lambda: self.notebook.select(1)
        )

        menubar.add_cascade(label="Modo", menu=menu_modo)
        self.config(menu=menubar)


def main() -> None:
    app = ConversorApp()
    app.mainloop()


if __name__ == "__main__":
    main()


