import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk, simpledialog
import pandas as pd
import os
import warnings
import json
import math
import difflib
import tempfile
import ctypes
import sys
from openpyxl.styles import Alignment
from openpyxl import load_workbook
from datetime import datetime

# Bibliotecas Visuais e Leitura de PDF
HAS_PDF_VISION = True
try:
    import fitz  # PyMuPDF
    from PIL import Image, ImageTk, ImageDraw
except ImportError:
    HAS_PDF_VISION = False

# Bibliotecas do Word e PowerPoint
try:
    import docx
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import pptx
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

# Biblioteca de OCR (Leitura de Escaneados)
HAS_OCR = True
TESSERACT_DISPONIVEL = False
try:
    import pytesseract

    def configurar_tesseract():
        """Localiza o Tesseract empacotado com o app ou instalado no Windows."""
        diretorios_base = []
        if getattr(sys, "frozen", False):
            diretorios_base.append(os.path.dirname(sys.executable))
            diretorios_base.append(getattr(sys, "_MEIPASS", ""))
        else:
            diretorios_base.append(os.path.dirname(os.path.abspath(__file__)))

        candidatos = []
        for base in diretorios_base:
            if base:
                candidatos.append(os.path.join(base, "tesseract", "tesseract.exe"))

        candidatos.extend([
            os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "Tesseract-OCR", "tesseract.exe"),
            os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), "Tesseract-OCR", "tesseract.exe"),
            r"C:\Users\X458530\Tesseract\tesseract.exe"
        ])

        for executavel in candidatos:
            if os.path.isfile(executavel):
                pytesseract.pytesseract.tesseract_cmd = executavel
                pasta_dados = os.path.join(os.path.dirname(executavel), "tessdata")
                if os.path.isdir(pasta_dados):
                    os.environ["TESSDATA_PREFIX"] = pasta_dados
                return True

        # Permite usar uma instalação já adicionada ao PATH do Windows.
        pytesseract.pytesseract.tesseract_cmd = "tesseract"
        return True

    TESSERACT_DISPONIVEL = configurar_tesseract()
except ImportError:
    HAS_OCR = False

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')


def obter_diretorio_dados_aplicacao():
    """Usa AppData quando empacotado, evitando gravar dados dentro da pasta do programa."""
    if getattr(sys, "frozen", False):
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
        diretorio = os.path.join(base, "EstudioDeDevolutivas")
        os.makedirs(diretorio, exist_ok=True)
        return diretorio
    return os.getcwd()


def normalizar_texto_comparacao(valor):
    """Normaliza células do Excel para comparar conteúdo sem diferença de maiúsculas/espaços."""
    if valor is None:
        return ""
    if isinstance(valor, float) and math.isnan(valor):
        return ""
    texto = str(valor).strip().lower()
    texto = " ".join(texto.split())
    return texto


def montar_assinatura_linha(mes, unidade, quem, assunto, resolucao=""):
    """Cria uma chave de comparação usando os campos importantes da devolutiva."""
    campos = [mes, unidade, quem, assunto, resolucao]
    return " | ".join(normalizar_texto_comparacao(campo) for campo in campos)


def obter_valor_linha(row, indice):
    return str(row.iloc[indice]).strip() if len(row) > indice and normalizar_texto_comparacao(row.iloc[indice]) else ""


def ler_planilha_excel(caminho, aba=None):
    """Lê uma aba específica ou reúne todas as abas sem perder a identificação da origem."""
    aba_limpa = aba.strip() if isinstance(aba, str) else aba
    sheet_name = aba_limpa if aba_limpa else None

    # sheet_name=None retorna um dicionário de DataFrames; o fillna precisa
    # ser aplicado em cada aba, não no dicionário.
    dados = pd.read_excel(caminho, sheet_name=sheet_name, header=None)
    if isinstance(dados, dict):
        partes = []
        for nome_aba, df in dados.items():
            if df.empty:
                continue
            df = df.fillna("").copy()
            df["__aba_origem__"] = nome_aba
            partes.append(df)
        if not partes:
            return pd.DataFrame()
        return pd.concat(partes, ignore_index=True)

    return dados.fillna("")

class AssistenteTriagem:
    def __init__(self, root):
        self.root = root
        self.root.title("Estúdio de Devolutivas | Painel de Trabalho")
        
        try:
            self.root.state('zoomed')
        except tk.TclError:
            self.root.geometry("1200x800")

        # Remove qualquer estado TOPMOST nativo que possa ter permanecido no Windows.
        self._definir_janela_nao_topmost(self.root)
        self.root.after(500, lambda: self._definir_janela_nao_topmost(self.root))
        # bind_all acompanha também o foco que sai de janelas secundárias do Estúdio.
        self.root.bind_all("<FocusOut>", self._agendar_rebaixamento_se_outra_aplicacao_ativar, add="+")

        style = ttk.Style()
        style.theme_use('clam')
        style.configure("TNotebook", background="#f3f6fa", borderwidth=0)
        style.configure("TNotebook.Tab", background="#e8edf4", foreground="#344054",
                        padding=(14, 8), font=("Segoe UI", 9, "bold"))
        style.map("TNotebook.Tab", background=[("selected", "#ffffff")],
                  foreground=[("selected", "#172b4d")])
        style.configure("TPanedwindow", background="#f3f6fa")
        style.configure("TSeparator", background="#d8e0e8")
        
        self.nome_arquivo_atual = ""
        self.id_historico_atual = ""  
        self.ultimo_indice_busca = "1.0"
        
        self.linha_em_edicao = None
        self.tree_hist = None
        self.entry_busca_hist = None
        self.combo_filtro_status_hist = None
        self.var_status_hist = None
        self.item_historico_selecionado = None
        self.labels_resumo_hist = {}
        self.lbl_hist_detalhe_nome = None
        self.lbl_hist_detalhe_status = None
        self.lbl_hist_detalhe_pasta = None
        self.lbl_hist_detalhe_caminho = None
        self.lbl_hist_detalhe_datas = None
        self.txt_hist_eventos = None
        self.btn_fechar_aba = None
        self._focus_out_after_id = None
        
        self.poly_coords = [] 
        self.drag_mode = "new"
        self.last_x = 0
        self.last_y = 0
        
        diretorio_dados = obter_diretorio_dados_aplicacao()
        self.arquivo_historico = os.path.join(diretorio_dados, "historico_status_arquivos.json")
        self.arquivo_config = os.path.join(diretorio_dados, "config_estudio.json")
        self.arquivo_notas = os.path.join(diretorio_dados, "notas_arquivos_indecifraveis.txt")
        
        self.arquivos_processados = {}
        self.caminho_master = "Base_Reclamacoes.xlsx"
        self.aba_padrao = "2024"
        self.abas_abertas = {}
        
        self.carregar_config()
        self.carregar_historico()
        # ==============================================================================
        # TOPO: CONFIGURAÇÃO DA BASE E FERRAMENTAS GERAIS
        # ==============================================================================
        frame_topo = tk.Frame(self.root, bg="#172b4d", pady=8, padx=16)
        frame_topo.pack(fill=tk.X)

        tk.Label(frame_topo, text="Planilha Master", bg="#172b4d", fg="white",
                 font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 7))

        self.entry_arquivo_saida = tk.Entry(
            frame_topo, width=48, font=("Segoe UI", 9), relief=tk.FLAT,
            bg="white", fg="#243447", insertbackground="#243447"
        )
        self.entry_arquivo_saida.insert(0, self.caminho_master)
        self.entry_arquivo_saida.pack(side=tk.LEFT, padx=(0, 3), ipady=4)

        tk.Button(
            frame_topo, text="📂", bg="#64748b", fg="white",
            activebackground="#475569", activeforeground="white",
            relief=tk.FLAT, font=("Segoe UI", 9, "bold"),
            padx=9, command=self.escolher_master
        ).pack(side=tk.LEFT, padx=(0, 16))

        tk.Label(frame_topo, text="Aba/Ano", bg="#172b4d", fg="#dbeafe",
                 font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))

        self.entry_aba = tk.Entry(
            frame_topo, width=8, font=("Segoe UI", 10, "bold"),
            relief=tk.FLAT, bg="white", fg="#172b4d", justify=tk.CENTER
        )
        self.entry_aba.insert(0, self.aba_padrao)
        self.entry_aba.pack(side=tk.LEFT, ipady=3)

        tk.Button(
            frame_topo, text="🔎  Conferir e importar",
            bg="#2874a6", fg="white", activebackground="#1d5d85",
            activeforeground="white", relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"), padx=12, pady=6,
            command=self.abrir_comparador
        ).pack(side=tk.RIGHT, padx=2)

        # ==============================================================================
        # ÁREA PRINCIPAL: PAINEL + ESPAÇO DE EXTRAÇÃO
        # ==============================================================================
        self.app_notebook = ttk.Notebook(self.root)
        self.app_notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        self.dashboard_page = tk.Frame(self.app_notebook, bg="#f3f6fa")
        self.workspace_page = tk.Frame(self.app_notebook, bg="#f3f6fa")
        self.app_notebook.add(self.dashboard_page, text="📊  Painel de trabalho")
        self.app_notebook.add(self.workspace_page, text="🧾  Extração e devolutivas")

        self._montar_dashboard_principal(self.dashboard_page)

        # A abertura de arquivos é iniciada no painel, sem um segundo atalho global.
        paned_window = ttk.PanedWindow(self.workspace_page, orient=tk.HORIZONTAL)
        paned_window.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        frame_esq = tk.LabelFrame(
            paned_window, text="  ARQUIVOS ABERTOS  ",
            font=("Segoe UI", 10, "bold"), padx=10, pady=8,
            bg="white", fg="#172b4d", bd=1, relief=tk.SOLID
        )
        paned_window.add(frame_esq, weight=6)

        frame_cabecalho_documento = tk.Frame(frame_esq, bg="white")
        frame_cabecalho_documento.pack(fill=tk.X, pady=(0, 8))

        self.lbl_foco = tk.Label(
            frame_cabecalho_documento,
            text="Nenhum documento aberto. Selecione um arquivo no Painel de trabalho.",
            fg="#64748b", bg="white",
            font=("Segoe UI", 9, "bold"), anchor="w"
        )
        self.lbl_foco.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        self.btn_fechar_aba = tk.Button(
            frame_cabecalho_documento,
            text="✕  Fechar documento",
            bg="#f1f5f9", fg="#475569",
            activebackground="#e2e8f0", activeforeground="#172b4d",
            disabledforeground="#a0aab8",
            relief=tk.FLAT, font=("Segoe UI", 8, "bold"),
            padx=10, pady=5, state=tk.DISABLED,
            command=self.fechar_aba_atual
        )
        self.btn_fechar_aba.pack(side=tk.RIGHT)

        frame_busca = tk.Frame(frame_esq, bg="#f8fafc", pady=8, padx=10)
        frame_busca.pack(fill=tk.X, side=tk.BOTTOM, pady=(8, 0))

        tk.Label(
            frame_busca, text="🔍  Buscar palavra",
            font=("Segoe UI", 9, "bold"), bg="#f8fafc", fg="#344054"
        ).pack(side=tk.LEFT, padx=(0, 5))

        self.entry_busca = tk.Entry(
            frame_busca, font=("Segoe UI", 9), width=25,
            relief=tk.SOLID, bd=1
        )
        self.entry_busca.pack(side=tk.LEFT, padx=5, ipady=3)
        self.entry_busca.bind("<Return>", lambda e: self.executar_busca())

        tk.Button(
            frame_busca, text="Buscar", bg="#2874a6", fg="white",
            activebackground="#1d5d85", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=9, pady=4,
            command=self.executar_busca
        ).pack(side=tk.LEFT, padx=2)

        tk.Button(
            frame_busca, text="Próxima", bg="#196f3d", fg="white",
            activebackground="#145a32", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=9, pady=4,
            command=self.proxima_busca
        ).pack(side=tk.LEFT, padx=2)

        tk.Button(
            frame_busca, text="Limpar", bg="#64748b", fg="white",
            activebackground="#475569", relief=tk.FLAT,
            font=("Segoe UI", 8), padx=9, pady=4,
            command=self.limpar_busca
        ).pack(side=tk.LEFT, padx=2)

        self.lbl_resultado_busca = tk.Label(
            frame_busca, text="", font=("Segoe UI", 8, "bold"),
            bg="#f8fafc", fg="#196f3d"
        )
        self.lbl_resultado_busca.pack(side=tk.LEFT, padx=8)

        self.notebook = ttk.Notebook(frame_esq)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        self.notebook.bind("<<NotebookTabChanged>>", self.ao_trocar_aba)

        frame_dir = tk.LabelFrame(
            paned_window, text="  MONTAR LINHA DE DESTINO  ",
            font=("Segoe UI", 10, "bold"), padx=14, pady=10,
            bg="white", fg="#172b4d", bd=1, relief=tk.SOLID
        )
        paned_window.add(frame_dir, weight=4)

        self.campo_mes = self.criar_campo_simples(frame_dir, "MÊS")
        self.campo_unidade = self.criar_campo_simples(frame_dir, "UNIDADE")
        self.campo_quem = self.criar_campo_simples(frame_dir, "QUEM (SETOR)")
        self.campo_quem.insert(0, "DAS")

        frame_assunto = tk.Frame(frame_dir, bg="white")
        frame_assunto.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        frame_ctrl_assunto = tk.Frame(frame_assunto, bg="white")
        frame_ctrl_assunto.pack(fill=tk.X)

        tk.Label(
            frame_ctrl_assunto, text="ASSUNTO DA RECLAMAÇÃO",
            font=("Segoe UI", 9, "bold"), bg="white", fg="#344054"
        ).pack(side=tk.LEFT)

        tk.Button(
            frame_ctrl_assunto, text="Colar", bg="#64748b", fg="white",
            activebackground="#475569", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=3,
            command=lambda: self.colar_para_texto_longo(self.campo_assunto)
        ).pack(side=tk.RIGHT, padx=(3, 0))

        tk.Button(
            frame_ctrl_assunto, text="Juntar", bg="#0f766e", fg="white",
            activebackground="#115e59", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=3,
            command=lambda: self.puxar_para_texto_longo(self.campo_assunto, limpar_antes=False)
        ).pack(side=tk.RIGHT, padx=3)

        tk.Button(
            frame_ctrl_assunto, text="Puxar novo", bg="#2874a6", fg="white",
            activebackground="#1d5d85", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=3,
            command=lambda: self.puxar_para_texto_longo(self.campo_assunto, limpar_antes=True)
        ).pack(side=tk.RIGHT, padx=3)

        self.campo_assunto = scrolledtext.ScrolledText(
            frame_assunto, height=4, wrap=tk.WORD, font=("Segoe UI", 10),
            bg="white", fg="#243447", insertbackground="#243447",
            relief=tk.SOLID, bd=1
        )
        self.campo_assunto.pack(fill=tk.BOTH, expand=True, pady=(4, 7))

        frame_resolucao = tk.Frame(frame_dir, bg="white")
        frame_resolucao.pack(fill=tk.BOTH, expand=True, pady=(5, 0))
        frame_ctrl_resolucao = tk.Frame(frame_resolucao, bg="white")
        frame_ctrl_resolucao.pack(fill=tk.X)

        tk.Label(
            frame_ctrl_resolucao, text="RESOLUÇÃO / DEVOLUTIVA",
            font=("Segoe UI", 9, "bold"), bg="white", fg="#344054"
        ).pack(side=tk.LEFT)

        tk.Button(
            frame_ctrl_resolucao, text="Colar", bg="#64748b", fg="white",
            activebackground="#475569", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=3,
            command=lambda: self.colar_para_texto_longo(self.campo_resolucao)
        ).pack(side=tk.RIGHT, padx=(3, 0))

        tk.Button(
            frame_ctrl_resolucao, text="Juntar", bg="#0f766e", fg="white",
            activebackground="#115e59", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=3,
            command=lambda: self.puxar_para_texto_longo(self.campo_resolucao, limpar_antes=False)
        ).pack(side=tk.RIGHT, padx=3)

        tk.Button(
            frame_ctrl_resolucao, text="Puxar novo", bg="#2874a6", fg="white",
            activebackground="#1d5d85", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=3,
            command=lambda: self.puxar_para_texto_longo(self.campo_resolucao, limpar_antes=True)
        ).pack(side=tk.RIGHT, padx=3)

        self.campo_resolucao = scrolledtext.ScrolledText(
            frame_resolucao, height=4, wrap=tk.WORD, font=("Segoe UI", 10),
            bg="white", fg="#243447", insertbackground="#243447",
            relief=tk.SOLID, bd=1
        )
        self.campo_resolucao.pack(fill=tk.BOTH, expand=True, pady=(4, 7))

        frame_botoes = tk.Frame(frame_dir, bg="white")
        frame_botoes.pack(fill=tk.X, side=tk.BOTTOM, pady=(8, 0))
        tk.Frame(frame_botoes, height=1, bg="#d8e0e8").pack(fill=tk.X, pady=(0, 8))

        self.lbl_modo_edicao = tk.Label(
            frame_botoes, text="", fg="#b45309", bg="white",
            font=("Segoe UI", 9, "bold")
        )
        self.lbl_modo_edicao.pack(fill=tk.X, pady=(0, 3))

        tk.Button(
            frame_botoes, text="🔎  Buscar / editar reclamação existente",
            bg="#172b4d", fg="white", activebackground="#243b60",
            relief=tk.FLAT, font=("Segoe UI", 9, "bold"), pady=7,
            command=self.abrir_busca_master
        ).pack(fill=tk.X, pady=(0, 4))

        self.btn_salvar = tk.Button(
            frame_botoes, text="💾  INSERIR NA PLANILHA MASTER",
            bg="#d97706", fg="white", activebackground="#b45309",
            relief=tk.FLAT, font=("Segoe UI", 11, "bold"),
            height=2, command=self.salvar_registro
        )
        self.btn_salvar.pack(fill=tk.X, pady=3)

        tk.Button(
            frame_botoes, text="Limpar campos  ·  Cancelar edição",
            bg="#f1f5f9", fg="#475569", activebackground="#e2e8f0",
            relief=tk.FLAT, font=("Segoe UI", 8), pady=5,
            command=self.limpar_campos
        ).pack(fill=tk.X, pady=(3, 4))

        tk.Button(
            frame_botoes, text="⚠  Marcar arquivo como indecifrável / dúvida",
            bg="#fef3c7", fg="#92400e", activebackground="#fde68a",
            relief=tk.FLAT, font=("Segoe UI", 8, "bold"), pady=6,
            command=self.marcar_indecifravel
        ).pack(fill=tk.X, pady=(0, 2))

    def _definir_janela_nao_topmost(self, janela):
        """Remove o estado 'sempre no topo' também no HWND do Windows."""
        try:
            if not janela or not janela.winfo_exists():
                return

            try:
                janela.attributes("-topmost", False)
            except tk.TclError:
                pass

            if os.name == "nt":
                hwnd = ctypes.c_void_p(janela.winfo_id())
                flags = 0x0001 | 0x0002 | 0x0010  # NOMOVE | NOSIZE | NOACTIVATE
                ctypes.windll.user32.SetWindowPos(
                    hwnd,
                    ctypes.c_void_p(-2),  # HWND_NOTOPMOST
                    0, 0, 0, 0,
                    flags
                )
        except Exception:
            pass

    def _processo_em_primeiro_plano(self):
        """Retorna o PID da janela ativa no Windows, ou None fora do Windows."""
        if os.name != "nt":
            return None
        try:
            hwnd = ctypes.windll.user32.GetForegroundWindow()
            if not hwnd:
                return None
            pid = ctypes.c_ulong()
            ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            return pid.value
        except Exception:
            return None

    def _agendar_rebaixamento_se_outra_aplicacao_ativar(self, event=None):
        """Após a troca de foco, verifica se o usuário mudou para outro programa."""
        try:
            if self._focus_out_after_id:
                self.root.after_cancel(self._focus_out_after_id)
            self._focus_out_after_id = self.root.after(
                180,
                self._rebaixar_se_outra_aplicacao_estiver_ativa
            )
        except tk.TclError:
            self._focus_out_after_id = None

    def _rebaixar_se_outra_aplicacao_estiver_ativa(self):
        self._focus_out_after_id = None
        if os.name != "nt":
            return

        pid_ativo = self._processo_em_primeiro_plano()
        if pid_ativo is None or pid_ativo == os.getpid():
            return

        try:
            # Abaixa diálogos do Estúdio primeiro e a janela principal por último.
            for filha in self.root.winfo_children():
                if isinstance(filha, tk.Toplevel) and filha.winfo_exists():
                    self._definir_janela_nao_topmost(filha)
                    filha.lower()

            self._definir_janela_nao_topmost(self.root)
            self.root.lower()
        except tk.TclError:
            pass

    def exibir_janela_secundaria(self, janela):
        """Traz um pop-up para frente sem deixá-lo sempre no topo das outras aplicações."""
        try:
            if not janela or not janela.winfo_exists():
                return

            janela.transient(self.root)
            janela.deiconify()
            janela.update_idletasks()
            self._definir_janela_nao_topmost(janela)
            janela.lift()
            janela.focus_force()

            if os.name == "nt":
                hwnd = ctypes.c_void_p(janela.winfo_id())
                user32 = ctypes.windll.user32
                user32.ShowWindow(hwnd, 9)  # SW_RESTORE
                user32.SetWindowPos(
                    hwnd,
                    ctypes.c_void_p(0),  # HWND_TOP, sem tornar TOPMOST
                    0, 0, 0, 0,
                    0x0001 | 0x0002 | 0x0040  # NOMOVE | NOSIZE | SHOWWINDOW
                )
                user32.SetForegroundWindow(hwnd)
        except Exception:
            try:
                janela.lift()
                janela.focus_force()
            except tk.TclError:
                pass

    def janela_dialogo_ativa(self):
        """Retorna a janela Tk em uso para ancorar diálogos no local correto."""
        try:
            widget_focado = self.root.focus_get()
            if widget_focado:
                janela = widget_focado.winfo_toplevel()
                if janela and janela.winfo_exists():
                    return janela
        except (tk.TclError, AttributeError):
            pass

        try:
            for filha in self.root.winfo_children():
                if isinstance(filha, tk.Toplevel) and filha.winfo_exists():
                    if filha.focus_displayof():
                        return filha
        except tk.TclError:
            pass

        return self.root

    # ==============================================================================
    # ⚖️ COMPARADOR DE PLANILHAS BLINDADO (FIM DOS TRAVAMENTOS E ESCONDIDOS)
    # ==============================================================================
    def abrir_comparador(self):
        """Confere uma ou várias planilhas recebidas contra a Master configurada no Estúdio."""
        janela = tk.Toplevel(self.root)
        janela.title("Conferir e importar reclamações")
        janela.geometry("1220x760")
        janela.minsize(1000, 650)
        self.exibir_janela_secundaria(janela)

        azul = "#172b4d"
        azul_botao = "#2874a6"
        fundo = "#f3f6fa"
        borda = "#d8e0e8"

        estilo = ttk.Style()
        estilo.configure(
            "Importacao.Treeview",
            background="white", foreground="#243447",
            fieldbackground="white", rowheight=27,
            font=("Segoe UI", 9)
        )
        estilo.configure(
            "Importacao.Treeview.Heading",
            background="#e8edf4", foreground=azul,
            font=("Segoe UI", 9, "bold"), padding=(7, 7)
        )
        estilo.map(
            "Importacao.Treeview",
            background=[("selected", "#dbeafe")],
            foreground=[("selected", azul)]
        )

        topo = tk.Frame(janela, bg=azul, padx=18, pady=13)
        topo.pack(fill=tk.X)
        tk.Label(
            topo, text="CONFERIR E IMPORTAR RECLAMAÇÕES",
            bg=azul, fg="white", font=("Segoe UI", 14, "bold")
        ).pack(anchor="w")
        tk.Label(
            topo,
            text="Identifique registros repetidos e importe apenas o que ainda não está na Planilha Master.",
            bg=azul, fg="#d5dfeb", font=("Segoe UI", 9)
        ).pack(anchor="w", pady=(3, 0))

        config = tk.Frame(
            janela, bg="white", padx=14, pady=11,
            highlightbackground=borda, highlightthickness=1
        )
        config.pack(fill=tk.X, padx=14, pady=10)

        tk.Label(
            config, text="PLANILHA RECEBIDA OU PASTA",
            bg="white", fg="#344054", font=("Segoe UI", 9, "bold")
        ).grid(row=0, column=0, sticky="w", pady=(0, 4))

        entrada_origem = tk.Entry(
            config, font=("Segoe UI", 9), relief=tk.SOLID,
            bd=1, bg="white", fg="#243447"
        )
        entrada_origem.grid(row=1, column=0, sticky="ew", padx=(0, 6), ipady=5)

        def definir_origem(caminho):
            entrada_origem.delete(0, tk.END)
            entrada_origem.insert(0, os.path.normpath(caminho))

        def escolher_arquivo():
            caminho = filedialog.askopenfilename(
                parent=janela, title="Selecione a planilha recebida",
                filetypes=[("Planilhas Excel", "*.xlsx *.xls *.xlsm")]
            )
            if caminho:
                definir_origem(caminho)

        def escolher_pasta():
            caminho = filedialog.askdirectory(
                parent=janela, title="Selecione a pasta com planilhas recebidas",
                mustexist=True
            )
            if caminho:
                definir_origem(caminho)

        tk.Button(
            config, text="📄 Arquivo", bg=azul_botao, fg="white",
            activebackground="#1d5d85", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=10, pady=6,
            command=escolher_arquivo
        ).grid(row=1, column=1, padx=3)

        tk.Button(
            config, text="📁 Pasta", bg="#64748b", fg="white",
            activebackground="#475569", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=10, pady=6,
            command=escolher_pasta
        ).grid(row=1, column=2, padx=3)

        tk.Label(
            config, text="Aba de origem (opcional; vazia = todas as abas)",
            bg="white", fg="#667085", font=("Segoe UI", 8)
        ).grid(row=2, column=0, sticky="w", pady=(8, 2))

        entrada_aba_origem = tk.Entry(
            config, width=24, font=("Segoe UI", 9), relief=tk.SOLID, bd=1
        )
        entrada_aba_origem.grid(row=3, column=0, sticky="w", ipady=3)

        master_configurada = self.entry_arquivo_saida.get().strip()
        if not os.path.splitext(master_configurada)[1]:
            master_configurada += ".xlsx"

        quadro_master = tk.Frame(config, bg="#f8fafc", padx=10, pady=8)
        quadro_master.grid(row=2, column=1, rowspan=2, columnspan=2,
                           sticky="nsew", padx=(16, 0), pady=(5, 0))
        tk.Label(
            quadro_master, text="PLANILHA MASTER DO ESTÚDIO",
            bg="#f8fafc", fg="#344054", font=("Segoe UI", 8, "bold")
        ).pack(anchor="w")
        tk.Label(
            quadro_master, text=master_configurada or "Não configurada",
            bg="#f8fafc", fg="#475569", font=("Segoe UI", 8),
            justify=tk.LEFT, anchor="w", wraplength=570
        ).pack(fill=tk.X, anchor="w", pady=(3, 0))

        config.grid_columnconfigure(0, weight=1)
        tk.Label(
            config, text="Aba/Ano da Master",
            bg="white", fg="#344054", font=("Segoe UI", 8, "bold")
        ).grid(row=4, column=0, sticky="w", pady=(8, 2))

        entrada_aba_master = tk.Entry(
            config, width=14, font=("Segoe UI", 9, "bold"),
            relief=tk.SOLID, bd=1, justify=tk.CENTER
        )
        entrada_aba_master.insert(0, self.entry_aba.get().strip() or "Geral")
        entrada_aba_master.grid(row=5, column=0, sticky="w", ipady=3)

        tk.Label(
            config,
            text="Compara Mês, Unidade, Setor, Assunto e Resolução. A origem não é alterada.",
            bg="white", fg="#667085", font=("Segoe UI", 8)
        ).grid(row=5, column=1, columnspan=2, sticky="w", padx=(16, 0))

        resumo = tk.Frame(janela, bg=fundo, padx=10)
        resumo.pack(fill=tk.X, padx=10)
        cards = {}
        for chave, titulo, cor in [
            ("total", "REGISTROS ANALISADOS", "#344054"),
            ("novas", "NOVAS PARA IMPORTAR", "#196f3d"),
            ("repetidas", "JÁ CADASTRADAS", "#b45309")
        ]:
            card = tk.Frame(
                resumo, bg="white", padx=13, pady=7,
                highlightbackground=borda, highlightthickness=1
            )
            card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4, pady=4)
            tk.Label(
                card, text=titulo, bg="white", fg="#667085",
                font=("Segoe UI", 8, "bold")
            ).pack(anchor="w")
            valor = tk.Label(
                card, text="—", bg="white", fg=cor,
                font=("Segoe UI", 18, "bold")
            )
            valor.pack(anchor="w")
            cards[chave] = valor

        filtros = tk.Frame(janela, bg="white", padx=12, pady=8)
        filtros.pack(fill=tk.X, padx=14, pady=(5, 7))

        tk.Label(
            filtros, text="Mostrar", bg="white", fg="#344054",
            font=("Segoe UI", 8, "bold")
        ).pack(side=tk.LEFT)

        var_filtro = tk.StringVar(value="Todos")
        combo_filtro = ttk.Combobox(
            filtros, textvariable=var_filtro,
            values=["Todos", "Somente novas", "Somente repetidas"],
            state="readonly", width=17
        )
        combo_filtro.pack(side=tk.LEFT, padx=(7, 12))

        var_busca = tk.StringVar()
        tk.Label(
            filtros, text="Filtrar resultados", bg="white",
            fg="#344054", font=("Segoe UI", 8, "bold")
        ).pack(side=tk.LEFT)
        entrada_busca = tk.Entry(
            filtros, textvariable=var_busca, width=30,
            font=("Segoe UI", 9), relief=tk.SOLID, bd=1
        )
        entrada_busca.pack(side=tk.LEFT, padx=7, ipady=3)

        lbl_contagem = tk.Label(
            filtros, text="Aguardando análise",
            bg="white", fg="#667085", font=("Segoe UI", 8)
        )
        lbl_contagem.pack(side=tk.RIGHT)

        frame_tabela = tk.Frame(janela, bg="white")
        frame_tabela.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 8))

        colunas = ("status", "origem", "mes", "unidade", "setor", "assunto")
        tree = ttk.Treeview(
            frame_tabela, columns=colunas, show="headings",
            style="Importacao.Treeview", selectmode="browse"
        )
        titulos = {
            "status": "Resultado", "origem": "Arquivo / Aba",
            "mes": "Mês", "unidade": "Unidade",
            "setor": "Quem / Setor", "assunto": "Resumo do assunto"
        }
        larguras = {
            "status": (105, 90), "origem": (195, 135),
            "mes": (90, 70), "unidade": (155, 110),
            "setor": (165, 115), "assunto": (430, 220)
        }
        for coluna in colunas:
            tree.heading(coluna, text=titulos[coluna])
            tree.column(
                coluna, width=larguras[coluna][0],
                minwidth=larguras[coluna][1],
                anchor="center" if coluna in ("status", "mes") else "w",
                stretch=(coluna == "assunto")
            )

        scroll_y = ttk.Scrollbar(frame_tabela, orient=tk.VERTICAL, command=tree.yview)
        scroll_x = ttk.Scrollbar(frame_tabela, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        tree.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        frame_tabela.grid_rowconfigure(0, weight=1)
        frame_tabela.grid_columnconfigure(0, weight=1)
        tree.tag_configure("nova", foreground="#196f3d", background="#f0fdf4")
        tree.tag_configure("repetida", foreground="#92400e", background="#fffbeb")

        rodape = tk.Frame(janela, bg=fundo, padx=14, pady=8)
        rodape.pack(fill=tk.X)
        lbl_status = tk.Label(
            rodape, text="Selecione uma planilha ou pasta para começar.",
            bg=fundo, fg="#667085", font=("Segoe UI", 9), anchor="w"
        )
        lbl_status.pack(fill=tk.X)
        progresso = ttk.Progressbar(
            rodape, orient=tk.HORIZONTAL, mode="determinate", maximum=100
        )
        progresso.pack(fill=tk.X, pady=(5, 8))
        acoes = tk.Frame(rodape, bg=fundo)
        acoes.pack(fill=tk.X)

        resultados = []
        novas_para_importar = []
        estado = {"analisada": False, "master": "", "aba": "", "mtime": None}

        def atualizar_resultados(*args):
            for item in tree.get_children():
                tree.delete(item)
            filtro = var_filtro.get()
            termo = normalizar_texto_comparacao(var_busca.get())
            exibidos = 0

            for indice, registro in enumerate(resultados):
                if filtro == "Somente novas" and registro["status"] != "NOVA":
                    continue
                if filtro == "Somente repetidas" and registro["status"] != "REPETIDA":
                    continue
                texto = " ".join(
                    str(registro.get(campo, ""))
                    for campo in ("origem", "mes", "unidade", "quem", "assunto", "resolucao")
                )
                if termo and termo not in normalizar_texto_comparacao(texto):
                    continue

                resumo_assunto = registro["assunto"].replace("\n", " ")
                if len(resumo_assunto) > 110:
                    resumo_assunto = resumo_assunto[:110] + "..."
                tree.insert(
                    "", tk.END, iid=str(indice),
                    values=(
                        registro["status"], registro["origem"],
                        registro["mes"], registro["unidade"],
                        registro["quem"], resumo_assunto
                    ),
                    tags=("nova" if registro["status"] == "NOVA" else "repetida",)
                )
                exibidos += 1
            lbl_contagem.config(text=f"Exibindo {exibidos} de {len(resultados)} registros")

        combo_filtro.bind("<<ComboboxSelected>>", atualizar_resultados)
        entrada_busca.bind("<KeyRelease>", atualizar_resultados)

        def listar_arquivos(caminho):
            extensoes = {".xlsx", ".xls", ".xlsm"}
            if os.path.isfile(caminho):
                if os.path.splitext(caminho)[1].lower() not in extensoes:
                    raise ValueError("Escolha um arquivo Excel (.xlsx, .xls ou .xlsm).")
                return [os.path.abspath(caminho)]
            if not os.path.isdir(caminho):
                raise FileNotFoundError("O caminho selecionado não existe ou não está acessível.")

            encontrados = []
            ignorar = {".git", "__pycache__", "$RECYCLE.BIN", "System Volume Information"}
            for raiz, pastas, nomes in os.walk(caminho):
                pastas[:] = [
                    pasta for pasta in pastas
                    if pasta not in ignorar and not pasta.startswith(".")
                ]
                for nome in nomes:
                    if nome.startswith("~$") or nome.startswith("."):
                        continue
                    if os.path.splitext(nome)[1].lower() in extensoes:
                        encontrados.append(os.path.abspath(os.path.join(raiz, nome)))
            return sorted(encontrados, key=lambda valor: valor.lower())

        def analisar():
            origem = os.path.normpath(entrada_origem.get().strip())
            master = os.path.normpath(self.entry_arquivo_saida.get().strip())
            if not os.path.splitext(master)[1]:
                master += ".xlsx"
            master = os.path.abspath(master)
            aba_master = entrada_aba_master.get().strip() or "Geral"
            aba_origem = entrada_aba_origem.get().strip() or None

            if not origem:
                messagebox.showwarning(
                    "Origem não selecionada",
                    "Escolha uma planilha recebida ou uma pasta.",
                    parent=janela
                )
                return
            if not master.lower().endswith(".xlsx") or not os.path.isfile(master):
                messagebox.showerror(
                    "Master indisponível",
                    "A Planilha Master configurada precisa existir e estar no formato .xlsx.\n\n"
                    "Confira o caminho no topo do Estúdio.",
                    parent=janela
                )
                return

            try:
                arquivos = listar_arquivos(origem)
            except Exception as erro:
                messagebox.showerror("Origem inválida", str(erro), parent=janela)
                return

            master_norm = os.path.normcase(os.path.normpath(master))
            arquivos = [
                caminho for caminho in arquivos
                if os.path.normcase(os.path.normpath(caminho)) != master_norm
            ]
            if not arquivos:
                messagebox.showwarning(
                    "Nenhum arquivo encontrado",
                    "Não encontrei planilhas Excel na origem escolhida. "
                    "A própria Planilha Master é ignorada.",
                    parent=janela
                )
                return

            resultados.clear()
            novas_para_importar.clear()
            estado["analisada"] = False
            btn_migrar.config(state=tk.DISABLED, text="🚀 Migrar novas para a Master")
            for card in cards.values():
                card.config(text="—")
            for item in tree.get_children():
                tree.delete(item)
            progresso.config(value=0, maximum=100)
            btn_analisar.config(state=tk.DISABLED, text="Analisando...")
            lbl_status.config(text="Lendo arquivos recebidos...", fg=azul_botao)
            janela.update_idletasks()

            erros = []
            entrada = []
            try:
                for indice_arquivo, caminho in enumerate(arquivos, start=1):
                    lbl_status.config(
                        text=f"Lendo {indice_arquivo}/{len(arquivos)}: {os.path.basename(caminho)}",
                        fg=azul_botao
                    )
                    janela.update_idletasks()
                    try:
                        df = ler_planilha_excel(caminho, aba_origem)
                        if df is None or df.empty:
                            erros.append(f"{os.path.basename(caminho)}: sem dados")
                            continue

                        for _, linha in df.iterrows():
                            mes = obter_valor_linha(linha, 0)
                            unidade = obter_valor_linha(linha, 1)
                            quem = obter_valor_linha(linha, 2)
                            assunto = obter_valor_linha(linha, 3)
                            resolucao = obter_valor_linha(linha, 4)

                            if mes.upper().replace("Ê", "E") == "MES" and unidade.upper() == "UNIDADE":
                                continue
                            if not any([mes, unidade, quem, assunto, resolucao]):
                                continue

                            nome_aba = ""
                            if "__aba_origem__" in linha.index:
                                nome_aba = str(linha.get("__aba_origem__", "")).strip()
                            elif aba_origem:
                                nome_aba = aba_origem

                            nome_origem = os.path.basename(caminho)
                            if nome_aba:
                                nome_origem += f" · {nome_aba}"

                            entrada.append({
                                "origem": nome_origem,
                                "mes": mes, "unidade": unidade,
                                "quem": quem, "assunto": assunto,
                                "resolucao": resolucao
                            })
                    except Exception as erro_arquivo:
                        erros.append(f"{os.path.basename(caminho)}: {erro_arquivo}")

                if not entrada:
                    detalhe = "\n".join(erros[:6])
                    raise ValueError(
                        "Não encontrei linhas válidas para comparar.\n\n"
                        "Confira se as cinco primeiras colunas seguem esta ordem: "
                        "Mês, Unidade, Quem/Setor, Assunto e Resolução.\n\n" + detalhe
                    )

                lbl_status.config(
                    text=f"Comparando {len(entrada)} registros com a aba '{aba_master}'...",
                    fg=azul_botao
                )
                progresso.config(value=0, maximum=max(1, len(entrada)))
                janela.update_idletasks()

                wb_master = load_workbook(master, data_only=True, read_only=True)
                try:
                    if aba_master not in wb_master.sheetnames:
                        raise ValueError(f"A aba '{aba_master}' não existe na Planilha Master.")
                    ws = wb_master[aba_master]
                    assinaturas_master = set()
                    grupos_master = {}

                    for numero, row in enumerate(ws.iter_rows(values_only=True), start=1):
                        if numero == 1:
                            continue
                        if not any(valor is not None and str(valor).strip() for valor in row):
                            continue
                        valores = [
                            row[posicao] if len(row) > posicao else ""
                            for posicao in range(5)
                        ]
                        mes_m, unidade_m, quem_m, assunto_m, resolucao_m = valores
                        assinatura = montar_assinatura_linha(
                            mes_m, unidade_m, quem_m, assunto_m, resolucao_m
                        )
                        assinaturas_master.add(assinatura)
                        chave = (
                            normalizar_texto_comparacao(mes_m),
                            normalizar_texto_comparacao(unidade_m),
                            normalizar_texto_comparacao(quem_m)
                        )
                        grupos_master.setdefault(chave, []).append((
                            normalizar_texto_comparacao(assunto_m),
                            normalizar_texto_comparacao(resolucao_m)
                        ))
                finally:
                    wb_master.close()

                assinaturas_vistas = set()
                grupos_vistos = {}
                repetidas = 0

                for indice, registro in enumerate(entrada, start=1):
                    assinatura = montar_assinatura_linha(
                        registro["mes"], registro["unidade"], registro["quem"],
                        registro["assunto"], registro["resolucao"]
                    )
                    chave = (
                        normalizar_texto_comparacao(registro["mes"]),
                        normalizar_texto_comparacao(registro["unidade"]),
                        normalizar_texto_comparacao(registro["quem"])
                    )
                    duplicada = (
                        assinatura in assinaturas_master
                        or assinatura in assinaturas_vistas
                    )

                    if not duplicada:
                        assunto_novo = normalizar_texto_comparacao(registro["assunto"])
                        resolucao_nova = normalizar_texto_comparacao(registro["resolucao"])
                        candidatos = grupos_master.get(chave, []) + grupos_vistos.get(chave, [])
                        if assunto_novo:
                            for assunto_existente, resolucao_existente in candidatos:
                                parecido_assunto = (
                                    bool(assunto_existente)
                                    and difflib.SequenceMatcher(
                                        None, assunto_novo, assunto_existente
                                    ).ratio() >= 0.85
                                )
                                parecido_resolucao = (
                                    (not resolucao_nova and not resolucao_existente)
                                    or (
                                        bool(resolucao_nova and resolucao_existente)
                                        and difflib.SequenceMatcher(
                                            None, resolucao_nova, resolucao_existente
                                        ).ratio() >= 0.85
                                    )
                                )
                                if parecido_assunto and parecido_resolucao:
                                    duplicada = True
                                    break

                    registro["status"] = "REPETIDA" if duplicada else "NOVA"
                    resultados.append(registro)
                    if duplicada:
                        repetidas += 1
                    else:
                        novas_para_importar.append({
                            "MÊS": registro["mes"],
                            "UNIDADE": registro["unidade"],
                            "QUEM": registro["quem"],
                            "ASSUNTO DA RECLAMAÇÃO": registro["assunto"],
                            "RESOLUÇÃO DA RECLAMAÇÃO": registro["resolucao"],
                            "TAG": ""
                        })

                    assinaturas_vistas.add(assinatura)
                    grupos_vistos.setdefault(chave, []).append((
                        normalizar_texto_comparacao(registro["assunto"]),
                        normalizar_texto_comparacao(registro["resolucao"])
                    ))

                    if indice % 30 == 0 or indice == len(entrada):
                        progresso.config(value=indice)
                        lbl_status.config(
                            text=f"Comparando registros: {indice} de {len(entrada)}",
                            fg=azul_botao
                        )
                        janela.update_idletasks()

                novas = len(novas_para_importar)
                cards["total"].config(text=str(len(resultados)))
                cards["novas"].config(text=str(novas))
                cards["repetidas"].config(text=str(repetidas))
                atualizar_resultados()

                estado["analisada"] = True
                estado["master"] = master
                estado["aba"] = aba_master
                estado["mtime"] = os.path.getmtime(master)

                if novas:
                    btn_migrar.config(
                        state=tk.NORMAL,
                        text=f"🚀 Inserir {novas} nova(s) na Master"
                    )
                else:
                    btn_migrar.config(
                        state=tk.DISABLED,
                        text="Nenhum registro novo para inserir"
                    )

                texto_status = f"Concluído: {novas} nova(s) e {repetidas} repetida(s)."
                if erros:
                    texto_status += f" {len(erros)} arquivo(s)/aba(s) ignorado(s)."
                    messagebox.showwarning(
                        "Análise concluída com ressalvas",
                        "Alguns arquivos não puderam ser lidos:\n\n"
                        + "\n".join(erros[:6])
                        + (f"\n\nE mais {len(erros) - 6} ocorrência(s)." if len(erros) > 6 else ""),
                        parent=janela
                    )
                lbl_status.config(
                    text=texto_status,
                    fg="#b45309" if erros else "#196f3d"
                )

            except PermissionError:
                lbl_status.config(text="Feche a Planilha Master no Excel e tente novamente.", fg="#b45309")
                messagebox.showerror(
                    "Master em uso",
                    "Não foi possível acessar a Planilha Master. Feche o arquivo no Excel e tente novamente.",
                    parent=janela
                )
            except Exception as erro:
                lbl_status.config(text="Falha na análise.", fg="#b91c1c")
                messagebox.showerror("Falha ao comparar", str(erro), parent=janela)
            finally:
                btn_analisar.config(state=tk.NORMAL, text="🔍 Analisar planilhas")

        def migrar_novas():
            if not estado["analisada"]:
                messagebox.showwarning("Análise necessária", "Execute a análise antes de importar.", parent=janela)
                return
            if not novas_para_importar:
                messagebox.showinfo("Sem registros novos", "Não há reclamações novas para inserir.", parent=janela)
                return

            master_atual = os.path.normpath(self.entry_arquivo_saida.get().strip())
            if not os.path.splitext(master_atual)[1]:
                master_atual += ".xlsx"
            master_atual = os.path.abspath(master_atual)
            aba_atual = entrada_aba_master.get().strip() or "Geral"

            if (
                os.path.normcase(master_atual) != os.path.normcase(estado["master"])
                or aba_atual != estado["aba"]
                or not os.path.isfile(master_atual)
                or os.path.getmtime(master_atual) != estado["mtime"]
            ):
                messagebox.showwarning(
                    "Master alterada",
                    "A Master ou a aba selecionada mudou depois da análise.\n\n"
                    "Execute a análise novamente antes de importar para evitar duplicatas.",
                    parent=janela
                )
                return

            confirmado = messagebox.askyesno(
                "Confirmar importação",
                f"Serão inseridas {len(novas_para_importar)} reclamação(ões) novas na aba '{aba_atual}'.\n\n"
                "As repetidas serão ignoradas. Deseja continuar?",
                parent=janela
            )
            if not confirmado:
                return

            btn_migrar.config(state=tk.DISABLED, text="Inserindo...")
            lbl_status.config(text="Gravando registros na Planilha Master...", fg=azul_botao)
            janela.update_idletasks()

            wb = None
            try:
                wb = load_workbook(master_atual)
                if aba_atual not in wb.sheetnames:
                    raise ValueError(f"A aba '{aba_atual}' não existe na Planilha Master.")
                ws = wb[aba_atual]

                for registro in novas_para_importar:
                    ws.append([
                        registro["MÊS"],
                        registro["UNIDADE"],
                        registro["QUEM"],
                        registro["ASSUNTO DA RECLAMAÇÃO"],
                        registro["RESOLUÇÃO DA RECLAMAÇÃO"],
                        registro["TAG"]
                    ])
                    for celula in ws[ws.max_row][:6]:
                        celula.alignment = Alignment(
                            horizontal="center", vertical="center", wrap_text=True
                        )

                wb.save(master_atual)
                wb.close()
                wb = None

                self.entry_aba.delete(0, tk.END)
                self.entry_aba.insert(0, aba_atual)
                self.salvar_config()
                quantidade = len(novas_para_importar)

                messagebox.showinfo(
                    "Importação concluída",
                    f"{quantidade} reclamação(ões) nova(s) foram adicionadas à aba '{aba_atual}'.",
                    parent=janela
                )
                janela.destroy()

            except PermissionError:
                messagebox.showerror(
                    "Planilha em uso",
                    "A Planilha Master está aberta no Excel ou sem permissão de gravação.\n\n"
                    "Feche o Excel e tente novamente.",
                    parent=janela
                )
                btn_migrar.config(
                    state=tk.NORMAL,
                    text=f"🚀 Inserir {len(novas_para_importar)} nova(s) na Master"
                )
            except Exception as erro:
                messagebox.showerror("Erro na importação", str(erro), parent=janela)
                btn_migrar.config(
                    state=tk.NORMAL,
                    text=f"🚀 Inserir {len(novas_para_importar)} nova(s) na Master"
                )
            finally:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass

        btn_analisar = tk.Button(
            acoes, text="🔍 Analisar planilhas",
            bg=azul_botao, fg="white", activebackground="#1d5d85",
            relief=tk.FLAT, font=("Segoe UI", 9, "bold"),
            padx=14, pady=7, command=analisar
        )
        btn_analisar.pack(side=tk.LEFT)

        btn_migrar = tk.Button(
            acoes, text="🚀 Migrar novas para a Master",
            bg="#196f3d", fg="white", activebackground="#145a32",
            relief=tk.FLAT, font=("Segoe UI", 9, "bold"),
            padx=14, pady=7, state=tk.DISABLED, command=migrar_novas
        )
        btn_migrar.pack(side=tk.RIGHT)

    def abrir_busca_master(self):
        """Busca reclamações em todas as abas/anos da Master, com filtros e prévia."""
        arq = os.path.normpath(self.entry_arquivo_saida.get().strip())
        aba_atual = self.entry_aba.get().strip() or "Geral"
        if not os.path.splitext(arq)[1]:
            arq += ".xlsx"

        if not arq.lower().endswith(".xlsx") or not os.path.isfile(arq):
            messagebox.showwarning(
                "Planilha não encontrada",
                "Confira o caminho e o formato .xlsx da Planilha Master.",
                parent=self.janela_dialogo_ativa()
            )
            return

        dados_master = []
        abas_disponiveis = []
        wb = None
        try:
            wb = load_workbook(arq, data_only=True, read_only=True)
            abas_disponiveis = list(wb.sheetnames)
            if not abas_disponiveis:
                messagebox.showwarning(
                    "Planilha vazia",
                    "A Planilha Master não possui abas para pesquisar.",
                    parent=self.janela_dialogo_ativa()
                )
                return

            # Carrega cada aba da Master para permitir pesquisar por ano sem
            # obrigar a fechar e reabrir a janela a cada troca de ano.
            for nome_aba in abas_disponiveis:
                ws = wb[nome_aba]
                for indice, row in enumerate(ws.iter_rows(values_only=True), start=1):
                    if indice == 1:
                        continue
                    if not any(valor is not None and str(valor).strip() for valor in row):
                        continue

                    valores = [
                        str(row[coluna]).strip()
                        if len(row) > coluna and row[coluna] is not None else ""
                        for coluna in range(5)
                    ]
                    # Os seis primeiros campos permanecem no formato antigo,
                    # e a aba é guardada no índice 6 para editar/excluir no ano correto.
                    dados_master.append((indice, *valores, nome_aba))
        except Exception as erro:
            messagebox.showerror(
                "Erro ao ler a Master",
                f"Não consegui abrir as abas da Planilha Master.\n\n{erro}",
                parent=self.janela_dialogo_ativa()
            )
            return
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

        janela_busca = tk.Toplevel(self.root)
        janela_busca.title("Buscar, revisar e editar reclamações")
        janela_busca.geometry("1280x760")
        janela_busca.minsize(1050, 650)
        self.exibir_janela_secundaria(janela_busca)

        cor_azul = "#172b4d"
        cor_fundo = "#f3f6fa"
        cor_borda = "#d8e0e8"

        estilo = ttk.Style()
        estilo.configure(
            "BuscaMaster.Treeview",
            background="white", foreground="#243447",
            fieldbackground="white", rowheight=28,
            font=("Segoe UI", 9)
        )
        estilo.configure(
            "BuscaMaster.Treeview.Heading",
            background="#e8edf4", foreground="#172b4d",
            font=("Segoe UI", 9, "bold"), padding=(7, 7)
        )
        estilo.map(
            "BuscaMaster.Treeview",
            background=[("selected", "#dbeafe")],
            foreground=[("selected", "#172b4d")]
        )

        topo = tk.Frame(janela_busca, bg=cor_azul, padx=18, pady=13)
        topo.pack(fill=tk.X)
        tk.Label(
            topo, text="BUSCAR NA PLANILHA MASTER",
            bg=cor_azul, fg="white", font=("Segoe UI", 14, "bold")
        ).pack(anchor="w")
        tk.Label(
            topo,
            text=f"Base: {os.path.basename(arq)}  •  {len(abas_disponiveis)} aba(s)/ano(s) disponíveis",
            bg=cor_azul, fg="#d5dfeb", font=("Segoe UI", 8)
        ).pack(anchor="w", pady=(3, 0))

        filtros = tk.Frame(
            janela_busca, bg="white", padx=14, pady=10,
            highlightbackground=cor_borda, highlightthickness=1
        )
        filtros.pack(fill=tk.X, padx=14, pady=10)

        tk.Label(
            filtros, text="Pesquisar", bg="white", fg="#344054",
            font=("Segoe UI", 9, "bold")
        ).pack(side=tk.LEFT)

        var_busca = tk.StringVar()
        entry_filtro = tk.Entry(
            filtros, textvariable=var_busca, width=34,
            font=("Segoe UI", 10), relief=tk.SOLID, bd=1
        )
        entry_filtro.pack(side=tk.LEFT, padx=(8, 12), ipady=4)

        tk.Label(
            filtros, text="Ano / Aba", bg="white", fg="#344054",
            font=("Segoe UI", 9, "bold")
        ).pack(side=tk.LEFT)

        opcoes_ano = ["Todos os anos"] + abas_disponiveis
        ano_inicial = aba_atual if aba_atual in abas_disponiveis else "Todos os anos"
        var_ano = tk.StringVar(value=ano_inicial)
        combo_ano = ttk.Combobox(
            filtros, textvariable=var_ano,
            values=opcoes_ano, state="readonly", width=15
        )
        combo_ano.pack(side=tk.LEFT, padx=(7, 12))

        tk.Label(
            filtros, text="Mês", bg="white", fg="#344054",
            font=("Segoe UI", 9, "bold")
        ).pack(side=tk.LEFT)

        var_mes = tk.StringVar(value="Todos")
        combo_mes = ttk.Combobox(
            filtros, textvariable=var_mes,
            values=["Todos"], state="readonly", width=16
        )
        combo_mes.pack(side=tk.LEFT, padx=(7, 12))

        lbl_contagem = tk.Label(
            filtros, text="", bg="white", fg="#667085",
            font=("Segoe UI", 8)
        )
        lbl_contagem.pack(side=tk.RIGHT, padx=4)

        principal = ttk.PanedWindow(janela_busca, orient=tk.HORIZONTAL)
        principal.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 8))

        frame_lista = tk.LabelFrame(
            principal, text="  RECLAMAÇÕES ENCONTRADAS  ",
            bg="white", fg="#344054", font=("Segoe UI", 9, "bold"),
            padx=8, pady=8
        )
        principal.add(frame_lista, weight=7)

        colunas = ("linha", "ano", "mes", "unidade", "quem", "assunto")
        tree = ttk.Treeview(
            frame_lista, columns=colunas, show="headings",
            style="BuscaMaster.Treeview", selectmode="browse"
        )
        for coluna, titulo in [
            ("linha", "Linha"), ("ano", "Ano"),
            ("mes", "Mês"), ("unidade", "Unidade"),
            ("quem", "Quem / Setor"), ("assunto", "Resumo do assunto")
        ]:
            tree.heading(coluna, text=titulo)

        tree.column("linha", width=55, minwidth=48, anchor="center", stretch=False)
        tree.column("ano", width=75, minwidth=65, anchor="center", stretch=False)
        tree.column("mes", width=90, minwidth=75, anchor="center", stretch=False)
        tree.column("unidade", width=140, minwidth=105)
        tree.column("quem", width=155, minwidth=115)
        tree.column("assunto", width=420, minwidth=220)

        barra_y = ttk.Scrollbar(frame_lista, orient=tk.VERTICAL, command=tree.yview)
        barra_x = ttk.Scrollbar(frame_lista, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=barra_y.set, xscrollcommand=barra_x.set)
        tree.grid(row=0, column=0, sticky="nsew")
        barra_y.grid(row=0, column=1, sticky="ns")
        barra_x.grid(row=1, column=0, sticky="ew")
        frame_lista.grid_rowconfigure(0, weight=1)
        frame_lista.grid_columnconfigure(0, weight=1)
        tree.tag_configure("par", background="#f8fafc")

        frame_detalhes = tk.LabelFrame(
            principal, text="  PRÉVIA DO REGISTRO  ",
            bg="white", fg="#344054", font=("Segoe UI", 9, "bold"),
            padx=10, pady=8
        )
        principal.add(frame_detalhes, weight=4)

        lbl_detalhe = tk.Label(
            frame_detalhes, text="Selecione uma reclamação na lista.",
            bg="white", fg="#667085", font=("Segoe UI", 9, "bold"),
            justify=tk.LEFT, wraplength=320
        )
        lbl_detalhe.pack(fill=tk.X, anchor="w", pady=(0, 8))

        tk.Label(
            frame_detalhes, text="ASSUNTO",
            bg="white", fg="#344054", font=("Segoe UI", 8, "bold")
        ).pack(anchor="w")

        texto_assunto = scrolledtext.ScrolledText(
            frame_detalhes, height=8, wrap=tk.WORD,
            font=("Segoe UI", 8), bg="#f8fafc",
            fg="#344054", padx=7, pady=6
        )
        texto_assunto.pack(fill=tk.BOTH, expand=True, pady=(3, 8))

        tk.Label(
            frame_detalhes, text="RESOLUÇÃO / DEVOLUTIVA",
            bg="white", fg="#344054", font=("Segoe UI", 8, "bold")
        ).pack(anchor="w")

        texto_resolucao = scrolledtext.ScrolledText(
            frame_detalhes, height=8, wrap=tk.WORD,
            font=("Segoe UI", 8), bg="#f8fafc",
            fg="#344054", padx=7, pady=6
        )
        texto_resolucao.pack(fill=tk.BOTH, expand=True, pady=(3, 0))
        for widget in (texto_assunto, texto_resolucao):
            widget.config(state=tk.DISABLED)

        dados_por_id = {str(indice): registro for indice, registro in enumerate(dados_master)}
        btn_carregar = None
        btn_excluir = None

        def preencher_texto(widget, valor):
            widget.config(state=tk.NORMAL)
            widget.delete("1.0", tk.END)
            widget.insert(tk.END, valor or "")
            widget.config(state=tk.DISABLED)

        def registro_selecionado():
            selecionados = tree.selection()
            if not selecionados:
                return None
            return dados_por_id.get(selecionados[0])

        def atualizar_previa(event=None):
            registro = registro_selecionado()
            if not registro:
                lbl_detalhe.config(text="Selecione uma reclamação na lista.")
                preencher_texto(texto_assunto, "")
                preencher_texto(texto_resolucao, "")
                if btn_carregar:
                    btn_carregar.config(state=tk.DISABLED)
                    btn_excluir.config(state=tk.DISABLED)
                return

            linha, ano = registro[0], registro[6]
            lbl_detalhe.config(
                text=f"Ano {ano}  •  Linha {linha}  •  {registro[1]}  •  {registro[2]}  •  {registro[3]}"
            )
            preencher_texto(texto_assunto, registro[4])
            preencher_texto(texto_resolucao, registro[5])
            btn_carregar.config(state=tk.NORMAL)
            btn_excluir.config(state=tk.NORMAL)

        def atualizar_opcoes_meses():
            ano_selecionado = var_ano.get()
            meses = sorted({
                registro[1] for registro in dados_master
                if registro[1] and (
                    ano_selecionado == "Todos os anos"
                    or registro[6] == ano_selecionado
                )
            }, key=lambda valor: valor.casefold())

            combo_mes.configure(values=["Todos"] + meses)
            if var_mes.get() not in ["Todos"] + meses:
                var_mes.set("Todos")

        def popular_tabela(*args):
            filtro = normalizar_texto_comparacao(var_busca.get())
            ano_selecionado = var_ano.get()
            mes_selecionado = var_mes.get()

            for item in tree.get_children():
                tree.delete(item)
            exibidos = 0

            for indice, registro in enumerate(dados_master):
                if ano_selecionado != "Todos os anos" and registro[6] != ano_selecionado:
                    continue
                if mes_selecionado != "Todos" and registro[1] != mes_selecionado:
                    continue

                texto = normalizar_texto_comparacao(
                    " ".join(str(c) for c in registro[1:])
                )
                if filtro and filtro not in texto:
                    continue

                resumo = registro[4].replace("\n", " ")
                if len(resumo) > 110:
                    resumo = resumo[:110] + "..."

                chave = str(indice)
                tree.insert(
                    "", tk.END, iid=chave,
                    values=(
                        registro[0], registro[6], registro[1],
                        registro[2], registro[3], resumo
                    ),
                    tags=("par",) if exibidos % 2 else ()
                )
                exibidos += 1

            lbl_contagem.config(text=f"{exibidos} de {len(dados_master)} registros")
            atualizar_previa()

        def ao_trocar_ano(event=None):
            atualizar_opcoes_meses()
            popular_tabela()

        def limpar_filtros():
            var_busca.set("")
            var_ano.set("Todos os anos")
            var_mes.set("Todos")
            atualizar_opcoes_meses()
            popular_tabela()
            entry_filtro.focus_set()

        tk.Button(
            filtros, text="Limpar filtros",
            bg="#64748b", fg="white", activebackground="#475569",
            relief=tk.FLAT, font=("Segoe UI", 8, "bold"),
            padx=10, pady=5, command=limpar_filtros
        ).pack(side=tk.LEFT)

        entry_filtro.bind("<KeyRelease>", popular_tabela)
        entry_filtro.bind("<Return>", popular_tabela)
        combo_ano.bind("<<ComboboxSelected>>", ao_trocar_ano)
        combo_mes.bind("<<ComboboxSelected>>", popular_tabela)
        tree.bind("<<TreeviewSelect>>", atualizar_previa)

        frame_acoes = tk.Frame(janela_busca, bg=cor_fundo, padx=14, pady=9)
        frame_acoes.pack(fill=tk.X)

        btn_carregar = tk.Button(
            frame_acoes, text="✏  Carregar para edição",
            bg="#196f3d", fg="white", activebackground="#145a32",
            relief=tk.FLAT, font=("Segoe UI", 9, "bold"),
            padx=13, pady=8, state=tk.DISABLED
        )
        btn_carregar.pack(side=tk.LEFT)

        btn_excluir = tk.Button(
            frame_acoes, text="🗑  Excluir linha da Master",
            bg="#b91c1c", fg="white", activebackground="#991b1b",
            relief=tk.FLAT, font=("Segoe UI", 9, "bold"),
            padx=13, pady=8, state=tk.DISABLED
        )
        btn_excluir.pack(side=tk.RIGHT)

        def carregar_selecionado():
            registro = registro_selecionado()
            if not registro:
                return

            # A edição grava usando a aba configurada no formulário principal.
            self.entry_aba.delete(0, tk.END)
            self.entry_aba.insert(0, registro[6])
            self.salvar_config()
            self.entrar_modo_edicao(registro[:6])
            self.app_notebook.select(self.workspace_page)
            janela_busca.destroy()

        def excluir_linha_selecionada():
            registro = registro_selecionado()
            if not registro:
                return

            linha = registro[0]
            ano = registro[6]
            confirmado = messagebox.askyesno(
                "Confirmar exclusão",
                f"Tem certeza de que deseja excluir a linha {linha} da aba '{ano}'?\n\n"
                "Essa alteração na Planilha Master não pode ser desfeita.",
                parent=janela_busca
            )
            if not confirmado:
                return

            wb_excluir = None
            try:
                wb_excluir = load_workbook(arq)
                if ano not in wb_excluir.sheetnames:
                    raise ValueError(f"A aba '{ano}' não existe mais na planilha.")

                wb_excluir[ano].delete_rows(linha, 1)
                wb_excluir.save(arq)
                wb_excluir.close()
                wb_excluir = None

                self.entry_aba.delete(0, tk.END)
                self.entry_aba.insert(0, ano)
                self.salvar_config()

                messagebox.showinfo(
                    "Linha excluída",
                    f"A linha {linha} foi removida da aba '{ano}'.",
                    parent=janela_busca
                )
                janela_busca.destroy()
                self.abrir_busca_master()

            except PermissionError:
                messagebox.showerror(
                    "Planilha em uso",
                    "Feche a Planilha Master no Excel antes de excluir uma linha.",
                    parent=janela_busca
                )
            except Exception as erro:
                messagebox.showerror("Erro ao excluir", str(erro), parent=janela_busca)
            finally:
                if wb_excluir is not None:
                    try:
                        wb_excluir.close()
                    except Exception:
                        pass

        btn_carregar.config(command=carregar_selecionado)
        btn_excluir.config(command=excluir_linha_selecionada)
        tree.bind("<Double-1>", lambda e: carregar_selecionado())

        atualizar_opcoes_meses()
        popular_tabela()
        entry_filtro.focus_set()

    def entrar_modo_edicao(self, dados_linha):
        self.linha_em_edicao = dados_linha[0]
        self.campo_mes.delete(0, tk.END)
        self.campo_mes.insert(0, dados_linha[1])
        self.campo_unidade.delete(0, tk.END)
        self.campo_unidade.insert(0, dados_linha[2])
        self.campo_quem.delete(0, tk.END)
        self.campo_quem.insert(0, dados_linha[3])
        self.campo_assunto.delete(1.0, tk.END)
        self.campo_assunto.insert(tk.END, dados_linha[4])
        self.campo_resolucao.delete(1.0, tk.END)
        self.campo_resolucao.insert(tk.END, dados_linha[5])
        
        self.lbl_modo_edicao.config(text=f"⚠️ MODO DE EDIÇÃO: Atualizando a Linha {self.linha_em_edicao} na Aba '{self.entry_aba.get()}'")
        self.btn_salvar.config(text=f"💾 ATUALIZAR LINHA {self.linha_em_edicao} EXISTENTE", bg="#2874a6")

    def sair_modo_edicao(self):
        self.linha_em_edicao = None
        self.lbl_modo_edicao.config(text="")
        self.btn_salvar.config(text="💾  INSERIR NA PLANILHA MASTER", bg="#d97706")

    def limpar_campos(self):
        self.campo_unidade.delete(0, tk.END)
        self.campo_assunto.delete(1.0, tk.END)
        self.campo_resolucao.delete(1.0, tk.END)
        self.campo_quem.delete(0, tk.END)
        self.campo_quem.insert(0, "DAS")
        self.sair_modo_edicao() 

    # ==============================================================================
    # 📝 FUNÇÃO: MARCAR ARQUIVO INDECIFRÁVEL (NOTAS)
    # ==============================================================================
    def marcar_indecifravel(self):
        id_aba = self.notebook.select()
        if not id_aba or not self.id_historico_atual:
            messagebox.showwarning("Aviso", "Não há nenhum arquivo aberto no momento para ser marcado.", parent=self.janela_dialogo_ativa())
            return
            
        caminho_abs = self.id_historico_atual
        nome_arq = self.nome_arquivo_atual
        
        timestamp = datetime.now().strftime("%d/%m/%Y %H:%M")
        with open(self.arquivo_notas, "a", encoding="utf-8") as f:
            f.write(f"[{timestamp}] Arquivo: {nome_arq} | Caminho: {caminho_abs}\n")
            
        if caminho_abs in self.arquivos_processados:
            self.atualizar_status_arquivo(
                caminho_abs,
                "Indecifrável",
                detalhes="Arquivo marcado manualmente como indecifrável ou com dúvida de leitura."
            )
            
        self.lbl_foco.config(text=f"⚠️ {nome_arq} salvo nas notas de dúvida!", fg="#7f8c8d")
        messagebox.showinfo("Arquivo Separado", f"O arquivo '{nome_arq}' foi salvo no bloco de notas.\n\nO status dele no histórico também foi atualizado.", parent=self.janela_dialogo_ativa())

    # ==============================================================================
    # 🎨 DESENHO E LÓGICA DO POLÍGONO INTELIGENTE
    # ==============================================================================
    def desenhar_poligono(self, canvas):
        canvas.delete("poly")
        canvas.delete("handle")
        if len(self.poly_coords) == 8:
            canvas.create_polygon(self.poly_coords, outline="red", fill="", dash=(4, 4), width=2, tags="poly")
            r = 5
            for i in range(4):
                px, py = self.poly_coords[i*2], self.poly_coords[i*2+1]
                canvas.create_rectangle(px-r, py-r, px+r, py+r, fill="#3498db", outline="white", tags="handle")

    def no_mouse_hover(self, event, canvas):
        if not self.poly_coords:
            canvas.config(cursor="crosshair")
            return
        x, y = canvas.canvasx(event.x), canvas.canvasy(event.y)
        for i in range(4):
            cx, cy = self.poly_coords[i*2], self.poly_coords[i*2+1]
            if abs(x - cx) < 12 and abs(y - cy) < 12:
                canvas.config(cursor="fleur")
                return
        min_x, min_y = min(self.poly_coords[0::2]), min(self.poly_coords[1::2])
        max_x, max_y = max(self.poly_coords[0::2]), max(self.poly_coords[1::2])
        if min_x < x < max_x and min_y < y < max_y:
            canvas.config(cursor="hand2")
        else:
            canvas.config(cursor="crosshair")

    def iniciar_selecao(self, event, canvas):
        x, y = canvas.canvasx(event.x), canvas.canvasy(event.y)
        self.drag_mode = "new"
        if self.poly_coords:
            for i in range(4):
                cx, cy = self.poly_coords[i*2], self.poly_coords[i*2+1]
                if abs(x - cx) < 12 and abs(y - cy) < 12:
                    self.drag_mode = f"corner_{i}"
                    return
            min_x, min_y = min(self.poly_coords[0::2]), min(self.poly_coords[1::2])
            max_x, max_y = max(self.poly_coords[0::2]), max(self.poly_coords[1::2])
            if min_x < x < max_x and min_y < y < max_y:
                self.drag_mode = "move"
                self.last_x, self.last_y = x, y
                return
        self.drag_mode = "new"
        self.start_x, self.start_y = x, y
        self.poly_coords = [x, y, x, y, x, y, x, y]
        self.desenhar_poligono(canvas)

    def arrastar_selecao(self, event, canvas):
        x, y = canvas.canvasx(event.x), canvas.canvasy(event.y)
        if self.drag_mode == "new":
            self.poly_coords = [self.start_x, self.start_y, x, self.start_y, x, y, self.start_x, y]
        elif self.drag_mode.startswith("corner_"):
            idx = int(self.drag_mode.split("_")[1])
            self.poly_coords[idx*2] = x
            self.poly_coords[idx*2+1] = y
        elif self.drag_mode == "move":
            dx = x - self.last_x
            dy = y - self.last_y
            for i in range(4):
                self.poly_coords[i*2] += dx
                self.poly_coords[i*2+1] += dy
            self.last_x, self.last_y = x, y
        self.desenhar_poligono(canvas)

    def finalizar_selecao(self, event, canvas):
        self.lbl_foco.config(text="Polígono ajustado! Clique em PUXAR na direita para extrair e alinhar.", fg="#27ae60")

    # ==============================================================================
    # GERENCIAMENTO OPCIONAL DO PDF ABERTO
    # ==============================================================================
    def gerenciar_paginas_pdf(self):
        if not HAS_PDF_VISION:
            messagebox.showwarning("Recurso indisponível", "O gerenciamento de páginas exige PyMuPDF. Instale com: pip install pymupdf", parent=self.janela_dialogo_ativa())
            return

        id_aba = self.notebook.select()
        dados_aba = self.abas_abertas.get(id_aba)
        if not dados_aba or os.path.splitext(dados_aba.get("id_hist", ""))[1].lower() != ".pdf":
            messagebox.showwarning("PDF não selecionado", "Abra um arquivo PDF para gerenciar as páginas.", parent=self.janela_dialogo_ativa())
            return

        caminho = dados_aba.get("id_hist", "")
        if not os.path.isfile(caminho):
            messagebox.showerror("Arquivo não encontrado", "Não foi possível localizar o PDF aberto.", parent=self.janela_dialogo_ativa())
            return

        try:
            with fitz.open(caminho) as documento:
                total_paginas = len(documento)
                descricoes = []
                for indice in range(total_paginas):
                    texto = documento.load_page(indice).get_text("text").strip()
                    texto = " ".join(texto.split())
                    resumo = texto[:105] + ("..." if len(texto) > 105 else "")
                    if not resumo:
                        resumo = "Página digitalizada ou sem texto selecionável"
                    descricoes.append(f"Página {indice + 1:03d}  |  {resumo}")
        except Exception as e:
            messagebox.showerror("Erro ao ler PDF", f"Não foi possível carregar as páginas.\n\nDetalhe: {e}", parent=self.janela_dialogo_ativa())
            return

        if total_paginas == 0:
            messagebox.showinfo("PDF vazio", "Este arquivo não possui páginas para gerenciar.", parent=self.janela_dialogo_ativa())
            return

        janela = tk.Toplevel(self.root)
        janela.title("Gerenciar páginas do PDF")
        janela.geometry("760x560")
        janela.minsize(620, 420)

        tk.Label(
            janela,
            text=f"Gerenciar páginas — {os.path.basename(caminho)}",
            font=("Segoe UI", 12, "bold"),
            fg="#2c3e50"
        ).pack(anchor="w", padx=16, pady=(14, 3))

        tk.Label(
            janela,
            text=f"O arquivo possui {total_paginas} página(s). Selecione uma ou mais páginas na lista.",
            font=("Segoe UI", 9),
            fg="#566573"
        ).pack(anchor="w", padx=16, pady=(0, 10))

        frame_lista = tk.Frame(janela)
        frame_lista.pack(fill=tk.BOTH, expand=True, padx=16, pady=4)

        lista = tk.Listbox(
            frame_lista,
            selectmode=tk.EXTENDED,
            exportselection=False,
            font=("Segoe UI", 9),
            activestyle="dotbox",
            selectbackground="#2980b9",
            selectforeground="white",
            height=18
        )
        barra = tk.Scrollbar(frame_lista, orient=tk.VERTICAL, command=lista.yview)
        lista.configure(yscrollcommand=barra.set)
        lista.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        barra.pack(side=tk.RIGHT, fill=tk.Y)

        for descricao in descricoes:
            lista.insert(tk.END, descricao)

        frame_selecao = tk.Frame(janela)
        frame_selecao.pack(fill=tk.X, padx=16, pady=(6, 2))

        def selecionar_todas():
            lista.selection_set(0, tk.END)

        def limpar_selecao():
            lista.selection_clear(0, tk.END)

        tk.Button(
            frame_selecao,
            text="Selecionar todas",
            command=selecionar_todas,
            font=("Segoe UI", 8)
        ).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(
            frame_selecao,
            text="Limpar seleção",
            command=limpar_selecao,
            font=("Segoe UI", 8)
        ).pack(side=tk.LEFT)

        tk.Label(
            janela,
            text="A ação gera um novo PDF. O arquivo original não será alterado.",
            font=("Segoe UI", 9, "italic"),
            fg="#7f8c8d"
        ).pack(anchor="w", padx=16, pady=(8, 4))

        frame_botoes = tk.Frame(janela)
        frame_botoes.pack(fill=tk.X, padx=16, pady=(5, 14))

        def executar_acao(modo):
            indices = list(lista.curselection())
            if not indices:
                messagebox.showwarning("Nenhuma página selecionada", "Selecione ao menos uma página na lista.", parent=janela)
                return

            if modo == "excluir" and len(indices) == total_paginas:
                messagebox.showwarning(
                    "Ação não permitida",
                    "Não é possível excluir todas as páginas. O PDF precisa manter ao menos uma página.",
                    parent=janela
                )
                return

            arquivo_gerado = self._salvar_paginas_pdf(caminho, indices, modo, janela)
            if arquivo_gerado:
                janela.destroy()
                acao = "com as páginas selecionadas" if modo == "extrair" else "sem as páginas selecionadas"
                if messagebox.askyesno(
                    "PDF criado",
                    f"O novo arquivo foi salvo com sucesso:\n\n{arquivo_gerado}\n\nDeseja abrir a cópia agora?",
                    parent=self.root
                ):
                    self.abrir_arquivo_por_caminho(arquivo_gerado)

        tk.Button(
            frame_botoes,
            text="📄 Extrair selecionadas para outro PDF",
            bg="#2980b9",
            fg="white",
            activebackground="#1f618d",
            activeforeground="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=7,
            command=lambda: executar_acao("extrair")
        ).pack(side=tk.LEFT)

        tk.Button(
            frame_botoes,
            text="🗑️ Excluir selecionadas da cópia",
            bg="#c0392b",
            fg="white",
            activebackground="#922b21",
            activeforeground="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=7,
            command=lambda: executar_acao("excluir")
        ).pack(side=tk.LEFT, padx=8)

        tk.Button(
            frame_botoes,
            text="Cancelar",
            font=("Segoe UI", 9),
            padx=12,
            pady=7,
            command=janela.destroy
        ).pack(side=tk.RIGHT)

        self.exibir_janela_secundaria(janela)

    def _salvar_paginas_pdf(self, caminho, indices, modo, parent):
        documento = None
        novo_documento = None
        caminho_temporario = None

        try:
            documento = fitz.open(caminho)
            selecionadas = set(indices)

            if modo == "extrair":
                paginas_manter = sorted(selecionadas)
                sufixo = "paginas_selecionadas"
            else:
                paginas_manter = [i for i in range(len(documento)) if i not in selecionadas]
                sufixo = "sem_paginas_selecionadas"

            if not paginas_manter:
                messagebox.showwarning("PDF sem páginas", "A operação não pode gerar um PDF vazio.", parent=parent)
                return None

            pasta = os.path.dirname(caminho)
            nome_base = os.path.splitext(os.path.basename(caminho))[0]
            destino = filedialog.asksaveasfilename(
                parent=parent,
                title="Salvar novo PDF",
                initialdir=pasta,
                initialfile=f"{nome_base}_{sufixo}.pdf",
                defaultextension=".pdf",
                filetypes=[("Arquivo PDF", "*.pdf")]
            )
            if not destino:
                return None

            destino = os.path.normpath(destino)
            if os.path.normcase(os.path.abspath(destino)) == os.path.normcase(os.path.abspath(caminho)):
                messagebox.showwarning(
                    "Escolha outro nome",
                    "Para preservar o original, salve o resultado em um arquivo diferente.",
                    parent=parent
                )
                return None

            novo_documento = fitz.open()
            for indice in paginas_manter:
                novo_documento.insert_pdf(documento, from_page=indice, to_page=indice)

            # Grava primeiro em um temporário e só depois substitui o destino escolhido.
            pasta_destino = os.path.dirname(destino) or os.getcwd()
            descritor, caminho_temporario = tempfile.mkstemp(
                prefix="pdf_editado_",
                suffix=".pdf",
                dir=pasta_destino
            )
            os.close(descritor)
            os.remove(caminho_temporario)

            novo_documento.save(caminho_temporario, garbage=4, deflate=True)
            os.replace(caminho_temporario, destino)
            caminho_temporario = None
            return destino

        except Exception as e:
            messagebox.showerror("Erro ao salvar PDF", f"Não foi possível criar o novo arquivo.\n\nDetalhe: {e}", parent=parent)
            return None
        finally:
            if novo_documento is not None:
                try:
                    novo_documento.close()
                except Exception:
                    pass
            if documento is not None:
                try:
                    documento.close()
                except Exception:
                    pass
            if caminho_temporario and os.path.exists(caminho_temporario):
                try:
                    os.remove(caminho_temporario)
                except Exception:
                    pass

    # ==============================================================================
    # RENOMEAR ARQUIVOS ABERTOS
    # ==============================================================================
    def _icone_por_extensao(self, caminho):
        extensao = os.path.splitext(caminho)[1].lower()
        if extensao == ".pdf":
            return "📄"
        if extensao in [".png", ".jpg", ".jpeg"]:
            return "🖼️"
        if extensao in [".xlsx", ".xls", ".csv"]:
            return "📊"
        if extensao == ".pptx":
            return "📽️"
        return "📝"

    def renomear_arquivo_aberto(self):
        id_aba_atual = self.notebook.select()
        dados_aba = self.abas_abertas.get(id_aba_atual)
        if not dados_aba:
            messagebox.showwarning("Nenhum arquivo aberto", "Selecione uma aba com arquivo aberto para renomear.", parent=self.janela_dialogo_ativa())
            return

        caminho_atual = os.path.normpath(dados_aba.get("id_hist", ""))
        if not caminho_atual or not os.path.isfile(caminho_atual):
            messagebox.showerror("Arquivo não encontrado", "Não foi possível localizar o arquivo para renomear.", parent=self.janela_dialogo_ativa())
            return

        nome_atual = os.path.basename(caminho_atual)
        nome_base, extensao = os.path.splitext(nome_atual)
        novo_nome = simpledialog.askstring(
            "Renomear arquivo",
            f"Digite o novo nome do arquivo (a extensão {extensao} será mantida):",
            initialvalue=nome_base,
            parent=self.janela_dialogo_ativa()
        )
        if novo_nome is None:
            return

        novo_nome = novo_nome.strip()
        if not novo_nome or novo_nome in [".", ".."]:
            messagebox.showwarning("Nome inválido", "Digite um nome válido para o arquivo.", parent=self.janela_dialogo_ativa())
            return

        caracteres_invalidos = '<>:"/\\|?*'
        if any(caractere in novo_nome for caractere in caracteres_invalidos):
            messagebox.showwarning("Nome inválido", "O nome não pode conter estes caracteres: <>:\"/\\|?*", parent=self.janela_dialogo_ativa())
            return

        nome_digitado, extensao_digitada = os.path.splitext(novo_nome)
        if extensao_digitada:
            if extensao_digitada.lower() == extensao.lower():
                novo_nome = nome_digitado
            else:
                messagebox.showwarning(
                    "Extensão preservada",
                    f"Este arquivo continuará com a extensão {extensao}. Digite apenas o novo nome, sem trocar o formato."
                , parent=self.janela_dialogo_ativa())
                return

        novo_nome = novo_nome.strip()
        if not novo_nome:
            messagebox.showwarning("Nome inválido", "Digite um nome válido para o arquivo.", parent=self.janela_dialogo_ativa())
            return

        novo_caminho = os.path.join(os.path.dirname(caminho_atual), novo_nome + extensao)
        if os.path.normcase(os.path.abspath(novo_caminho)) == os.path.normcase(os.path.abspath(caminho_atual)):
            return
        if os.path.exists(novo_caminho):
            messagebox.showwarning("Arquivo já existe", f"Já existe um arquivo com este nome:\n\n{novo_caminho}", parent=self.janela_dialogo_ativa())
            return

        try:
            os.rename(caminho_atual, novo_caminho)
        except PermissionError:
            messagebox.showerror(
                "Arquivo em uso",
                "O Windows não permitiu renomear este arquivo. Feche-o em programas externos (Excel, Word ou leitor de PDF) e tente novamente."
            , parent=self.janela_dialogo_ativa())
            return
        except OSError as e:
            messagebox.showerror("Erro ao renomear", f"Não foi possível renomear o arquivo.\n\nDetalhe: {e}", parent=self.janela_dialogo_ativa())
            return

        novo_caminho = os.path.normpath(novo_caminho)
        novo_nome_completo = os.path.basename(novo_caminho)
        caminho_antigo_normalizado = os.path.normcase(os.path.normpath(caminho_atual))

        chave_historico = None
        for chave in self.arquivos_processados:
            try:
                if os.path.normcase(os.path.normpath(chave)) == caminho_antigo_normalizado:
                    chave_historico = chave
                    break
            except Exception:
                continue

        if chave_historico is not None:
            dados_historico = self.arquivos_processados.pop(chave_historico)
        else:
            dados_historico = {"status": "Em andamento"}

        dados_historico["nome"] = novo_nome_completo
        dados_historico["pasta"] = self.obter_nome_pasta(novo_caminho)
        self.arquivos_processados[novo_caminho] = dados_historico
        self.registrar_evento_historico(
            novo_caminho,
            "Arquivo renomeado",
            f"Nome anterior: {nome_atual} | Novo nome: {novo_nome_completo}"
        )

        novo_titulo = f"{self._icone_por_extensao(novo_caminho)} {novo_nome_completo[:12]}..."
        for widget_id, dados in self.abas_abertas.items():
            caminho_aba = dados.get("id_hist", "")
            if caminho_aba and os.path.normcase(os.path.normpath(caminho_aba)) == caminho_antigo_normalizado:
                dados["id_hist"] = novo_caminho
                dados["nome"] = novo_nome_completo
                dados["pasta"] = self.obter_nome_pasta(novo_caminho)
                try:
                    self.notebook.tab(widget_id, text=novo_titulo)
                except tk.TclError:
                    pass

        if self.id_historico_atual and os.path.normcase(os.path.normpath(self.id_historico_atual)) == caminho_antigo_normalizado:
            self.id_historico_atual = novo_caminho
            self.nome_arquivo_atual = novo_nome_completo
            self.campo_unidade.delete(0, tk.END)
            self.campo_unidade.insert(0, os.path.splitext(novo_nome_completo)[0].upper())
            self.lbl_foco.config(text=f"Arquivo renomeado: {novo_nome_completo}", fg="#27ae60")

        self.salvar_historico()
        try:
            self.atualizar_treeview_historico()
        except Exception:
            pass

        messagebox.showinfo("Arquivo renomeado", f"O arquivo foi renomeado com sucesso:\n\n{novo_caminho}", parent=self.janela_dialogo_ativa())

    # ==============================================================================
    # OBTENÇÃO DINÂMICA DO NOME DA PASTA E ABERTURA DE ARQUIVOS
    # ==============================================================================
    def obter_nome_pasta(self, caminho):
        try:
            caminho_norm = os.path.normpath(caminho)
            dir_path = os.path.dirname(caminho_norm)
            parent = os.path.basename(dir_path)
            grandparent = os.path.basename(os.path.dirname(dir_path))
            
            if grandparent and not grandparent.endswith(':') and grandparent not in ['\\', '/', '']:
                return f"{grandparent} / {parent}"
            return parent or "Raiz"
        except:
            return "Raiz"

    def carregar_arquivo(self):
        caminho = filedialog.askopenfilename(title="Selecione o Arquivo", filetypes=[("Arquivos Suportados", "*.pdf *.docx *.doc *.pptx *.xlsx *.xls *.csv *.png *.jpg *.jpeg")], parent=self.janela_dialogo_ativa())
        if caminho:
            self.abrir_arquivo_por_caminho(caminho)
            self.app_notebook.select(self.workspace_page)

    def abrir_arquivo_por_caminho(self, caminho):
        caminho_windows = os.path.normpath(caminho)
        
        for widget_id, dados in self.abas_abertas.items():
            if dados.get("id_hist") == caminho_windows:
                try:
                    self.notebook.select(widget_id)
                    if dados.get("tipo") == "externo":
                        try:
                            os.startfile(caminho_windows)
                        except Exception:
                            import subprocess
                            subprocess.Popen(['start', '', f'"{caminho_windows}"'], shell=True)
                        self.root.lower()
                    else:
                        self.root.lift()
                    return
                except: pass

        extensao = caminho_windows.split('.')[-1].lower()
        nome_arquivo = os.path.basename(caminho_windows)
        pasta_pai = self.obter_nome_pasta(caminho_windows)
        
        id_hist = caminho_windows 
        nova_aba = tk.Frame(self.notebook, bg="#f3f6fa")
        self.poly_coords = [] 

        # Barra de ações do arquivo: os comandos são opcionais e não interferem na extração.
        frame_acoes = tk.Frame(nova_aba, bg="#e8edf4", padx=10, pady=5)
        frame_acoes.pack(fill=tk.X, side=tk.TOP)
        tk.Label(
            frame_acoes,
            text="AÇÕES DO ARQUIVO",
            bg="#e8edf4",
            fg="#344054",
            font=("Segoe UI", 8, "bold")
        ).pack(side=tk.LEFT)
        tk.Button(
            frame_acoes,
            text="✏️ Renomear arquivo",
            bg="#607d8b",
            fg="white",
            activebackground="#455a64",
            activeforeground="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=4,
            command=self.renomear_arquivo_aberto
        ).pack(side=tk.RIGHT, padx=3)
        
        try:
            if id_hist in self.arquivos_processados:
                status_arq = self.arquivos_processados[id_hist]["status"]
                messagebox.showinfo("Arquivo Já Aberto", f"Você já abriu este arquivo anteriormente!\n\nArquivo: {nome_arquivo}\nStatus atual: {status_arq.upper()}", parent=self.janela_dialogo_ativa())

            if extensao in ['xlsx', 'xls', 'csv', 'doc']:
                lbl_instrucoes = tk.Label(nova_aba, 
                    text=f"📊 ARQUIVO ABERTO EXTERNAMENTE!\n\n"
                         "Deixe a janela do Excel ou Word visível, selecione o texto desejado\n"
                         "e depois use os botões de 'PUXAR' aqui no painel da direita.", 
                    font=("Segoe UI", 11, "bold"), bg="#ecf0f1", fg="#2c3e50")
                lbl_instrucoes.pack(expand=True)
                
                try: os.startfile(caminho_windows)
                except:
                    import subprocess
                    subprocess.Popen(['start', '', f'"{caminho_windows}"'], shell=True)
                    
                icone = "📊" if extensao.startswith('xls') or extensao == 'csv' else "📝"
                self.notebook.add(nova_aba, text=f"{icone} {nome_arquivo[:15]}...")
                self.notebook.select(nova_aba)
                self.abas_abertas[nova_aba._w] = {"tipo": "externo", "nome": nome_arquivo, "id_hist": id_hist, "pasta": pasta_pai, "widget": None}

            elif extensao in ['pdf', 'png', 'jpg', 'jpeg']:
                # Controles de zoom para PDFs e imagens, disponíveis na própria barra do arquivo.
                tk.Button(
                    frame_acoes,
                    text="＋",
                    bg="#1d4ed8",
                    fg="white",
                    activebackground="#1e40af",
                    activeforeground="white",
                    relief=tk.FLAT,
                    font=("Segoe UI", 11, "bold"),
                    width=3,
                    command=lambda: self.ajustar_zoom_arquivo(1.2)
                ).pack(side=tk.RIGHT, padx=2)
                tk.Button(
                    frame_acoes,
                    text="－",
                    bg="#1d4ed8",
                    fg="white",
                    activebackground="#1e40af",
                    activeforeground="white",
                    relief=tk.FLAT,
                    font=("Segoe UI", 11, "bold"),
                    width=3,
                    command=lambda: self.ajustar_zoom_arquivo(1/1.2)
                ).pack(side=tk.RIGHT, padx=2)
                tk.Button(
                    frame_acoes,
                    text="100%",
                    bg="#dbeafe",
                    fg="#1e40af",
                    activebackground="#bfdbfe",
                    relief=tk.FLAT,
                    font=("Segoe UI", 9, "bold"),
                    padx=8,
                    command=lambda: self.definir_zoom_arquivo(1.0)
                ).pack(side=tk.RIGHT, padx=2)

                if extensao == 'pdf':
                    tk.Button(
                        frame_acoes,
                        text="🗂️ Gerenciar páginas",
                        bg="#2980b9",
                        fg="white",
                        activebackground="#1f618d",
                        activeforeground="white",
                        relief=tk.FLAT,
                        font=("Segoe UI", 9, "bold"),
                        padx=10,
                        pady=4,
                        command=self.gerenciar_paginas_pdf
                    ).pack(side=tk.RIGHT, padx=3)

                paned_pdf = ttk.PanedWindow(nova_aba, orient=tk.VERTICAL)
                paned_pdf.pack(fill=tk.BOTH, expand=True)
                
                frame_pdf_imagem = tk.Frame(paned_pdf)
                paned_pdf.add(frame_pdf_imagem, weight=6) 
                canvas_pdf = self.criar_canvas_scroll(frame_pdf_imagem)
                
                canvas_pdf.bind("<Enter>", lambda e, c=canvas_pdf: c.focus_set())
                canvas_pdf.bind("<MouseWheel>", lambda e, c=canvas_pdf: c.yview_scroll(int(-1*(e.delta/120)), "units"))
                
                frame_pdf_texto = tk.LabelFrame(paned_pdf, text="Texto Backup", font=("Segoe UI", 8))
                paned_pdf.add(frame_pdf_texto, weight=1) 
                caixa_texto = scrolledtext.ScrolledText(frame_pdf_texto, wrap=tk.WORD, font=("Segoe UI", 9), bg="#ffffff", fg="#2c3e50")
                caixa_texto.pack(fill=tk.BOTH, expand=True)
                
                icone = "📄"
                if extensao in ['png', 'jpg', 'jpeg']: icone = "🖼️"
                
                if HAS_PDF_VISION:
                    images = []
                    total_h = 0
                    max_w = 0
                    self.lbl_foco.config(text="Renderizando em alta qualidade...", fg="#f39c12")
                    self.root.update()
                    
                    if extensao == 'pdf':
                        doc = fitz.open(caminho_windows)
                        for i in range(len(doc)):
                            texto_pag = doc.load_page(i).get_text("text").strip()
                            if len(texto_pag) < 15:
                                caixa_texto.insert(tk.END, f"\n[Pág {i+1}] Desenhe o polígono contornando a inclinação do texto e clique em PUXAR NOVO na direita.\n")
                            elif texto_pag: 
                                caixa_texto.insert(tk.END, f"\n--- PÁGINA {i+1} ---\n" + texto_pag + "\n")
                                
                            pix = doc.load_page(i).get_pixmap(matrix=fitz.Matrix(1.5, 1.5))
                            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                            images.append(img)
                            total_h += img.height + 10
                            if img.width > max_w: max_w = img.width
                        doc.close()
                    else:
                        img = Image.open(caminho_windows)
                        caixa_texto.insert(tk.END, f"\nIMAGEM DETECTADA! Desenhe o polígono na imagem.\n")
                        if img.width > 2000:
                            ratio = 2000 / img.width
                            img = img.resize((int(img.width * ratio), int(img.height * ratio)), Image.LANCZOS)
                        images.append(img)
                        total_h += img.height
                        max_w = img.width
                        
                    if images:
                        comp = Image.new('RGB', (max_w, total_h), "#bdc3c7")
                        y_off = 0
                        for img in images:
                            x_off = (max_w - img.width) // 2
                            comp.paste(img, (x_off, y_off))
                            y_off += img.height + 10
                            
                        img_tk = ImageTk.PhotoImage(comp)
                        canvas_pdf.create_image(0, 0, anchor=tk.NW, image=img_tk)
                        canvas_pdf.config(scrollregion=canvas_pdf.bbox(tk.ALL))
                        canvas_pdf.image = img_tk  
                        
                        canvas_pdf.bind("<Motion>", lambda e, c=canvas_pdf: self.no_mouse_hover(e, c))
                        canvas_pdf.bind("<ButtonPress-1>", lambda e, c=canvas_pdf: self.iniciar_selecao(e, c))
                        canvas_pdf.bind("<B1-Motion>", lambda e, c=canvas_pdf: self.arrastar_selecao(e, c))
                        canvas_pdf.bind("<ButtonRelease-1>", lambda e, c=canvas_pdf: self.finalizar_selecao(e, c))

                    self.notebook.add(nova_aba, text=f"{icone} {nome_arquivo[:12]}...")
                    self.notebook.select(nova_aba)
                    self.abas_abertas[nova_aba._w] = {
                        "tipo": "pdf_imagem", 
                        "nome": nome_arquivo, 
                        "id_hist": id_hist, 
                        "pasta": pasta_pai,
                        "widget": caixa_texto,
                        "canvas": canvas_pdf,
                        "pil_image": comp if images else None,
                        "pil_image_base": comp.copy() if images else None,
                        "zoom": 1.0
                    }
                else:
                    caixa_texto.insert(tk.END, "PyMuPDF não instalado.")

            elif extensao in ['docx', 'pptx']:
                caixa_texto = scrolledtext.ScrolledText(nova_aba, wrap=tk.WORD, font=("Segoe UI", 12), bg="#ffffff", fg="#2c3e50", padx=30, pady=20)
                caixa_texto.pack(fill=tk.BOTH, expand=True)
                
                if extensao == 'docx':
                    icone = "📝"
                    if not HAS_DOCX:
                        caixa_texto.insert(tk.END, "⚠️ ATENÇÃO: O leitor interno do Word não está instalado no seu computador.\n\npip install python-docx")
                    else:
                        try:
                            doc = docx.Document(caminho_windows)
                            leu_algo = False
                            
                            caixa_texto.insert(tk.END, "--- TEXTO DO DOCUMENTO ---\n\n")
                            for p in doc.paragraphs:
                                if p.text.strip(): 
                                    caixa_texto.insert(tk.END, p.text + "\n\n")
                                    leu_algo = True
                            
                            if doc.tables:
                                caixa_texto.insert(tk.END, "\n\n--- DADOS ENCONTRADOS EM TABELAS ---\n\n")
                                for table in doc.tables:
                                    for row in table.rows:
                                        linha_dados = []
                                        for cell in row.cells:
                                            txt = cell.text.strip().replace('\n', ' ')
                                            if txt and txt not in linha_dados: 
                                                linha_dados.append(txt)
                                        if linha_dados:
                                            caixa_texto.insert(tk.END, " | ".join(linha_dados) + "\n")
                                            leu_algo = True
                                    caixa_texto.insert(tk.END, "\n")
                                    
                            if not leu_algo:
                                caixa_texto.insert(tk.END, "⚠️ O arquivo abriu, mas o aplicativo não encontrou textos.")
                                
                        except Exception as e:
                            caixa_texto.insert(tk.END, f"⚠️ Erro ao tentar ler o arquivo Word nativamente.\n\nDetalhe: {e}")
                else:
                    icone = "📽️"
                    if not HAS_PPTX:
                        caixa_texto.insert(tk.END, "⚠️ ATENÇÃO: O leitor do PowerPoint não está instalado.\n\npip install python-pptx")
                    else:
                        try:
                            prs = pptx.Presentation(caminho_windows)
                            for i, slide in enumerate(prs.slides):
                                caixa_texto.insert(tk.END, f" 🖥️ SLIDE {i+1} ---\n")
                                for shape in slide.shapes:
                                    if hasattr(shape, "text") and shape.text.strip():
                                        caixa_texto.insert(tk.END, shape.text + "\n")
                                caixa_texto.insert(tk.END, "\n\n")
                        except Exception as e:
                            caixa_texto.insert(tk.END, f"⚠️ Erro ao ler PowerPoint: {e}")

                self.notebook.add(nova_aba, text=f"{icone} {nome_arquivo[:12]}...")
                self.notebook.select(nova_aba)
                self.abas_abertas[nova_aba._w] = {"tipo": "texto", "nome": nome_arquivo, "id_hist": id_hist, "pasta": pasta_pai, "widget": caixa_texto}

            self.campo_unidade.delete(0, tk.END)
            self.campo_unidade.insert(0, os.path.splitext(nome_arquivo)[0].upper())

            if id_hist in self.arquivos_processados:
                self.registrar_evento_historico(
                    id_hist,
                    "Arquivo aberto para análise",
                    "O arquivo foi aberto novamente no Estúdio."
                )
                status_arq = self.arquivos_processados[id_hist]["status"]
                if status_arq == "Concluído": self.lbl_foco.config(text=f"✅ {nome_arquivo} (Já Concluído)", fg="#27ae60")
                elif status_arq == "Parei nesse": self.lbl_foco.config(text=f"🛑 Retomando: {nome_arquivo} (Parei neste)", fg="#c0392b")
                elif status_arq == "Não encontrado": self.lbl_foco.config(text=f"⚠️ Revisando: {nome_arquivo} (Não Encontrado)", fg="#8e44ad")
                elif status_arq == "Indecifrável": self.lbl_foco.config(text=f"⚠️ Revisando: {nome_arquivo} (Indecifrável)", fg="#7f8c8d")
                else: self.lbl_foco.config(text=f"⏳ Lendo: {nome_arquivo}", fg="#f39c12")
            else:
                self.lbl_foco.config(text=f"Lendo: {nome_arquivo}", fg="#2980b9")
                self.adicionar_ao_historico(id_hist, nome_arquivo, pasta_pai)
                
            if extensao in ['xlsx', 'xls', 'csv', 'doc']:
                self.root.lower()
            else:
                self.root.lift()

        except Exception as e:
            messagebox.showerror("Erro de Carregamento", f"Falha ao abrir o arquivo:\n{e}", parent=self.janela_dialogo_ativa())

    # ==============================================================================
    # EXTRATOR OCR COM ALINHAMENTO E SUPORTE A WORD EXTERNO (WIN32COM)
    # ==============================================================================
    def _obter_texto_foco(self):
        id_aba_atual = self.notebook.select()
        if not id_aba_atual: return ""
        dados_aba = self.abas_abertas.get(id_aba_atual)
        if not dados_aba: return ""

        if dados_aba["tipo"] == "externo":
            try:
                import win32com.client
                try:
                    excel = win32com.client.GetActiveObject("Excel.Application")
                    val = excel.ActiveCell.Value
                    if val is not None: return str(val).strip()
                except: pass
                
                try:
                    word = win32com.client.GetActiveObject("Word.Application")
                    val = word.Selection.Text
                    if val and val.strip(): return str(val).strip()
                except: pass
                
                return ""
            except: return ""
        
        elif dados_aba["tipo"] == "pdf_imagem":
            if len(self.poly_coords) == 8:
                try:
                    self.lbl_foco.config(text="Corrigindo inclinação e analisando texto...", fg="#f39c12")
                    self.root.update()
                    img_completa = dados_aba["pil_image"]
                    # As coordenadas do polígono estão no tamanho exibido no Canvas;
                    # convertemos para a imagem-base antes de recortar para o OCR.
                    fator_zoom = max(0.4, min(3.0, float(dados_aba.get("zoom", 1.0))))
                    coords_base = [coord / fator_zoom for coord in self.poly_coords]
                    xs = coords_base[0::2]
                    ys = coords_base[1::2]
                    left, top = min(xs), min(ys)
                    right, bottom = max(xs), max(ys)
                    
                    if abs(right - left) < 10 or abs(bottom - top) < 10: return ""
                    crop_img = img_completa.crop((left, top, right, bottom))
                    mask = Image.new('L', crop_img.size, 0)
                    poly_shifted = [(coords_base[i] - left, coords_base[i+1] - top) for i in range(0, 8, 2)]
                    ImageDraw.Draw(mask).polygon(poly_shifted, outline=255, fill=255)
                    white_bg = Image.new('RGB', crop_img.size, (255, 255, 255))
                    masked_img = Image.composite(crop_img, white_bg, mask)
                    
                    dx = coords_base[2] - coords_base[0]
                    dy = coords_base[3] - coords_base[1]
                    angle = math.degrees(math.atan2(dy, dx))
                    
                    rotated_img = masked_img.rotate(angle, fillcolor=(255,255,255), expand=True)
                    final_img = rotated_img.convert('L')
                    
                    texto_bruto = pytesseract.image_to_string(final_img, lang='por', config='--psm 6')
                    linhas = texto_bruto.split('\n')
                    linhas_limpas = [l.strip() for l in linhas if l.strip()]
                    texto_perfeito = " ".join(linhas_limpas)
                    
                    self.lbl_foco.config(text="Extração Direta Concluída!", fg="#27ae60")
                    return texto_perfeito
                except Exception as e:
                    messagebox.showerror("Erro OCR", f"Erro no Tesseract:\n{e}", parent=self.janela_dialogo_ativa())
                    return ""
            
            try: return dados_aba["widget"].selection_get().strip()
            except: 
                messagebox.showwarning("Aviso", "Desenhe o polígono em volta do texto inclinado antes de puxar.", parent=self.janela_dialogo_ativa())
                return ""

        elif dados_aba["tipo"] == "texto":
            try: return dados_aba["widget"].selection_get().strip()
            except tk.TclError:
                messagebox.showwarning("Seleção Vazia", "Selecione o texto na caixa da esquerda antes de puxar.", parent=self.janela_dialogo_ativa())
                return ""

    def puxar_para_simples(self, widget_destino):
        texto = self._obter_texto_foco()
        if not texto: return
        widget_destino.delete(0, tk.END)
        widget_destino.insert(0, texto)

    def puxar_para_texto_longo(self, widget_destino, limpar_antes):
        texto = self._obter_texto_foco()
        if not texto: return
        
        if limpar_antes:
            widget_destino.delete(1.0, tk.END)
            widget_destino.insert(tk.END, f"• {texto}")
        else:
            atual = widget_destino.get(1.0, tk.END).strip()
            if os.linesep in atual or atual: widget_destino.insert(tk.END, f"\n• {texto}")
            else: widget_destino.insert(tk.END, f"• {texto}")

    def ao_trocar_aba(self, event):
        id_aba_atual = self.notebook.select()
        if self.poly_coords:
            for dados in self.abas_abertas.values():
                if "canvas" in dados:
                    try: 
                        dados["canvas"].delete("poly")
                        dados["canvas"].delete("handle")
                    except: pass
            self.poly_coords = []
            
        if id_aba_atual in self.abas_abertas:
            dados = self.abas_abertas[id_aba_atual]
            self.nome_arquivo_atual = dados["nome"]
            self.id_historico_atual = dados["id_hist"]
            self.lbl_foco.config(text=f"Arquivo ativo: {self.nome_arquivo_atual}", fg="#2874a6")
            if self.btn_fechar_aba and self.btn_fechar_aba.winfo_exists():
                self.btn_fechar_aba.config(state=tk.NORMAL)
            self.campo_unidade.delete(0, tk.END)
            self.campo_unidade.insert(0, os.path.splitext(self.nome_arquivo_atual)[0].upper())
            self.ultimo_indice_busca = "1.0"
        else:
            self.nome_arquivo_atual = ""
            self.id_historico_atual = ""
            self.lbl_foco.config(text="Nenhum documento aberto. Selecione um arquivo no Painel de trabalho.", fg="#64748b")
            if self.btn_fechar_aba and self.btn_fechar_aba.winfo_exists():
                self.btn_fechar_aba.config(state=tk.DISABLED)

    def fechar_aba_atual(self):
        id_aba_atual = self.notebook.select()
        if not id_aba_atual:
            return
        self.notebook.forget(id_aba_atual)
        self.abas_abertas.pop(id_aba_atual, None)
        self.limpar_busca()
        self.root.after_idle(lambda: self.ao_trocar_aba(None))

    def _redesenhar_arquivo_com_zoom(self, dados):
        """Redimensiona a imagem base sem acumular perda de qualidade."""
        canvas = dados.get("canvas")
        imagem_base = dados.get("pil_image_base") or dados.get("pil_image")
        if not canvas or imagem_base is None:
            return

        zoom = max(0.4, min(3.0, float(dados.get("zoom", 1.0))))
        dados["zoom"] = zoom
        largura = max(1, int(imagem_base.width * zoom))
        altura = max(1, int(imagem_base.height * zoom))
        try:
            filtro = Image.Resampling.LANCZOS
        except AttributeError:
            filtro = Image.LANCZOS
        imagem_exibida = imagem_base.resize((largura, altura), filtro)
        imagem_tk = ImageTk.PhotoImage(imagem_exibida)
        canvas.delete("all")
        canvas.create_image(0, 0, anchor=tk.NW, image=imagem_tk)
        canvas.image = imagem_tk
        canvas.config(scrollregion=(0, 0, largura, altura))
        # A seleção é reiniciada para manter as coordenadas corretas após o zoom.
        self.poly_coords = []

    def _dados_arquivo_ativo_para_zoom(self):
        aba = self.notebook.select()
        if not aba:
            return None
        return self.abas_abertas.get(aba)

    def ajustar_zoom_arquivo(self, fator):
        dados = self._dados_arquivo_ativo_para_zoom()
        if not dados or dados.get("tipo") != "pdf_imagem":
            return
        dados["zoom"] = max(0.4, min(3.0, float(dados.get("zoom", 1.0)) * fator))
        self._redesenhar_arquivo_com_zoom(dados)

    def definir_zoom_arquivo(self, valor):
        dados = self._dados_arquivo_ativo_para_zoom()
        if not dados or dados.get("tipo") != "pdf_imagem":
            return
        dados["zoom"] = valor
        self._redesenhar_arquivo_com_zoom(dados)

    def criar_canvas_scroll(self, pai):
        scroll_y = tk.Scrollbar(pai)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x = tk.Scrollbar(pai, orient=tk.HORIZONTAL)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        canvas = tk.Canvas(pai, bg="#f8fafc", yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        canvas.pack(fill=tk.BOTH, expand=True)
        scroll_y.config(command=canvas.yview)
        scroll_x.config(command=canvas.xview)
        return canvas

    def criar_campo_simples(self, pai, texto_label):
        frame = tk.Frame(pai, bg="white")
        frame.pack(fill=tk.X, pady=(3, 5))
        frame_topo = tk.Frame(frame, bg="white")
        frame_topo.pack(fill=tk.X)

        tk.Label(frame_topo, text=texto_label, font=("Segoe UI", 9, "bold"),
                 bg="white", fg="#344054").pack(side=tk.LEFT)

        tk.Button(
            frame_topo, text="Colar", bg="#64748b", fg="white",
            activebackground="#475569", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=2,
            command=lambda: self.colar_para_simples(entrada)
        ).pack(side=tk.RIGHT, padx=(3, 0))

        tk.Button(
            frame_topo, text="Puxar", bg="#2874a6", fg="white",
            activebackground="#1d5d85", relief=tk.FLAT,
            font=("Segoe UI", 8, "bold"), padx=8, pady=2,
            command=lambda: self.puxar_para_simples(entrada)
        ).pack(side=tk.RIGHT, padx=3)

        entrada = tk.Entry(
            frame, font=("Segoe UI", 10), relief=tk.SOLID, bd=1,
            bg="white", fg="#243447", insertbackground="#243447"
        )
        entrada.pack(fill=tk.X, pady=(3, 0), ipady=3)
        return entrada

    def _ler_area_transferencia(self):
        try:
            import win32clipboard
            win32clipboard.OpenClipboard()
            try: texto = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
            except: texto = win32clipboard.GetClipboardData(win32clipboard.CF_TEXT).decode('utf-8', errors='ignore')
            win32clipboard.CloseClipboard()
            return texto
        except Exception:
            try: return self.root.clipboard_get()
            except: return ""

    def colar_para_simples(self, widget_destino):
        texto = self._ler_area_transferencia().strip()
        if texto:
            widget_destino.delete(0, tk.END)
            widget_destino.insert(0, texto)

    def colar_para_texto_longo(self, widget_destino):
        texto = self._ler_area_transferencia().strip()
        if texto:
            texto_limpo = texto.replace('\n', ' ') 
            atual = widget_destino.get(1.0, tk.END).strip()
            if os.linesep in atual or atual: widget_destino.insert(tk.END, f"\n• {texto_limpo}")
            else: widget_destino.insert(tk.END, f"• {texto_limpo}")

    def limpar_campos(self):
        self.campo_unidade.delete(0, tk.END)
        self.campo_assunto.delete(1.0, tk.END)
        self.campo_resolucao.delete(1.0, tk.END)
        self.campo_quem.delete(0, tk.END)
        self.campo_quem.insert(0, "DAS")
        self.sair_modo_edicao() 

    # ==============================================================================
    # 📡 RADAR ANTI-DUPLICATAS E SALVAMENTO SEGURO
    # ==============================================================================
    def salvar_registro(self):
        mes = self.campo_mes.get().strip()
        unidade = self.campo_unidade.get().strip()
        quem = self.campo_quem.get().strip()
        assunto = self.campo_assunto.get(1.0, tk.END).strip()
        resolucao = self.campo_resolucao.get(1.0, tk.END).strip()
        
        if not assunto and not resolucao:
            messagebox.showwarning("Aviso", "Preencha o Assunto ou a Resolução antes de guardar!", parent=self.janela_dialogo_ativa())
            return

        if self.linha_em_edicao is not None:
            self.executar_salvamento()
            return

        arq = self.entry_arquivo_saida.get().strip()
        aba = self.entry_aba.get().strip()
        if not arq.endswith('.xlsx'): arq += '.xlsx'
        if not aba: aba = "Geral"

        possiveis_duplicatas = []
        try:
            if os.path.exists(arq):
                wb = load_workbook(arq, data_only=True)
                if aba in wb.sheetnames:
                    ws = wb[aba]
                    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
                        if i == 1 or not any(row): continue
                        
                        mes_plan = str(row[0]) if len(row)>0 and row[0] is not None else ""
                        unid_plan = str(row[1]) if len(row)>1 and row[1] is not None else ""
                        quem_plan = str(row[2]) if len(row)>2 and row[2] is not None else ""
                        assunto_plan = str(row[3]) if len(row)>3 and row[3] is not None else ""
                        resol_plan = str(row[4]) if len(row)>4 and row[4] is not None else ""
                        
                        sim_assunto = 0
                        if assunto and assunto_plan:
                            sim_assunto = difflib.SequenceMatcher(None, assunto.lower(), assunto_plan.lower()).ratio()
                        
                        is_dup = False
                        if unidade and unid_plan and unidade.lower() == unid_plan.lower() and mes.lower() == mes_plan.lower() and quem.lower() == quem_plan.lower():
                            is_dup = True
                        if sim_assunto > 0.70:
                            is_dup = True
                            
                        if is_dup:
                            possiveis_duplicatas.append((i, mes_plan, unid_plan, quem_plan, assunto_plan, resol_plan, sim_assunto))
        except Exception: pass

        if possiveis_duplicatas:
            possiveis_duplicatas.sort(key=lambda x: x[6], reverse=True)
            melhor_match = possiveis_duplicatas[0]
            self.mostrar_alerta_duplicata(melhor_match)
        else:
            self.executar_salvamento()

    def mostrar_alerta_duplicata(self, dados_match):
        linha, mes_p, unid_p, quem_p, assunto_p, resol_p, sim = dados_match
        
        janela_aviso = tk.Toplevel(self.root)
        janela_aviso.title("⚠️ Atenção: Possível Reclamação Duplicada!")
        janela_aviso.geometry("680x380")
        
        tk.Label(janela_aviso, text="🚨 Encontramos uma reclamação parecida já salva na planilha!", font=("Segoe UI", 12, "bold"), fg="#c0392b").pack(pady=10)
        
        frame_info = tk.LabelFrame(janela_aviso, text=f" Dados Salvos na Planilha (Linha {linha}) ", font=("Segoe UI", 10, "bold"), padx=10, pady=10)
        frame_info.pack(fill=tk.BOTH, expand=True, padx=20, pady=5)
        
        tk.Label(frame_info, text=f"Unidade: {unid_p} | Quem: {quem_p} | Mês: {mes_p}", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        texto_assunto = assunto_p[:150] + "..." if len(assunto_p) > 150 else assunto_p
        tk.Label(frame_info, text=f"Assunto Original:\n{texto_assunto}", font=("Segoe UI", 10), wraplength=600, justify=tk.LEFT).pack(anchor="w", pady=5)
        
        tk.Label(janela_aviso, text="O que você deseja fazer com o que acabou de digitar?", font=("Segoe UI", 10, "bold")).pack(pady=(10, 5))
        
        frame_botoes = tk.Frame(janela_aviso)
        frame_botoes.pack(pady=5)
        
        def acao_mesclar():
            texto_atual_assunto = self.campo_assunto.get(1.0, tk.END).strip()
            texto_atual_resol = self.campo_resolucao.get(1.0, tk.END).strip()
            texto_clipboard = ""
            if texto_atual_assunto: texto_clipboard += f"COMPLEMENTO DE ASSUNTO:\n{texto_atual_assunto}\n\n"
            if texto_atual_resol: texto_clipboard += f"NOVA RESOLUÇÃO:\n{texto_atual_resol}"
            
            if texto_clipboard:
                self.root.clipboard_clear()
                self.root.clipboard_append(texto_clipboard)
                messagebox.showinfo("Texto Copiado!", "O texto que você digitou nas caixas foi salvo na sua Área de Transferência!\n\nA linha antiga foi carregada para a tela. Agora é só você clicar no botão roxo '➕ JUNTAR' para colar a sua novidade sem apagar o que já estava lá.", parent=self.janela_dialogo_ativa())
            
            self.entrar_modo_edicao(dados_match[:6]) 
            janela_aviso.destroy()
            
        def acao_salvar_nova():
            janela_aviso.destroy()
            self.executar_salvamento()
            
        def acao_cancelar():
            janela_aviso.destroy()
            
        tk.Button(frame_botoes, text="✏️ Mesclar / Carregar Linha Antiga", bg="#27ae60", fg="white", font=("Segoe UI", 9, "bold"), command=acao_mesclar).pack(side=tk.LEFT, padx=10)
        tk.Button(frame_botoes, text="💾 Ignorar e Salvar como Nova", bg="#e67e22", fg="white", font=("Segoe UI", 9, "bold"), command=acao_salvar_nova).pack(side=tk.LEFT, padx=10)
        tk.Button(frame_botoes, text="❌ Cancelar", bg="#7f8c8d", fg="white", font=("Segoe UI", 9, "bold"), command=acao_cancelar).pack(side=tk.LEFT, padx=10)

        self.exibir_janela_secundaria(janela_aviso)

    def executar_salvamento(self):
        self.salvar_config() 
        arq = self.entry_arquivo_saida.get().strip()
        if not arq.endswith('.xlsx'): arq += '.xlsx'
        aba = self.entry_aba.get().strip()
        if not aba: aba = "Geral"

        mes = self.campo_mes.get().strip()
        unidade = self.campo_unidade.get().strip()
        quem = self.campo_quem.get().strip()
        assunto = self.campo_assunto.get(1.0, tk.END).strip()
        resolucao = self.campo_resolucao.get(1.0, tk.END).strip()

        if self.linha_em_edicao is not None:
            try:
                wb = load_workbook(arq)
                ws = wb[aba]
                
                ws.cell(row=self.linha_em_edicao, column=1, value=mes)
                ws.cell(row=self.linha_em_edicao, column=2, value=unidade)
                ws.cell(row=self.linha_em_edicao, column=3, value=quem)
                ws.cell(row=self.linha_em_edicao, column=4, value=assunto)
                ws.cell(row=self.linha_em_edicao, column=5, value=resolucao)
                
                estilo_alinhamento = Alignment(horizontal='center', vertical='center', wrap_text=True)
                for col in range(1, 7):
                    ws.cell(row=self.linha_em_edicao, column=col).alignment = estilo_alinhamento
                
                wb.save(arq)
                
                if self.id_historico_atual and self.id_historico_atual in self.arquivos_processados:
                    self.atualizar_status_arquivo(
                        self.id_historico_atual,
                        "Concluído",
                        detalhes=f"Linha {self.linha_em_edicao} atualizada na aba '{aba}' da planilha Master."
                    )
                messagebox.showinfo("Sucesso", f"✅ Linha {self.linha_em_edicao} atualizada com sucesso na Aba '{aba}'!", parent=self.janela_dialogo_ativa())
                self.sair_modo_edicao() 
                
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao atualizar linha.\nVerifique se a planilha '{arq}' está fechada no Excel.\n\nDetalhes: {e}", parent=self.janela_dialogo_ativa())
            return

        novo_reg = pd.DataFrame([{"MÊS": mes, "UNIDADE": unidade, "QUEM": quem, "ASSUNTO DA RECLAMAÇÃO": assunto, "RESOLUÇÃO DA RECLAMAÇÃO": resolucao, "TAG": ""}])
        try:
            if os.path.exists(arq):
                with pd.ExcelWriter(arq, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                    if aba in writer.book.sheetnames:
                        ultima_linha = writer.book[aba].max_row
                        novo_reg.to_excel(writer, sheet_name=aba, startrow=ultima_linha, index=False, header=False)
                    else:
                        novo_reg.to_excel(writer, sheet_name=aba, index=False)
            else:
                with pd.ExcelWriter(arq, engine='openpyxl') as writer:
                    novo_reg.to_excel(writer, sheet_name=aba, index=False)
            
            try:
                with pd.ExcelWriter(arq, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                    ws = writer.book[aba]
                    estilo_alinhamento = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    for row in ws.iter_rows():
                        for cell in row: cell.alignment = estilo_alinhamento
                    ws.column_dimensions['A'].width = 15  
                    ws.column_dimensions['B'].width = 25  
                    ws.column_dimensions['C'].width = 25  
                    ws.column_dimensions['D'].width = 45  
                    ws.column_dimensions['E'].width = 45  
                    ws.column_dimensions['F'].width = 15  
            except: pass
            
            if self.id_historico_atual:
                if self.id_historico_atual in self.arquivos_processados:
                    self.atualizar_status_arquivo(
                        self.id_historico_atual,
                        "Concluído",
                        detalhes=f"Nova devolutiva registrada na aba '{aba}' da planilha Master."
                    )
                    self.lbl_foco.config(text=f"✅ Salvo e Concluído!", fg="#27ae60")
            messagebox.showinfo("Sucesso", f"✅ Nova reclamação salva na Aba '{aba}'!", parent=self.janela_dialogo_ativa())
            self.campo_assunto.delete(1.0, tk.END)
            self.campo_resolucao.delete(1.0, tk.END)
            
        except PermissionError:
            messagebox.showerror("Erro", f"A planilha Master '{arq}' está aberta no Excel.\nFeche a Master para poder salvar.", parent=self.janela_dialogo_ativa())
    # ==============================================================================
    # HISTÓRICO EM ÁRVORE SINCRONIZADO COM ABERTURA DIRETA
    # ==============================================================================
    def carregar_config(self):
        if os.path.exists(self.arquivo_config):
            try:
                with open(self.arquivo_config, 'r', encoding='utf-8') as f:
                    dados = json.load(f)
                    self.caminho_master = dados.get("master", "Base_Reclamacoes.xlsx")
                    self.aba_padrao = dados.get("aba", "2024")
            except: pass

    def salvar_config(self):
        dados = {"master": self.entry_arquivo_saida.get().strip(), "aba": self.entry_aba.get().strip()}
        try:
            with open(self.arquivo_config, 'w', encoding='utf-8') as f: json.dump(dados, f)
        except: pass

    def escolher_master(self):
        caminho = filedialog.asksaveasfilename(title="Selecione a Planilha Master", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], initialfile=os.path.basename(self.caminho_master), parent=self.janela_dialogo_ativa())
        if caminho:
            self.entry_arquivo_saida.delete(0, tk.END)
            self.entry_arquivo_saida.insert(0, caminho)
            self.salvar_config() 

    def _agora_historico(self):
        """Retorna data/hora local com fuso para registrar movimentações."""
        return datetime.now().astimezone().isoformat(timespec="seconds")

    def _formatar_data_historico(self, valor):
        if not valor:
            return "Não registrado"
        try:
            data = datetime.fromisoformat(str(valor))
            return data.strftime("%d/%m/%Y às %H:%M")
        except (TypeError, ValueError):
            return str(valor)

    def carregar_historico(self):
        """Carrega o formato atual e mantém compatibilidade com os registros antigos."""
        self.arquivos_processados = {}
        if not os.path.exists(self.arquivo_historico):
            return

        try:
            with open(self.arquivo_historico, "r", encoding="utf-8") as f:
                conteudo = json.load(f)

            if not isinstance(conteudo, dict):
                raise ValueError("O arquivo de histórico não contém uma lista de registros válida.")

            for chave, valor in conteudo.items():
                if isinstance(valor, dict):
                    dados = dict(valor)
                else:
                    # Compatibilidade com versões antigas que salvavam apenas o status.
                    dados = {
                        "nome": os.path.basename(chave),
                        "pasta": self.obter_nome_pasta(chave),
                        "status": str(valor)
                    }

                eh_pasta_manual = str(chave).startswith("PASTA_MANUAL")
                dados.setdefault("nome", os.path.basename(chave))
                dados.setdefault("status", "Em andamento")
                if not eh_pasta_manual:
                    dados["pasta"] = self.obter_nome_pasta(chave)
                else:
                    dados.setdefault("pasta", "--- FECHAMENTO ---")

                # Registros antigos não possuem linha do tempo. Mantemos a lista vazia
                # para não atribuir datas fictícias às atividades passadas.
                if not isinstance(dados.get("eventos"), list):
                    dados["eventos"] = []
                else:
                    dados["eventos"] = [
                        evento for evento in dados["eventos"]
                        if isinstance(evento, dict)
                    ]

                if not dados.get("criado_em") and not dados["eventos"]:
                    # Indica que o item já existia antes da linha do tempo detalhada.
                    dados["cadastro_legado_sem_data"] = True
                elif dados.get("eventos") and not dados.get("criado_em"):
                    primeira_data = dados["eventos"][0].get("data")
                    if primeira_data:
                        dados["criado_em"] = primeira_data

                self.arquivos_processados[chave] = dados

        except Exception as e:
            messagebox.showerror(
                "Erro ao carregar histórico",
                f"Não foi possível ler o arquivo de histórico:\n\n{e}\n\n"
                "O arquivo original foi preservado. Verifique se o JSON não foi alterado manualmente."
            , parent=self.janela_dialogo_ativa())

    def salvar_historico(self):
        """Salva o histórico de forma atômica para reduzir o risco de corrupção."""
        caminho_temporario = None
        try:
            caminho_absoluto = os.path.abspath(self.arquivo_historico)
            pasta_destino = os.path.dirname(caminho_absoluto) or os.getcwd()
            os.makedirs(pasta_destino, exist_ok=True)

            descritor, caminho_temporario = tempfile.mkstemp(
                prefix="historico_",
                suffix=".tmp",
                dir=pasta_destino
            )
            with os.fdopen(descritor, "w", encoding="utf-8") as f:
                json.dump(self.arquivos_processados, f, ensure_ascii=False, indent=4)
                f.flush()
                os.fsync(f.fileno())

            os.replace(caminho_temporario, caminho_absoluto)
            caminho_temporario = None
            return True

        except Exception as e:
            messagebox.showerror(
                "Erro ao salvar histórico",
                f"Não foi possível salvar o histórico.\n\nDetalhe: {e}"
            , parent=self.janela_dialogo_ativa())
            return False
        finally:
            if caminho_temporario and os.path.exists(caminho_temporario):
                try:
                    os.remove(caminho_temporario)
                except OSError:
                    pass

    def registrar_evento_historico(self, id_historico, acao, detalhes=""):
        """Acrescenta uma movimentação ao histórico sem apagar as anteriores."""
        dados = self.arquivos_processados.get(id_historico)
        if not dados:
            return False

        agora = self._agora_historico()
        dados.setdefault("eventos", [])
        if not isinstance(dados["eventos"], list):
            dados["eventos"] = []

        evento = {
            "data": agora,
            "acao": str(acao).strip(),
            "detalhes": str(detalhes).strip()
        }
        dados["eventos"].append(evento)
        if not dados.get("criado_em") and not dados.get("cadastro_legado_sem_data"):
            dados["criado_em"] = agora
        dados["atualizado_em"] = agora

        salvo = self.salvar_historico()
        if salvo:
            self.atualizar_treeview_historico()
            self.atualizar_detalhes_historico()
        return salvo

    def atualizar_status_arquivo(self, id_historico, novo_status, detalhes=""):
        """Atualiza o status e registra a transição na linha do tempo."""
        dados = self.arquivos_processados.get(id_historico)
        if not dados:
            return False

        status_anterior = dados.get("status", "Sem status")
        if status_anterior == novo_status:
            return False

        dados["status"] = novo_status
        transicao = f"Status anterior: {status_anterior}\nNovo status: {novo_status}."
        texto_detalhe = f"{transicao}\n{detalhes}".strip() if detalhes else transicao
        return self.registrar_evento_historico(
            id_historico,
            "Status alterado",
            texto_detalhe
        )

    def adicionar_ao_historico(self, id_historico, nome, pasta):
        if not id_historico:
            return
        if id_historico not in self.arquivos_processados:
            self.arquivos_processados[id_historico] = {
                "nome": nome,
                "pasta": pasta,
                "status": "Em andamento",
                "eventos": []
            }
            self.registrar_evento_historico(
                id_historico,
                "Arquivo registrado",
                "Primeira abertura deste arquivo no Estúdio."
            )

    def importar_pasta_para_historico(self):
        """Localiza arquivos compatíveis em uma pasta e os adiciona à fila sem sobrescrever histórico."""
        extensoes_suportadas = {
            ".pdf", ".docx", ".doc", ".pptx",
            ".xlsx", ".xls", ".csv",
            ".png", ".jpg", ".jpeg"
        }

        pasta_selecionada = filedialog.askdirectory(
            parent=self.root,
            title="Escolha a pasta que deseja adicionar à fila de trabalho",
            mustexist=True
        )
        if not pasta_selecionada:
            return

        pasta_selecionada = os.path.normpath(os.path.abspath(pasta_selecionada))
        arquivos_encontrados = []
        erros_leitura = []

        def registrar_erro_pasta(erro):
            erros_leitura.append(str(erro))

        pastas_ignoradas = {
            ".git", "__pycache__", "$RECYCLE.BIN", "System Volume Information"
        }

        try:
            for raiz, diretorios, nomes_arquivos in os.walk(
                pasta_selecionada,
                onerror=registrar_erro_pasta
            ):
                diretorios[:] = [
                    nome for nome in diretorios
                    if nome not in pastas_ignoradas and not nome.startswith(".")
                ]

                for nome in nomes_arquivos:
                    if nome.startswith("~$") or nome.startswith("."):
                        continue

                    extensao = os.path.splitext(nome)[1].lower()
                    if extensao not in extensoes_suportadas:
                        continue

                    caminho = os.path.normpath(os.path.abspath(os.path.join(raiz, nome)))
                    if os.path.isfile(caminho):
                        arquivos_encontrados.append(caminho)

        except Exception as e:
            messagebox.showerror(
                "Erro ao percorrer pasta",
                f"Não foi possível listar os arquivos da pasta escolhida.\n\nDetalhe: {e}",
                parent=self.root
            )
            return

        if not arquivos_encontrados:
            mensagem = (
                "Não encontrei arquivos compatíveis com o Estúdio nesta pasta ou em suas subpastas.\n\n"
                "Formatos aceitos: PDF, Word, PowerPoint, Excel, CSV e imagens."
            )
            if erros_leitura:
                mensagem += f"\n\nPastas sem acesso: {len(erros_leitura)}."
            messagebox.showinfo(
                "Nenhum arquivo compatível",
                mensagem,
                parent=self.root
            )
            return

        # Compara caminhos normalizados para não duplicar um mesmo arquivo por diferença de barras ou maiúsculas.
        chaves_existentes = {}
        for chave in self.arquivos_processados:
            if str(chave).startswith("PASTA_MANUAL"):
                continue
            try:
                normalizada = os.path.normcase(os.path.normpath(os.path.abspath(chave)))
                chaves_existentes[normalizada] = chave
            except (OSError, TypeError, ValueError):
                continue

        adicionados = 0
        ja_cadastrados = 0
        agora = self._agora_historico()

        for caminho in sorted(set(arquivos_encontrados), key=lambda p: p.casefold()):
            chave_normalizada = os.path.normcase(os.path.normpath(os.path.abspath(caminho)))
            if chave_normalizada in chaves_existentes:
                # O status e a linha do tempo já existentes são preservados integralmente.
                ja_cadastrados += 1
                continue

            nome = os.path.basename(caminho)
            caminho_relativo = os.path.relpath(os.path.dirname(caminho), pasta_selecionada)
            if caminho_relativo == ".":
                caminho_relativo = os.path.basename(pasta_selecionada) or pasta_selecionada

            self.arquivos_processados[caminho] = {
                "nome": nome,
                "pasta": self.obter_nome_pasta(caminho),
                "status": "Não iniciado",
                "eventos": [{
                    "data": agora,
                    "acao": "Adicionado à fila da pasta",
                    "detalhes": (
                        f"Arquivo localizado em '{caminho_relativo}'. "
                        "Aguardando abertura e processamento."
                    )
                }],
                "criado_em": agora,
                "atualizado_em": agora,
                "fila_origem": pasta_selecionada,
                "fila_relativa": caminho_relativo
            }
            chaves_existentes[chave_normalizada] = caminho
            adicionados += 1

        if adicionados:
            salvo = self.salvar_historico()
            if not salvo:
                return
            self.atualizar_treeview_historico()

        # Limpa pesquisa e filtro para que o usuário veja imediatamente os arquivos recém-importados.
        if self.entry_busca_hist and self.entry_busca_hist.winfo_exists():
            self.entry_busca_hist.delete(0, tk.END)
        if self.combo_filtro_status_hist and self.combo_filtro_status_hist.winfo_exists():
            self.combo_filtro_status_hist.set("Todos os status")
        if self.tree_hist and self.tree_hist.winfo_exists():
            self.atualizar_treeview_historico()

        resumo = (
            f"Pasta importada:\n{pasta_selecionada}\n\n"
            f"Novos arquivos adicionados à fila: {adicionados}\n"
            f"Arquivos que já estavam no histórico: {ja_cadastrados}\n"
            f"Total de arquivos compatíveis encontrados: {len(set(arquivos_encontrados))}"
        )
        if erros_leitura:
            resumo += f"\n\nPastas sem permissão de leitura: {len(erros_leitura)}"
        resumo += (
            "\n\nOs novos arquivos estão com status 'Não iniciado'. "
            "Dê duplo clique em um item para abrir no Estúdio."
        )

        parent = self.root
        messagebox.showinfo("Fila de trabalho atualizada", resumo, parent=parent)

    def adicionar_mes_manual(self):
        parent = self.root
        mes = simpledialog.askstring(
            "Adicionar referência",
            "Digite o mês/ano ou nome da pasta para acompanhar:\n\nExemplo: JANEIRO 2027",
            parent=parent
        )
        if not mes or not mes.strip():
            return

        nome = mes.strip().upper()
        id_mes = f"PASTA_MANUAL_{nome}"
        if id_mes in self.arquivos_processados:
            messagebox.showinfo("Já cadastrado", f"A referência '{nome}' já existe no histórico.", parent=parent)
            return

        self.arquivos_processados[id_mes] = {
            "nome": f"📁 {nome}",
            "pasta": "--- REFERÊNCIAS MANUAIS ---",
            "status": "Concluído",
            "eventos": []
        }
        self.registrar_evento_historico(
            id_mes,
            "Referência criada",
            "Referência manual adicionada para organização do acompanhamento."
        )

    def copiar_nao_encontrados(self):
        status_pendentes = {"Não iniciado", "Parei nesse", "Não encontrado", "Indecifrável"}
        pendentes = []
        for caminho, dados in self.arquivos_processados.items():
            if caminho.startswith("PASTA_MANUAL"):
                continue
            if dados.get("status") in status_pendentes:
                pendentes.append(
                    f"• {dados.get('nome', os.path.basename(caminho))} | "
                    f"Status: {dados.get('status', 'Sem status')} | "
                    f"Local: {dados.get('pasta', 'Não informado')} | "
                    f"Caminho: {caminho}"
                )

        if not pendentes:
            messagebox.showinfo("Sem pendências", "Não há arquivos parados, não encontrados ou indecifráveis.", parent=self.janela_dialogo_ativa())
            return

        texto = "ARQUIVOS QUE PRECISAM DE ATENÇÃO\n\n" + "\n".join(pendentes)
        self.root.clipboard_clear()
        self.root.clipboard_append(texto)
        messagebox.showinfo("Lista copiada", f"{len(pendentes)} arquivo(s) copiado(s) para a área de transferência.", parent=self.janela_dialogo_ativa())

    def atualizar_treeview_historico(self):
        if not self.tree_hist or not self.tree_hist.winfo_exists():
            return

        busca = self.entry_busca_hist.get().strip().casefold() if self.entry_busca_hist else ""
        filtro = self.combo_filtro_status_hist.get() if self.combo_filtro_status_hist else "Todos os status"
        selecionado_anterior = self.item_historico_selecionado

        registros = list(self.arquivos_processados.items())
        total_arquivos = [
            (chave, dados) for chave, dados in registros
            if not str(chave).startswith("PASTA_MANUAL")
        ]
        nao_iniciados = sum(1 for _, d in total_arquivos if d.get("status") == "Não iniciado")
        concluidos = sum(1 for _, d in total_arquivos if d.get("status") == "Concluído")
        andamento = sum(1 for _, d in total_arquivos if d.get("status") == "Em andamento")
        revisar = sum(
            1 for _, d in total_arquivos
            if d.get("status") in {"Parei nesse", "Não encontrado", "Indecifrável"}
        )

        for chave, quantidade in {
            "total": len(total_arquivos),
            "nao_iniciados": nao_iniciados,
            "concluidos": concluidos,
            "andamento": andamento,
            "revisar": revisar
        }.items():
            label = self.labels_resumo_hist.get(chave)
            if label and label.winfo_exists():
                label.config(text=str(quantidade))

        for item in self.tree_hist.get_children():
            self.tree_hist.delete(item)

        registros_ordenados = sorted(
            registros,
            key=lambda item: (
                item[1].get("atualizado_em", ""),
                str(item[1].get("nome", "")).casefold()
            ),
            reverse=True
        )

        visiveis = set()
        for chave, dados in registros_ordenados:
            nome = str(dados.get("nome", os.path.basename(chave)))
            pasta = str(dados.get("fila_relativa") or dados.get("pasta", ""))
            status = str(dados.get("status", "Sem status"))
            caminho = "" if str(chave).startswith("PASTA_MANUAL") else str(chave)
            origem_fila = str(dados.get("fila_origem", ""))
            ultima = dados.get("eventos", [])
            ultima_acao = ultima[-1].get("acao", "Movimentação não registrada") if ultima else "Histórico anterior"
            data_atualizacao = self._formatar_data_historico(dados.get("atualizado_em"))

            texto_busca = f"{nome} {pasta} {caminho} {status} {origem_fila}".casefold()
            if busca and busca not in texto_busca:
                continue
            if filtro != "Todos os status" and status != filtro:
                continue

            tags = (status,) if status in {
                "Não iniciado", "Concluído", "Em andamento", "Parei nesse", "Não encontrado", "Indecifrável"
            } else ("Sem status",)

            self.tree_hist.insert(
                "",
                tk.END,
                iid=chave,
                values=(nome, pasta, status, data_atualizacao, ultima_acao),
                tags=tags
            )
            visiveis.add(chave)

        if selecionado_anterior in visiveis:
            self.tree_hist.selection_set(selecionado_anterior)
            self.tree_hist.focus(selecionado_anterior)
        else:
            self.item_historico_selecionado = None
            self.atualizar_detalhes_historico()

        total_visivel = len(visiveis)
        if hasattr(self, "lbl_resultado_hist") and self.lbl_resultado_hist.winfo_exists():
            self.lbl_resultado_hist.config(text=f"{total_visivel} registro(s) exibido(s)")

    def atualizar_detalhes_historico(self, event=None):
        if not self.txt_hist_eventos or not self.txt_hist_eventos.winfo_exists():
            return

        selecao = self.tree_hist.selection() if self.tree_hist and self.tree_hist.winfo_exists() else ()
        chave = selecao[0] if selecao else self.item_historico_selecionado
        dados = self.arquivos_processados.get(chave) if chave else None

        self.txt_hist_eventos.config(state=tk.NORMAL)
        self.txt_hist_eventos.delete("1.0", tk.END)

        if not dados:
            self.item_historico_selecionado = None
            self.lbl_hist_detalhe_nome.config(text="Selecione um registro")
            self.lbl_hist_detalhe_status.config(text="STATUS: —", bg="#ecf0f1", fg="#566573")
            self.lbl_hist_detalhe_pasta.config(text="Local: —")
            self.lbl_hist_detalhe_caminho.config(text="Caminho: —")
            self.lbl_hist_detalhe_datas.config(text="Datas: —")
            self.txt_hist_eventos.insert(
                tk.END,
                "Selecione um arquivo na lista para consultar os detalhes e as movimentações."
            )
            self.txt_hist_eventos.config(state=tk.DISABLED)
            return

        self.item_historico_selecionado = chave
        nome = dados.get("nome", os.path.basename(chave))
        status = dados.get("status", "Sem status")
        pasta = dados.get("fila_relativa") or dados.get("pasta", "Não informado")
        eh_manual = str(chave).startswith("PASTA_MANUAL")
        caminho = "Referência manual (não é um arquivo físico)" if eh_manual else str(chave)
        origem_fila = dados.get("fila_origem")

        cores = {
            "Não iniciado": ("#f4f6f7", "#566573"),
            "Concluído": ("#e8f6ef", "#196f3d"),
            "Em andamento": ("#ebf5fb", "#21618c"),
            "Parei nesse": ("#fef5e7", "#9c640c"),
            "Não encontrado": ("#f5eef8", "#6c3483"),
            "Indecifrável": ("#f2f3f4", "#626567")
        }
        fundo, texto = cores.get(status, ("#ecf0f1", "#566573"))

        self.lbl_hist_detalhe_nome.config(text=nome)
        self.lbl_hist_detalhe_status.config(text=f"STATUS: {status.upper()}", bg=fundo, fg=texto)
        self.lbl_hist_detalhe_pasta.config(text=f"Local: {pasta}")
        texto_caminho = f"Caminho: {caminho}"
        if origem_fila and not eh_manual:
            texto_caminho += f"\nPasta importada: {origem_fila}"
        self.lbl_hist_detalhe_caminho.config(text=texto_caminho)
        data_cadastro = (
            "Anterior ao histórico detalhado (data não disponível)"
            if dados.get("cadastro_legado_sem_data")
            else self._formatar_data_historico(dados.get("criado_em"))
        )
        self.lbl_hist_detalhe_datas.config(
            text=(
                f"Cadastrado: {data_cadastro}\n"
                f"Última atualização: {self._formatar_data_historico(dados.get('atualizado_em'))}"
            )
        )

        eventos = dados.get("eventos", [])
        if not eventos:
            self.txt_hist_eventos.insert(
                tk.END,
                "Este registro veio de uma versão anterior do histórico.\n\n"
                "Na versão antiga, o programa guardava somente o status atual. "
                "Por isso, não existem datas ou movimentações anteriores disponíveis. "
                "As próximas alterações serão registradas aqui."
            )
        else:
            for evento in reversed(eventos):
                data = self._formatar_data_historico(evento.get("data"))
                acao = evento.get("acao", "Movimentação")
                detalhes = evento.get("detalhes", "")
                self.txt_hist_eventos.insert(tk.END, f"{data}\n")
                self.txt_hist_eventos.insert(tk.END, f"{acao}\n", "acao")
                if detalhes:
                    self.txt_hist_eventos.insert(tk.END, f"{detalhes}\n")
                self.txt_hist_eventos.insert(tk.END, "\n")

        self.txt_hist_eventos.tag_configure("acao", font=("Segoe UI", 9, "bold"), foreground="#2c3e50")
        self.txt_hist_eventos.config(state=tk.DISABLED)

        if self.var_status_hist:
            self.var_status_hist.set(status)

    def abrir_item_historico(self):
        selecao = self.tree_hist.selection() if self.tree_hist and self.tree_hist.winfo_exists() else ()
        if not selecao:
            messagebox.showwarning("Selecione um registro", "Escolha um arquivo na lista primeiro.", parent=self.root)
            return

        chave = selecao[0]
        if str(chave).startswith("PASTA_MANUAL"):
            messagebox.showinfo("Referência manual", "Este item é apenas uma referência de organização; não corresponde a um arquivo para abrir.", parent=self.root)
            return
        if not os.path.isfile(chave):
            messagebox.showwarning(
                "Arquivo indisponível",
                "O registro foi mantido no histórico, mas o arquivo não está acessível neste momento.\n\n"
                "Verifique se a unidade de rede está conectada ou se o arquivo foi movido.",
                parent=self.root
            )
            return

        self.abrir_arquivo_por_caminho(chave)
        self.app_notebook.select(self.workspace_page)
        arquivo_aberto = any(
            os.path.normcase(os.path.normpath(dados.get("id_hist", ""))) ==
            os.path.normcase(os.path.normpath(chave))
            for dados in self.abas_abertas.values()
        )
        if arquivo_aberto:
            dados_historico = self.arquivos_processados.get(chave, {})
            if dados_historico.get("status") == "Não iniciado":
                self.atualizar_status_arquivo(
                    chave,
                    "Em andamento",
                    detalhes="Arquivo aberto a partir da fila de trabalho."
                )
        extensao = os.path.splitext(chave)[1].lower()
        if extensao not in {".xlsx", ".xls", ".csv", ".doc"}:
            self.root.lift()
        else:
            self.root.lower()

    def aplicar_status_selecionado_historico(self):
        selecao = self.tree_hist.selection() if self.tree_hist and self.tree_hist.winfo_exists() else ()
        if not selecao:
            messagebox.showwarning("Selecione um registro", "Escolha um arquivo antes de alterar o status.", parent=self.root)
            return

        chave = selecao[0]
        if str(chave).startswith("PASTA_MANUAL"):
            messagebox.showwarning("Referência manual", "O status das referências manuais não é alterado por este controle.", parent=self.root)
            return

        novo_status = self.var_status_hist.get() if self.var_status_hist else ""
        if not novo_status:
            return
        atual = self.arquivos_processados.get(chave, {}).get("status")
        if atual == novo_status:
            messagebox.showinfo("Nenhuma alteração", "Este registro já possui esse status.", parent=self.root)
            return

        self.atualizar_status_arquivo(
            chave,
            novo_status,
            detalhes=f"Status alterado manualmente de '{atual}' para '{novo_status}'."
        )
        self.atualizar_detalhes_historico()

    def remover_registro_historico(self):
        selecao = self.tree_hist.selection() if self.tree_hist and self.tree_hist.winfo_exists() else ()
        if not selecao:
            messagebox.showwarning("Selecione um registro", "Escolha o registro que deseja remover.", parent=self.root)
            return

        chave = selecao[0]
        dados = self.arquivos_processados.get(chave, {})
        nome = dados.get("nome", chave)
        resposta = messagebox.askyesno(
            "Remover do histórico",
            f"Deseja remover apenas o registro de '{nome}' do histórico?\n\n"
            "O arquivo original NÃO será apagado do computador ou da rede.",
            parent=self.root
        )
        if not resposta:
            return

        self.arquivos_processados.pop(chave, None)
        self.salvar_historico()
        self.item_historico_selecionado = None
        self.atualizar_treeview_historico()
        self.atualizar_detalhes_historico()

    def _montar_dashboard_principal(self, parent):
        """Constrói o painel de fila, status e linha do tempo dentro da janela principal."""
        # Cabeçalho do dashboard
        topo = tk.Frame(parent, bg="#172b4d", padx=20, pady=14)
        topo.pack(fill=tk.X)
        tk.Label(
            topo,
            text="PAINEL DE PROCESSAMENTO",
            bg="#172b4d",
            fg="white",
            font=("Segoe UI", 16, "bold")
        ).pack(anchor="w")
        tk.Label(
            topo,
            text="Organize a fila, abra documentos no extrator e acompanhe cada devolutiva.",
            bg="#172b4d",
            fg="#d5dfeb",
            font=("Segoe UI", 9)
        ).pack(anchor="w", pady=(3, 0))

        # Indicadores
        frame_resumo = tk.Frame(parent, padx=12, pady=10, bg="#f3f6fa")
        frame_resumo.pack(fill=tk.X)
        definicoes_cards = [
            ("total", "ARQUIVOS NA FILA", "#34495e"),
            ("nao_iniciados", "NÃO INICIADOS", "#667085"),
            ("andamento", "EM ANDAMENTO", "#21618c"),
            ("concluidos", "CONCLUÍDOS", "#196f3d"),
            ("revisar", "PRECISAM DE ATENÇÃO", "#9c640c")
        ]
        self.labels_resumo_hist = {}
        for chave, titulo, cor in definicoes_cards:
            card = tk.Frame(
                frame_resumo,
                bg="white",
                padx=13,
                pady=8,
                highlightbackground="#d8e0e8",
                highlightthickness=1
            )
            card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
            tk.Label(
                card,
                text=titulo,
                bg="white",
                fg="#667085",
                font=("Segoe UI", 8, "bold")
            ).pack(anchor="w")
            valor = tk.Label(
                card,
                text="0",
                bg="white",
                fg=cor,
                font=("Segoe UI", 20, "bold")
            )
            valor.pack(anchor="w", pady=(1, 0))
            self.labels_resumo_hist[chave] = valor

        # Barra de busca e ações da fila
        frame_filtros = tk.Frame(parent, bg="white", padx=14, pady=9)
        frame_filtros.pack(fill=tk.X, padx=12, pady=(0, 9))

        tk.Label(
            frame_filtros,
            text="Buscar arquivo:",
            bg="white",
            fg="#34495e",
            font=("Segoe UI", 9, "bold")
        ).pack(side=tk.LEFT)

        self.entry_busca_hist = tk.Entry(frame_filtros, font=("Segoe UI", 10), width=30)
        self.entry_busca_hist.pack(side=tk.LEFT, padx=(7, 12), ipady=4)
        self.entry_busca_hist.bind("<KeyRelease>", lambda e: self.atualizar_treeview_historico())

        tk.Label(
            frame_filtros,
            text="Status:",
            bg="white",
            fg="#34495e",
            font=("Segoe UI", 9, "bold")
        ).pack(side=tk.LEFT)

        self.combo_filtro_status_hist = ttk.Combobox(
            frame_filtros,
            values=[
                "Todos os status", "Não iniciado", "Em andamento",
                "Parei nesse", "Concluído", "Não encontrado", "Indecifrável"
            ],
            state="readonly",
            width=17
        )
        self.combo_filtro_status_hist.set("Todos os status")
        self.combo_filtro_status_hist.pack(side=tk.LEFT, padx=7)
        self.combo_filtro_status_hist.bind(
            "<<ComboboxSelected>>",
            lambda e: self.atualizar_treeview_historico()
        )

        self.lbl_resultado_hist = tk.Label(
            frame_filtros,
            text="",
            bg="white",
            fg="#667085",
            font=("Segoe UI", 9)
        )
        self.lbl_resultado_hist.pack(side=tk.LEFT, padx=8)

        tk.Button(
            frame_filtros,
            text="📁 Importar pasta",
            bg="#2874a6",
            fg="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=6,
            command=self.importar_pasta_para_historico
        ).pack(side=tk.RIGHT, padx=3)

        tk.Button(
            frame_filtros,
            text="📄 Adicionar arquivo",
            bg="#196f3d",
            fg="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=6,
            command=self.carregar_arquivo
        ).pack(side=tk.RIGHT, padx=3)

        tk.Button(
            frame_filtros,
            text="📋 Copiar pendências",
            bg="#d68910",
            fg="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=6,
            command=self.copiar_nao_encontrados
        ).pack(side=tk.RIGHT, padx=3)

        tk.Button(
            frame_filtros,
            text="➕ Referência",
            bg="#6c3483",
            fg="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=6,
            command=self.adicionar_mes_manual
        ).pack(side=tk.RIGHT, padx=3)

        # Área central: tabela da fila e painel de detalhes.
        principal = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        principal.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))

        frame_lista = tk.LabelFrame(
            principal,
            text="  FILA DE ARQUIVOS  ",
            font=("Segoe UI", 9, "bold"),
            padx=8,
            pady=8,
            bg="#f8fafc",
            fg="#34495e"
        )
        principal.add(frame_lista, weight=7)

        colunas = ("arquivo", "pasta", "status", "atualizado", "movimentacao")
        self.tree_hist = ttk.Treeview(
            frame_lista,
            columns=colunas,
            show="headings",
            selectmode="browse"
        )
        self.tree_hist.heading("arquivo", text="Arquivo")
        self.tree_hist.heading("pasta", text="Pasta / Local")
        self.tree_hist.heading("status", text="Status")
        self.tree_hist.heading("atualizado", text="Atualizado")
        self.tree_hist.heading("movimentacao", text="Última movimentação")
        self.tree_hist.column("arquivo", width=225, minwidth=150, anchor="w")
        self.tree_hist.column("pasta", width=150, minwidth=100, anchor="w")
        self.tree_hist.column("status", width=105, minwidth=95, anchor="center")
        self.tree_hist.column("atualizado", width=130, minwidth=115, anchor="center")
        self.tree_hist.column("movimentacao", width=150, minwidth=120, anchor="w")

        barra_y = ttk.Scrollbar(frame_lista, orient=tk.VERTICAL, command=self.tree_hist.yview)
        barra_x = ttk.Scrollbar(frame_lista, orient=tk.HORIZONTAL, command=self.tree_hist.xview)
        self.tree_hist.configure(yscrollcommand=barra_y.set, xscrollcommand=barra_x.set)
        self.tree_hist.grid(row=0, column=0, sticky="nsew")
        barra_y.grid(row=0, column=1, sticky="ns")
        barra_x.grid(row=1, column=0, sticky="ew")
        frame_lista.grid_rowconfigure(0, weight=1)
        frame_lista.grid_columnconfigure(0, weight=1)

        self.tree_hist.tag_configure("Não iniciado", foreground="#667085", background="#f2f4f7")
        self.tree_hist.tag_configure("Concluído", foreground="#196f3d", background="#edf7f1")
        self.tree_hist.tag_configure("Em andamento", foreground="#21618c")
        self.tree_hist.tag_configure("Parei nesse", foreground="#9c640c", background="#fef9e7")
        self.tree_hist.tag_configure("Não encontrado", foreground="#6c3483", background="#f5eef8")
        self.tree_hist.tag_configure("Indecifrável", foreground="#626567", background="#f2f3f4")
        self.tree_hist.tag_configure("Sem status", foreground="#566573")
        self.tree_hist.bind("<<TreeviewSelect>>", self.atualizar_detalhes_historico)
        self.tree_hist.bind("<Double-1>", lambda e: self.abrir_item_historico())

        frame_detalhes = tk.LabelFrame(
            principal,
            text="  DETALHES E AÇÕES  ",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=10,
            bg="white",
            fg="#34495e"
        )
        principal.add(frame_detalhes, weight=4)

        self.lbl_hist_detalhe_nome = tk.Label(
            frame_detalhes,
            text="Selecione um arquivo na fila",
            font=("Segoe UI", 11, "bold"),
            fg="#243447",
            bg="white",
            wraplength=330,
            justify=tk.LEFT
        )
        self.lbl_hist_detalhe_nome.pack(fill=tk.X, anchor="w", pady=(2, 8))

        self.lbl_hist_detalhe_status = tk.Label(
            frame_detalhes,
            text="STATUS: —",
            bg="#ecf0f1",
            fg="#566573",
            font=("Segoe UI", 9, "bold"),
            padx=9,
            pady=5
        )
        self.lbl_hist_detalhe_status.pack(anchor="w", pady=(0, 8))

        self.lbl_hist_detalhe_pasta = tk.Label(
            frame_detalhes,
            text="Local: —",
            font=("Segoe UI", 9),
            fg="#566573",
            bg="white",
            wraplength=330,
            justify=tk.LEFT
        )
        self.lbl_hist_detalhe_pasta.pack(fill=tk.X, anchor="w", pady=2)

        self.lbl_hist_detalhe_caminho = tk.Label(
            frame_detalhes,
            text="Caminho: —",
            font=("Segoe UI", 8),
            fg="#7b7d7d",
            bg="white",
            wraplength=330,
            justify=tk.LEFT
        )
        self.lbl_hist_detalhe_caminho.pack(fill=tk.X, anchor="w", pady=2)

        self.lbl_hist_detalhe_datas = tk.Label(
            frame_detalhes,
            text="Datas: —",
            font=("Segoe UI", 8),
            fg="#7b7d7d",
            bg="white",
            justify=tk.LEFT
        )
        self.lbl_hist_detalhe_datas.pack(fill=tk.X, anchor="w", pady=(5, 9))

        frame_abrir = tk.Frame(frame_detalhes, bg="white")
        frame_abrir.pack(fill=tk.X, pady=(0, 8))
        tk.Button(
            frame_abrir,
            text="📂 Abrir na área de extração",
            bg="#2874a6",
            fg="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=9,
            pady=7,
            command=self.abrir_item_historico
        ).pack(fill=tk.X)

        ttk.Separator(frame_detalhes, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=7)
        tk.Label(
            frame_detalhes,
            text="ALTERAR STATUS",
            font=("Segoe UI", 9, "bold"),
            fg="#34495e",
            bg="white"
        ).pack(anchor="w", pady=(1, 3))

        self.var_status_hist = tk.StringVar(master=parent, value="Em andamento")
        combo_status = ttk.Combobox(
            frame_detalhes,
            textvariable=self.var_status_hist,
            values=[
                "Não iniciado", "Em andamento", "Parei nesse",
                "Concluído", "Não encontrado", "Indecifrável"
            ],
            state="readonly"
        )
        combo_status.pack(fill=tk.X, pady=(2, 5))
        tk.Button(
            frame_detalhes,
            text="✓ Aplicar status",
            bg="#196f3d",
            fg="white",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=9,
            pady=7,
            command=self.aplicar_status_selecionado_historico
        ).pack(fill=tk.X)

        ttk.Separator(frame_detalhes, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=8)
        tk.Label(
            frame_detalhes,
            text="LINHA DO TEMPO",
            font=("Segoe UI", 9, "bold"),
            fg="#34495e",
            bg="white"
        ).pack(anchor="w", pady=(1, 4))

        self.txt_hist_eventos = scrolledtext.ScrolledText(
            frame_detalhes,
            wrap=tk.WORD,
            font=("Segoe UI", 8),
            height=9,
            bg="#f8fafc",
            fg="#344054",
            padx=8,
            pady=6
        )
        self.txt_hist_eventos.pack(fill=tk.BOTH, expand=True)

        tk.Button(
            frame_detalhes,
            text="Remover apenas do histórico",
            bg="#f2f4f7",
            fg="#922b21",
            relief=tk.FLAT,
            font=("Segoe UI", 8),
            padx=8,
            pady=5,
            command=self.remover_registro_historico
        ).pack(fill=tk.X, pady=(7, 0))

        self.atualizar_treeview_historico()
        self.atualizar_detalhes_historico()

    def mostrar_historico(self):
        """Navega para o dashboard integrado, sem abrir outra janela."""
        if not hasattr(self, "app_notebook") or not self.app_notebook.winfo_exists():
            return
        self.atualizar_treeview_historico()
        self.app_notebook.select(self.dashboard_page)

    def executar_busca(self):
        self.lbl_resultado_busca.config(text="")
        id_aba_atual = self.notebook.select()
        if not id_aba_atual or id_aba_atual not in self.abas_abertas: return
        dados_aba = self.abas_abertas[id_aba_atual]
        if dados_aba["tipo"] in ["excel", "externo"]: return
        widget_txt = dados_aba["widget"]
        widget_txt.tag_remove("busca", "1.0", tk.END) 
        palavra = self.entry_busca.get().strip()
        if not palavra: return
        widget_txt.tag_configure("busca", background="#f1c40f", foreground="black") 
        idx = "1.0"
        contagem = 0
        while True:
            idx = widget_txt.search(palavra, idx, nocase=True, stopindex=tk.END)
            if not idx: break
            fim_idx = f"{idx}+{len(palavra)}c"
            widget_txt.tag_add("busca", idx, fim_idx)
            idx = fim_idx
            contagem += 1
        if contagem > 0:
            self.lbl_resultado_busca.config(text=f"📊 {contagem} res", fg="#27ae60")
            primeiro = widget_txt.search(palavra, "1.0", nocase=True, stopindex=tk.END)
            if primeiro:
                widget_txt.see(primeiro)
                self.ultimo_indice_busca = f"{primeiro}+{len(palavra)}c"
        else: self.lbl_resultado_busca.config(text="❌ 0 res", fg="#c0392b")

    def proxima_busca(self):
        id_aba_atual = self.notebook.select()
        if not id_aba_atual or id_aba_atual not in self.abas_abertas: return
        dados_aba = self.abas_abertas[id_aba_atual]
        if dados_aba["tipo"] in ["excel", "externo"]: return
        widget_txt = dados_aba["widget"]
        palavra = self.entry_busca.get().strip()
        if not palavra: return
        prox = widget_txt.search(palavra, self.ultimo_indice_busca, nocase=True, stopindex=tk.END)
        if not prox: prox = widget_txt.search(palavra, "1.0", nocase=True, stopindex=tk.END)
        if prox:
            widget_txt.see(prox)
            self.ultimo_indice_busca = f"{prox}+{len(palavra)}c"

    def limpar_busca(self):
        self.entry_busca.delete(0, tk.END)
        self.lbl_resultado_busca.config(text="")
        for id_aba in self.abas_abertas:
            dados = self.abas_abertas[id_aba]
            if dados["tipo"] not in ["excel", "externo"]:
                try: dados["widget"].tag_remove("busca", "1.0", tk.END)
                except: pass
        self.ultimo_indice_busca = "1.0"

if __name__ == "__main__":
    root = tk.Tk()
    app = AssistenteTriagem(root)
    root.mainloop()
